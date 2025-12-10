import streamlit as st
import pandas as pd
from io import BytesIO

from openpyxl import load_workbook
from docx import Document
from docx.shared import Inches
from openai import OpenAI
from PIL import Image as PILImage


st.set_page_config(
    page_title="Gerador de eBook a partir de Excel",
    page_icon="📘",
    layout="centered",
)

EMU_PER_INCH = 914400  # unidade interna usada pelo Word


def limitar_tabela(df: pd.DataFrame, max_rows: int = 30, max_cols: int = 15) -> pd.DataFrame:
    """
    Limita a quantidade de linhas e colunas usadas no prompt,
    para não explodir o custo de tokens.
    """
    if df is None or df.empty:
        return df

    df_lim = df.copy()

    if max_rows is not None:
        df_lim = df_lim.head(max_rows)

    if max_cols is not None:
        df_lim = df_lim.iloc[:, :max_cols]

    return df_lim


def montar_prompt(sheet_name: str, tabela_resumo: str) -> str:
    linhas = [
        "Você é um escritor profissional de eBooks em português.",
        "",
        f"Crie um capítulo de livro baseado no conteúdo da aba '{sheet_name}' de um arquivo Excel.",
        "",
        "Use as seguintes informações estruturadas como base (linhas e colunas da planilha):",
        "",
        "```text",
        tabela_resumo or "[SEM DADOS TABULARES NESTA ABA]",
        "```",
        "",
        "Regras:",
        "- Escreva em tom didático e envolvente.",
        "- Explique o que esses dados significam na prática, como se fosse um livro.",
        "- Organize o texto com título e subtítulos, mas sem usar marcação Markdown.",
        "- Não repita a tabela nem use formato de lista; escreva em parágrafos corridos.",
        "- Linguagem direcionada a leitores leigos, sem exagerar em termos técnicos.",
        "- Mantenha um tamanho próximo de 2 a 3 páginas A4, mas sem citar páginas no texto.",
    ]
    return "\n".join(linhas)


def adicionar_imagem_redimensionada(document: Document, img_bytes: bytes, max_width_inches: float) -> None:
    """
    Adiciona uma imagem ao documento, redimensionando para caber na largura máxima
    do conteúdo da página, mantendo a proporção.
    """
    stream = BytesIO(img_bytes)

    try:
        img = PILImage.open(stream)
        w_px, h_px = img.size
        # Pega o DPI, se existir, senão assume 96
        dpi = img.info.get("dpi", (96, 96))[0] or 96
        original_width_in = w_px / dpi

        # Limita à largura máxima da página
        if original_width_in > max_width_inches:
            target_width_in = max_width_inches
        else:
            target_width_in = original_width_in

    except Exception:
        # Se der qualquer problema ao ler com PIL, usa a largura máxima direto
        target_width_in = max_width_inches

    # Volta o ponteiro pro início antes de mandar pro python-docx
    stream.seek(0)
    document.add_picture(stream, width=Inches(target_width_in))


def main():
    st.title("📘 Gerador de eBook a partir de Excel")
    st.write(
        """
        Envie um arquivo Excel (`.xlsx` ou `.xlsm`) e gere um eBook em **.docx**
        com um capítulo para cada aba, usando a OpenAI para transformar as tabelas
        em texto de livro. Imagens presentes nas abas serão adicionadas como figuras,
        ajustadas automaticamente ao tamanho da página.
        """
    )

    uploaded_file = st.file_uploader(
        "Envie o arquivo Excel",
        type=["xlsx", "xlsm"],
    )

    # Lê a chave da OpenAI a partir dos secrets do Streamlit Cloud
    if "OPENAI_API_KEY" in st.secrets:
        api_key = st.secrets["OPENAI_API_KEY"]
    else:
        api_key = None

    if not api_key:
        st.warning(
            "⚠️ Nenhuma chave da OpenAI encontrada em `st.secrets`.\n\n"
            "No Streamlit Cloud, crie um secret chamado `OPENAI_API_KEY` "
            "com a sua chave da OpenAI para habilitar a geração do eBook."
        )

    client = None
    if api_key:
        client = OpenAI(api_key=api_key)

    if uploaded_file is not None and client is not None:
        if st.button("Gerar eBook"):
            # Lê bytes do arquivo enviado
            file_bytes = uploaded_file.getvalue()
            excel_name = uploaded_file.name.rsplit(".", 1)[0]

            # Abre o Excel com openpyxl para acesso às imagens
            try:
                wb = load_workbook(BytesIO(file_bytes), data_only=True)
            except Exception as e:
                st.error(f"Erro ao ler o arquivo Excel com openpyxl: {e}")
                return

            # Cria o documento do eBook
            document = Document()
            document.add_heading(f"EBook gerado a partir de '{excel_name}'", level=0)
            document.add_paragraph(
                "Este eBook foi gerado automaticamente a partir das abas do arquivo Excel anexado."
            )

            # Calcula largura máxima útil da página (descontando margens)
            section = document.sections[0]
            page_width_emu = section.page_width - section.left_margin - section.right_margin
            max_width_inches = page_width_emu / EMU_PER_INCH

            # Percorre todas as abas da planilha
            for sheet_name in wb.sheetnames:
                ws = wb[sheet_name]

                # Lê o conteúdo tabular da aba com pandas
                try:
                    df = pd.read_excel(BytesIO(file_bytes), sheet_name=sheet_name)
                except Exception:
                    df = pd.DataFrame()

                # Imagens da aba
                images = getattr(ws, "_images", [])

                # Se não há dados nem imagens, ignora essa aba
                if df.dropna(how="all").empty and len(images) == 0:
                    continue

                st.write(f"✏️ Processando aba: **{sheet_name}**")

                # Limita a tabela que vai para o prompt para evitar textos gigantes
                tabela_resumo = ""
                if not df.empty:
                    df_lim = limitar_tabela(df)
                    tabela_resumo = df_lim.to_string(index=False)

                # Monta o prompt
                prompt = montar_prompt(sheet_name, tabela_resumo)

                # Chamada à OpenAI para gerar o texto do capítulo
                with st.spinner(f"Gerando texto da aba {sheet_name} com a OpenAI..."):
                    try:
                        response = client.responses.create(
                            model="gpt-4.1-mini",
                            input=prompt,
                        )
                        if hasattr(response, "output_text"):
                            chapter_text = response.output_text
                        else:
                            chapter_text = str(response)
                    except Exception as e:
                        chapter_text = (
                            f"[Falha ao gerar capítulo para a aba {sheet_name}: {e}]"
                        )

                # Nova página + título da aba no eBook
                document.add_page_break()
                document.add_heading(sheet_name, level=1)

                # Adiciona o texto gerado como parágrafos
                for paragraph in chapter_text.split("\n"):
                    if paragraph.strip():
                        document.add_paragraph(paragraph.strip())

                # Opcional: adiciona um resumo da tabela (amostra) como texto bruto
                if tabela_resumo:
                    document.add_paragraph("")
                    document.add_paragraph(
                        "Resumo tabular (amostra dos dados da planilha):"
                    )
                    document.add_paragraph(tabela_resumo)

                # Adiciona imagens da aba, se existirem, já redimensionadas
                if images:
                    document.add_paragraph("")
                    document.add_paragraph("Imagens desta aba:")
                    for img in images:
                        try:
                            img_bytes = img._data()
                            adicionar_imagem_redimensionada(
                                document, img_bytes, max_width_inches
                            )
                        except Exception as e:
                            document.add_paragraph(
                                f"[Não foi possível inserir uma imagem desta aba: {e}]"
                            )

            # Salva o eBook em memória e oferece para download
            output_buffer = BytesIO()
            document.save(output_buffer)
            output_buffer.seek(0)

            st.success("✅ eBook gerado com sucesso!")
            st.download_button(
                label="📥 Baixar eBook (.docx)",
                data=output_buffer,
                file_name=f"ebook_{excel_name}.docx",
                mime=(
                    "application/vnd.openxmlformats-officedocument."
                    "wordprocessingml.document"
                ),
            )


if __name__ == "__main__":
    main()
