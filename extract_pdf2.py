import streamlit as st
import pdfplumber
import pandas as pd
import re
from io import BytesIO

st.title("Leitor PDF - Histórico Sinistro")

st.info("""
### Sobre esta ferramenta

Esta aplicação lê o **histórico de sinistro** a partir de um arquivo PDF exportado do sistema e extrai automaticamente os seguintes campos:

• **Número do Sinistro**  
• **Título do bloco do histórico**  
• **Data do registro**  
• **Hora do registro**

A leitura inicia após o campo **"Filtrar por"** presente no documento e identifica os blocos que possuem uma **data e hora no formato padrão**.

### Observação importante

Devido à forma como o texto é estruturado dentro do PDF, **quebras de página ou formatação do arquivo podem causar pequenas divergências na leitura de alguns títulos**.

Caso identifique qualquer informação inconsistente ou comportamento inesperado, **por favor comunique para que possamos avaliar e ajustar a regra de leitura**.
""")

uploaded_file = st.file_uploader(
    "Faça upload do PDF do histórico",
    type="pdf"
)

if uploaded_file:

    dados = []

    with pdfplumber.open(uploaded_file) as pdf:

        texto = ""

        for page in pdf.pages:
            page_text = page.extract_text()
            if page_text:
                texto += page_text + "\n"

    # -------------------------
    # Extrair número do sinistro
    # -------------------------

    sinistro_match = re.search(r"Sinistro:\s*(\d+)", texto)
    sinistro = sinistro_match.group(1) if sinistro_match else "N/A"

    # -------------------------
    # Começar leitura após "Filtrar por"
    # -------------------------

    if "Filtrar por" in texto:
        texto = texto.split("Filtrar por",1)[1]

    linhas = texto.split("\n")

    data_regex = r"(\d{2}/\d{2}/\d{4})\s(\d{2}:\d{2}:\d{2})"

    ignorar = [
        "Exibir apenas notas pendentes de resposta",
        "Novo Registro",
        ""
    ]

    for i in range(len(linhas)-1):

        titulo = linhas[i].strip()

        if titulo in ignorar:
            continue

        data_match = re.search(data_regex, linhas[i+1])

        if data_match:

            data = data_match.group(1)
            hora = data_match.group(2)

            # ignorar registros com hora zerada
            if hora == "00:00:00":
                continue

            dados.append({
                "Sinistro": sinistro,
                "Titulo": titulo,
                "Data": data,
                "Hora": hora
            })

    df = pd.DataFrame(dados)

    # -------------------------
    # Mostrar quantidade
    # -------------------------

    st.success(f"Títulos encontrados: {len(df)}")

    # -------------------------
    # Visualização da tabela
    # -------------------------

    st.dataframe(df, use_container_width=True)

    # -------------------------
    # Gerar Excel para download
    # -------------------------

    buffer = BytesIO()

    with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
        df.to_excel(writer, index=False)

    st.download_button(
        label="Baixar Excel",
        data=buffer.getvalue(),
        file_name="historico_sinistro.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )