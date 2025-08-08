import streamlit as st
import pandas as pd
from io import StringIO, BytesIO

st.set_page_config(page_title="Unificador de CSVs", layout="wide")
st.title("🔗 Unificador de Arquivos CSV para Excel")

uploaded_files = st.file_uploader(
    "📂 Envie até 182 arquivos CSV",
    type=["csv"],
    accept_multiple_files=True
)

if uploaded_files:
    st.info(f"{len(uploaded_files)} arquivos carregados. Processando...")

    lista_df = []
    todas_colunas = set()

    # Primeiro passo: descobrir todas as colunas
    for file in uploaded_files:
        try:
            content = file.read().decode("utf-8")
            df = pd.read_csv(StringIO(content))
            todas_colunas.update(df.columns)
            lista_df.append(df)
        except Exception as e:
            st.error(f"Erro ao processar {file.name}: {e}")

    todas_colunas = list(todas_colunas)

    # Padronizar todos os DataFrames
    dfs_padronizados = []
    for df in lista_df:
        for col in todas_colunas:
            if col not in df.columns:
                df[col] = None  # Preenche colunas ausentes
        df = df[todas_colunas]  # Reordena
        dfs_padronizados.append(df)

    # Junta tudo
    df_final = pd.concat(dfs_padronizados, ignore_index=True)

    st.success("✅ Arquivos unificados com sucesso!")
    st.dataframe(df_final.head())

    # Exportar para Excel
    output = BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df_final.to_excel(writer, index=False, sheet_name="Planilha_Unificada")
    output.seek(0)

    st.download_button(
        label="📥 Baixar Excel Unificado",
        data=output,
        file_name="planilha_unificada.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
