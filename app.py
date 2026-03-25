import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from io import BytesIO
import pdfplumber
from docx import Document
from pptx import Presentation

st.set_page_config(
    page_title="Axis Dashboards",
    page_icon="🧭",
    layout="wide"
)

st.markdown("""
    <style>
    .main { background-color: #0f1117; }
    .stMetric { background-color: #1e2130; border-radius: 10px; padding: 10px; }
    </style>
""", unsafe_allow_html=True)

st.title("🧭 Axis Dashboards")
st.caption("Envie um arquivo e gere dashboards interativos automaticamente.")

# --- Upload ---
uploaded = st.file_uploader(
    "Arraste ou selecione um arquivo",
    type=["xlsx", "xls", "csv", "pdf", "docx", "pptx", "html"],
    help="Formatos suportados: Excel, CSV, PDF, Word, PowerPoint, HTML"
)

def load_excel(file):
    xl = pd.ExcelFile(file)
    sheet = st.selectbox("Selecione a aba", xl.sheet_names)
    return pd.read_excel(file, sheet_name=sheet)

def load_csv(file):
    return pd.read_csv(file)

def load_pdf(file):
    rows = []
    with pdfplumber.open(file) as pdf:
        for page in pdf.pages:
            tables = page.extract_tables()
            for table in tables:
                for row in table:
                    rows.append(row)
    if rows:
        df = pd.DataFrame(rows[1:], columns=rows[0])
        return df
    return None

def load_docx(file):
    doc = Document(file)
    data = []
    for table in doc.tables:
        for row in table.rows:
            data.append([cell.text for cell in row.cells])
    if data:
        return pd.DataFrame(data[1:], columns=data[0])
    return None

if uploaded:
    df = None
    fname = uploaded.name.lower()

    with st.spinner("Processando arquivo..."):
        if fname.endswith((".xlsx", ".xls")):
            df = load_excel(uploaded)
        elif fname.endswith(".csv"):
            df = load_csv(uploaded)
        elif fname.endswith(".pdf"):
            df = load_pdf(uploaded)
        elif fname.endswith(".docx"):
            df = load_docx(uploaded)
        else:
            st.warning("Formato em desenvolvimento. Envie Excel, CSV, PDF ou Word.")

    if df is not None:
        df = df.dropna(how="all")
        for col in df.columns:
            try:
                df[col] = pd.to_numeric(df[col])
            except:
                pass

        st.success(f"✅ Arquivo carregado: **{df.shape[0]} linhas × {df.shape[1]} colunas**")

        # --- KPIs ---
        num_cols = df.select_dtypes(include="number").columns.tolist()
        if num_cols:
            st.markdown("### 📊 Indicadores")
            cols = st.columns(min(len(num_cols), 4))
            for i, col in enumerate(num_cols[:4]):
                with cols[i]:
                    st.metric(label=col, value=f"{df[col].sum():,.2f}", delta=f"Média: {df[col].mean():,.2f}")

        # --- Filtros ---
        cat_cols = df.select_dtypes(exclude="number").columns.tolist()
        st.markdown("### 🎛️ Filtros")
        filter_cols = st.multiselect("Filtrar por coluna(s)", cat_cols)
        filtered_df = df.copy()
        for fc in filter_cols:
            vals = st.multiselect(f"Valores de '{fc}'", df[fc].unique(), default=df[fc].unique())
            filtered_df = filtered_df[filtered_df[fc].isin(vals)]

        # --- Gráficos ---
        st.markdown("### 📈 Visualização")
        chart_type = st.selectbox("Tipo de gráfico", ["Barras", "Linha", "Pizza", "Scatter", "Histograma"])
        
        c1, c2 = st.columns(2)
        x_col = c1.selectbox("Eixo X", df.columns.tolist())
        y_col = c2.selectbox("Eixo Y", num_cols) if num_cols else None

        if y_col:
            if chart_type == "Barras":
                fig = px.bar(filtered_df, x=x_col, y=y_col, color=x_col, template="plotly_dark")
            elif chart_type == "Linha":
                fig = px.line(filtered_df, x=x_col, y=y_col, template="plotly_dark")
            elif chart_type == "Pizza":
                fig = px.pie(filtered_df, names=x_col, values=y_col, template="plotly_dark")
            elif chart_type == "Scatter":
                fig = px.scatter(filtered_df, x=x_col, y=y_col, template="plotly_dark")
            elif chart_type == "Histograma":
                fig = px.histogram(filtered_df, x=y_col, template="plotly_dark")
            
            fig.update_layout(height=450)
            st.plotly_chart(fig, use_container_width=True)

        # --- Tabela ---
        with st.expander("📋 Ver dados completos"):
            st.dataframe(filtered_df, use_container_width=True)

        # --- Export ---
        csv = filtered_df.to_csv(index=False).encode("utf-8")
        st.download_button("⬇️ Exportar CSV filtrado", csv, "dados_filtrados.csv", "text/csv")

else:
    st.info("👆 Faça upload de um arquivo para começar.")
    st.markdown("""
    **Formatos suportados:**
    - 📊 Excel (.xlsx, .xls)
    - 📄 CSV
    - 📕 PDF (com tabelas)
    - 📝 Word (.docx)
    - 🎞️ PowerPoint (.pptx) — em breve
    """)
