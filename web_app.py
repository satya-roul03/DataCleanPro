import streamlit as st
import pandas as pd
import plotly.express as px
from pathlib import Path
from app_core import *

st.set_page_config(page_title="DataCleaner Pro", page_icon="🧹", layout="wide")
st.markdown("""
<style>
.stApp {background:#f5f7fb;color:#172033}
[data-testid="stSidebar"] {background:#ffffff}
.block-container {padding-top:1.5rem}
div[data-testid="stMetric"] {background:white;padding:14px;border-radius:12px;border:1px solid #e6eaf0}
</style>
""", unsafe_allow_html=True)

st.title("🧹 DataCleaner Pro")
st.caption("Import • Profile • Clean • Validate • Visualize • Export")

if "df" not in st.session_state:
    st.session_state.df = None
    st.session_state.original = None
    st.session_state.history = []
    st.session_state.actions = []
    st.session_state.filename = "dataset"

def snapshot(action):
    st.session_state.history.append(st.session_state.df.copy(deep=True))
    st.session_state.actions.append(action)

def undo():
    if st.session_state.history:
        st.session_state.df = st.session_state.history.pop()
        if st.session_state.actions: st.session_state.actions.pop()

with st.sidebar:
    st.header("1. Import dataset")
    uploaded = st.file_uploader("Choose CSV or Excel", type=["csv","xlsx","xls"])
    sheet = None
    if uploaded:
        if uploaded.name.lower().endswith((".xlsx",".xls")):
            try:
                book = pd.ExcelFile(uploaded)
                sheet = st.selectbox("Excel sheet", book.sheet_names)
            except Exception as e: st.error(str(e))
        if st.button("Load dataset", type="primary", use_container_width=True):
            try:
                uploaded.seek(0)
                if uploaded.name.lower().endswith(".csv"):
                    try: data = pd.read_csv(uploaded, low_memory=False)
                    except UnicodeDecodeError:
                        uploaded.seek(0); data = pd.read_csv(uploaded, encoding="latin1", low_memory=False)
                else:
                    uploaded.seek(0); data = pd.read_excel(uploaded, sheet_name=sheet or 0)
                st.session_state.df = data
                st.session_state.original = data.copy(deep=True)
                st.session_state.filename = Path(uploaded.name).stem
                st.session_state.history = []; st.session_state.actions = []
                st.success(f"Loaded {len(data):,} rows.")
            except Exception as e: st.error(f"Import failed: {e}")

    st.divider()
    st.header("2. Cleaning operations")
    if st.session_state.df is not None:
        d = st.session_state.df
        operation = st.selectbox("Operation", [
            "Remove duplicates", "Handle missing values", "Standardize column names",
            "Clean text", "Convert data type", "Drop columns", "Handle outliers",
            "Remove negative values"
        ])
        cols = list(d.columns)
        if operation == "Handle missing values":
            selected = st.multiselect("Columns", cols, default=[c for c in cols if d[c].isna().any()])
            method = st.selectbox("Strategy", ["Median for numeric / mode for text","Drop rows","Mean","Median","Mode","Custom value","Drop column"])
            custom = st.text_input("Custom replacement value") if method == "Custom value" else None
        elif operation == "Clean text":
            selected = st.multiselect("Text columns", list(d.select_dtypes(include=["object","string"]).columns))
            method = st.selectbox("Text operation", ["Trim whitespace","Collapse repeated spaces","Lowercase","Uppercase","Title case"])
        elif operation == "Convert data type":
            selected = [st.selectbox("Column", cols)]
            method = st.selectbox("Target type", ["Integer","Float","Text","Datetime","Boolean"])
        elif operation == "Handle outliers":
            numeric = list(d.select_dtypes(include="number").columns)
            selected = [st.selectbox("Numeric column", numeric)] if numeric else []
            method = st.selectbox("Treatment", ["Cap using IQR","Remove outlier rows"]) if numeric else None
        elif operation == "Drop columns":
            selected = st.multiselect("Columns to drop", cols)
        elif operation == "Remove negative values":
            numeric = list(d.select_dtypes(include="number").columns)
            selected = [st.selectbox("Numeric column", numeric)] if numeric else []
        else:
            selected = []; method = None

        if st.button("Apply operation", type="primary", use_container_width=True):
            try:
                if operation == "Remove duplicates":
                    keep = st.selectbox("Keep duplicates", ["first","last","all"]) if False else "first"
                    count = int(d.duplicated().sum())
                    snapshot(f"Removed {count} duplicate rows (keep first)")
                    st.session_state.df = d.drop_duplicates(keep="first")
                elif operation == "Handle missing values":
                    if not selected: st.warning("Select at least one column.")
                    else:
                        snapshot(f"Missing values: {method} on {selected}")
                        st.session_state.df = clean_missing(d, selected, method, custom)
                elif operation == "Standardize column names":
                    snapshot("Standardized column names")
                    st.session_state.df = standardize_column_names(d)
                elif operation == "Clean text":
                    if selected:
                        snapshot(f"Text: {method} on {selected}")
                        st.session_state.df = clean_text(d, selected, method)
                    else: st.warning("Select at least one text column.")
                elif operation == "Convert data type":
                    snapshot(f"Converted {selected[0]} to {method}")
                    st.session_state.df = convert_column(d, selected[0], method)
                elif operation == "Drop columns":
                    if selected:
                        snapshot(f"Dropped columns {selected}")
                        st.session_state.df = d.drop(columns=selected)
                elif operation == "Handle outliers":
                    if selected:
                        new, count, low, high = apply_outliers(d, selected[0], method)
                        snapshot(f"Outliers {selected[0]}: {method}; {count} flagged")
                        st.session_state.df = new
                elif operation == "Remove negative values":
                    if selected:
                        col = selected[0]
                        numeric = pd.to_numeric(d[col], errors="coerce")
                        count = int((numeric < 0).sum())
                        snapshot(f"Removed {count} negative rows from {col}")
                        st.session_state.df = d.loc[numeric.isna() | (numeric >= 0)].copy()
                st.rerun()
            except Exception as e: st.error(f"Could not apply operation: {e}")
        if st.button("↶ Undo last operation", use_container_width=True):
            undo(); st.rerun()
        if st.button("Reset to original", use_container_width=True):
            st.session_state.df = st.session_state.original.copy()
            st.session_state.history=[]; st.session_state.actions=[]
            st.rerun()

if st.session_state.df is None:
    st.info("Upload a CSV or Excel file in the sidebar to get started.")
    st.stop()

df = st.session_state.df
p = profile_data(df)
m1,m2,m3,m4,m5 = st.columns(5)
m1.metric("Rows", f"{p['rows']:,}")
m2.metric("Columns", f"{p['columns']:,}")
m3.metric("Missing cells", f"{p['missing']:,}")
m4.metric("Duplicate rows", f"{p['duplicates']:,}")
m5.metric("Memory", f"{p['memory_mb']} MB")

tab1,tab2,tab3,tab4,tab5 = st.tabs(["Preview","Data profile & charts","Auto suggestions","Validation","Export & report"])
with tab1:
    st.subheader("Dataset preview")
    st.caption("Preview is limited to the first 1,000 rows for browser responsiveness; cleaning applies to the full in-memory dataset.")
    st.dataframe(df.head(1000), use_container_width=True, height=440)
    st.subheader("Column summary")
    st.dataframe(p["summary"], use_container_width=True)
with tab2:
    st.subheader("Data quality")
    summary = p["summary"]
    if len(summary):
        fig = px.bar(summary, x="column", y="missing", title="Missing values by column")
        st.plotly_chart(fig, use_container_width=True)
        numeric = list(df.select_dtypes(include="number").columns)
        if numeric:
            c = st.selectbox("Numeric column for distribution", numeric)
            fig2 = px.histogram(df, x=c, title=f"Distribution of {c}")
            st.plotly_chart(fig2, use_container_width=True)
        else: st.info("No numeric columns available for a distribution chart.")
    st.subheader("Descriptive statistics")
    st.dataframe(df.describe(include="all").T, use_container_width=True)
with tab3:
    st.subheader("Automatic cleaning suggestions")
    for suggestion in automatic_suggestions(df):
        st.write("• " + suggestion)
    st.warning("Suggestions are diagnostic only. Review business context before applying destructive changes.")
with tab4:
    st.subheader("Data validation")
    all_cols = list(df.columns)
    email_cols = st.multiselect("Email columns", all_cols)
    phone_cols = st.multiselect("Phone columns", all_cols)
    date_cols = st.multiselect("Date columns", all_cols)
    if st.button("Run validation"):
        result = validate_columns(df, email_cols, phone_cols, date_cols)
        st.session_state.validation_result = result
    if "validation_result" in st.session_state:
        st.dataframe(st.session_state.validation_result, use_container_width=True)
with tab5:
    st.subheader("Export cleaned dataset")
    fmt = st.radio("Format", ["CSV","Excel"], horizontal=True)
    default = st.session_state.filename + "_cleaned." + ("csv" if fmt=="CSV" else "xlsx")
    name = st.text_input("Output filename", default)
    if st.button("Prepare download", type="primary"):
        try:
            from io import BytesIO
            if fmt == "CSV":
                payload = df.to_csv(index=False).encode("utf-8-sig")
                mime = "text/csv"
            else:
                buffer = BytesIO()
                df.to_excel(buffer, index=False, engine="openpyxl")
                payload = buffer.getvalue()
                mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            st.download_button("Download cleaned dataset", payload, file_name=name, mime=mime)
            report_text = [
                "DATACLEANER PRO - DATA CLEANING REPORT",
                f"Original file: {st.session_state.filename}",
                f"Original shape: {st.session_state.original.shape}",
                f"Cleaned shape: {df.shape}",
                f"Missing cells: {st.session_state.original.isna().sum().sum()} -> {df.isna().sum().sum()}",
                f"Duplicates: {st.session_state.original.duplicated().sum()} -> {df.duplicated().sum()}",
                "", "ACTIONS:", *[f"- {x}" for x in st.session_state.actions]
            ]
            st.download_button("Download cleaning report", "\n".join(report_text), file_name=Path(name).stem+"_cleaning_report.txt", mime="text/plain")
        except Exception as e: st.error(str(e))
