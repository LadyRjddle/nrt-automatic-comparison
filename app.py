"""
app.py
======
Interfaccia web (Streamlit) per il tool di confronto NRT.

Uso in locale:
    streamlit run app.py

Deploy gratuito:
    vedi README.md - sezione "Deploy gratuito su Streamlit Community Cloud"
"""

import io
import tempfile
import os

import streamlit as st
import pandas as pd

from nrt_compare import compare_datasets, load_table, ToleranceConfig
from nrt_report import write_report

st.set_page_config(page_title="NRT Automatic Comparison", page_icon="🔍", layout="wide")

st.title("🔍 NRT Automatic Comparison")
st.caption(
    "Confronto automatico tra due dataset (Non Regression Test) — sostituisce il controllo manuale "
    "colonna per colonna, con supporto a tolleranza configurabile su numeri e date."
)

# --------------------------------------------------------------------
# Sidebar - configurazione
# --------------------------------------------------------------------
with st.sidebar:
    st.header("⚙️ Configurazione")
    st.subheader("Tolleranza")
    numeric_tol = st.number_input("Tolleranza numerica assoluta", min_value=0.0, value=0.0, step=0.01, format="%.4f")
    numeric_pct_tol = st.number_input("Tolleranza numerica % (0 = disattiva)", min_value=0.0, value=0.0, step=0.01, format="%.4f")
    date_tol_days = st.number_input("Tolleranza date (giorni)", min_value=0.0, value=0.0, step=1.0)
    case_insensitive = st.checkbox("Ignora maiuscole/minuscole nel testo", value=False)
    trim_ws = st.checkbox("Rimuovi spazi iniziali/finali nel testo", value=True)

st.markdown("### 1️⃣ Carica i due dataset")
col1, col2 = st.columns(2)
with col1:
    st.markdown("**Dataset A — riferimento / regola**")
    file_a = st.file_uploader("Carica file A", type=["xlsx", "xls", "csv"], key="file_a")
    name_a = st.text_input("Nome dataset A", value="A")
with col2:
    st.markdown("**Dataset B — da verificare**")
    file_b = st.file_uploader("Carica file B", type=["xlsx", "xls", "csv"], key="file_b")
    name_b = st.text_input("Nome dataset B", value="B")


def _sheet_names(uploaded_file):
    if uploaded_file.name.lower().endswith(".csv"):
        return None
    import openpyxl
    uploaded_file.seek(0)
    wb = openpyxl.load_workbook(uploaded_file, read_only=True)
    names = wb.sheetnames
    uploaded_file.seek(0)
    return names


df_a, df_b = None, None

if file_a is not None and file_b is not None:
    st.markdown("### 2️⃣ Seleziona foglio e riga di intestazione")
    c1, c2 = st.columns(2)

    with c1:
        sheets_a = _sheet_names(file_a)
        if sheets_a:
            sheet_a = st.selectbox("Foglio - Dataset A", sheets_a, key="sheet_a")
        else:
            sheet_a = 0
        header_row_a = st.number_input("Riga intestazione A (0 = prima riga)", min_value=0, value=0, step=1, key="hra")

    with c2:
        sheets_b = _sheet_names(file_b)
        if sheets_b:
            sheet_b = st.selectbox("Foglio - Dataset B", sheets_b, key="sheet_b")
        else:
            sheet_b = 0
        header_row_b = st.number_input("Riga intestazione B (0 = prima riga)", min_value=0, value=0, step=1, key="hrb")

    try:
        file_a.seek(0)
        file_b.seek(0)
        df_a = load_table(file_a, sheet=sheet_a, header_row=header_row_a)
        df_b = load_table(file_b, sheet=sheet_b, header_row=header_row_b)
    except Exception as e:
        st.error(f"Errore nella lettura dei file: {e}")

if df_a is not None and df_b is not None:
    st.success(f"Dataset A: {df_a.shape[0]} righe, {df_a.shape[1]} colonne — Dataset B: {df_b.shape[0]} righe, {df_b.shape[1]} colonne")

    st.markdown("### 3️⃣ Scegli le colonne chiave")
    common_cols = [c for c in df_a.columns if c in df_b.columns]
    key_cols = st.multiselect(
        "Colonna/e chiave per allineare le righe (es. numero documento, o combinazione di più campi)",
        options=common_cols,
    )

    columns_to_compare = st.multiselect(
        "Colonne da confrontare (vuoto = tutte quelle in comune, tranne la chiave)",
        options=[c for c in common_cols if c not in key_cols],
    )

    run = st.button("▶️ Esegui confronto", type="primary", disabled=(len(key_cols) == 0))

    if run:
        tol = ToleranceConfig(
            numeric_abs_tolerance=numeric_tol,
            numeric_pct_tolerance=(numeric_pct_tol if numeric_pct_tol > 0 else None),
            date_tolerance_days=date_tol_days,
            case_insensitive=case_insensitive,
            trim_whitespace=trim_ws,
        )
        with st.spinner("Confronto in corso..."):
            try:
                result = compare_datasets(
                    df_a, df_b, key_cols=key_cols, tolerance=tol,
                    name_a=name_a, name_b=name_b,
                    columns_to_compare=(columns_to_compare or None),
                )
            except ValueError as e:
                st.error(str(e))
                st.stop()

        st.markdown("### 4️⃣ Risultati")
        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Righe in comune", len(result.result_df))
        m2.metric(f"Solo in {name_a}", len(result.missing_in_b))
        m3.metric(f"Solo in {name_b}", len(result.missing_in_a))
        m4.metric("Differenze puntuali", len(result.differences_df))

        st.markdown("**Riepilogo per colonna** (ordinato per numero di mismatch)")
        st.dataframe(result.summary_df, use_container_width=True, height=300)

        if not result.differences_df.empty:
            st.markdown("**Prime differenze trovate**")
            st.dataframe(result.differences_df.head(200), use_container_width=True, height=300)

        with tempfile.TemporaryDirectory() as tmp:
            out_path = os.path.join(tmp, "nrt_result.xlsx")
            write_report(result, out_path, tol, key_cols=key_cols)
            with open(out_path, "rb") as f:
                data = f.read()

        st.download_button(
            "⬇️ Scarica report Excel completo",
            data=data,
            file_name="nrt_result.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
else:
    st.info("Carica entrambi i dataset per continuare.")
