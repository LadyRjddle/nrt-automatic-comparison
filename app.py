"""
app.py
======
Interfaccia web (Streamlit) per il tool di confronto:
  - Scheda "Confronto NRT"  -> confronto diretto tra due dataset (la app di oggi, invariata)
  - Scheda "Confronto KPI"  -> v2.0, confronto di KPI calcolati da regole (where/group by/formula)

Uso in locale:
    streamlit run app.py

Deploy gratuito:
    vedi README.md - sezione "Deploy gratuito su Streamlit Community Cloud"
"""

import os
import tempfile

import streamlit as st
import pandas as pd

from nrt_compare import compare_datasets, load_table, ToleranceConfig
from nrt_report import write_report
from kpi_engine import run_kpi_comparison, write_kpi_report

st.set_page_config(page_title="NRT Automatic Comparison", page_icon="🧭", layout="wide")

# ======================================================================
# Identita' visiva
# ======================================================================
st.markdown(
    """
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&family=IBM+Plex+Mono:wght@500;600&display=swap');

    html, body, [class*="css"]  { font-family: 'Inter', sans-serif; }

    .ntx-banner {
        background: #10192B;
        color: #F5F6F8;
        padding: 28px 36px;
        border-radius: 6px;
        margin-bottom: 28px;
        border-left: 5px solid #0F7173;
    }
    .ntx-banner h1 {
        font-size: 1.55rem;
        font-weight: 600;
        margin: 0 0 6px 0;
        letter-spacing: -0.01em;
    }
    .ntx-banner p {
        color: #AEB7C4;
        margin: 0;
        font-size: 0.92rem;
        line-height: 1.5;
    }

    [data-testid="stMetricValue"] {
        font-family: 'IBM Plex Mono', monospace;
        font-weight: 600;
        color: #10192B;
    }
    [data-testid="stMetricLabel"] { color: #4B5768; }

    div[data-testid="stMetric"] {
        background: #FFFFFF;
        border: 1px solid #E2E5EA;
        border-radius: 4px;
        padding: 14px 16px 10px 16px;
    }

    .stTabs [data-baseweb="tab-list"] { gap: 4px; }
    .stTabs [data-baseweb="tab"] {
        background: #FFFFFF;
        border: 1px solid #E2E5EA;
        border-bottom: none;
        border-radius: 4px 4px 0 0;
        padding: 10px 18px;
        font-weight: 500;
    }
    .stTabs [aria-selected="true"] {
        background: #10192B;
        color: #F5F6F8 !important;
    }

    .ntx-section-label {
        font-family: 'IBM Plex Mono', monospace;
        font-size: 0.72rem;
        color: #0F7173;
        font-weight: 600;
        letter-spacing: 0.04em;
        margin-bottom: 2px;
    }

    div.stButton > button[kind="primary"] {
        background: #0F7173;
        border: none;
    }
    div.stButton > button[kind="primary"]:hover { background: #0C5B5C; }
    </style>

    <div class="ntx-banner">
        <h1>Confronto automatico estrazioni &amp; KPI BW</h1>
        <p>Sostituisce il controllo manuale colonna per colonna con tolleranza configurabile,
        e verifica il calcolo dei KPI di una query BEx a partire dai dati grezzi.</p>
    </div>
    """,
    unsafe_allow_html=True,
)

tab_nrt, tab_kpi = st.tabs(["🔍  Confronto NRT", "📊  Confronto KPI"])


# ======================================================================
# SCHEDA 1 - Confronto NRT (logica invariata rispetto alla v1)
# ======================================================================
with tab_nrt:
    with st.sidebar:
        st.markdown('<div class="ntx-section-label">CONFRONTO NRT — TOLLERANZA</div>', unsafe_allow_html=True)
        numeric_tol = st.number_input("Tolleranza numerica assoluta", min_value=0.0, value=0.0, step=0.01, format="%.4f", key="nrt_numtol")
        numeric_pct_tol = st.number_input("Tolleranza numerica % (0 = disattiva)", min_value=0.0, value=0.0, step=0.01, format="%.4f", key="nrt_pcttol")
        date_tol_days = st.number_input("Tolleranza date (giorni)", min_value=0.0, value=0.0, step=1.0, key="nrt_datetol")
        case_insensitive = st.checkbox("Ignora maiuscole/minuscole nel testo", value=False, key="nrt_ci")
        trim_ws = st.checkbox("Rimuovi spazi iniziali/finali nel testo", value=True, key="nrt_trim")

    st.markdown("##### 1 · Carica i due dataset")
    col1, col2 = st.columns(2)
    with col1:
        st.markdown("**Dataset A — riferimento / regola**")
        file_a = st.file_uploader("Carica file A", type=["xlsx", "xls", "csv"], key="file_a")
        name_a = st.text_input("Nome dataset A", value="A", key="name_a")
    with col2:
        st.markdown("**Dataset B — da verificare**")
        file_b = st.file_uploader("Carica file B", type=["xlsx", "xls", "csv"], key="file_b")
        name_b = st.text_input("Nome dataset B", value="B", key="name_b")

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
        st.markdown("##### 2 · Seleziona foglio e riga di intestazione")
        c1, c2 = st.columns(2)
        with c1:
            sheets_a = _sheet_names(file_a)
            sheet_a = st.selectbox("Foglio - Dataset A", sheets_a, key="sheet_a") if sheets_a else 0
            header_row_a = st.number_input("Riga intestazione A (0 = prima riga)", min_value=0, value=0, step=1, key="hra")
        with c2:
            sheets_b = _sheet_names(file_b)
            sheet_b = st.selectbox("Foglio - Dataset B", sheets_b, key="sheet_b") if sheets_b else 0
            header_row_b = st.number_input("Riga intestazione B (0 = prima riga)", min_value=0, value=0, step=1, key="hrb")

        try:
            file_a.seek(0); file_b.seek(0)
            df_a = load_table(file_a, sheet=sheet_a, header_row=header_row_a)
            df_b = load_table(file_b, sheet=sheet_b, header_row=header_row_b)
        except Exception as e:
            st.error(f"Errore nella lettura dei file: {e}")

    if df_a is not None and df_b is not None:
        st.success(f"Dataset A: {df_a.shape[0]} righe, {df_a.shape[1]} colonne — Dataset B: {df_b.shape[0]} righe, {df_b.shape[1]} colonne")

        st.markdown("##### 3 · Scegli le colonne chiave")
        common_cols = [c for c in df_a.columns if c in df_b.columns]
        key_cols = st.multiselect(
            "Colonna/e chiave per allineare le righe (es. numero documento, o combinazione di più campi)",
            options=common_cols, key="nrt_keycols",
        )
        columns_to_compare = st.multiselect(
            "Colonne da confrontare (vuoto = tutte quelle in comune, tranne la chiave)",
            options=[c for c in common_cols if c not in key_cols], key="nrt_cols",
        )

        run = st.button("▶  Esegui confronto", type="primary", disabled=(len(key_cols) == 0), key="nrt_run")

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

            st.markdown("##### 4 · Risultati")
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
                "⬇  Scarica report Excel completo", data=data,
                file_name="nrt_result.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="nrt_download",
            )
    else:
        st.info("Carica entrambi i dataset per continuare.")


# ======================================================================
# SCHEDA 2 - Confronto KPI (v2.0)
# ======================================================================
with tab_kpi:
    st.caption(
        "Calcola gli stessi KPI su due dataset grezzi (produzione e test), a partire da una tabella "
        "di regole (filtro, dimensioni, formula, aggregazione), e confronta i risultati con tolleranza."
    )

    st.markdown("##### 1 · Definisci i KPI da confrontare")

    rules_mode = st.radio(
        "Come vuoi definire le regole?",
        ["⚡ Costruisci qui (veloce, senza Excel)", "📄 Carica un file Excel"],
        horizontal=True, key="kpi_rules_mode",
    )

    rules_df = None

    RULE_COLUMNS = ["KPI", "FILTRO (WHERE)", "DIMENSIONI (GROUP BY)", "MISURA", "FORMULA",
                     "AGGREGAZIONE", "CARATTERISTICHE DI RIFERIMENTO", "TOLLERANZA", "NOTE"]

    AGGREGAZIONI_DISPONIBILI = [
        "somma", "media", "conteggio", "conteggio distinto", "minimo", "massimo",
        "media (tutti i valori)", "media (valori diversi da zero)", "mediana",
        "primo valore", "ultimo valore", "deviazione standard", "varianza",
        "contatore (tutti i valori)", "contatore (valori diversi da zero)",
    ]

    TEMPLATES = {
        "Somma semplice": {"FILTRO (WHERE)": "", "MISURA": "", "FORMULA": "", "AGGREGAZIONE": "somma", "CARATTERISTICHE DI RIFERIMENTO": "", "TOLLERANZA": "1%"},
        "Conteggio documenti": {"FILTRO (WHERE)": "", "MISURA": "", "FORMULA": "", "AGGREGAZIONE": "conteggio distinto", "CARATTERISTICHE DI RIFERIMENTO": "", "TOLLERANZA": "0"},
        "Key figure ristretta (con filtro)": {"FILTRO (WHERE)": "PAESE == 'DE'", "MISURA": "", "FORMULA": "", "AGGREGAZIONE": "somma", "CARATTERISTICHE DI RIFERIMENTO": "", "TOLLERANZA": "1%"},
        "Formula con IF/NDIV0": {"FILTRO (WHERE)": "", "MISURA": "", "FORMULA": "IF(colonna_a + colonna_b > 0, colonna_a, 0)", "AGGREGAZIONE": "somma", "CARATTERISTICHE DI RIFERIMENTO": "", "TOLLERANZA": "1%"},
        "Media con aggregazione con eccezione": {"FILTRO (WHERE)": "", "MISURA": "", "FORMULA": "", "AGGREGAZIONE": "media (tutti i valori)", "CARATTERISTICHE DI RIFERIMENTO": "CLIENTE", "TOLLERANZA": "5%"},
    }

    if rules_mode.startswith("⚡"):
        if "kpi_builder_rows" not in st.session_state:
            st.session_state.kpi_builder_rows = pd.DataFrame(columns=RULE_COLUMNS)

        st.caption("Scegli un tipo di KPI per aggiungere una riga già pre-impostata, poi modifica solo i campi che ti servono (nome, colonne, valori).")
        tcols = st.columns(len(TEMPLATES))
        for tcol, (label, values) in zip(tcols, TEMPLATES.items()):
            if tcol.button(label, key=f"tpl_{label}", use_container_width=True):
                new_row = {"KPI": f"Nuovo KPI ({label})", "DIMENSIONI (GROUP BY)": "", "NOTE": ""}
                new_row.update(values)
                st.session_state.kpi_builder_rows = pd.concat(
                    [st.session_state.kpi_builder_rows, pd.DataFrame([new_row])[RULE_COLUMNS]],
                    ignore_index=True,
                )

        edited = st.data_editor(
            st.session_state.kpi_builder_rows,
            use_container_width=True,
            num_rows="dynamic",
            height=260,
            column_config={
                "AGGREGAZIONE": st.column_config.SelectboxColumn("AGGREGAZIONE", options=AGGREGAZIONI_DISPONIBILI, width="medium"),
                "FORMULA": st.column_config.TextColumn("FORMULA", help="Es: IF(colonna_a + colonna_b > 0, colonna_a, 0) — funzioni: IF, NDIV0, NOERR, ABS, MAX, MIN, SQRT"),
                "FILTRO (WHERE)": st.column_config.TextColumn("FILTRO (WHERE)", help="Es: STATO != 'ANNULLATO' AND PAESE == 'DE'"),
                "DIMENSIONI (GROUP BY)": st.column_config.TextColumn("DIMENSIONI (GROUP BY)", help="Nomi colonna separati da virgola, es: REGIONE, CLIENTE"),
                "CARATTERISTICHE DI RIFERIMENTO": st.column_config.TextColumn("CARATTERISTICHE DI RIFERIMENTO", help="Solo per aggregazioni con eccezione, es: CLIENTE"),
                "TOLLERANZA": st.column_config.TextColumn("TOLLERANZA", help="Numero assoluto (es. 50) o percentuale (es. 1%)"),
            },
            key="kpi_data_editor",
        )
        st.session_state.kpi_builder_rows = edited
        rules_df = edited[edited["KPI"].astype(str).str.strip().ne("")].copy()

    else:
        rules_file = st.file_uploader(
            "File Excel con il foglio 'Regole KPI' (e opzionalmente 'Variabili')",
            type=["xlsx"], key="kpi_rules_file",
        )
        if rules_file is not None:
            try:
                import openpyxl
                rules_file.seek(0)
                wb = openpyxl.load_workbook(rules_file, read_only=True)
                sheet_names = wb.sheetnames
                rules_file.seek(0)
                default_sheet = "Regole KPI" if "Regole KPI" in sheet_names else sheet_names[0]
                rules_sheet = st.selectbox("Foglio regole", sheet_names, index=sheet_names.index(default_sheet), key="kpi_rules_sheet")
                rules_file.seek(0)
                rules_df = pd.read_excel(rules_file, sheet_name=rules_sheet)
                rules_df = rules_df.dropna(how="all")
                st.dataframe(rules_df, use_container_width=True, height=220)

                if "Variabili" in sheet_names:
                    rules_file.seek(0)
                    auto_vars = pd.read_excel(rules_file, sheet_name="Variabili").dropna(how="all")
                    if not auto_vars.empty:
                        st.session_state.kpi_variables_rows = auto_vars
            except Exception as e:
                st.error(f"Errore nella lettura del file regole: {e}")

    with st.expander("🔧 Variabili (esercizio fiscale, periodo...) — opzionale, solo se usate nelle regole con $NOME"):
        if "kpi_variables_rows" not in st.session_state:
            st.session_state.kpi_variables_rows = pd.DataFrame(columns=["Nome variabile", "Valore per questo test"])
        variables_edited = st.data_editor(
            st.session_state.kpi_variables_rows,
            use_container_width=True, num_rows="dynamic", height=140, key="kpi_variables_editor",
        )
        st.session_state.kpi_variables_rows = variables_edited
        st.caption("Per usarle, scrivi $NOME_VARIABILE dentro FILTRO o FORMULA (es: ESERCIZIO == $ESERCIZIO_FISCALE).")

    variables_df = st.session_state.kpi_variables_rows[
        st.session_state.kpi_variables_rows["Nome variabile"].astype(str).str.strip().ne("")
    ] if not st.session_state.kpi_variables_rows.empty else None

    st.markdown("##### 2 · Carica i dataset grezzi")
    col1, col2 = st.columns(2)
    with col1:
        st.markdown("**Produzione**")
        file_prod = st.file_uploader("Carica dataset produzione", type=["xlsx", "xls", "csv"], key="kpi_file_prod")
    with col2:
        st.markdown("**Test**")
        file_test = st.file_uploader("Carica dataset test", type=["xlsx", "xls", "csv"], key="kpi_file_test")

    df_prod, df_test = None, None

    def _sheet_names_kpi(uploaded_file):
        if uploaded_file.name.lower().endswith(".csv"):
            return None
        import openpyxl
        uploaded_file.seek(0)
        wb = openpyxl.load_workbook(uploaded_file, read_only=True)
        names = wb.sheetnames
        uploaded_file.seek(0)
        return names

    if file_prod is not None and file_test is not None:
        c1, c2 = st.columns(2)
        with c1:
            sheets_p = _sheet_names_kpi(file_prod)
            sheet_p = st.selectbox("Foglio - Produzione", sheets_p, key="kpi_sheet_prod") if sheets_p else 0
            header_p = st.number_input("Riga intestazione (0 = prima riga)", min_value=0, value=0, step=1, key="kpi_hr_prod")
        with c2:
            sheets_t = _sheet_names_kpi(file_test)
            sheet_t = st.selectbox("Foglio - Test", sheets_t, key="kpi_sheet_test") if sheets_t else 0
            header_t = st.number_input("Riga intestazione (0 = prima riga)", min_value=0, value=0, step=1, key="kpi_hr_test")
        try:
            file_prod.seek(0); file_test.seek(0)
            df_prod = load_table(file_prod, sheet=sheet_p, header_row=header_p)
            df_test = load_table(file_test, sheet=sheet_t, header_row=header_t)
        except Exception as e:
            st.error(f"Errore nella lettura dei dataset: {e}")

    if df_prod is not None and df_test is not None and rules_df is not None and not rules_df.empty:
        st.success(f"Produzione: {df_prod.shape[0]} righe — Test: {df_test.shape[0]} righe — {len(rules_df)} regole caricate")

        st.markdown("##### 3 · Colonna chiave record (per il drill-down)")
        common_cols = [c for c in df_prod.columns if c in df_test.columns]
        record_key_col = st.selectbox(
            "Colonna che identifica il singolo documento/record (es. numero documento)",
            options=common_cols, key="kpi_record_key",
        )

        run_kpi = st.button("▶  Calcola e confronta i KPI", type="primary", key="kpi_run")

        if run_kpi:
            with st.spinner("Calcolo dei KPI in corso..."):
                try:
                    results = run_kpi_comparison(df_prod, df_test, rules_df, record_key_col=record_key_col, variables_df=variables_df)
                except Exception as e:
                    st.error(f"Errore durante il calcolo: {e}")
                    st.stop()

            confronto = results["confronto"]
            if confronto.empty:
                st.warning("Nessun KPI valido trovato nella tabella regole (controlla che la colonna KPI non sia vuota).")
            else:
                st.markdown("##### 4 · Risultati")
                n_match = int((confronto["Esito"] == "MATCH").sum())
                n_tol = int((confronto["Esito"] == "TOLERANCE").sum())
                n_mis = int((confronto["Esito"] == "MISMATCH").sum())
                m1, m2, m3, m4 = st.columns(4)
                m1.metric("Combinazioni confrontate", len(confronto))
                m2.metric("Entro tolleranza", n_tol)
                m3.metric("Mismatch", n_mis)
                m4.metric("% match (incl. tolleranza)", f"{round((n_match+n_tol)/max(len(confronto),1)*100, 1)}%")

                st.markdown("**Riepilogo per KPI**")
                st.dataframe(results["riepilogo"], use_container_width=True, height=200)

                def _color_esito(val):
                    colors = {"MATCH": "#C6EFCE", "TOLERANCE": "#FFEB9C", "MISMATCH": "#FFC7CE"}
                    return f"background-color: {colors.get(val, '')}"

                st.markdown("**Confronto completo**")
                styler = confronto.style
                # pandas >= 2.1 ha rinominato applymap in map (e in pandas 3.x applymap e' stato rimosso)
                style_fn = styler.map if hasattr(styler, "map") else styler.applymap
                st.dataframe(
                    style_fn(_color_esito, subset=["Esito"]),
                    use_container_width=True, height=320,
                )

                if not results["solo_produzione"].empty or not results["solo_test"].empty:
                    st.markdown("**Combinazioni presenti solo da un lato**")
                    cc1, cc2 = st.columns(2)
                    with cc1:
                        st.caption("Solo in Produzione")
                        st.dataframe(results["solo_produzione"], use_container_width=True, height=180)
                    with cc2:
                        st.caption("Solo in Test")
                        st.dataframe(results["solo_test"], use_container_width=True, height=180)

                with tempfile.TemporaryDirectory() as tmp:
                    out_path = os.path.join(tmp, "kpi_result.xlsx")
                    write_kpi_report(results, out_path, rules_df)
                    with open(out_path, "rb") as f:
                        data = f.read()

                st.download_button(
                    "⬇  Scarica report Excel completo", data=data,
                    file_name="kpi_result.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key="kpi_download",
                )
    else:
        st.info("Definisci almeno un KPI (con il costruttore rapido o un file Excel) e carica i due dataset grezzi (produzione e test) per continuare.")
