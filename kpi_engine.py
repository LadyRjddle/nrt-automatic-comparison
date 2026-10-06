"""
kpi_engine.py
=============
PROTOTIPO per la v2.0: legge una tabella di regole KPI (stessa struttura del
foglio "Regole KPI" mostrato al capo), calcola ogni KPI sia sul dataset
"produzione" sia su "test" a livello delle dimensioni indicate, e confronta
i risultati riusando lo stesso motore di tolleranza gia' costruito per l'NRT
(nrt_compare.compare_datasets).

Non serve nessuna libreria nuova: solo pandas (gia' in requirements.txt).
"""

from __future__ import annotations
import numpy as np
import pandas as pd

from nrt_compare import compare_datasets, ToleranceConfig, build_key

# mappa le parole italiane usate nel foglio Excel alle funzioni pandas reali
# (aggregazione standard, sulla misura gia' filtrata)
_AGG_MAP = {
    "somma": "sum",
    "media": "mean",
    "conteggio": "count",
    "conteggio distinto": "nunique",
    "minimo": "min",
    "massimo": "max",
}

# mappa le parole italiane per l'AGGREGAZIONE CON ECCEZIONE (secondo livello,
# applicata dopo aver gia' aggregato alle "caratteristiche di riferimento")
_EXCEPTION_AGG_MAP = {
    "media (tutti i valori)": "mean",
    "media (valori diversi da zero)": lambda s: s[s != 0].mean() if (s != 0).any() else 0,
    "contatore (tutti i valori)": "count",
    "contatore (valori diversi da zero)": lambda s: (s != 0).sum(),
    "primo valore": "first",
    "ultimo valore": "last",
    "massimo": "max",
    "minimo": "min",
    "mediana": "median",
    "deviazione standard": "std",
    "varianza": "var",
    "somma": "sum",
}

# --- funzioni "sicure" richiamabili dentro il campo FORMULA (stile BEx) ---
def _bex_if(cond, true_val, false_val):
    return np.where(cond, true_val, false_val)


def _bex_ndiv0(numeratore, denominatore):
    """Come NDIV0 di BEx: divisione che ritorna 0 invece di errore se il denominatore e' 0."""
    denominatore = np.asarray(denominatore, dtype=float)
    numeratore = np.asarray(numeratore, dtype=float)
    return np.where(denominatore == 0, 0.0, numeratore / np.where(denominatore == 0, 1, denominatore))


def _bex_noerr(valore, fallback=0):
    """Come NOERR di BEx: se il valore e' NaN/inf, ritorna il fallback."""
    valore = np.asarray(valore, dtype=float)
    return np.where(np.isnan(valore) | np.isinf(valore), fallback, valore)


def _bex_delta(valore):
    """Come DELTA di BEx: 1 se il valore e' diverso da 0, altrimenti 0."""
    valore = np.asarray(valore, dtype=float)
    return np.where(valore != 0, 1, 0)


def _bex_count(valore):
    """Come COUNT di BEx: 1 se il valore e' diverso da 0, altrimenti 0 (si somma poi per contare)."""
    return _bex_delta(valore)


_SAFE_FUNCTIONS = {
    "IF": _bex_if,
    "NDIV0": _bex_ndiv0,
    "NOERR": _bex_noerr,
    "DELTA": _bex_delta,
    "COUNT": _bex_count,
    "ABS": np.abs,
    "MAX": np.maximum,
    "MIN": np.minimum,
    "SQRT": np.sqrt,
    "FLOOR": np.floor,
    "CEIL": np.ceil,
    "MOD": np.mod,
    "SIGN": np.sign,
}


def parse_variables(variables_df: pd.DataFrame | None) -> dict:
    """Legge il foglio 'Variabili' (Nome variabile | Valore per questo test) e
    lo trasforma in un dizionario {nome: valore}, per la sostituzione dentro
    FILTRO e FORMULA. Se il valore e' numerico lo tiene come numero, altrimenti
    come stringa (per poterlo confrontare correttamente).
    """
    variables = {}
    if variables_df is None or variables_df.empty:
        return variables
    name_col = variables_df.columns[0]
    value_col = variables_df.columns[1]
    for _, row in variables_df.iterrows():
        name = row.get(name_col)
        if pd.isna(name) or str(name).strip() == "":
            continue
        value = row.get(value_col)
        variables[str(name).strip()] = value
    return variables


def _substitute_variables(expr: str, variables: dict) -> str:
    """Sostituisce i riferimenti a variabili (scritte come $NOME_VARIABILE)
    dentro FILTRO/FORMULA con il valore concreto definito nel foglio Variabili.
    Una stringa viene racchiusa tra apici, un numero resta cosi' com'e'.
    """
    if not expr or not variables:
        return expr
    for name, value in variables.items():
        placeholder = f"${name}"
        if placeholder in expr:
            if isinstance(value, (int, float)) and not isinstance(value, bool):
                literal = str(value)
            else:
                literal = "'" + str(value).replace("'", "\\'") + "'"
            expr = expr.replace(placeholder, literal)
    return expr


def _apply_where(df: pd.DataFrame, where: str, variables: dict | None = None) -> pd.DataFrame:
    """Applica il filtro scritto in linguaggio 'stile Excel' (AND/OR maiuscolo),
    risolvendo prima eventuali variabili ($NOME), poi traducendolo nella
    sintassi che pandas.query() si aspetta.
    """
    where_str = "" if (where is None or (isinstance(where, float) and pd.isna(where))) else str(where).strip()
    if where_str == "" or where_str.lower() == "nan":
        return df
    expr = _substitute_variables(where_str, variables or {})
    expr = expr.replace(" AND ", " and ").replace(" OR ", " or ")
    return df.query(expr)


def _evaluate_measure(subset: pd.DataFrame, rule: dict, variables: dict | None = None) -> pd.Series:
    """Calcola la colonna misura da usare nell'aggregazione: o e' direttamente
    una colonna esistente (campo MISURA), oppure - se e' presente il campo
    FORMULA - la calcola valutando l'espressione stile BEx (IF, NDIV0, NOERR,
    DELTA, COUNT, funzioni matematiche, operatori normali), risolvendo prima
    eventuali variabili, sulle colonne del dataset.
    """
    formula = rule.get("FORMULA")
    if formula is not None and str(formula).strip() and str(formula).lower() != "nan":
        formula_risolta = _substitute_variables(str(formula), variables or {})
        namespace = {col: subset[col] for col in subset.columns}
        namespace.update(_SAFE_FUNCTIONS)
        risultato = eval(formula_risolta, {"__builtins__": {}}, namespace)  # noqa: S307 - namespace ristretto
        return pd.Series(risultato, index=subset.index).astype(float)
    return subset[rule["MISURA"]]


def compute_kpi(df_raw: pd.DataFrame, rule: dict, record_key_col: str, variables: dict | None = None) -> pd.DataFrame:
    """Calcola UN KPI (una riga della tabella regole) su un dataset grezzo.

    Ritorna un DataFrame indicizzato dalla combinazione delle dimensioni,
    con il valore del KPI e la lista delle chiavi dei record che hanno
    contribuito (per il drill-down).

    Supporta anche l'AGGREGAZIONE CON ECCEZIONE: se la regola specifica un
    campo "CARATTERISTICHE DI RIFERIMENTO", il calcolo avviene in due passi
    (prima si aggrega - di solito con somma - a quel livello piu' fine, poi
    si applica la funzione di eccezione, es. media, quando si sale alle
    dimensioni finali), esattamente come fa BW.
    """
    dims = [d.strip() for d in rule["DIMENSIONI (GROUP BY)"].split(",") if d.strip()]
    agg_ita = str(rule["AGGREGAZIONE"]).strip().lower()

    subset = _apply_where(df_raw, rule.get("FILTRO (WHERE)", ""), variables).copy()
    subset["__MISURA__"] = _evaluate_measure(subset, rule, variables)

    ref_chars_raw = rule.get("CARATTERISTICHE DI RIFERIMENTO")
    has_exception_agg = ref_chars_raw is not None and str(ref_chars_raw).strip() not in ("", "nan")

    if has_exception_agg:
        ref_chars = [c.strip() for c in str(ref_chars_raw).split(",") if c.strip()]
        exc_func = _EXCEPTION_AGG_MAP[agg_ita]
        # passo 1: aggrego (somma) al livello fine delle caratteristiche di riferimento
        base = subset.groupby(ref_chars, dropna=False).agg(
            __MISURA__=("__MISURA__", "sum"),
            __DOCS__=(record_key_col, list),
        ).reset_index()
        # per risalire alle dimensioni finali, riporto anche quelle colonne (sono un sottoinsieme/superset)
        extra_dims = [d for d in dims if d not in ref_chars]
        if extra_dims:
            mapping = subset[ref_chars + extra_dims].drop_duplicates(subset=ref_chars)
            base = base.merge(mapping, on=ref_chars, how="left")
        # passo 2: applico la funzione di eccezione risalendo alle dimensioni finali
        grouped = base.groupby(dims, dropna=False)
        valore = grouped["__MISURA__"].agg(exc_func)
        contributori = grouped["__DOCS__"].apply(lambda lists: [d for sub in lists for d in sub])
    else:
        agg_func = _AGG_MAP[agg_ita]
        grouped = subset.groupby(dims, dropna=False)
        if agg_func == "count":
            valore = grouped[record_key_col].count()
        elif agg_func == "nunique":
            valore = grouped[rule["MISURA"]].nunique()
        else:
            valore = grouped["__MISURA__"].agg(agg_func)
        contributori = grouped[record_key_col].apply(list)

    out = pd.DataFrame({"VALORE": valore, "DOCUMENTI": contributori}).reset_index()
    # ricostruisco una chiave leggibile dalla combinazione di dimensioni
    out["__DIM_KEY__"] = build_key(out, dims)
    return out


def run_kpi_comparison(
    df_prod: pd.DataFrame,
    df_test: pd.DataFrame,
    rules_df: pd.DataFrame,
    record_key_col: str,
    default_tolerance: ToleranceConfig | None = None,
    variables_df: pd.DataFrame | None = None,
) -> dict:
    """Esegue tutte le regole della tabella e ritorna un dizionario con tutti
    i pezzi del report (stessa logica della v1 - nrt_report):
      - 'confronto'        : una riga per ogni combinazione di dimensioni confrontata
      - 'solo_produzione'  : combinazioni di dimensioni presenti solo in produzione
      - 'solo_test'        : combinazioni di dimensioni presenti solo in test
      - 'riepilogo'        : conteggio MATCH/TOLERANCE/MISMATCH per KPI
      - 'config'           : le tolleranze effettivamente usate per KPI

    variables_df: il foglio 'Variabili' (Nome variabile | Valore per questo test),
    usato per risolvere i riferimenti $NOME_VARIABILE dentro FILTRO e FORMULA.
    """
    tolerance = default_tolerance or ToleranceConfig()
    variables = parse_variables(variables_df)
    report_rows = []
    solo_prod_rows = []
    solo_test_rows = []
    config_rows = []

    for _, rule in rules_df.iterrows():
        if pd.isna(rule.get("KPI")) or str(rule["KPI"]).strip() == "":
            continue  # riga vuota nel template, la salto

        kpi_name = rule["KPI"]
        dims = [d.strip() for d in rule["DIMENSIONI (GROUP BY)"].split(",") if d.strip()]

        kpi_prod = compute_kpi(df_prod, rule, record_key_col, variables)
        kpi_test = compute_kpi(df_test, rule, record_key_col, variables)

        # tolleranza specifica della regola, se indicata (assoluta o %)
        tol_str = str(rule.get("TOLLERANZA", "0")).strip()
        if tol_str.lower() in ("", "nan", "none"):
            tol_str = "0"
        if tol_str.endswith("%"):
            rule_tol = ToleranceConfig(numeric_pct_tolerance=float(tol_str.rstrip("%")) / 100)
        else:
            rule_tol = ToleranceConfig(numeric_abs_tolerance=float(tol_str or 0))
        config_rows.append({
            "KPI": kpi_name,
            "FILTRO (WHERE)": rule.get("FILTRO (WHERE)", ""),
            "DIMENSIONI (GROUP BY)": rule["DIMENSIONI (GROUP BY)"],
            "AGGREGAZIONE": rule["AGGREGAZIONE"],
            "TOLLERANZA": tol_str,
        })

        # confronto: riuso il motore NRT gia' esistente, sulla chiave dimensionale
        comparison = compare_datasets(
            kpi_prod[["__DIM_KEY__", "VALORE"] + dims],
            kpi_test[["__DIM_KEY__", "VALORE"] + dims],
            key_cols=["__DIM_KEY__"],
            tolerance=rule_tol,
            name_a="Produzione",
            name_b="Test",
            columns_to_compare=["VALORE"],
        )

        prod_by_key = kpi_prod.set_index("__DIM_KEY__")
        test_by_key = kpi_test.set_index("__DIM_KEY__")

        counts = {"MATCH": 0, "TOLERANCE": 0, "MISMATCH": 0}
        for _, r in comparison.result_df.iterrows():
            key = r["KEY"]
            esito = r["VALORE"]
            counts[esito] = counts.get(esito, 0) + 1
            v_prod = prod_by_key.loc[key, "VALORE"] if key in prod_by_key.index else None
            v_test = test_by_key.loc[key, "VALORE"] if key in test_by_key.index else None
            docs = []
            if esito != "MATCH":
                docs_prod = prod_by_key.loc[key, "DOCUMENTI"] if key in prod_by_key.index else []
                docs_test = test_by_key.loc[key, "DOCUMENTI"] if key in test_by_key.index else []
                docs = sorted(set(docs_prod) ^ set(docs_test)) or sorted(set(docs_prod) | set(docs_test))
            dim_values = prod_by_key.loc[key, dims] if key in prod_by_key.index else test_by_key.loc[key, dims]
            row = {"KPI": kpi_name}
            row.update(dim_values.to_dict() if hasattr(dim_values, "to_dict") else {})
            row["Valore Produzione"] = v_prod
            row["Valore Test"] = v_test
            row["Esito"] = esito
            row["Documenti coinvolti (drill-down)"] = ", ".join(map(str, docs))
            report_rows.append(row)

        # combinazioni di dimensioni presenti solo da un lato (es. un nuovo CLIENTE apparso solo in test)
        for _, r in comparison.missing_in_b.iterrows():  # solo in produzione
            row = {"KPI": kpi_name}
            row.update({d: r[d] for d in dims if d in r})
            row["Valore Produzione"] = r["VALORE"]
            solo_prod_rows.append(row)
        for _, r in comparison.missing_in_a.iterrows():  # solo in test
            row = {"KPI": kpi_name}
            row.update({d: r[d] for d in dims if d in r})
            row["Valore Test"] = r["VALORE"]
            solo_test_rows.append(row)

        n_tot = max(sum(counts.values()), 1)
        report_rows_summary = counts
        config_rows[-1]["MATCH"] = counts["MATCH"]
        config_rows[-1]["TOLLERANZA"] = counts["TOLERANCE"]
        config_rows[-1]["MISMATCH"] = counts["MISMATCH"]
        config_rows[-1]["% MATCH (incl. tolleranza)"] = round((counts["MATCH"] + counts["TOLERANCE"]) / n_tot * 100, 2)

    return {
        "confronto": pd.DataFrame(report_rows),
        "solo_produzione": pd.DataFrame(solo_prod_rows),
        "solo_test": pd.DataFrame(solo_test_rows),
        "riepilogo": pd.DataFrame(config_rows)[["KPI", "MATCH", "TOLLERANZA", "MISMATCH", "% MATCH (incl. tolleranza)"]] if config_rows else pd.DataFrame(),
        "config": pd.DataFrame(config_rows)[["KPI", "FILTRO (WHERE)", "DIMENSIONI (GROUP BY)", "AGGREGAZIONE", "TOLLERANZA"]] if config_rows else pd.DataFrame(),
    }


# ============================================================
# Scrittura del risultato in un vero file Excel
# ============================================================

def write_kpi_report(results: dict, output_path: str, rules_df: pd.DataFrame | None = None) -> str:
    """Scrive il confronto KPI in un file Excel leggibile, allineato come struttura
    alla v1 (nrt_report.write_report):
    - Read Me
    - Config (tolleranza/regole effettivamente usate)
    - Confronto KPI (con colori MATCH/TOLERANCE/MISMATCH e drill-down)
    - Solo differenze
    - Riepilogo (per KPI)
    - Solo in Produzione / Solo in Test (combinazioni di dimensioni mancanti da un lato)
    - Regole usate (la tabella regole originale, per tracciabilita' completa)
    """
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter

    report_df = results["confronto"]
    solo_prod = results["solo_produzione"]
    solo_test = results["solo_test"]
    riepilogo = results["riepilogo"]
    config = results["config"]

    FONT_NAME = "Arial"
    HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
    HEADER_FONT = Font(name=FONT_NAME, bold=True, color="FFFFFF")
    MATCH_FILL = PatternFill("solid", fgColor="C6EFCE")
    TOL_FILL = PatternFill("solid", fgColor="FFEB9C")
    MISMATCH_FILL = PatternFill("solid", fgColor="FFC7CE")
    NORMAL = Font(name=FONT_NAME)
    BOLD = Font(name=FONT_NAME, bold=True)

    def _write_table(ws, df, esito_col=None, empty_msg="Nessun dato."):
        cols = list(df.columns)
        for j, col in enumerate(cols, start=1):
            c = ws.cell(row=1, column=j, value=str(col))
            c.font = HEADER_FONT
            c.fill = HEADER_FILL
        if df.empty:
            ws.cell(row=2, column=1, value=empty_msg).font = BOLD
            return
        for i, (_, row) in enumerate(df.iterrows(), start=2):
            for j, col in enumerate(cols, start=1):
                val = row[col]
                c = ws.cell(row=i, column=j, value=val)
                c.font = NORMAL
                if esito_col and col == esito_col:
                    c.fill = {"MATCH": MATCH_FILL, "TOLERANCE": TOL_FILL, "MISMATCH": MISMATCH_FILL}.get(val)
        ws.freeze_panes = "A2"
        for j, col in enumerate(cols, start=1):
            width = max(14, min(45, max([len(str(col))] + [len(str(v)) for v in df[col].astype(str)]) + 2))
            ws.column_dimensions[get_column_letter(j)].width = width

    wb = openpyxl.Workbook()

    # --- Read Me ---
    ws = wb.active
    ws.title = "Read Me"
    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 100
    righe = [
        ("Sheet", "Descrizione"),
        ("Config", "Le regole (filtro, dimensioni, aggregazione, tolleranza) effettivamente usate per generare questo confronto."),
        ("Confronto KPI", ("Ogni riga e' un KPI a livello delle sue dimensioni, su produzione e test. "
                            "ESITO: MATCH = uguale, TOLERANCE = diverso ma entro soglia, MISMATCH = differenza reale. "
                            "L'ultima colonna elenca i documenti grezzi che spiegano la differenza (drill-down).")),
        ("Solo differenze", "Le sole righe TOLERANCE o MISMATCH, per non dover scorrere tutto."),
        ("Riepilogo", "Percentuale di match per ciascun KPI, per capire subito quali sono da controllare."),
        ("Solo in Produzione", "Combinazioni di dimensioni (es. un cliente) presenti in produzione ma non in test."),
        ("Solo in Test", "Combinazioni di dimensioni presenti in test ma non in produzione."),
        ("Regole usate", "La tabella di regole originale, per tracciabilita' completa."),
    ]
    for i, (a, b) in enumerate(righe, start=1):
        ca = ws.cell(row=i, column=1, value=a)
        cb = ws.cell(row=i, column=2, value=b)
        cb.alignment = Alignment(wrap_text=True, vertical="top")
        if i == 1:
            ca.fill = HEADER_FILL; ca.font = HEADER_FONT
            cb.fill = HEADER_FILL; cb.font = HEADER_FONT
        else:
            ca.font = BOLD; cb.font = NORMAL

    # --- Config ---
    _write_table(wb.create_sheet("Config"), config)

    # --- Confronto KPI ---
    _write_table(wb.create_sheet("Confronto KPI"), report_df, esito_col="Esito")

    # --- Solo differenze ---
    diffs = report_df[report_df["Esito"] != "MATCH"] if "Esito" in report_df.columns else report_df.iloc[0:0]
    _write_table(wb.create_sheet("Solo differenze"), diffs, esito_col="Esito", empty_msg="Nessuna differenza trovata.")

    # --- Riepilogo ---
    _write_table(wb.create_sheet("Riepilogo"), riepilogo)

    # --- Solo in Produzione / Solo in Test ---
    _write_table(wb.create_sheet("Solo in Produzione"), solo_prod, empty_msg="Nessuna combinazione mancante.")
    _write_table(wb.create_sheet("Solo in Test"), solo_test, empty_msg="Nessuna combinazione mancante.")

    # --- Regole usate ---
    if rules_df is not None:
        _write_table(wb.create_sheet("Regole usate"), rules_df)

    wb.save(output_path)
    return output_path
