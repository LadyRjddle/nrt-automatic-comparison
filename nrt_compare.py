"""
nrt_compare.py
================
Motore di confronto automatico per Non Regression Test (NRT).

Prende in input due dataset (Excel o CSV) - un dataset "regola/riferimento" (A)
e un dataset "da verificare" (B) - li allinea su una o piu' colonne chiave e
confronta tutte le colonne in comune, producendo un file Excel di output con
la stessa logica/struttura dei template NRT usati manualmente dal team BW
(sheet "Result" con TRUE/FALSE per cella + contatore differenze per colonna),
arricchito con:
  - gestione tolleranza configurabile (numerica, date, stringhe)
  - elenco puntuale delle differenze (per capire subito cosa e' cambiato)
  - righe presenti solo in A o solo in B
  - un riepilogo per colonna (% di match)

Autore: generato con Claude per automatizzare gli NRT manuali del team BW.
"""

from __future__ import annotations

import math
import datetime as dt
from dataclasses import dataclass, field
from typing import Optional, Union

import pandas as pd
import numpy as np


# --------------------------------------------------------------------------
# Configurazione tolleranza
# --------------------------------------------------------------------------

@dataclass
class ToleranceConfig:
    """Regole di tolleranza globali, con possibilita' di override per colonna."""

    # numerica
    numeric_abs_tolerance: float = 0.0        # es. 0.01 -> scarti fino a 0.01 sono tollerati
    numeric_pct_tolerance: Optional[float] = None  # es. 0.01 = 1% -> scarto relativo tollerato

    # date / datetime
    date_tolerance_days: float = 0.0          # es. 1 -> uno scarto di 1 giorno e' tollerato

    # stringhe
    case_insensitive: bool = False
    trim_whitespace: bool = True

    # override per singola colonna: stesse chiavi di sopra
    per_column: dict = field(default_factory=dict)

    def for_column(self, colname: str) -> "ToleranceConfig":
        """Ritorna una config effettiva per una colonna, applicando eventuali override."""
        if colname not in self.per_column:
            return self
        ov = self.per_column[colname]
        return ToleranceConfig(
            numeric_abs_tolerance=ov.get("numeric_abs_tolerance", self.numeric_abs_tolerance),
            numeric_pct_tolerance=ov.get("numeric_pct_tolerance", self.numeric_pct_tolerance),
            date_tolerance_days=ov.get("date_tolerance_days", self.date_tolerance_days),
            case_insensitive=ov.get("case_insensitive", self.case_insensitive),
            trim_whitespace=ov.get("trim_whitespace", self.trim_whitespace),
        )


# --------------------------------------------------------------------------
# Normalizzazione / confronto di singoli valori
# --------------------------------------------------------------------------

def _is_blank(v) -> bool:
    if v is None:
        return True
    if isinstance(v, float) and math.isnan(v):
        return True
    try:
        if pd.isna(v):
            return True
    except (TypeError, ValueError):
        pass
    if isinstance(v, str) and v.strip() == "":
        return True
    return False


def _to_number(v):
    if isinstance(v, (int, float, np.integer, np.floating)):
        return float(v)
    if isinstance(v, str):
        s = v.strip().replace("\u00a0", "")
        if s == "":
            return None
        # gestisce sia 1.234,56 (IT) sia 1,234.56 (EN) in modo semplice
        s2 = s.replace(".", "").replace(",", ".") if ("," in s and s.count(",") == 1 and s.rfind(",") > s.rfind(".")) else s.replace(",", "")
        try:
            return float(s2)
        except ValueError:
            try:
                return float(s)
            except ValueError:
                return None
    return None


def _to_datetime(v):
    if isinstance(v, (dt.datetime, dt.date, pd.Timestamp)):
        return pd.Timestamp(v)
    if isinstance(v, str):
        try:
            return pd.to_datetime(v, dayfirst=True, errors="raise")
        except Exception:
            return None
    return None


CellStatus = str  # "MATCH" | "TOLERANCE" | "MISMATCH"


def compare_values(a, b, tol: ToleranceConfig) -> tuple[CellStatus, str]:
    """Confronta due valori singoli applicando la tolleranza.

    Ritorna (status, dettaglio) dove status e' MATCH / TOLERANCE / MISMATCH
    e dettaglio spiega perche' (usato nel sheet "Differenze").
    """
    a_blank, b_blank = _is_blank(a), _is_blank(b)
    if a_blank and b_blank:
        return "MATCH", ""
    if a_blank != b_blank:
        return "MISMATCH", "un valore e' vuoto e l'altro no"

    # prova numerico
    na, nb = _to_number(a), _to_number(b)
    if na is not None and nb is not None:
        if na == nb:
            return "MATCH", ""
        diff = abs(na - nb)
        within_abs = diff <= tol.numeric_abs_tolerance
        within_pct = False
        if tol.numeric_pct_tolerance is not None:
            base = max(abs(na), abs(nb), 1e-9)
            within_pct = (diff / base) <= tol.numeric_pct_tolerance
        if within_abs or within_pct:
            return "TOLERANCE", f"scarto numerico = {diff:g}"
        return "MISMATCH", f"scarto numerico = {diff:g}"

    # prova data
    da, db = _to_datetime(a), _to_datetime(b)
    if da is not None and db is not None:
        if da == db:
            return "MATCH", ""
        diff_days = abs((da - db).total_seconds()) / 86400.0
        if diff_days <= tol.date_tolerance_days:
            return "TOLERANCE", f"scarto date = {diff_days:g} giorni"
        return "MISMATCH", f"scarto date = {diff_days:g} giorni"

    # fallback stringa
    sa, sb = str(a), str(b)
    if tol.trim_whitespace:
        sa, sb = sa.strip(), sb.strip()
    if tol.case_insensitive:
        sa, sb = sa.lower(), sb.lower()
    if sa == sb:
        return "MATCH", ""
    return "MISMATCH", "valori testuali diversi"


# --------------------------------------------------------------------------
# Caricamento dataset
# --------------------------------------------------------------------------

def load_table(path: str, sheet: Optional[Union[str, int]] = 0, header_row: int = 0) -> pd.DataFrame:
    """Carica un file Excel o CSV in un DataFrame.

    header_row: indice (0-based) della riga di intestazione (nomi colonna).
    """
    if str(path).lower().endswith(".csv"):
        df = pd.read_csv(path, header=header_row, dtype=object, keep_default_na=True)
    else:
        df = pd.read_excel(path, sheet_name=sheet, header=header_row, dtype=object)
    # normalizza nomi colonna (rimuove spazi doppi)
    df.columns = [str(c).strip() if c is not None else c for c in df.columns]
    return df


def build_key(df: pd.DataFrame, key_cols: list[str]) -> pd.Series:
    """Costruisce una chiave di concatenazione (come la colonna 'concat' del template)."""
    def _fmt(v):
        if _is_blank(v):
            return ""
        if isinstance(v, float) and v.is_integer():
            return str(int(v))
        return str(v).strip()

    return df[key_cols].apply(lambda row: "".join(_fmt(v) for v in row), axis=1)


# --------------------------------------------------------------------------
# Confronto dataset completo
# --------------------------------------------------------------------------

@dataclass
class ComparisonResult:
    key_col_name: str
    result_df: pd.DataFrame          # matrice larga: chiave + stato per colonna (MATCH/TOLERANCE/MISMATCH)
    differences_df: pd.DataFrame     # lista puntuale delle differenze
    missing_in_b: pd.DataFrame       # righe presenti solo in A
    missing_in_a: pd.DataFrame       # righe presenti solo in B
    summary_df: pd.DataFrame         # riepilogo per colonna
    df_a: pd.DataFrame
    df_b: pd.DataFrame
    name_a: str
    name_b: str


def compare_datasets(
    df_a: pd.DataFrame,
    df_b: pd.DataFrame,
    key_cols: list[str],
    tolerance: Optional[ToleranceConfig] = None,
    name_a: str = "A",
    name_b: str = "B",
    columns_to_compare: Optional[list[str]] = None,
) -> ComparisonResult:
    """Confronta due dataset seguendo la stessa logica del template NRT manuale:
    allineamento per chiave, confronto colonna per colonna, conteggio differenze.
    """
    tolerance = tolerance or ToleranceConfig()

    df_a = df_a.copy()
    df_b = df_b.copy()
    df_a["__KEY__"] = build_key(df_a, key_cols)
    df_b["__KEY__"] = build_key(df_b, key_cols)

    if df_a["__KEY__"].duplicated().any():
        dupes = df_a.loc[df_a["__KEY__"].duplicated(), "__KEY__"].unique()[:5]
        raise ValueError(f"Chiave non univoca nel dataset {name_a} (es: {list(dupes)}). Scegli altre colonne chiave.")
    if df_b["__KEY__"].duplicated().any():
        dupes = df_b.loc[df_b["__KEY__"].duplicated(), "__KEY__"].unique()[:5]
        raise ValueError(f"Chiave non univoca nel dataset {name_b} (es: {list(dupes)}). Scegli altre colonne chiave.")

    a_idx = df_a.set_index("__KEY__")
    b_idx = df_b.set_index("__KEY__")

    common_keys = a_idx.index.intersection(b_idx.index)
    only_a_keys = a_idx.index.difference(b_idx.index)
    only_b_keys = b_idx.index.difference(a_idx.index)

    if columns_to_compare is None:
        cols_a = [c for c in df_a.columns if c not in key_cols and c != "__KEY__"]
        cols_b = [c for c in df_b.columns if c not in key_cols and c != "__KEY__"]
        columns_to_compare = [c for c in cols_a if c in cols_b]
    else:
        columns_to_compare = [c for c in columns_to_compare if c in df_a.columns and c in df_b.columns]

    result_rows = []
    diff_rows = []
    col_stats = {c: {"MATCH": 0, "TOLERANCE": 0, "MISMATCH": 0} for c in columns_to_compare}

    for key in common_keys:
        row_a = a_idx.loc[key]
        row_b = b_idx.loc[key]
        # set_index puo' ritornare Series (riga singola) - garantito dall'unicita' controllata sopra
        out_row = {"KEY": key}
        for col in columns_to_compare:
            va = row_a[col] if col in row_a else None
            vb = row_b[col] if col in row_b else None
            col_tol = tolerance.for_column(col)
            status, detail = compare_values(va, vb, col_tol)
            out_row[col] = status
            col_stats[col][status] += 1
            if status != "MATCH":
                diff_rows.append({
                    "KEY": key,
                    "COLONNA": col,
                    f"VALORE_{name_a}": va,
                    f"VALORE_{name_b}": vb,
                    "ESITO": status,
                    "DETTAGLIO": detail,
                })
        result_rows.append(out_row)

    result_df = pd.DataFrame(result_rows)
    differences_df = pd.DataFrame(diff_rows)

    missing_in_b = df_a[df_a["__KEY__"].isin(only_a_keys)].drop(columns="__KEY__")
    missing_in_a = df_b[df_b["__KEY__"].isin(only_b_keys)].drop(columns="__KEY__")

    n_common = len(common_keys)
    summary_rows = []
    for col in columns_to_compare:
        st = col_stats[col]
        n = max(n_common, 1)
        summary_rows.append({
            "COLONNA": col,
            "MATCH": st["MATCH"],
            "TOLLERANZA": st["TOLERANCE"],
            "MISMATCH": st["MISMATCH"],
            "% MATCH (incl. tolleranza)": round((st["MATCH"] + st["TOLERANCE"]) / n * 100, 2),
        })
    summary_df = pd.DataFrame(summary_rows).sort_values("MISMATCH", ascending=False)

    return ComparisonResult(
        key_col_name="+".join(key_cols),
        result_df=result_df,
        differences_df=differences_df,
        missing_in_b=missing_in_b,
        missing_in_a=missing_in_a,
        summary_df=summary_df,
        df_a=df_a.drop(columns="__KEY__"),
        df_b=df_b.drop(columns="__KEY__"),
        name_a=name_a,
        name_b=name_b,
    )
