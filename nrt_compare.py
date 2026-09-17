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
import warnings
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


def _is_date_like(v) -> bool:
    return isinstance(v, (dt.datetime, dt.date, pd.Timestamp)) and not isinstance(v, bool)


def _compare_column_vectorized(
    sa: pd.Series, sb: pd.Series, tol: ToleranceConfig
) -> tuple[pd.Series, pd.Series]:
    """Confronta una colonna intera in un colpo solo (vettorizzato con pandas/numpy),
    invece di ciclare cella per cella in Python. Ritorna (status, dettaglio) come Series
    allineate all'indice di sa/sb. Stessa logica di compare_values, riscritta per velocita'
    su dataset grandi (10.000+ righe): le operazioni girano a livello di pandas/numpy invece
    che con un ciclo Python per ogni singola cella.
    """
    idx = sa.index
    blank_a = sa.isna() | sa.astype(str).str.strip().eq("")
    blank_b = sb.isna() | sb.astype(str).str.strip().eq("")
    both_blank = blank_a & blank_b
    xor_blank = blank_a ^ blank_b

    # --- tentativo numerico (vettorizzato, con fallback per formati IT tipo 1.234,56) ---
    numeric_a = pd.to_numeric(sa, errors="coerce")
    numeric_b = pd.to_numeric(sb, errors="coerce")
    retry_a = numeric_a.isna() & ~blank_a
    retry_b = numeric_b.isna() & ~blank_b
    if retry_a.any():
        numeric_a.loc[retry_a] = sa[retry_a].apply(_to_number).astype(float)
    if retry_b.any():
        numeric_b.loc[retry_b] = sb[retry_b].apply(_to_number).astype(float)
    both_numeric = numeric_a.notna() & numeric_b.notna()

    # --- tentativo data (solo su valori che sono gia' date o stringhe, mai su numeri puri) ---
    date_candidate_a = sa.where(sa.apply(_is_date_like) | sa.apply(lambda v: isinstance(v, str)))
    date_candidate_b = sb.where(sb.apply(_is_date_like) | sb.apply(lambda v: isinstance(v, str)))
    with warnings.catch_warnings():
        warnings.simplefilter("ignore", UserWarning)
        datetime_a = pd.to_datetime(date_candidate_a, errors="coerce", dayfirst=True, format="mixed")
        datetime_b = pd.to_datetime(date_candidate_b, errors="coerce", dayfirst=True, format="mixed")
    both_datetime = (~both_numeric) & datetime_a.notna() & datetime_b.notna()

    status = pd.Series("MISMATCH", index=idx, dtype=object)
    detail = pd.Series("", index=idx, dtype=object)

    status[both_blank] = "MATCH"

    # numerico
    diff_num = (numeric_a - numeric_b).abs()
    within_abs = diff_num <= tol.numeric_abs_tolerance
    if tol.numeric_pct_tolerance is not None:
        base = pd.concat([numeric_a.abs(), numeric_b.abs()], axis=1).max(axis=1).clip(lower=1e-9)
        within_pct = (diff_num / base) <= tol.numeric_pct_tolerance
    else:
        within_pct = pd.Series(False, index=idx)
    tol_num_ok = within_abs | within_pct

    exact_num = both_numeric & (diff_num == 0)
    tol_num = both_numeric & (diff_num > 0) & tol_num_ok
    mismatch_num = both_numeric & (diff_num > 0) & (~tol_num_ok)
    status[exact_num] = "MATCH"
    status[tol_num] = "TOLERANCE"
    status[mismatch_num] = "MISMATCH"
    num_detail_mask = both_numeric & (diff_num > 0)
    if num_detail_mask.any():
        detail[num_detail_mask] = diff_num[num_detail_mask].apply(lambda x: f"scarto numerico = {x:g}")

    # date
    diff_days = (datetime_a - datetime_b).abs().dt.total_seconds() / 86400.0
    exact_date = both_datetime & (diff_days == 0)
    tol_date = both_datetime & (diff_days > 0) & (diff_days <= tol.date_tolerance_days)
    mismatch_date = both_datetime & (diff_days > 0) & (diff_days > tol.date_tolerance_days)
    status[exact_date] = "MATCH"
    status[tol_date] = "TOLERANCE"
    status[mismatch_date] = "MISMATCH"
    date_detail_mask = both_datetime & (diff_days > 0)
    if date_detail_mask.any():
        detail[date_detail_mask] = diff_days[date_detail_mask].apply(lambda x: f"scarto date = {x:g} giorni")

    # fallback testuale
    remaining = ~both_blank & ~xor_blank & ~both_numeric & ~both_datetime
    if remaining.any():
        str_a = sa.astype(str)
        str_b = sb.astype(str)
        if tol.trim_whitespace:
            str_a = str_a.str.strip()
            str_b = str_b.str.strip()
        if tol.case_insensitive:
            str_a = str_a.str.lower()
            str_b = str_b.str.lower()
        eq_str = (str_a == str_b) & remaining
        mismatch_str = remaining & ~eq_str
        status[eq_str] = "MATCH"
        status[mismatch_str] = "MISMATCH"
        detail[mismatch_str] = "valori testuali diversi"

    # vuoto vs valorizzato ha sempre precedenza (coerente con compare_values)
    status[xor_blank] = "MISMATCH"
    detail[xor_blank] = "un valore e' vuoto e l'altro no"

    return status, detail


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

    Nota implementativa: il confronto e' vettorizzato colonna per colonna
    (vedi _compare_column_vectorized) invece che cella per cella in un doppio
    ciclo Python, per reggere bene anche dataset da 10.000+ righe.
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

    n_common = len(common_keys)
    a_common = a_idx.loc[common_keys]
    b_common = b_idx.loc[common_keys]

    result_data = {"KEY": common_keys.to_numpy()}
    diff_frames = []
    summary_rows = []

    for col in columns_to_compare:
        sa = a_common[col] if col in a_common.columns else pd.Series([None] * n_common, index=common_keys)
        sb = b_common[col] if col in b_common.columns else pd.Series([None] * n_common, index=common_keys)
        col_tol = tolerance.for_column(col)

        status, detail = _compare_column_vectorized(sa, sb, col_tol)
        result_data[col] = status.to_numpy()

        counts = status.value_counts()
        n_match = int(counts.get("MATCH", 0))
        n_tol = int(counts.get("TOLERANCE", 0))
        n_mismatch = int(counts.get("MISMATCH", 0))
        summary_rows.append({
            "COLONNA": col,
            "MATCH": n_match,
            "TOLLERANZA": n_tol,
            "MISMATCH": n_mismatch,
            "% MATCH (incl. tolleranza)": round((n_match + n_tol) / max(n_common, 1) * 100, 2),
        })

        non_match = status != "MATCH"
        if non_match.any():
            diff_frames.append(pd.DataFrame({
                "KEY": common_keys[non_match.to_numpy()],
                "COLONNA": col,
                f"VALORE_{name_a}": sa[non_match].to_numpy(),
                f"VALORE_{name_b}": sb[non_match].to_numpy(),
                "ESITO": status[non_match].to_numpy(),
                "DETTAGLIO": detail[non_match].to_numpy(),
            }))

    result_df = pd.DataFrame(result_data)
    differences_df = (
        pd.concat(diff_frames, ignore_index=True) if diff_frames
        else pd.DataFrame(columns=["KEY", "COLONNA", f"VALORE_{name_a}", f"VALORE_{name_b}", "ESITO", "DETTAGLIO"])
    )

    missing_in_b = df_a[df_a["__KEY__"].isin(only_a_keys)].drop(columns="__KEY__")
    missing_in_a = df_b[df_b["__KEY__"].isin(only_b_keys)].drop(columns="__KEY__")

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
