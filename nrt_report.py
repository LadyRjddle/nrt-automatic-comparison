"""
nrt_report.py
=============
Scrive il risultato di un ComparisonResult in un file Excel con struttura
analoga al template NRT manuale (sheet "Read Me", "Result" con contatore
differenze per colonna in testa, sheet sorgenti, differenze puntuali, righe
mancanti e riepilogo).
"""

from __future__ import annotations

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from nrt_compare import ComparisonResult, ToleranceConfig

FONT_NAME = "Arial"
HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(name=FONT_NAME, bold=True, color="FFFFFF")
MATCH_FILL = PatternFill("solid", fgColor="C6EFCE")
TOL_FILL = PatternFill("solid", fgColor="FFEB9C")
MISMATCH_FILL = PatternFill("solid", fgColor="FFC7CE")
BOLD = Font(name=FONT_NAME, bold=True)
NORMAL = Font(name=FONT_NAME)

MAX_COLS_RESULT_SHEET = 16000  # limite di sicurezza excel


def _autosize(ws: Worksheet, max_width: int = 40):
    for col_cells in ws.columns:
        length = 0
        col_letter = None
        for cell in col_cells:
            if col_letter is None:
                col_letter = cell.column_letter
            if cell.value is not None:
                length = max(length, len(str(cell.value)))
        if col_letter:
            ws.column_dimensions[col_letter].width = min(max_width, max(10, length + 2))


def _write_df(ws: Worksheet, df: pd.DataFrame, start_row: int = 1, header: bool = True):
    if header:
        for j, col in enumerate(df.columns, start=1):
            c = ws.cell(row=start_row, column=j, value=str(col))
            c.font = HEADER_FONT
            c.fill = HEADER_FILL
        start_row += 1
    for i, (_, row) in enumerate(df.iterrows()):
        for j, val in enumerate(row, start=1):
            if pd.isna(val):
                val = None
            elif hasattr(val, "isoformat"):
                pass  # openpyxl gestisce nativamente datetime
            ws.cell(row=start_row + i, column=j, value=val)


def write_report(
    result: ComparisonResult,
    output_path: str,
    tolerance: ToleranceConfig,
    key_cols: list[str],
    title: str = "NRT Automatic Comparison",
):
    wb = Workbook()

    # ---------------- Read Me ----------------
    ws = wb.active
    ws.title = "Read Me"
    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 110
    rows = [
        ("Sheet", "Descrizione"),
        ("Result", (
            f"Confronto automatico tra il dataset '{result.name_a}' (riferimento) e '{result.name_b}' (da verificare), "
            f"allineati sulla chiave: {', '.join(key_cols)}.\n"
            "Per ogni colonna in comune: MATCH = valori uguali, TOLLERANZA = diversi ma entro la soglia configurata, "
            "MISMATCH = differenza reale.\n"
            "La riga in alto mostra il contatore di MISMATCH per colonna, come nel template manuale (riga 'COUNTER FALSE')."
        )),
        (result.name_a, f"Estrazione originale del dataset '{result.name_a}' (riferimento/regola)."),
        (result.name_b, f"Estrazione originale del dataset '{result.name_b}' (da verificare)."),
        ("Differenze", "Elenco puntuale di ogni cella diversa (chiave, colonna, valore A, valore B, esito, dettaglio scarto)."),
        (f"Solo in {result.name_a}", f"Righe presenti in '{result.name_a}' ma assenti in '{result.name_b}' (chiave non trovata)."),
        (f"Solo in {result.name_b}", f"Righe presenti in '{result.name_b}' ma assenti in '{result.name_a}' (chiave non trovata)."),
        ("Riepilogo", "Percentuale di match per colonna, per capire subito dove si concentrano le differenze."),
        ("Config tolleranza", "Parametri di tolleranza usati per questo confronto."),
    ]
    for i, (a, b) in enumerate(rows, start=1):
        ca = ws.cell(row=i, column=1, value=a)
        cb = ws.cell(row=i, column=2, value=b)
        ca.font = BOLD if i == 1 else NORMAL
        cb.font = BOLD if i == 1 else NORMAL
        cb.alignment = Alignment(wrap_text=True, vertical="top")
        if i == 1:
            ca.fill = HEADER_FILL
            cb.fill = HEADER_FILL
            ca.font = HEADER_FONT
            cb.font = HEADER_FONT

    # ---------------- Config tolleranza ----------------
    ws2 = wb.create_sheet("Config tolleranza")
    cfg_rows = [
        ("Parametro", "Valore"),
        ("Tolleranza numerica assoluta", tolerance.numeric_abs_tolerance),
        ("Tolleranza numerica percentuale", tolerance.numeric_pct_tolerance),
        ("Tolleranza date (giorni)", tolerance.date_tolerance_days),
        ("Case insensitive (testo)", tolerance.case_insensitive),
        ("Trim spazi (testo)", tolerance.trim_whitespace),
        ("Colonne chiave", ", ".join(key_cols)),
    ]
    for i, (a, b) in enumerate(cfg_rows, start=1):
        ca = ws2.cell(row=i, column=1, value=a)
        ws2.cell(row=i, column=2, value=b)
        ca.font = BOLD if i == 1 else NORMAL
        if i == 1:
            ca.fill = HEADER_FILL
            ca.font = HEADER_FONT
    if tolerance.per_column:
        ws2.cell(row=len(cfg_rows) + 2, column=1, value="Override per colonna:").font = BOLD
        r = len(cfg_rows) + 3
        for col, ov in tolerance.per_column.items():
            ws2.cell(row=r, column=1, value=col)
            ws2.cell(row=r, column=2, value=str(ov))
            r += 1
    _autosize(ws2)

    # ---------------- Result (matrice larga MATCH/TOLERANCE/MISMATCH) ----------------
    ws3 = wb.create_sheet("Result")
    cols = list(result.result_df.columns)  # KEY + colonne confrontate
    ncols = len(cols)
    if ncols > MAX_COLS_RESULT_SHEET:
        raise ValueError("Troppe colonne per il foglio Result")

    # riga 1: contatore MISMATCH per colonna (come 'COUNTER FALSE' del template)
    ws3.cell(row=1, column=1, value="COUNTER MISMATCH")
    ws3.cell(row=1, column=1).font = BOLD
    mismatch_counts = {}
    if not result.result_df.empty:
        for col in cols[1:]:
            mismatch_counts[col] = int((result.result_df[col] == "MISMATCH").sum())
    for j, col in enumerate(cols[1:], start=2):
        c = ws3.cell(row=1, column=j, value=mismatch_counts.get(col, 0))
        c.font = BOLD

    # riga 2: header colonne
    for j, col in enumerate(cols, start=1):
        c = ws3.cell(row=2, column=j, value=str(col))
        c.font = HEADER_FONT
        c.fill = HEADER_FILL

    # dati con colore condizionale
    for i, (_, row) in enumerate(result.result_df.iterrows(), start=3):
        for j, col in enumerate(cols, start=1):
            val = row[col]
            c = ws3.cell(row=i, column=j, value=val)
            if val == "MATCH":
                c.fill = MATCH_FILL
            elif val == "TOLERANCE":
                c.fill = TOL_FILL
            elif val == "MISMATCH":
                c.fill = MISMATCH_FILL
    ws3.freeze_panes = "B3"
    _autosize(ws3, max_width=22)

    # ---------------- Differenze puntuali ----------------
    ws4 = wb.create_sheet("Differenze")
    if not result.differences_df.empty:
        _write_df(ws4, result.differences_df)
        # colora la colonna ESITO
        esito_col_idx = list(result.differences_df.columns).index("ESITO") + 1
        for i in range(2, len(result.differences_df) + 2):
            c = ws4.cell(row=i, column=esito_col_idx)
            c.fill = TOL_FILL if c.value == "TOLERANCE" else MISMATCH_FILL
    else:
        ws4.cell(row=1, column=1, value="Nessuna differenza trovata.").font = BOLD
    ws4.freeze_panes = "A2"
    _autosize(ws4)

    # ---------------- Riepilogo ----------------
    ws5 = wb.create_sheet("Riepilogo")
    _write_df(ws5, result.summary_df)
    ws5.freeze_panes = "A2"
    _autosize(ws5)

    # ---------------- Righe mancanti ----------------
    ws6 = wb.create_sheet(f"Solo in {result.name_a}"[:31])
    if not result.missing_in_b.empty:
        _write_df(ws6, result.missing_in_b)
    else:
        ws6.cell(row=1, column=1, value="Nessuna riga mancante.").font = BOLD
    _autosize(ws6)

    ws7 = wb.create_sheet(f"Solo in {result.name_b}"[:31])
    if not result.missing_in_a.empty:
        _write_df(ws7, result.missing_in_a)
    else:
        ws7.cell(row=1, column=1, value="Nessuna riga mancante.").font = BOLD
    _autosize(ws7)

    # ---------------- Sorgenti originali ----------------
    ws8 = wb.create_sheet(result.name_a[:31])
    _write_df(ws8, result.df_a)
    _autosize(ws8)

    ws9 = wb.create_sheet(result.name_b[:31])
    _write_df(ws9, result.df_b)
    _autosize(ws9)

    wb.save(output_path)
    return output_path
