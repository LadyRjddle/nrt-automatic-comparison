"""
main.py
=======
Esegue un confronto NRT da riga di comando.

ESEMPIO D'USO:
    python main.py rif.xlsx test.xlsx --key CONCAT --output risultato.xlsx

    python main.py rif.xlsx test.xlsx \
        --key SOURSYSTEM,DOC_NUMBER,S_ORD_ITEM \
        --sheet-a FW3 --sheet-b FW5 \
        --numeric-tol 0.01 --date-tol-days 1 \
        --output risultato.xlsx

Lancia "python main.py --help" per l'elenco completo delle opzioni.
"""

import argparse
import sys

from nrt_compare import compare_datasets, load_table, ToleranceConfig
from nrt_report import write_report


def parse_args():
    p = argparse.ArgumentParser(description="Confronto automatico NRT (Non Regression Test) tra due dataset.")
    p.add_argument("file_a", help="File 'riferimento/regola' (Excel o CSV)")
    p.add_argument("file_b", help="File 'da verificare' (Excel o CSV)")
    p.add_argument("--key", required=True, help="Colonne chiave separate da virgola, es: DOC_NUMBER,S_ORD_ITEM")
    p.add_argument("--sheet-a", default=0, help="Nome o indice foglio per file_a (default: primo foglio)")
    p.add_argument("--sheet-b", default=0, help="Nome o indice foglio per file_b (default: primo foglio)")
    p.add_argument("--header-row-a", type=int, default=0, help="Riga di intestazione (0-based) file_a. Default 0.")
    p.add_argument("--header-row-b", type=int, default=0, help="Riga di intestazione (0-based) file_b. Default 0.")
    p.add_argument("--columns", default=None, help="Lista di colonne da confrontare (default: tutte quelle in comune)")
    p.add_argument("--name-a", default="A", help="Nome descrittivo dataset A (default: A)")
    p.add_argument("--name-b", default="B", help="Nome descrittivo dataset B (default: B)")
    p.add_argument("--output", default="nrt_result.xlsx", help="Percorso file Excel di output")

    # tolleranza
    p.add_argument("--numeric-tol", type=float, default=0.0, help="Tolleranza numerica assoluta (default 0)")
    p.add_argument("--numeric-pct-tol", type=float, default=None, help="Tolleranza numerica percentuale, es 0.01 = 1%%")
    p.add_argument("--date-tol-days", type=float, default=0.0, help="Tolleranza date in giorni (default 0)")
    p.add_argument("--case-insensitive", action="store_true", help="Ignora maiuscole/minuscole nel confronto testi")
    p.add_argument("--no-trim", action="store_true", help="NON rimuovere spazi iniziali/finali nel confronto testi")

    return p.parse_args()


def main():
    args = parse_args()

    key_cols = [k.strip() for k in args.key.split(",") if k.strip()]
    columns = [c.strip() for c in args.columns.split(",")] if args.columns else None

    def _sheet(v):
        try:
            return int(v)
        except (TypeError, ValueError):
            return v

    print(f"Carico {args.file_a} (foglio: {args.sheet_a}) ...")
    df_a = load_table(args.file_a, sheet=_sheet(args.sheet_a), header_row=args.header_row_a)
    print(f"  -> {len(df_a)} righe, {len(df_a.columns)} colonne")

    print(f"Carico {args.file_b} (foglio: {args.sheet_b}) ...")
    df_b = load_table(args.file_b, sheet=_sheet(args.sheet_b), header_row=args.header_row_b)
    print(f"  -> {len(df_b)} righe, {len(df_b.columns)} colonne")

    for k in key_cols:
        if k not in df_a.columns:
            sys.exit(f"ERRORE: la colonna chiave '{k}' non esiste nel file A. Colonne disponibili: {list(df_a.columns)}")
        if k not in df_b.columns:
            sys.exit(f"ERRORE: la colonna chiave '{k}' non esiste nel file B. Colonne disponibili: {list(df_b.columns)}")

    tol = ToleranceConfig(
        numeric_abs_tolerance=args.numeric_tol,
        numeric_pct_tolerance=args.numeric_pct_tol,
        date_tolerance_days=args.date_tol_days,
        case_insensitive=args.case_insensitive,
        trim_whitespace=not args.no_trim,
    )

    print("Eseguo il confronto...")
    result = compare_datasets(
        df_a, df_b, key_cols=key_cols, tolerance=tol,
        name_a=args.name_a, name_b=args.name_b, columns_to_compare=columns,
    )

    print(f"  righe in comune: {len(result.result_df)}")
    print(f"  solo in {args.name_a}: {len(result.missing_in_b)}")
    print(f"  solo in {args.name_b}: {len(result.missing_in_a)}")
    print(f"  differenze puntuali totali: {len(result.differences_df)}")

    print(f"Scrivo il report in {args.output} ...")
    write_report(result, args.output, tol, key_cols=key_cols)
    print("Fatto.")


if __name__ == "__main__":
    main()
