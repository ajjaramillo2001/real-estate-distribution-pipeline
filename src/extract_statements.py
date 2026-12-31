"""Extract quarterly investor statements from .xls/.xlsx workbooks into DuckDB."""
import re
import sys
from datetime import datetime
from pathlib import Path

import duckdb
import pandas as pd
import win32com.client

QUARTER_MAP = {
    "first": 1,
    "second": 2,
    "third": 3,
    "fourth": 4,
}


def parse_title(title: str) -> tuple[int | None, int | None, str | None]:
    """Parse 'Account Statement - Fourth Quarter 2026' -> (2026, 4, '2026-Q4')."""
    match = re.search(r"(First|Second|Third|Fourth)\s+Quarter\s+(\d{4})", title, re.IGNORECASE)
    if not match:
        return None, None, None
    q_num = QUARTER_MAP[match.group(1).lower()]
    year = int(match.group(2))
    return year, q_num, f"{year}-Q{q_num}"


def parse_elapsed_formula(formula: str) -> tuple[int | None, int | None]:
    """Parse '*12/238' or '*36/887' from J41 so we can increment exact elapsed time."""
    if not isinstance(formula, str):
        return None, None
    match = re.search(r"\*(\d+)\s*/\s*(\d+)", formula)
    if not match:
        return None, None
    return int(match.group(1)), int(match.group(2))


def extract_folder(input_dir: Path, db_path: Path) -> None:
    excel_files = sorted(
        p for p in input_dir.glob("*.xls*")
        if not p.name.startswith("~$")
    )
    if not excel_files:
        print(f"No Excel files found in {input_dir}")
        return

    rows: list[dict] = []
    excel = win32com.client.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False

    try:
        for file_path in excel_files:
            wb = None
            try:
                wb = excel.Workbooks.Open(str(file_path.resolve()), UpdateLinks=0, ReadOnly=True)
                # Verify this is a statement workbook by checking cell A14 on the first tab
                # (smarter than relying on filenames like 'Statement' vs 'Stmnt')
                first_title = str(wb.Worksheets(1).Range("A14").Value or "")
                if not first_title.lower().startswith("account statement"):
                    print(f"Skipping non-statement workbook: {file_path.name}")
                    continue

                print(f"Extracting: {file_path.name} ({wb.Worksheets.Count} tabs)")
                for ws in wb.Worksheets:
                    title = str(ws.Range("A14").Value or "")
                    year, quarter_num, period_key = parse_title(title)
                    start_raw = ws.Range("F38").Value
                    start_date = start_raw.date() if hasattr(start_raw, "date") else None
                    rate_numer, rate_denom = parse_elapsed_formula(ws.Range("J41").Formula)

                    rows.append({
                        "source_file": file_path.name,
                        "sheet_name": ws.Name,
                        "is_total_sheet": ws.Name.strip().upper() == "TOTAL",
                        "statement_title": title,
                        "year": year,
                        "quarter_num": quarter_num,
                        "period_key": period_key,
                        "entity_name": str(ws.Range("G17").Value or "").strip(),
                        "partner_name": str(ws.Range("G18").Value or "").strip(),
                        "investment_period": str(ws.Range("E31").Value or "").strip(),
                        "original_investment": float(ws.Range("A31").Value or 0.0),
                        "partner_pct": float(ws.Range("C31").Value or 0.0),
                        "cash_distribution": float(ws.Range("H31").Value or 0.0),
                        "cash_on_cash_rate": float(ws.Range("J31").Value or 0.0),
                        "distributions_to_date": float(ws.Range("L31").Value or 0.0),
                        "start_date": start_date,
                        "year_range_label": str(ws.Range("F39").Value or "").strip(),
                        "remaining_at_risk": float(ws.Range("H41").Value or 0.0),
                        "avg_annual_rate": float(ws.Range("J41").Value or 0.0),
                        "pct_returned": float(ws.Range("L41").Value or 0.0),
                        "j41_numer": rate_numer,
                        "j41_denom": rate_denom,
                        "l31_formula": str(ws.Range("L31").Formula or ""),
                        "extracted_at": datetime.now(),
                    })
            finally:
                if wb is not None:
                    wb.Close(SaveChanges=False)
    finally:
        excel.Quit()

    if not rows:
        print("No statement rows extracted.")
        return

    df = pd.DataFrame(rows)

    # Idempotent load into DuckDB: replace rows for the files we just extracted
    con = duckdb.connect(str(db_path))
    con.execute("""
        CREATE TABLE IF NOT EXISTS raw_statements AS
        SELECT * FROM df WHERE 1=0
    """)
    con.execute("DELETE FROM raw_statements WHERE source_file IN (SELECT DISTINCT source_file FROM df)")
    con.execute("INSERT INTO raw_statements SELECT * FROM df")

    summary = con.execute("""
        SELECT
            source_file,
            entity_name,
            period_key,
            COUNT(*) FILTER (WHERE NOT is_total_sheet) AS investor_tabs,
            ROUND(SUM(cash_distribution) FILTER (WHERE NOT is_total_sheet), 2) AS sum_investor_cash,
            ROUND(MAX(cash_distribution) FILTER (WHERE is_total_sheet), 2) AS total_tab_cash
        FROM raw_statements
        GROUP BY 1, 2, 3
        ORDER BY 2, 3
    """).df()
    con.close()

    print("\nLoaded into DuckDB successfully:")
    print(summary.to_string(index=False))


if __name__ == "__main__":
    folder = Path(sys.argv[1]) if len(sys.argv) > 1 else Path("private")                        # which folder to read
    db_path = Path(sys.argv[2]) if len(sys.argv) > 2 else Path("distributions.duckdb")          # which database to write
    extract_folder(folder, db_path)