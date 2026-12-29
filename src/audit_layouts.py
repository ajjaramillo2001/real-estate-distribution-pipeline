# ---------- Imports  ---------- 
import csv
import re
from pathlib import Path
import win32com.client as win32

#  ---------- Paths & Constants ---------- 
BASE_DIR = Path(r"Z:\Management")
OUT_CSV = Path("output/layout_audit.csv")

# Matches all 3 filename styles found: "Account Statement", "Account Stmnt", "Acct. Stmnt."
STATEMENT_RE = re.compile(r"(account\s+(statement|stmnt)|acct\.\s*stmnt\.)", re.IGNORECASE)
MONTH_RE = re.compile(r"(\d{1,2})-26")
EXPECTED_CASH_ROW = 26
EXPECTED_SUMMARY_ROW = 35

# Statement months that count as regular quarter-end statements (skips off-cycle files like a mid-quarter refinance)
QUARTER_END_MONTHS = {3, 6, 9, 12}

# Summary tab names to skip (some entities use Totals)
TOTAL_TAB_NAMES = {"TOTAL", "TOTALS"}

# Column order for the audit CSV (every row uses these, even anchor_missing rows)
CSV_COLUMNS = [
    "entity", "file", "tab", "cash_row", "summary_row", "top_offset", "bottom_offset",
    "a14", "a31", "h31_formula", "l31_formula", "f39", "j41_formula", "flags",
]

# ---------- Functions ---------- 
# Searches column A of one worksheet for a label (like "CASH") and returns its row number
def find_anchor(ws, label: str, max_row: int = 80) -> int | None:
    # Grab cells A1 through A80 in ONE trip to Excel (much faster than 80 separate reads)
    column_a = ws.Range(f"A1:A{max_row}").Value2

    # Walk through those cells one at a time; enumerate counts the rows for us, starting at 1
    for row_number, cell in enumerate(column_a, start=1):
        # Each cell comes back wrapped in a 1-item tuple like ("CASH",), so unwrap it
        value = cell[0]

        # Blank cells come back as None, so skip them and move to the next row
        if value is None:
            continue

        # Clean up the text (drop extra spaces, ignore upper/lower case) and compare
        if str(value).strip().upper() == label.upper():
            # Found it, so hand back the row number and stop searching
            return row_number

    # We checked every row and never found the label, so say "not found"
    return None


# Finds the newest 2026 statement file inside each entity folder
def pick_latest_statements(base_dir: Path) -> list[tuple[str, Path]]:
    latest = []
    for entity_dir in sorted(base_dir.iterdir()):
        if not entity_dir.is_dir():
            continue
        year_dir = entity_dir / "2026"
        if not year_dir.exists():
            continue

        # Collect all matching statement workbooks (ignoring temp ~$ lock files)
        candidates = []
        for f in year_dir.glob("*.xls*"):
            if f.name.startswith("~$"):
                continue
            if STATEMENT_RE.search(f.name):
                m = MONTH_RE.search(f.name)
                month_num = int(m.group(1)) if m else 0
                # Only regular quarter-end statements qualify; skip off-cycle files like a refinance
                if month_num not in QUARTER_END_MONTHS:
                    continue
                candidates.append((month_num, f))

        if candidates:
            # Sort by month number descending and take the newest one
            candidates.sort(key=lambda x: x[0], reverse=True)
            latest.append((entity_dir.name, candidates[0][1]))
    return latest


# Opens one workbook read-only and checks the key cells on every visible tab
def audit_workbook(excel, entity: str, path: Path) -> list[dict]:
    rows = []
    wb = excel.Workbooks.Open(str(path), UpdateLinks=0, ReadOnly=True)
    try:
        for ws in wb.Worksheets:
            # -1 is Excel's constant for a visible worksheet (skip hidden/very-hidden tabs)
            if ws.Visible != -1:
                continue

            tab = ws.Name.strip()
            # Find the rows where this tab's CASH and SUMMARY labels actually are
            cash_row = find_anchor(ws, "CASH")
            summary_row = find_anchor(ws, "SUMMARY")

            # How far each block moved compared to source wb (None if the label wasn't found)
            top_offset = cash_row - EXPECTED_CASH_ROW if cash_row is not None else None
            bottom_offset = summary_row - EXPECTED_SUMMARY_ROW if summary_row is not None else None

            # Fail loud: if either anchor is missing, flag the tab and don't read any cells
            if cash_row is None or summary_row is None:
                rows.append({"entity": entity, "file": path.name, "tab": tab, "flags": "anchor_missing"})
                continue

            # Every key cell sits a fixed distance from its anchor
            data_row = cash_row + 5      # AW row 31 (Original Investment, H, J, L)
            range_row = summary_row + 4  # AW row 39 (year range in F)
            avg_row = summary_row + 6    # AW row 41 (J41 avg annual %)

            a14 = str(ws.Range("A14").Value or "").strip()
            a31 = ws.Range(f"A{data_row}").Value2
            h31_f = str(ws.Range(f"H{data_row}").Formula or "").strip()
            l31_f = str(ws.Range(f"L{data_row}").Formula or "").strip()
            # Year range can be text ("2007-2027") or a plain number (2026, read back as 2026.0)
            f39_raw = ws.Range(f"F{range_row}").Value2
            # If Excel gave us a number, drop the ".0"; otherwise clean up the text
            f39 = str(int(f39_raw)) if isinstance(f39_raw, float) else str(f39_raw or "").strip()
            j41_f = str(ws.Range(f"J{avg_row}").Formula or "").strip()

            flags = []
            if tab.upper() not in TOTAL_TAB_NAMES:
                if not isinstance(a31, (int, float)):
                    flags.append("A31_not_num")
                if not l31_f:
                    flags.append("L31_empty")
                if not re.match(r"^\d{4}(\s*-\s*\d{4})?$", f39):
                    flags.append(f"F39='{f39}'")
                if not j41_f.startswith("="):
                    flags.append("J41_no_formula")

            rows.append({
                "entity": entity,
                "file": path.name,
                "tab": tab,
                "cash_row": cash_row,
                "summary_row": summary_row,
                "top_offset": top_offset,
                "bottom_offset": bottom_offset,
                "a14": a14,
                "a31": a31,
                "h31_formula": h31_f,
                "l31_formula": l31_f,
                "f39": f39,
                "j41_formula": j41_f,
                "flags": "; ".join(flags),
            })
    finally:
        # Always close without saving, even if a cell read throws an error
        wb.Close(SaveChanges=False)
    return rows


#  ---------- Main Processing  ---------- 
def main():
    targets = pick_latest_statements(BASE_DIR)
    print(f"Found {len(targets)} entities with 2026 statements.\n")

    all_rows = []
    excel = win32.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    excel.AskToUpdateLinks = False

    try:
        for entity, path in targets:
            try:
                rows = audit_workbook(excel, entity, path)
                all_rows.extend(rows)
                flagged = [r for r in rows if r["flags"]]
                status = "OK" if not flagged else f"{len(flagged)} tab(s) flagged"
                print(f"{entity:<28} | {path.name:<42} | {len(rows):>2} tabs | {status}")
            except Exception as e:
                print(f"{entity:<28} | {path.name:<42} | ERROR: {e}")
    finally:
        excel.Quit()

    OUT_CSV.parent.mkdir(parents=True, exist_ok=True)
    if all_rows:
        with OUT_CSV.open("w", newline="", encoding="utf-8") as f:
            writer = csv.DictWriter(f, fieldnames=CSV_COLUMNS)
            writer.writeheader()
            writer.writerows(all_rows)
        print(f"\nSaved full tab-by-tab report to {OUT_CSV}")


if __name__ == "__main__":
    main()