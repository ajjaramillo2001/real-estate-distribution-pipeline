# ---------- Imports  ---------- 
import csv
import re
from pathlib import Path
import win32com.client as win32
from layout import locate_rows
from config import load_config

#  ---------- Paths & Constants ---------- 
BASE_DIR = Path(load_config()["management_dir"])
OUT_CSV = Path("output/layout_audit.csv")

# Matches all 3 filename styles found: "Account Statement", "Account Stmnt", "Acct. Stmnt."
STATEMENT_RE = re.compile(r"(account\s+(statement|stmnt)|acct\.\s*stmnt\.)", re.IGNORECASE)
MONTH_RE = re.compile(r"(\d{1,2})-26")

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
            # Find every key row on this tab (None if CASH or SUMMARY is missing)
            positions = locate_rows(ws)

            # Fail loud: if an anchor is missing, flag the tab and don't read any cells
            if positions is None:
                rows.append({"entity": entity, "file": path.name, "tab": tab, "flags": "anchor_missing"})
                continue

            # Pull out the rows this audit needs
            data_row = positions["data_row"]
            range_row = positions["range_row"]
            avg_row = positions["avg_row"]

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
                "cash_row": positions["cash_row"],
                "summary_row": positions["summary_row"],
                "top_offset": positions["top_offset"],
                "bottom_offset": positions["bottom_offset"],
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