import argparse
import re
import shutil
from pathlib import Path
import win32com.client as win32
from layout import locate_rows

# -------- Constants and Metadata --------
# Summary tab names to skip (some entities use Totals)
TOTAL_TAB_NAMES = {"TOTAL", "TOTALS"}

QUARTER_META = {
    1: ("First Quarter", "1/1/{yy}-3/31/{yy}"),
    2: ("Second Quarter", "4/1/{yy}-6/30/{yy}"),
    3: ("Third Quarter", "7/1/{yy}-9/30/{yy}"),
    4: ("Fourth Quarter", "10/1/{yy}-12/31/{yy}"),
}


def increment_j41_formula(formula: str) -> str:
    """Increment the J41 denominator by 1 quarter (+3 for *12/x, +9 for *36/x)."""
    match = re.search(r"\*(\d+)/(\d+)", formula)
    if not match:
        return formula
    numer = int(match.group(1))
    denom = int(match.group(2))
    new_denom = denom + (numer // 4)
    return formula[: match.start()] + f"*{numer}/{new_denom}" + formula[match.end() :]


def update_year_range(label: str, new_year: int) -> str:
    """Year range runs start year -> current year: '2007-2026' -> '2007-2027', '2026' -> '2026-2027'."""
    # Match a start year, optionally followed by "-YYYY" (the end year, which we replace anyway)
    match = re.match(r"^(\d{4})(\s*-\s*\d{4})?$", str(label).strip())
    # Not a year range we recognize, so leave it alone
    if not match:
        return label
    # Pull out the start year as a number
    start_year = int(match.group(1))
    # Same year as the statement (e.g. investment started this year), so a single year is correct
    if start_year == new_year:
        return str(new_year)
    # Otherwise build "start-current"
    return f"{start_year}-{new_year}"


def safe_folder_name(name: str) -> str:
    """Remove characters Windows forbids in folder names (including trailing dots)."""
    cleaned = re.sub(r'[<>:"/\\|?*]', "", name).strip().rstrip(".")
    return cleaned or "Unknown"


def roll_forward(prior_path: Path, out_path: Path, quarter: int, year: int, rate: float, pdf_root: Path | None, todate_path: Path | None = None):
    prior_path = prior_path.resolve()
    out_path = out_path.resolve()
    # To-Date links to the prior file unless a separate source is given (WP refinance)
    link_path = todate_path.resolve() if todate_path else prior_path
    out_path.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(prior_path, out_path)

    q_name, period_template = QUARTER_META[quarter]
    yy = str(year)[-2:]
    new_title = f"Account Statement - {q_name} {year}"
    new_period = period_template.format(yy=yy)

    excel = win32.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    prior_wb = None
    out_wb = None
    link_wb = None

    try:
        # Open prior workbook read-only so Excel resolves external L31 links immediately
        prior_wb = excel.Workbooks.Open(str(prior_path), UpdateLinks=0, ReadOnly=True)
        out_wb = excel.Workbooks.Open(str(out_path), UpdateLinks=0, ReadOnly=False)
        # Optional: open the To-Date source workbook too (read-only) so its links resolve
        if todate_path:
            link_wb = excel.Workbooks.Open(str(link_path), UpdateLinks=0, ReadOnly=True)
            link_tabs = {sheet.Name for sheet in link_wb.Worksheets}

        for ws in out_wb.Worksheets:
            # -1 is Excel's constant for a visible worksheet (skip hidden tabs; they're copied as-is)
            if ws.Visible != -1:
                continue
            sheet_name = ws.Name
            is_total = sheet_name.strip().upper() in TOTAL_TAB_NAMES

            # Find this tab's key rows; stop everything if an anchor is missing (never guess)
            positions = locate_rows(ws)
            if positions is None:
                raise ValueError(f"CASH/SUMMARY anchor missing on tab '{sheet_name}' in {prior_path.name}")
            # Pull out the rows this script writes to
            data_row = positions["data_row"]
            range_row = positions["range_row"]
            avg_row = positions["avg_row"]

            ws.Range("A14").Value = new_title
            ws.Range(f"E{data_row}").Value = new_period

            # Year range: Value2 gives the raw value; a plain year like 2026 comes back as 2026.0
            year_raw = ws.Range(f"F{range_row}").Value2
            if year_raw:
                year_text = str(int(year_raw)) if isinstance(year_raw, float) else str(year_raw)
                ws.Range(f"F{range_row}").Value = update_year_range(year_text, year)

            j41_formula = str(ws.Range(f"J{avg_row}").Formula)
            if j41_formula.startswith("="):
                ws.Range(f"J{avg_row}").Formula = increment_j41_formula(j41_formula)

            if not is_total:
                # Q1: rates change, but per-investor increases aren't built yet, so stop instead of guessing
                if quarter == 1:
                    raise NotImplementedError("Q1 roll-forward needs per-investor rate increases (not built yet)")
                # Q2-Q4: rates never change mid-year, so keep each investor's existing Cash Distribution formula
                escaped_sheet = sheet_name.replace("'", "''")
                if link_wb is not None:
                    # Prior To-Date comes from a different workbook (e.g. WP refinance); use that tab's own data row
                    if sheet_name not in link_tabs:
                        raise ValueError(f"Tab '{sheet_name}' not found in {link_path.name}")
                    link_positions = locate_rows(link_wb.Worksheets(sheet_name))
                    if link_positions is None:
                        raise ValueError(f"CASH/SUMMARY anchor missing on tab '{sheet_name}' in {link_path.name}")
                    link_row = link_positions["data_row"]
                else:
                    link_row = data_row
                ws.Range(f"L{data_row}").Formula = f"='[{link_path.name}]{escaped_sheet}'!$L${link_row}+H{data_row}"
                
        excel.CalculateFull()
        out_wb.Save()
        print(f"Saved rolled-forward workbook: {out_path}")

        if pdf_root:
            pdf_root = pdf_root.resolve()
            exported = 0
            for ws in out_wb.Worksheets:
                # -1 is Excel's constant for a visible worksheet (skip hidden tabs; they're copied as-is)
                if ws.Visible != -1:
                    continue
                if ws.Name.strip().upper() in TOTAL_TAB_NAMES:
                    continue
                investor_dir = pdf_root / safe_folder_name(ws.Name) / str(year)
                investor_dir.mkdir(parents=True, exist_ok=True)
                pdf_file = investor_dir / f"{out_path.stem} - {safe_folder_name(ws.Name)}.pdf"
                ws.ExportAsFixedFormat(0, str(pdf_file))
                exported += 1
            print(f"Exported {exported} investor PDFs to: {pdf_root}")
    finally:
        if out_wb is not None:
            out_wb.Close(SaveChanges=False)
        if link_wb is not None:
            link_wb.Close(SaveChanges=False)
        if prior_wb is not None:
            prior_wb.Close(SaveChanges=False)
        excel.Quit()


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Roll forward an distributions statement workbook by one quarter.")
    parser.add_argument("--prior", required=True, type=Path, help="Path to prior-quarter .xls file")
    parser.add_argument("--out", required=True, type=Path, help="Output path for rolled-forward .xls file")
    parser.add_argument("--quarter", required=True, type=int, choices=[1, 2, 3, 4])
    parser.add_argument("--year", required=True, type=int)
    parser.add_argument("--rate", required=True, type=float, help="Annual distribution rate, e.g. 0.26")
    parser.add_argument("--export-pdfs", type=Path, default=None, help="Optional root folder for investor PDFs")
    parser.add_argument("--todate-from", type=Path, default=None, help="Optional workbook to link prior To-Date from (e.g. a refinance statement)")
    args = parser.parse_args()

    roll_forward(args.prior, args.out, args.quarter, args.year, args.rate, args.export_pdfs, args.todate_from)