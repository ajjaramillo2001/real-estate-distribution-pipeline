"""Export one PDF per investor tab from finished statement workbooks."""

# ---------- Imports ----------
import argparse
from pathlib import Path
import win32com.client as win32
# Reuse the same rules as the roll-forward (importing skips its __main__ block)
from roll_forward import TOTAL_TAB_NAMES, safe_folder_name


# ---------- Functions ----------
# Exports every visible investor tab in one workbook and returns how many PDFs were made
def export_workbook(excel, wb_path: Path, pdf_root: Path, year: int) -> int:
    # Read-only: we never change the statement itself
    wb = excel.Workbooks.Open(str(wb_path), UpdateLinks=0, ReadOnly=True)
    exported = 0
    try:
        for ws in wb.Worksheets:
            # Skip hidden tabs (-1 = visible) and the summary tab
            if ws.Visible != -1:
                continue
            if ws.Name.strip().upper() in TOTAL_TAB_NAMES:
                continue
            # One folder per investor tab name, then the year
            investor_dir = pdf_root / safe_folder_name(ws.Name) / str(year)
            investor_dir.mkdir(parents=True, exist_ok=True)
            pdf_file = investor_dir / f"{wb_path.stem} - {safe_folder_name(ws.Name)}.pdf"
            # 0 = PDF format
            ws.ExportAsFixedFormat(0, str(pdf_file))
            exported += 1
    finally:
        # Always close without saving, even if an export fails partway
        wb.Close(SaveChanges=False)
    return exported


# Runs the export for every workbook, keeps going past a bad file, and reports at the end
def main(files: list[str], pdf_root: Path, year: int):
    pdf_root = pdf_root.resolve()
    excel = win32.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    total = 0
    failures = []
    try:
        for f in files:
            path = Path(f).resolve()
            try:
                count = export_workbook(excel, path, pdf_root, year)
                print(f"{count:>4} PDFs  {path.name}")
                total += count
            except Exception as err:
                # Record it and move on so one bad file doesn't block the other 20
                failures.append(path.name)
                print(f"FAILED  {path.name}: {err}")
    finally:
        excel.Quit()

    print(f"\nTotal: {total} PDFs from {len(files) - len(failures)} of {len(files)} workbooks -> {pdf_root}")
    # Exit with an error if anything failed, so it can't be missed
    if failures:
        raise SystemExit(f"{len(failures)} workbook(s) failed: {failures}")


# ---------- Run ----------
if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Export one PDF per investor tab from statement workbooks.")
    parser.add_argument("files", nargs="+", help="Statement workbooks to export")
    parser.add_argument("--out", required=True, type=Path, help="Root folder for investor PDFs")
    parser.add_argument("--year", required=True, type=int)
    args = parser.parse_args()
    main(args.files, args.out, args.year)