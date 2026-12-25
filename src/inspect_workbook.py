"""Read-only inspector for both .xls and .xlsx workbooks via Windows Excel."""
import sys
from pathlib import Path
import win32com.client


def inspect_workbook(excel_path: Path) -> None:
    # DispatchEx starts an isolated Excel instance so it won't touch any Excel windows you have open
    excel = win32com.client.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    wb = None
    try:
        # ReadOnly=True and UpdateLinks=0 keep the live file completely untouched
        wb = excel.Workbooks.Open(str(excel_path.resolve()), UpdateLinks=0, ReadOnly=True)
        sheet_names = [ws.Name for ws in wb.Worksheets]

        print(f"\nWorkbook: {excel_path.name}")
        print(f"Sheets ({len(sheet_names)}): {sheet_names}\n")

        sheets_to_show = list(dict.fromkeys(
            sheet_names[:2] + [s for s in sheet_names if "total" in s.lower()]
        ))

        for name in sheets_to_show:
            print("=" * 60)
            print(f"SHEET: {name}")
            print("=" * 60)
            ws = wb.Worksheets(name)
            used = ws.UsedRange
            for row in range(1, used.Rows.Count + 1):
                for col in range(1, used.Columns.Count + 1):
                    cell = used.Cells(row, col)
                    formula = cell.Formula
                    val = cell.Value
                    if formula not in (None, ""):
                        addr = cell.Address.replace("$", "")
                        if isinstance(formula, str) and formula.startswith("="):
                            print(f"  {addr:<5} FORMULA: {formula}   (value: {val})")
                        else:
                            print(f"  {addr:<5} VALUE:   {val}")
    finally:
        # Always close without saving so Excel never lingers in the background
        if wb is not None:
            wb.Close(SaveChanges=False)
        excel.Quit()


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print('Usage: python src/inspect_workbook.py "Z:\\path\\to\\workbook.xls"')
        sys.exit(1)
    inspect_workbook(Path(sys.argv[1]))