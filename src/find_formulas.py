# ===== imports =====
import argparse
from pathlib import Path

import win32com.client as win32


# ===== defs =====
def col_letter(n):
    """Turn a column number into letters, like 1 -> A, 12 -> L, 28 -> AB."""
    letters = ""
    while n > 0:
        n, rem = divmod(n - 1, 26)
        letters = chr(65 + rem) + letters
    return letters


def main():
    parser = argparse.ArgumentParser(description="List cells whose formula contains some text.")
    parser.add_argument("--folder", required=True, help="Folder of workbooks")
    parser.add_argument("--text", required=True, help="Text to look for, like 6-26")
    args = parser.parse_args()

    excel = win32.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    hits = 0
    try:
        for path in sorted(Path(args.folder).glob("*.xls")):
            wb = excel.Workbooks.Open(str(path.resolve()), UpdateLinks=0, ReadOnly=True)
            try:
                for ws in wb.Worksheets:
                    used = ws.UsedRange
                    formulas = used.Formula
                    if not isinstance(formulas, tuple):   # a one-cell sheet returns a plain value
                        formulas = ((formulas,),)
                    for r, row in enumerate(formulas):
                        for c, value in enumerate(row):
                            if isinstance(value, str) and args.text in value:
                                address = f"{col_letter(used.Column + c)}{used.Row + r}"
                                print(f"{path.name} | {ws.Name} | {address} | {value}")
                                hits += 1
            finally:
                wb.Close(SaveChanges=False)
    finally:
        excel.Quit()

    print(f"{hits} cells contain '{args.text}'")


# ===== output =====
if __name__ == "__main__":
    main()