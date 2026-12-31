# ---- imports ----
import argparse
import csv
from collections import defaultdict
from pathlib import Path

import win32com.client

# ---- paths and constants ----
DEFAULT_OUT = Path("private") / "workbook_diff.csv"
SUMMARY_LIMIT = 30


# ---- defs ----
def col_letter(n):
    """Column number to letters: 1 -> A, 27 -> AA."""
    letters = ""
    while n:
        n, rem = divmod(n - 1, 26)
        letters = chr(65 + rem) + letters
    return letters


def read_formulas(wb):
    """{tab name: {cell address: formula or typed value}} for every non-empty cell."""
    sheets = {}
    for ws in wb.Worksheets:
        used = ws.UsedRange
        data = used.Formula
        if not isinstance(data, tuple):
            data = ((data,),)  # a one-cell range comes back as a single value
        cells = {}
        for r, row in enumerate(data):
            for c, value in enumerate(row):
                if value not in ("", None):
                    address = f"{col_letter(used.Column + c)}{used.Row + r}"
                    cells[address] = str(value)
        sheets[ws.Name] = cells
    return sheets


def open_and_read(excel, path):
    """Open a workbook read-only, read it, and always close it."""
    wb = excel.Workbooks.Open(str(Path(path).absolute()), UpdateLinks=0, ReadOnly=True)
    try:
        return read_formulas(wb)
    finally:
        wb.Close(SaveChanges=False)


# ---- processing and output ----
if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="List every cell that changed between two workbooks.")
    parser.add_argument("--old", required=True)
    parser.add_argument("--new", required=True)
    parser.add_argument("--out", default=str(DEFAULT_OUT))
    args = parser.parse_args()

    excel = win32com.client.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    try:
        old = open_and_read(excel, args.old)
        new = open_and_read(excel, args.new)
    finally:
        excel.Quit()

    common = sorted(set(old) & set(new))
    print(f"{len(common)} tabs in both | only in old: {sorted(set(old) - set(new))} | only in new: {sorted(set(new) - set(old))}")

    diff_rows = []
    by_cell = defaultdict(list)
    for tab in common:
        for address in sorted(set(old[tab]) | set(new[tab])):
            before = old[tab].get(address, "")
            after = new[tab].get(address, "")
            if before != after:
                diff_rows.append([tab, address, before, after])
                by_cell[address].append((before, after))

    with open(args.out, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["tab", "cell", "old", "new"])
        writer.writerows(diff_rows)

    print(f"{len(diff_rows)} changed cells -> {args.out}")
    print("Most common changes (cell: tabs changed, one example):")
    ranked = sorted(by_cell.items(), key=lambda item: len(item[1]), reverse=True)
    for address, changes in ranked[:SUMMARY_LIMIT]:
        before, after = changes[0]
        print(f"  {address}: {len(changes)} tabs | {before!r} -> {after!r}")