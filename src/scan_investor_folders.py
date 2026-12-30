# ---- imports ----
import argparse
import csv
import re
from pathlib import Path

# ---- paths and constants ----
# Matches statement PDFs like "2026 Q1 AB - Smith, J.pdf" (any spacing around the dash)
PDF_PATTERN = re.compile(r"^(\d{4}) Q([1-4]) ([A-Z]{2})\s*-\s*(.+)\.pdf$", re.IGNORECASE)
DEFAULT_OUT = Path("private") / "investor_folders.csv"


# ---- defs ----
def investor_folder(pdf, root):
    """Folder path under root, minus a trailing year folder (Smith\\2026 -> Smith)."""
    parts = list(pdf.parent.relative_to(root).parts)
    if parts and parts[-1].isdigit():
        parts = parts[:-1]
    return "\\".join(parts)


def scan(root):
    """One row per (folder, entity, tab) with the latest quarter seen and a PDF count."""
    found = {}
    skipped = 0
    for pdf in root.rglob("*.pdf"):
        match = PDF_PATTERN.match(pdf.name)
        if match is None:
            skipped += 1  # tax forms, older naming styles, etc.
            continue
        year, quarter, entity, tab = match.groups()
        key = (investor_folder(pdf, root), entity.upper(), tab.strip())
        period = (int(year), int(quarter))
        last, count = found.get(key, (period, 0))
        found[key] = (max(last, period), count + 1)
    return found, skipped


def write_csv(found, out_path):
    out_path.parent.mkdir(parents=True, exist_ok=True)
    with open(out_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["folder", "entity", "tab_name", "last_year", "last_quarter", "pdf_count"])
        for (folder, entity, tab), ((year, quarter), count) in sorted(found.items()):
            writer.writerow([folder, entity, tab, year, quarter, count])


# ---- processing and output ----
if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Map past statement PDFs to investor folders.")
    parser.add_argument("--root", required=True, help="Folder holding one subfolder per investor")
    parser.add_argument("--out", default=str(DEFAULT_OUT))
    args = parser.parse_args()

    found, skipped = scan(Path(args.root))
    write_csv(found, Path(args.out))
    print(f"{len(found)} folder/entity/tab rows -> {args.out}")
    print(f"{skipped} PDFs skipped (name didn't match the pattern)")