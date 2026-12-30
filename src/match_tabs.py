# ---- imports ----
import argparse
import csv
import re
from collections import defaultdict
from pathlib import Path

# ---- paths and constants ----
DEFAULT_MAP = Path("private") / "investor_folders.csv"
DEFAULT_OUT = Path("private") / "tab_matches.csv"
# Investor class marker at the end of a tab name, e.g. "Smith, J (A)"
CLASS_SUFFIX = re.compile(r"\s*\((a|b)\)\s*$")


# ---- defs ----
def norm(text):
    """Compare names loosely: lowercase, periods as spaces, no class suffix, single spaces."""
    text = text.lower().replace(".", " ")
    text = CLASS_SUFFIX.sub("", text)
    return " ".join(text.split())


def surname(text):
    """First part of a name before the comma: "Smith, J" -> "smith"."""
    return norm(text).split(",")[0].strip()


def load_folder_map(map_path):
    """Exact lookup (entity, tab) -> folders, plus surname -> folders for suggestions."""
    lookup = defaultdict(list)
    by_surname = defaultdict(set)
    with open(map_path, newline="", encoding="utf-8") as f:
        for row in csv.DictReader(f):
            key = (row["entity"].upper(), norm(row["tab_name"]))
            if row["folder"] not in lookup[key]:
                lookup[key].append(row["folder"])
            by_surname[surname(row["tab_name"])].add(row["folder"])
    return lookup, by_surname


def current_tabs(pdf_root):
    """(entity, tab) pairs from <pdf_root>\\<tab>\\<year>\\<file>.pdf."""
    tabs = set()
    for pdf in Path(pdf_root).rglob("*.pdf"):
        entity = pdf.name[:2].upper()
        tab = pdf.parent.parent.name
        tabs.add((entity, tab))
    return sorted(tabs)


# ---- processing and output ----
if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Match this quarter's tabs to investor folders.")
    parser.add_argument("--pdfs", required=True, help="This quarter's exported PDF folder")
    parser.add_argument("--map", default=str(DEFAULT_MAP))
    parser.add_argument("--out", default=str(DEFAULT_OUT))
    args = parser.parse_args()

    lookup, by_surname = load_folder_map(args.map)
    counts = defaultdict(int)

    with open(args.out, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["entity", "tab_name", "status", "folder", "suggestions"])
        for entity, tab in current_tabs(args.pdfs):
            folders = lookup.get((entity, norm(tab)), [])
            suggestions = ""
            if len(folders) == 1:
                status = "matched"
            elif len(folders) > 1:
                status = "multiple"  # same tab filed in 2+ folders: needs review
            else:
                status = "unmatched"  # new investor or renamed tab
                suggestions = "; ".join(sorted(by_surname.get(surname(tab), [])))
            counts[status] += 1
            writer.writerow([entity, tab, status, "; ".join(folders), suggestions])

    for status, n in sorted(counts.items()):
        print(f"{status}: {n}")
    print(f"-> {args.out}")