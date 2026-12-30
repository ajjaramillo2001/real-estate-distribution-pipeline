# ---- imports ----
import argparse
import csv
from pathlib import Path

# ---- paths and constants ----
DEFAULT_IN = Path("private") / "tab_matches.csv"
DEFAULT_OUT = Path("private") / "tab_review.csv"


# ---- defs ----
def build_rows(matches_path):
    """Copy every match row and add confirmed_folder (pre-filled when matched) and notes."""
    rows = []
    with open(matches_path, newline="", encoding="utf-8") as f:
        for row in csv.DictReader(f):
            row["confirmed_folder"] = row["folder"] if row["status"] == "matched" else ""
            row["notes"] = ""
            rows.append(row)
    # Put the rows that need review at the top
    rows.sort(key=lambda r: (r["status"] == "matched", r["entity"], r["tab_name"]))
    return rows


# ---- processing and output ----
if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Create the tab review sheet.")
    parser.add_argument("--matches", default=str(DEFAULT_IN))
    parser.add_argument("--out", default=str(DEFAULT_OUT))
    args = parser.parse_args()

    out_path = Path(args.out)
    if out_path.exists():
        raise SystemExit(f"{out_path} already exists; not overwriting your review.")

    rows = build_rows(args.matches)
    with open(out_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=list(rows[0].keys()))
        writer.writeheader()
        writer.writerows(rows)

    to_review = sum(1 for r in rows if not r["confirmed_folder"])
    print(f"{len(rows)} rows, {to_review} to review -> {out_path}")