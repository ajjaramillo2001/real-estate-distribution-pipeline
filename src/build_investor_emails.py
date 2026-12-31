# ---- imports ----
import argparse
import csv
from pathlib import Path

# ---- paths and constants ----
DEFAULT_REVIEW = Path("private") / "tab_review.csv"
DEFAULT_OUT = Path("private") / "investor_emails.csv"
EMAIL_COLUMNS = ["folder", "to", "cc", "notes"]


# ---- defs ----
def read_review(review_path):
    """Return (rows, blanks): all review rows, plus the tabs with no confirmed_folder."""
    with open(review_path, newline="", encoding="utf-8-sig") as f:
        rows = list(csv.DictReader(f))
    blanks = [r for r in rows if not r["confirmed_folder"].strip()]
    return rows, blanks


def missing_folders(folders, root):
    """Folders that don't exist under root (usually a typo)."""
    return sorted(name for name in folders if not (root / name).is_dir())


def load_existing(out_path):
    """Existing email rows keyed by folder, so typed emails are never lost."""
    if not out_path.exists():
        return {}
    with open(out_path, newline="", encoding="utf-8-sig") as f:
        return {row["folder"]: row for row in csv.DictReader(f)}


# ---- processing and output ----
if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Check the tab review and build the investor email sheet.")
    parser.add_argument("--root", required=True, help="Folder holding one subfolder per investor")
    parser.add_argument("--review", default=str(DEFAULT_REVIEW))
    parser.add_argument("--out", default=str(DEFAULT_OUT))
    args = parser.parse_args()

    rows, blanks = read_review(args.review)
    if blanks:
        for r in blanks:
            print(f"  blank: {r['entity']} | {r['tab_name']}")
        raise SystemExit(f"{len(blanks)} tabs still need confirmed_folder.")

    folders = {r["confirmed_folder"].strip() for r in rows}
    missing = missing_folders(folders, Path(args.root))
    if missing:
        for name in missing:
            print(f"  not found: {name}")
        raise SystemExit(f"{len(missing)} confirmed folders don't exist; fix spelling or create them.")

    existing = load_existing(Path(args.out))
    added = 0
    for name in folders:
        if name not in existing:
            existing[name] = {"folder": name, "to": "", "cc": "", "notes": ""}
            added += 1

    with open(args.out, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=EMAIL_COLUMNS, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(sorted(existing.values(), key=lambda r: r["folder"]))

    need_email = sum(1 for r in existing.values() if not r["to"].strip())
    print(f"{len(rows)} tabs -> {len(folders)} investors ({added} new rows)")
    print(f"{need_email} investors still need a 'to' email -> {args.out}")