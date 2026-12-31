# ===== imports =====
import argparse
import shutil
from pathlib import Path

from config import load_config
from create_drafts import REVIEW_CSV, group_pdfs, load_tab_folders   # reuse, don't rewrite

# ===== paths and constants =====
CFG = load_config()                                # reads private\config.json
MANAGEMENT = Path(CFG["management_dir"])
INVESTORS = Path(CFG["investors_dir"])
BACKUP = Path("output") / "z_backup"


# ===== defs =====
def file_statements(stmt_dir, year, apply):
    """Copy each rolled workbook into its entity's year folder, backing up any file it replaces."""
    copied, replaced, problems = 0, 0, []
    for src in sorted(stmt_dir.glob("*.xls")):
        code = src.name[:2].upper()
        parents = {p.parent for p in MANAGEMENT.glob(f"*/{year}/{code} -*.xls")}
        if len(parents) != 1:
            problems.append(f"{src.name}: found {len(parents)} {year} folders for {code}")
            continue
        dest = parents.pop() / src.name
        action = "replace" if dest.exists() else "new"
        print(f"  {action}: {dest}")
        if apply:
            if action == "replace":
                BACKUP.mkdir(parents=True, exist_ok=True)
                shutil.copy2(dest, BACKUP / dest.name)   # keep the old placeholder, just in case
            shutil.copy2(src, dest)
        copied += 1
        replaced += action == "replace"
    return copied, replaced, problems


def pdf_home(folder_path, year):
    """Where this year's PDFs go: next to an existing PDF from the same year,
    else a year subfolder if the investor uses them, else the investor folder itself."""
    existing = sorted(folder_path.rglob(f"{year} Q* *.pdf"))
    if existing:
        return existing[-1].parent
    if any(p.is_dir() and p.name.isdigit() for p in folder_path.iterdir()):
        return folder_path / str(year)
    return folder_path


def file_pdfs(pdf_dir, year, quarter, apply):
    """Copy each PDF into its investor folder on P:, never overwriting one that's already there."""
    grouped = group_pdfs(pdf_dir, load_tab_folders(REVIEW_CSV))
    copied, skipped, new_dirs = 0, 0, set()
    for folder, pdfs in sorted(grouped.items()):
        home = pdf_home(INVESTORS / folder, year)
        if not home.exists():
            new_dirs.add(str(home))
        for pdf, entity, tab in pdfs:
            dest = home / f"{year} Q{quarter} {entity} - {tab}.pdf"
            if dest.exists():
                skipped += 1   # already filed
                continue
            if apply:
                home.mkdir(parents=True, exist_ok=True)
                shutil.copy2(pdf, dest)
            copied += 1
    return copied, skipped, new_dirs


def main():
    parser = argparse.ArgumentParser(description="File statements on Z: and PDFs in each investor folder on P:.")
    parser.add_argument("--year", type=int, required=True)
    parser.add_argument("--quarter", type=int, required=True, choices=[1, 2, 3, 4])
    parser.add_argument("--apply", action="store_true", help="Copy files. Without it, only show the plan.")
    args = parser.parse_args()
    tag = f"q{args.quarter}_{args.year}"

    print("Statements -> Z:")
    copied, replaced, problems = file_statements(Path("output") / tag, args.year, args.apply)
    for p in problems:
        print("  PROBLEM:", p)

    pdf_copied, pdf_skipped, new_dirs = file_pdfs(Path("output") / "pdfs" / tag, args.year, args.quarter, args.apply)

    mode = "copied" if args.apply else "to copy (dry run)"
    print(f"\n{copied} statements {mode} ({replaced} replace an existing file, backed up to {BACKUP})")
    print(f"{pdf_copied} PDFs {mode}, {pdf_skipped} already there")
    print(f"{len(new_dirs)} new year folders on P:")
    for d in sorted(new_dirs):
        print("   ", d)


# ===== output =====
if __name__ == "__main__":
    main()