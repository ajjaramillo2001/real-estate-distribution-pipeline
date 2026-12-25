import argparse
import csv
import re
from collections import defaultdict
from email.message import EmailMessage
from pathlib import Path


def normalize_key(name: str) -> str:
    """Match folder names (which strip Windows-forbidden chars and trailing dots) to CSV aliases."""
    cleaned = re.sub(r'[<>:"/\\|?*]', "", name).strip().rstrip(".")
    return cleaned.lower()


def load_directory(csv_path: Path) -> dict[str, tuple[str, str]]:
    """Load sheet_alias -> (canonical_investor, email) from investors.csv."""
    directory = {}
    with csv_path.open(newline="", encoding="utf-8-sig") as f:
        for row in csv.DictReader(f):
            key = normalize_key(row["sheet_alias"])
            directory[key] = (row["canonical_investor"].strip(), row["email"].strip())
    return directory


def group_pdfs_by_investor(pdf_root: Path, year: int, directory: dict[str, tuple[str, str]]):
    """Scan output\\pdfs\\<Investor>\\<Year>\\*.pdf and bundle all PDFs per canonical investor."""
    grouped: dict[tuple[str, str], list[Path]] = defaultdict(list)
    unmatched: list[str] = []

    for investor_dir in sorted(pdf_root.iterdir()):
        if not investor_dir.is_dir():
            continue
        year_dir = investor_dir / str(year)
        if not year_dir.exists():
            continue

        pdfs = sorted(year_dir.glob("*.pdf"))
        if not pdfs:
            continue

        key = normalize_key(investor_dir.name)
        if key not in directory:
            unmatched.append(investor_dir.name)
            continue

        canonical_name, email = directory[key]
        grouped[(canonical_name, email)].extend(pdfs)

    return grouped, unmatched


def build_mime_message(investor_name: str, to_email: str, quarter_label: str, pdf_paths: list[Path]) -> EmailMessage:
    """Create a standard email draft with all of an investor's entity PDFs attached."""
    msg = EmailMessage()
    msg["To"] = to_email
    msg["Subject"] = f"Quarterly Account Statements - {quarter_label}"

    bullet_list = "\n".join(f"  - {p.stem}" for p in pdf_paths)
    body = (
        f"Hello {investor_name},\n\n"
        f"Please find attached your {quarter_label} account statement(s):\n"
        f"{bullet_list}\n\n"
        f"Please let us know if you have any questions.\n\n"
        f"Best regards,\n"
        f"Property Management\n"
    )
    msg.set_content(body)

    for pdf in pdf_paths:
        msg.add_attachment(
            pdf.read_bytes(),
            maintype="application",
            subtype="pdf",
            filename=pdf.name,
        )
    return msg


def run_drafts(pdf_root: Path, directory_csv: Path, drafts_dir: Path, year: int, quarter_label: str):
    directory = load_directory(directory_csv)
    grouped, unmatched = group_pdfs_by_investor(pdf_root, year, directory)

    if unmatched:
        print(f"WARNING - Unmatched investor folders (not in {directory_csv.name}): {unmatched}")

    drafts_dir.mkdir(parents=True, exist_ok=True)
    log_rows = []

    for (investor_name, email), pdfs in sorted(grouped.items()):
        msg = build_mime_message(investor_name, email, quarter_label, pdfs)
        safe_name = re.sub(r'[<>:"/\\|?*]', "", investor_name).strip().rstrip(".")
        eml_path = drafts_dir / f"{safe_name} - {quarter_label}.eml"
        eml_path.write_bytes(msg.as_bytes())

        log_rows.append({
            "canonical_investor": investor_name,
            "email": email,
            "pdf_count": len(pdfs),
            "attachments": "; ".join(p.name for p in pdfs),
            "draft_file": eml_path.name,
            "status": "draft_eml_created",
        })

    log_path = drafts_dir / "dispatch_log.csv"
    with log_path.open("w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(
            f,
            fieldnames=["canonical_investor", "email", "pdf_count", "attachments", "draft_file", "status"],
        )
        writer.writeheader()
        writer.writerows(log_rows)

    print(f"Created {len(log_rows)} consolidated email drafts in: {drafts_dir.resolve()}")
    print(f"Audit log written to: {log_path.resolve()}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Build consolidated investor email drafts with attached PDFs.")
    parser.add_argument("--pdfs", required=True, type=Path, help="Root folder containing <Investor>/<Year>/*.pdf")
    parser.add_argument("--directory", required=True, type=Path, help="Path to investors.csv")
    parser.add_argument("--out-dir", required=True, type=Path, help="Output folder for .eml drafts and audit log")
    parser.add_argument("--year", required=True, type=int)
    parser.add_argument("--quarter-label", required=True, help='Label like "Q1 2027"')
    args = parser.parse_args()

    run_drafts(args.pdfs, args.directory, args.out_dir, args.year, args.quarter_label)