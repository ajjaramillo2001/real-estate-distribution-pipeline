# ===== imports =====
import argparse
import base64
import csv
import html as html_lib
import re
from collections import defaultdict
from email.message import EmailMessage
from pathlib import Path

from gmail_auth import gmail_service

# ===== paths and constants =====
REVIEW_CSV = Path("private") / "tab_review.csv"
EMAILS_CSV = Path("private") / "investor_emails.csv"
TEMPLATE = Path("private") / "email_template.html"
DRAFTS_LOG = Path("private") / "drafts_log.csv"
SKIP = "NONE"
ORDINALS = {1: "1st", 2: "2nd", 3: "3rd", 4: "4th"}
SUBJECT = "{ordinal} Quarter {year} Distributions"


# ===== defs =====
def load_tab_folders(path):
    """(entity, tab name) -> investor folder, from your reviewed tab sheet."""
    with open(path, newline="", encoding="utf-8-sig") as f:
        return {
            (row["entity"].upper(), row["tab_name"].strip()): row["confirmed_folder"].strip()
            for row in csv.DictReader(f)
        }


def group_pdfs(pdf_root, tab_folders):
    """investor folder -> list of (pdf, entity, tab). Stops if any PDF has no folder."""
    grouped = defaultdict(list)
    unmapped = []
    for pdf in sorted(Path(pdf_root).rglob("*.pdf")):
        entity = pdf.name[:2].upper()
        tab = pdf.parent.parent.name
        folder = tab_folders.get((entity, tab))
        if folder is None:
            unmapped.append(f"{entity} | {tab}")
        else:
            grouped[folder].append((pdf, entity, tab))
    if unmapped:
        for item in unmapped:
            print("  no folder:", item)
        raise SystemExit(f"{len(unmapped)} PDFs have no investor folder in {REVIEW_CSV}.")
    return grouped


def load_logged(path):
    """Folders that already have a draft, so rerunning never makes duplicates."""
    if not path.exists():
        return set()
    with open(path, newline="", encoding="utf-8") as f:
        return {row["folder"] for row in csv.DictReader(f)}


def fill(text, greeting, year, quarter):
    """Swap the placeholders for this investor's values."""
    return (text.replace("{greeting}", greeting)
                .replace("{ordinal}", ORDINALS[quarter])
                .replace("{year}", str(year)))


def html_to_text(html):
    """Rough plain-text copy of the HTML, for email apps that can't show HTML."""
    text = re.sub(r"<br\s*/?>|</div>|</p>", "\n", html, flags=re.IGNORECASE)
    text = re.sub(r"<[^>]+>", "", text)
    return re.sub(r"\n{3,}", "\n\n", html_lib.unescape(text)).strip() + "\n"


def build_message(to, cc, subject, html, pdfs, year, quarter):
    """One email (plain text + HTML) with every PDF attached, encoded the way Gmail expects."""
    msg = EmailMessage()
    msg["To"] = to
    if cc:
        msg["Cc"] = cc
    msg["Subject"] = subject
    msg.set_content(html_to_text(html))          # plain-text version
    msg.add_alternative(html, subtype="html")     # the version with the logo and links
    for pdf, entity, tab in pdfs:
        name = f"{year} Q{quarter} {entity} - {tab}.pdf"   # same naming as the investor folders
        msg.add_attachment(pdf.read_bytes(), maintype="application", subtype="pdf", filename=name)
    return base64.urlsafe_b64encode(msg.as_bytes()).decode()


def main():
    parser = argparse.ArgumentParser(description="Create one Gmail draft per investor with all their PDFs.")
    parser.add_argument("--pdfs", required=True, help="This quarter's PDF folder, like output\\pdfs\\q4_2026")
    parser.add_argument("--year", type=int, required=True)
    parser.add_argument("--quarter", type=int, required=True, choices=[1, 2, 3, 4])
    parser.add_argument("--only", help="Make a draft for just this one investor folder (a test)")
    parser.add_argument("--create", action="store_true", help="Create drafts. Without it, only show the plan.")
    args = parser.parse_args()

    grouped = group_pdfs(args.pdfs, load_tab_folders(REVIEW_CSV))
    template = TEMPLATE.read_text(encoding="utf-8")
    if "{greeting}" not in template:
        raise SystemExit("Put {greeting} in the template where the first name goes.")
    subject = fill(SUBJECT, "", args.year, args.quarter)

    with open(EMAILS_CSV, newline="", encoding="utf-8-sig") as f:
        emails = {row["folder"]: row for row in csv.DictReader(f)}

    problems = []
    for folder in grouped:
        row = emails.get(folder, {})
        to = (row.get("to") or "").strip()
        if not to:
            problems.append(f"no email yet: {folder}")
        elif to.upper() != SKIP and not (row.get("greeting") or "").strip():
            problems.append(f"no greeting: {folder}")
    if problems:
        for item in sorted(problems):
            print("  " + item)
        raise SystemExit(f"{len(problems)} rows need fixing in {EMAILS_CSV}.")

    logged = load_logged(DRAFTS_LOG)
    service = gmail_service() if args.create else None
    made, skipped, no_email, failed = 0, 0, [], []

    for folder in sorted(grouped):
        if args.only and folder != args.only:
            continue
        row = emails[folder]
        to, cc = row["to"].strip(), (row.get("cc") or "").strip()
        pdfs = grouped[folder]
        if to.upper() == SKIP:
            no_email.append(f"{folder} ({len(pdfs)} PDFs)")
            continue
        if folder in logged:
            skipped += 1
            continue
        greeting = row["greeting"].strip()
        if not args.create:
            print(f"{folder}: {len(pdfs)} PDFs | {greeting} | to: {to} | cc: {cc}")
            continue
        try:
            html = fill(template, greeting, args.year, args.quarter)
            raw = build_message(to, cc, subject, html, pdfs, args.year, args.quarter)
            draft = service.users().drafts().create(
                userId="me", body={"message": {"raw": raw}}
            ).execute(num_retries=6)
        except Exception as err:
            failed.append(f"{folder}: {err}")
            continue   # one bad row shouldn't stop the rest
        new_log = not DRAFTS_LOG.exists()
        with open(DRAFTS_LOG, "a", newline="", encoding="utf-8") as f:
            writer = csv.writer(f)
            if new_log:
                writer.writerow(["folder", "draft_id", "pdfs"])
            writer.writerow([folder, draft["id"], len(pdfs)])
        made += 1
        print(f"  draft: {folder} ({len(pdfs)} PDFs)")

    print(f"\nSubject: {subject}")
    print(f"{len(grouped)} investors, {sum(len(p) for p in grouped.values())} PDFs")
    print(f"{made} drafts created, {skipped} already had one (see {DRAFTS_LOG})")
    print(f"{len(no_email)} marked NONE (handle another way):")
    for item in no_email:
        print("   ", item)
    if failed:
        print(f"{len(failed)} FAILED:")
        for item in failed:
            print("   ", item)


# ===== output =====
if __name__ == "__main__":
    main()