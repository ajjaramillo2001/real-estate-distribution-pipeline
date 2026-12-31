# ===== imports =====
import argparse
import base64
import csv
import re
import shutil
from pathlib import Path

from gmail_auth import gmail_service

# ===== paths and constants =====
# Statement PDFs look like "2026 Q3 AB - Smith, J.pdf"
PDF_PATTERN = re.compile(r"^(\d{4}) Q([1-4]) ([A-Z]{2})\s*-\s*(.+)\.pdf$", re.IGNORECASE)
FOLDERS_CSV = Path("private") / "investor_folders.csv"
EMAILS_CSV = Path("private") / "investor_emails.csv"
REPORT_CSV = Path("private") / "sent_email_matches.csv"
OUT_COLUMNS = ["folder", "to", "cc", "notes", "greeting"]


# ===== defs =====
def load_folder_map(path):
    """(entity, tab name) -> investor folder, like ("AB", "smith, j") -> "Smith, J"."""
    folder_map = {}
    with open(path, newline="", encoding="utf-8-sig") as f:
        for row in csv.DictReader(f):
            key = (row["entity"].upper(), row["tab_name"].strip().lower())
            folder_map[key] = row["folder"]
    return folder_map


def header(headers, name):
    """Value of one email header, like To or Cc, or "" if it's missing."""
    for h in headers:
        if h["name"].lower() == name.lower():
            return h["value"]
    return ""


def walk(part):
    """Every part of an email, including parts nested inside other parts."""
    yield part
    for child in part.get("parts", []):
        yield from walk(child)


def attachment_names(payload):
    """Every attachment file name in an email."""
    return [p["filename"] for p in walk(payload) if p.get("filename")]


def greeting_of(payload):
    """First line of the plain-text body, exactly as written, like "Smith," or "J.". Blank if it's too long to be a greeting."""
    for part in walk(payload):
        data = part.get("body", {}).get("data")
        if part.get("mimeType") == "text/plain" and data:
            text = base64.urlsafe_b64decode(data).decode("utf-8", errors="replace")
            for line in text.splitlines():
                line = line.strip()
                if line:
                    return line if len(line) <= 40 else ""
    return ""


def scan_sent(service, query, folder_map):
    """folder -> newest (time, to, cc, greeting) from sent mail, plus statement PDFs that matched no folder."""
    found = {}
    unmatched = set()
    page_token = None
    while True:
        resp = service.users().messages().list(
            userId="me", q=query, pageToken=page_token, maxResults=100
        ).execute(num_retries=6)
        for item in resp.get("messages", []):
            msg = service.users().messages().get(userId="me", id=item["id"], format="full").execute(num_retries=6)
            payload = msg["payload"]
            headers = payload.get("headers", [])
            to, cc = header(headers, "To"), header(headers, "Cc")
            greeting = greeting_of(payload)
            sent_ms = int(msg["internalDate"])
            for name in attachment_names(payload):
                match = PDF_PATTERN.match(name)
                if match is None:
                    continue   # not a statement PDF
                entity, tab = match.group(3).upper(), match.group(4).strip().lower()
                folder = folder_map.get((entity, tab))
                if folder is None:
                    unmatched.add(name)
                    continue
                if folder not in found or sent_ms > found[folder][0]:
                    found[folder] = (sent_ms, to, cc, greeting)   # keep the newest email per folder
        page_token = resp.get("nextPageToken")
        if not page_token:
            break   # no more pages of results
    return found, unmatched


def main():
    parser = argparse.ArgumentParser(description="Fill investor emails and greetings from last quarter's sent statements.")
    parser.add_argument("--query", default="in:sent has:attachment filename:pdf after:2026/10/01")
    parser.add_argument("--apply", action="store_true", help="Write into investor_emails.csv. Without it, only report.")
    args = parser.parse_args()

    folder_map = load_folder_map(FOLDERS_CSV)
    found, unmatched = scan_sent(gmail_service(), args.query, folder_map)

    with open(REPORT_CSV, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerow(["folder", "to", "cc", "greeting"])
        for folder in sorted(found):
            _, to, cc, greeting = found[folder]
            writer.writerow([folder, to, cc, greeting])

    with open(EMAILS_CSV, newline="", encoding="utf-8-sig") as f:
        rows = list(csv.DictReader(f))

    filled, greeted = 0, 0
    for row in rows:
        row.setdefault("greeting", "")
        hit = found.get(row["folder"])
        if hit is None:
            continue
        _, to, cc, greeting = hit
        if greeting and not (row["greeting"] or "").strip():
            greeted += 1
            if args.apply:
                row["greeting"] = greeting
        if row["to"].strip():
            continue   # you already have an email here
        filled += 1
        if args.apply:
            row["to"], row["cc"] = to, cc
            if not (row.get("notes") or "").strip():
                row["notes"] = "auto: from last quarter's sent email"

    if args.apply:
        shutil.copy(EMAILS_CSV, EMAILS_CSV.with_suffix(".bak.csv"))   # backup first
        with open(EMAILS_CSV, "w", newline="", encoding="utf-8-sig") as f:
            writer = csv.DictWriter(f, fieldnames=OUT_COLUMNS, extrasaction="ignore")
            writer.writeheader()
            writer.writerows(rows)

    mode = "written" if args.apply else "found (dry run)"
    print(f"{len(found)} investor folders found in sent mail -> {REPORT_CSV}")
    print(f"{filled} blank emails and {greeted} greetings {mode}")
    print(f"{sum(1 for r in rows if not r['to'].strip())} rows without a 'to' email")
    print(f"{len(unmatched)} statement PDFs didn't match a folder")


# ===== output =====
if __name__ == "__main__":
    main()