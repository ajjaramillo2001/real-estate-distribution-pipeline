# ---- imports ----
import argparse
import csv
from collections import defaultdict
from pathlib import Path

# ---- paths and constants ----
DEFAULT_CONTACTS = Path("private") / "contacts.csv"
DEFAULT_EMAILS = Path("private") / "investor_emails.csv"
OUT_COLUMNS = ["folder", "to", "cc", "notes", "suggested"]


# ---- defs ----
def key_word(text):
    """First word of the last name: "Smith, J" -> "smith", "Doe 1997 Trust" -> "doe"."""
    name = text.split("\\")[-1].split(",")[0]
    words = name.lower().replace(".", " ").split()
    return words[0] if words else ""


def load_contacts(contacts_path):
    """Map last-name or organization key word -> list of "Name <email>" strings."""
    index = defaultdict(list)
    with open(contacts_path, newline="", encoding="utf-8-sig") as f:
        for row in csv.DictReader(f):
            first = row.get("First Name") or row.get("Given Name") or ""
            last = row.get("Last Name") or row.get("Family Name") or ""
            org = row.get("Organization Name") or row.get("Organization 1 - Name") or ""
            emails = []
            for column, value in row.items():
                if column and "E-mail" in column and "Value" in column and value:
                    emails.extend(e.strip() for e in value.split(":::") if e.strip())
            if not emails:
                continue
            label = f"{first} {last}".strip() or org
            for source in (last, org):
                word = key_word(source)
                if word:
                    for email in emails:
                        index[word].append(f"{label} <{email}>")
    return index


# ---- processing and output ----
if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Suggest investor emails from a contacts export.")
    parser.add_argument("--contacts", default=str(DEFAULT_CONTACTS))
    parser.add_argument("--emails", default=str(DEFAULT_EMAILS))
    args = parser.parse_args()

    index = load_contacts(args.contacts)
    with open(args.emails, newline="", encoding="utf-8-sig") as f:
        rows = list(csv.DictReader(f))

    suggested = 0
    for row in rows:
        row["suggested"] = ""
        if row["to"].strip():
            continue  # already filled in by hand
        matches = sorted(set(index.get(key_word(row["folder"]), [])))
        row["suggested"] = "; ".join(matches)
        if matches:
            suggested += 1

    with open(args.emails, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=OUT_COLUMNS, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(rows)

    empty = sum(1 for r in rows if not r["to"].strip())
    print(f"{suggested} of {empty} investors without an email got suggestions -> {args.emails}")
