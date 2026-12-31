# ===== imports =====
import argparse
import base64
from pathlib import Path

from gmail_auth import gmail_service

# ===== paths and constants =====
OUT_HTML = Path("private") / "email_template.html"
IMG_DIR = Path("private") / "template_images"


# ===== defs =====
def walk(part):
    """Every part of an email, including parts nested inside other parts."""
    yield part
    for child in part.get("parts", []):
        yield from walk(child)


def header(part, name):
    """Value of one header on a part, or "" if it's missing."""
    for h in part.get("headers", []):
        if h["name"].lower() == name.lower():
            return h["value"]
    return ""


def part_bytes(service, msg_id, part):
    """The raw content of one part. Big parts like images are stored separately and fetched by id."""
    body = part.get("body", {})
    data = body.get("data")
    if data is None and body.get("attachmentId"):
        data = service.users().messages().attachments().get(
            userId="me", messageId=msg_id, id=body["attachmentId"]
        ).execute(num_retries=6)["data"]
    return base64.urlsafe_b64decode(data) if data else b""


def main():
    parser = argparse.ArgumentParser(description="Save last quarter's email (HTML and logo) as a template.")
    parser.add_argument("--query", default='in:sent subject:"3rd Quarter 2026 Distributions"')
    args = parser.parse_args()

    service = gmail_service()
    found = service.users().messages().list(userId="me", q=args.query, maxResults=1).execute(num_retries=6)
    if not found.get("messages"):
        raise SystemExit("No email matched the search.")
    msg_id = found["messages"][0]["id"]
    msg = service.users().messages().get(userId="me", id=msg_id, format="full").execute(num_retries=6)

    html, images = None, 0
    for part in walk(msg["payload"]):
        mime = part.get("mimeType", "")
        if mime == "text/html" and html is None:
            html = part_bytes(service, msg_id, part).decode("utf-8", errors="replace")
        cid = header(part, "Content-ID").strip("<> ")
        if mime.startswith("image/") and cid:   # an image shown inside the email, like a logo
            IMG_DIR.mkdir(parents=True, exist_ok=True)
            (IMG_DIR / f"{cid}.{mime.split('/')[1]}").write_bytes(part_bytes(service, msg_id, part))
            images += 1

    if html is None:
        raise SystemExit("That email has no HTML part.")
    OUT_HTML.write_text(html, encoding="utf-8")
    print(f"Saved HTML -> {OUT_HTML}")
    print(f"{images} inline images saved -> {IMG_DIR}")
    print(f"Logo stored as: {'inline image (cid:)' if 'cid:' in html else 'web link' if '<img' in html else 'no image found'}")


# ===== output =====
if __name__ == "__main__":
    main()