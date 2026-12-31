# ===== imports =====
from pathlib import Path

from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build

# ===== paths and constants =====
CREDENTIALS = Path("private") / "credentials.json"   # the key you downloaded
TOKEN = Path("private") / "token.json"               # saved after the first sign-in
SCOPES = [
    "https://www.googleapis.com/auth/gmail.readonly",  # read last quarter's sent emails
    "https://www.googleapis.com/auth/gmail.compose",   # create drafts
]


# ===== defs =====
def gmail_service():
    """Sign in once (opens the browser), then reuse the saved token every run after."""
    creds = None
    if TOKEN.exists():
        creds = Credentials.from_authorized_user_file(str(TOKEN), SCOPES)
    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())   # token expired: renew it quietly
        else:
            flow = InstalledAppFlow.from_client_secrets_file(str(CREDENTIALS), SCOPES)
            creds = flow.run_local_server(port=0)   # opens the Google sign-in page
        TOKEN.write_text(creds.to_json())
    return build("gmail", "v1", credentials=creds)