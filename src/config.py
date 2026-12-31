# ---- imports ----
import json
from pathlib import Path

# ---- paths and constants ----
# src\config.py -> parent is src, parent.parent is the project root
CONFIG_PATH = Path(__file__).resolve().parent.parent / "private" / "config.json"


# ---- defs ----
def load_config():
    """Read private\\config.json and return its settings as a dict."""
    if not CONFIG_PATH.exists():
        raise FileNotFoundError(
            f"Missing {CONFIG_PATH}. Copy config.example.json there and fill in your paths."
        )
    with open(CONFIG_PATH, encoding="utf-8") as f:
        return json.load(f)