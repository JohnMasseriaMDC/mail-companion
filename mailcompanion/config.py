import os
from pathlib import Path

APP_DIR = Path(os.getenv("MAILCOMPANION_HOME", Path.home() / ".mailcompanion"))
PROFILE_DIR = APP_DIR / "browser_profile"
DB_PATH = APP_DIR / "mailcompanion.db"

OUTLOOK_WEB_URL = os.getenv("MAILCOMPANION_OUTLOOK_URL", "https://outlook.office.com/mail/")

# Local LLM defaults (works with Ollama out of the box)
LLM_BASE_URL = os.getenv("MAILCOMPANION_LLM_URL", "http://localhost:11434/v1")
LLM_MODEL = os.getenv("MAILCOMPANION_LLM_MODEL", "llama3.2")
LLM_API_KEY = os.getenv("MAILCOMPANION_LLM_API_KEY", "ollama")


def ensure_app_dirs() -> None:
    APP_DIR.mkdir(parents=True, exist_ok=True)
    PROFILE_DIR.mkdir(parents=True, exist_ok=True)
