import os
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent.parent
SECRET_KEY = os.environ.get("SECRET_KEY", "dev-secret-change-in-production")
DATABASE_URL = os.environ.get("DATABASE_URL", f"sqlite:///{(BASE_DIR / 'data.db').as_posix()}")
TOKEN_EXPIRY_DAYS = int(os.environ.get("TOKEN_EXPIRY_DAYS", "7"))

# --- Standalone mode: one exported system, its own DB/accounts/branding ---
MODE = os.environ.get("ETS_MODE", "saas").lower()
STANDALONE = MODE == "standalone"
APP_NAME = os.environ.get("ETS_APP_NAME", "")
SEED_FILE = os.environ.get("ETS_SEED_FILE", "")
INITIAL_ADMIN_NAME = os.environ.get("INITIAL_ADMIN_NAME", "")
INITIAL_ADMIN_EMAIL = os.environ.get("INITIAL_ADMIN_EMAIL", "")
INITIAL_ADMIN_PASSWORD = os.environ.get("INITIAL_ADMIN_PASSWORD", "")
