"""Build a self-contained standalone ZIP for one converted system.

The ZIP snapshots the current runtime source (backend + frontend),
adds a seed file (schema + records), freshly generated secrets, Docker
files and a README — enough for the recipient to run this one system
independently with `docker compose up --build`.
"""
from __future__ import annotations

import io
import json
import secrets
import shutil
import tempfile
import zipfile
from datetime import datetime, timezone
from pathlib import Path

from sqlalchemy import select
from sqlalchemy.orm import Session

from .excel_engine import slugify
from .models import App, Record, User

BACKEND_DIR = Path(__file__).resolve().parent.parent          # backend/
PROJECT_ROOT = BACKEND_DIR.parent                              # repo root
FRONTEND_DIR = PROJECT_ROOT / "frontend"
ASSETS_DIR = BACKEND_DIR / "standalone_assets"

_IGNORE = shutil.ignore_patterns(
    "__pycache__", "*.pyc", "*.pyo", "node_modules", ".venv",
    "data.db", "*.db", ".pytest_cache", "data",
)


def build_seed(db: Session, the_app: App, owner: User, admin: dict) -> dict:
    tables = []
    for t in the_app.tables:
        recs = db.scalars(
            select(Record).where(Record.app_table_id == t.id).order_by(Record.id)).all()
        tables.append({
            "sheet_name": t.sheet_name,
            "table_name": t.table_name,
            "columns": t.columns or [],
            "relationships": t.relationships or [],
            "records": [r.data or {} for r in recs],
        })
    return {
        "version": 1,
        "exported_at": datetime.now(timezone.utc).isoformat(),
        "app": {"name": the_app.name, "source_filename": the_app.source_filename,
                "macro_detected": the_app.macro_detected},
        "admin": admin,
        "tables": tables,
    }


def _copytree(src: Path, dst: Path):
    if src.exists():
        shutil.copytree(src, dst, ignore=_IGNORE)


def export_app_zip(db: Session, the_app: App, owner: User) -> tuple[bytes, str]:
    slug = slugify(the_app.name, fallback="system") or "system"
    folder = f"{slug}-standalone"
    admin = {
        "name": "System Owner",
        "email": f"admin@{slug.replace('_', '-')}.local",
        "password": secrets.token_urlsafe(12),
    }
    secret_key = secrets.token_hex(32)
    seed = build_seed(db, the_app, owner, admin)
    exported_at = seed["exported_at"]

    stage_root = Path(tempfile.mkdtemp(prefix="ets-export-"))
    try:
        stage = stage_root / folder
        stage.mkdir(parents=True)

        _copytree(BACKEND_DIR, stage / "backend")
        _copytree(FRONTEND_DIR, stage / "frontend")

        # assets: Dockerfile, compose, setup scripts, README template
        for name in ("Dockerfile", "docker-compose.yml", "setup.ps1", "setup.sh"):
            src = ASSETS_DIR / name
            if src.exists():
                shutil.copy2(src, stage / name)
        readme_tpl = (ASSETS_DIR / "README-STANDALONE.md").read_text(encoding="utf-8")
        readme = (readme_tpl
                  .replace("{{APP_NAME}}", the_app.name)
                  .replace("{{ADMIN_EMAIL}}", admin["email"])
                  .replace("{{ADMIN_PASSWORD}}", admin["password"])
                  .replace("{{OWNER_NAME}}", owner.name)
                  .replace("{{OWNER_EMAIL}}", owner.email)
                  .replace("{{EXPORTED_AT}}", exported_at))
        (stage / "README-STANDALONE.md").write_text(readme, encoding="utf-8")

        (stage / "seed.json").write_text(
            json.dumps(seed, ensure_ascii=False, indent=1), encoding="utf-8")

        env_text = (
            "# Generated for this standalone instance only. Keep secret!\n"
            f"SECRET_KEY={secret_key}\n"
            "ETS_MODE=standalone\n"
            "ETS_SEED_FILE=./seed.json\n"
            f"ETS_APP_NAME={the_app.name}\n"
            f"INITIAL_ADMIN_NAME={admin['name']}\n"
            f"INITIAL_ADMIN_EMAIL={admin['email']}\n"
            f"INITIAL_ADMIN_PASSWORD={admin['password']}\n"
            "PORT=8000\n"
        )
        (stage / ".env").write_text(env_text, encoding="utf-8")

        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
            for path in sorted(stage.rglob("*")):
                if path.is_file():
                    zf.write(path, arcname=str(path.relative_to(stage_root)))
        return buf.getvalue(), f"{folder}.zip"
    finally:
        shutil.rmtree(stage_root, ignore_errors=True)
