"""Schema migrations for converted systems (C7).

Two layers:
1. Platform DB: `ensure_app_columns` adds missing columns to existing
   tables (SQLAlchemy's create_all never alters existing tables, so an
   upgraded install keeps its data).
2. Converted-system schema: each App carries `schema_version`; column
   dicts stored as JSON are upgraded in place to the current shape
   (`migrate_column_dict`), filling defaults for keys added by newer
   converter versions. Migrations are idempotent and additive-only.
"""
from sqlalchemy import inspect, text

from .excel_engine import SCHEMA_VERSION

CURRENT_APP_SCHEMA_VERSION = SCHEMA_VERSION

_COLUMN_DEFAULTS = {
    "label": None,  # filled from name
    "type": "text",
    "letter": None,
    "dropdown_values": [],
    "is_calculated": False,
    "hidden": False,
    "formula": None,
    "formula_base_row": None,
    "formula_status": None,
    "fallback_cells": 0,
    "cached_mismatches": 0,
    "confidence": None,
    "warning": None,
    "is_pk": False,
}


def migrate_column_dict(col: dict) -> dict:
    """Return a copy of a stored column dict with all current keys present."""
    out = dict(col)
    for key, default in _COLUMN_DEFAULTS.items():
        if key not in out:
            out[key] = out["name"] if key == "label" else (
                list(default) if isinstance(default, list) else default)
    return out


def ensure_app_columns(engine) -> list[str]:
    """Add missing platform columns to existing tables. Returns added names."""
    added: list[str] = []
    inspector = inspect(engine)
    if "apps" not in inspector.get_table_names():
        return added
    existing = {c["name"] for c in inspector.get_columns("apps")}
    statements = []
    if "schema_version" not in existing:
        statements.append(
            "ALTER TABLE apps ADD COLUMN schema_version INTEGER NOT NULL DEFAULT 2")
    if statements:
        with engine.begin() as conn:
            for stmt in statements:
                conn.execute(text(stmt))
        added.extend(s.split()[5] for s in statements)
    return added


def migrate_app(app) -> bool:
    """Upgrade one App's stored table schemas in place. True if changed."""
    changed = False
    if (getattr(app, "schema_version", None) or 0) < CURRENT_APP_SCHEMA_VERSION:
        app.schema_version = CURRENT_APP_SCHEMA_VERSION
        changed = True
    for table in getattr(app, "tables", []) or []:
        cols = getattr(table, "columns", None) or []
        migrated = [migrate_column_dict(c) if isinstance(c, dict) else c for c in cols]
        if migrated != cols:
            table.columns = migrated
            changed = True
        if getattr(table, "relationships", None) is None:
            table.relationships = []
            changed = True
    return changed


def run_migrations(db) -> int:
    """Migrate every stored app; returns the number of apps changed."""
    from .models import App

    changed = 0
    for app in db.query(App).all():
        if migrate_app(app):
            changed += 1
    if changed:
        db.commit()
    return changed
