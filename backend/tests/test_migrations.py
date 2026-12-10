"""C7: converted-system schema migrations are additive and idempotent."""
from types import SimpleNamespace

from sqlalchemy import create_engine, inspect, text

from app.migrations import (CURRENT_APP_SCHEMA_VERSION, ensure_app_columns,
                            migrate_app, migrate_column_dict)


def test_migrate_column_dict_fills_current_keys():
    old = {"name": "amount", "type": "number"}
    new = migrate_column_dict(old)
    assert new["label"] == "amount"
    assert new["dropdown_values"] == []
    assert new["is_calculated"] is False
    assert new["cached_mismatches"] == 0
    assert new["formula"] is None
    # idempotent
    assert migrate_column_dict(new) == new
    # input untouched
    assert old == {"name": "amount", "type": "number"}


def test_migrate_app_upgrades_version_and_columns_once():
    table = SimpleNamespace(columns=[{"name": "id", "type": "integer"}], relationships=None)
    app = SimpleNamespace(schema_version=1, tables=[table])
    assert migrate_app(app) is True
    assert app.schema_version == CURRENT_APP_SCHEMA_VERSION
    assert table.columns[0]["label"] == "id"
    assert table.relationships == []
    assert migrate_app(app) is False


def test_ensure_app_columns_adds_to_existing_table():
    engine = create_engine("sqlite://")
    with engine.begin() as conn:
        conn.execute(text("CREATE TABLE apps (id INTEGER PRIMARY KEY, name VARCHAR(255))"))
        conn.execute(text("INSERT INTO apps (id, name) VALUES (1, 'legacy')"))
    added = ensure_app_columns(engine)
    assert added == ["schema_version"]
    cols = {c["name"] for c in inspect(engine).get_columns("apps")}
    assert "schema_version" in cols
    with engine.connect() as conn:
        value = conn.execute(text("SELECT schema_version FROM apps WHERE id = 1")).scalar()
    assert value == 2
    # second run is a no-op
    assert ensure_app_columns(engine) == []
