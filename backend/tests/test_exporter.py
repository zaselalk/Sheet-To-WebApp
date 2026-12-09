import io
import os
import tempfile
import zipfile
from pathlib import Path

os.environ.setdefault("DATABASE_URL", "sqlite:///" + str(Path(tempfile.mkdtemp()) / "x.db"))
os.environ.setdefault("SECRET_KEY", "test-secret-for-export")

from fastapi.testclient import TestClient  # noqa: E402
from sqlalchemy import create_engine, select  # noqa: E402
from sqlalchemy.orm import sessionmaker  # noqa: E402

from app.exporter import build_seed, export_app_zip  # noqa: E402
from app.main import app, seed_standalone_data  # noqa: E402
from app.models import App, AppMember, AppTable, Base, Record, User  # noqa: E402
from app.security import create_token, hash_password  # noqa: E402

SAMPLES = Path(__file__).resolve().parents[2] / "samples"
client = TestClient(app)


def _make_app(db, email="exporter@test.example"):
    owner = User(name="Exporter", email=email, hashed_password=hash_password("secret123"))
    db.add(owner)
    db.flush()
    the_app = App(owner_id=owner.id, name="Export Inventory", source_filename="01_inventory.xlsx")
    db.add(the_app)
    db.flush()
    db.add(AppMember(app_id=the_app.id, user_id=owner.id, role="owner"))
    t = AppTable(
        app_id=the_app.id, sheet_name="Products", table_name="products",
        columns=[
            {"name": "product_id", "label": "product_id", "type": "integer", "letter": "A", "is_pk": True, "is_calculated": False, "dropdown_values": [], "formula": None, "formula_base_row": None},
            {"name": "stock_value", "label": "stock_value", "type": "number", "letter": "B", "is_pk": False, "is_calculated": True, "dropdown_values": [], "formula": "=A2*10", "formula_base_row": 2},
        ],
        relationships=[])
    db.add(t)
    db.flush()
    db.add(Record(app_table_id=t.id, data={"product_id": 1, "stock_value": 300}))
    db.commit()
    return owner, the_app


def test_seed_import_and_idempotency():
    engine = create_engine("sqlite:///" + str(Path(tempfile.mkdtemp()) / "seed.db"))
    Base.metadata.create_all(engine)
    Session = sessionmaker(bind=engine)
    db = Session()
    owner, the_app = _make_app(db, email="seed-src@test.example")
    seed = build_seed(db, the_app, owner,
                      {"name": "System Owner", "email": "admin@x.local", "password": "pw-test-123"})
    assert seed["tables"][0]["records"] == [{"product_id": 1, "stock_value": 300}]

    # fresh DB gets seeded
    engine2 = create_engine("sqlite:///" + str(Path(tempfile.mkdtemp()) / "seed2.db"))
    Base.metadata.create_all(engine2)
    db2 = sessionmaker(bind=engine2)()
    assert seed_standalone_data(db2, seed, seed["admin"]) is True
    user = db2.scalar(select(User).where(User.email == "admin@x.local"))
    assert user is not None
    seeded_app = db2.scalar(select(App))
    assert seeded_app.name == "Export Inventory"
    rec = db2.scalar(select(Record))
    assert rec.data["stock_value"] == 300
    # second call is a no-op (users exist)
    assert seed_standalone_data(db2, seed, seed["admin"]) is False


def test_export_zip_contents():
    from app.main import SessionLocal
    db = SessionLocal()
    owner, the_app = _make_app(db, email="zipexport@test.example")
    data, filename = export_app_zip(db, the_app, owner)
    assert filename == "export_inventory-standalone.zip"
    assert data[:2] == b"PK"
    with zipfile.ZipFile(io.BytesIO(data)) as zf:
        names = zf.namelist()
        assert any(n.endswith("/seed.json") for n in names)
        assert any(n.endswith("/Dockerfile") for n in names)
        assert any(n.endswith("/docker-compose.yml") for n in names)
        assert any(n.endswith("/.env") for n in names)
        assert any(n.endswith("/backend/app/main.py") for n in names)
        assert any(n.endswith("/frontend/package.json") for n in names)
        assert any(n.endswith("/README-STANDALONE.md") for n in names)
        assert not any(n.endswith("data.db") for n in names)
        assert not any("node_modules" in n for n in names)
        seed_name = next(n for n in names if n.endswith("/seed.json"))
        seed = __import__("json").loads(zf.read(seed_name))
        assert seed["app"]["name"] == "Export Inventory"
        assert seed["admin"]["password"]
        env_name = next(n for n in names if n.endswith("/.env"))
        env = zf.read(env_name).decode()
        assert "ETS_MODE=standalone" in env
        assert "ETS_SEED_FILE=./seed.json" in env  # native runs; Docker overrides to /app/seed.json


def test_config_endpoint_defaults_to_saas():
    r = client.get("/api/config")
    assert r.status_code == 200
    cfg = r.json()
    assert cfg["standalone"] is False
    assert cfg["allow_registration"] is True


def test_export_endpoint_owner_only_and_works():
    from app.main import SessionLocal
    db = SessionLocal()
    owner, the_app = _make_app(db, email="endpoint@test.example")
    token = create_token(owner.id, owner.email)
    headers = {"Authorization": f"Bearer {token}"}
    r = client.post(f"/api/apps/{the_app.id}/export-standalone", headers=headers)
    assert r.status_code == 200, r.text
    assert r.headers["content-type"] == "application/zip"
    assert r.content[:2] == b"PK"

    # a second user (no membership) gets 403, anonymous gets 401
    other = User(name="Other", email="other@test.example", hashed_password=hash_password("secret123"))
    db.add(other)
    db.commit()
    other_headers = {"Authorization": f"Bearer {create_token(other.id, other.email)}"}
    assert client.post(f"/api/apps/{the_app.id}/export-standalone",
                       headers=other_headers).status_code == 403
    assert client.post(f"/api/apps/{the_app.id}/export-standalone").status_code == 401
