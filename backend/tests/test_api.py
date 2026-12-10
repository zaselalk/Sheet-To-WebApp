import os
import tempfile
from pathlib import Path

_db = Path(tempfile.mkdtemp()) / "test.db"
os.environ.setdefault("DATABASE_URL", f"sqlite:///{_db.as_posix()}")
os.environ.setdefault("SECRET_KEY", "test-secret")

import pytest  # noqa: E402
from fastapi.testclient import TestClient  # noqa: E402

from app.main import app  # noqa: E402

SAMPLES = Path(__file__).resolve().parents[2] / "samples"
client = TestClient(app)


def auth_headers(token):
    return {"Authorization": f"Bearer {token}"}


@pytest.fixture(scope="module")
def owner():
    r = client.post("/api/auth/register", json={
        "name": "Owner", "email": "owner@test.example", "password": "secret123"})
    assert r.status_code == 200, r.text
    return r.json()


@pytest.fixture(scope="module")
def made_app(owner):
    data = (SAMPLES / "02_sales.xlsx").read_bytes()
    r = client.post("/api/parse", headers=auth_headers(owner["token"]),
                    files={"file": ("02_sales.xlsx", data)})
    assert r.status_code == 200, r.text
    draft = r.json()
    assert draft["sheets"][1]["row_count"] == 5
    r = client.post("/api/apps/from-draft", headers=auth_headers(owner["token"]), json={
        "draft_id": draft["draft_id"], "app_name": "Sales",
        "sheets": draft["sheets"], "relationships": draft["relationships"]})
    assert r.status_code == 200, r.text
    return r.json(), owner["token"]


def test_full_flow_crud_and_formulas(made_app):
    made, token = made_app
    assert {t["table_name"] for t in made["tables"]} == {"customers", "orders", "summarybycity"}

    # imported calculated values survive
    r = client.get(f"/api/apps/{made['id']}/tables/orders/records", headers=auth_headers(token))
    assert r.status_code == 200
    rows = {row["data"]["order_id"]: row["data"] for row in r.json()["records"]}
    assert rows["O1001"]["grand_total"] == 274.89
    assert rows["O1001"]["customer_name"] == "Contoso Retail"

    # create: formulas incl. VLOOKUP + chained tax/grand_total recompute
    r = client.post(f"/api/apps/{made['id']}/tables/orders/records",
                    headers=auth_headers(token),
                    json={"data": {"order_id": "O2001", "order_date": "2026-04-01",
                                   "customer_id": "C002", "product_name": "Desk Lamp",
                                   "quantity": 3, "unit_price": 10, "status": "Paid"}})
    assert r.status_code == 200, r.text
    created = r.json()["data"]
    assert created["line_total"] == 30
    assert created["tax"] == 3
    assert created["grand_total"] == 33
    assert created["customer_name"] == "Fabrikam Labs"

    # enum validation
    r = client.post(f"/api/apps/{made['id']}/tables/orders/records",
                    headers=auth_headers(token),
                    json={"data": {"order_id": "O2002", "status": "Bogus"}})
    assert r.status_code == 422

    # duplicate PK
    r = client.post(f"/api/apps/{made['id']}/tables/orders/records",
                    headers=auth_headers(token),
                    json={"data": {"order_id": "O2001"}})
    assert r.status_code == 409

    # patch recomputes chained formulas
    rec_id = [row for row in client.get(
        f"/api/apps/{made['id']}/tables/orders/records?search=O2001",
        headers=auth_headers(token)).json()["records"]][0]["id"]
    r = client.patch(f"/api/apps/{made['id']}/tables/orders/records/{rec_id}",
                     headers=auth_headers(token),
                     json={"data": {"quantity": 4}})
    assert r.json()["data"]["grand_total"] == 44

    # dashboard + export
    r = client.get(f"/api/apps/{made['id']}/dashboard", headers=auth_headers(token))
    orders_dash = next(t for t in r.json()["tables"] if t["table_name"] == "orders")
    assert orders_dash["row_count"] == 6
    r = client.get(f"/api/apps/{made['id']}/tables/orders/export?format=csv",
                   headers=auth_headers(token))
    assert "O2001" in r.text and "grand_total" in r.text

    # delete
    r = client.delete(f"/api/apps/{made['id']}/tables/orders/records/{rec_id}",
                      headers=auth_headers(token))
    assert r.status_code == 200


def test_reimport_sync(made_app):
    made, token = made_app
    data = (SAMPLES / "02_sales.xlsx").read_bytes()
    r = client.post(f"/api/apps/{made['id']}/reimport", headers=auth_headers(token),
                    files={"file": ("02_sales.xlsx", data)})
    assert r.status_code == 200, r.text
    report = r.json()
    assert report["updated"] >= 5  # all original orders matched by PK


def test_viewer_role_is_read_only(made_app):
    made, token = made_app
    r = client.post("/api/auth/register", json={
        "name": "Viewer", "email": "viewer@test.example", "password": "secret123"})
    viewer_token = r.json()["token"]
    r = client.post(f"/api/apps/{made['id']}/members", headers=auth_headers(token),
                    json={"email": "viewer@test.example", "role": "viewer"})
    assert r.status_code == 200, r.text

    r = client.get(f"/api/apps/{made['id']}/tables/orders/records",
                   headers=auth_headers(viewer_token))
    assert r.status_code == 200
    r = client.post(f"/api/apps/{made['id']}/tables/orders/records",
                    headers=auth_headers(viewer_token),
                    json={"data": {"order_id": "O9999"}})
    assert r.status_code == 403


def test_auth_required():
    assert client.get("/api/apps").status_code == 401


def test_upload_size_guard(monkeypatch):
    import app.main as main_module
    r = client.post("/api/auth/register", json={
        "name": "Guard", "email": "guard@test.example", "password": "secret123"})
    token = r.json()["token"]
    monkeypatch.setattr(main_module, "MAX_UPLOAD_MB", 0)
    r = client.post("/api/parse", headers=auth_headers(token),
                    files={"file": ("tiny.xlsx", b"x")})
    assert r.status_code == 413


def test_parse_job_flow(owner):
    import time as _time
    data = (SAMPLES / "01_inventory.xlsx").read_bytes()
    r = client.post("/api/parse/jobs", headers=auth_headers(owner["token"]),
                    files={"file": ("01_inventory.xlsx", data)})
    assert r.status_code == 202, r.text
    job_id = r.json()["job_id"]
    result = None
    for _ in range(50):
        r = client.get(f"/api/parse/jobs/{job_id}", headers=auth_headers(owner["token"]))
        assert r.status_code == 200
        body = r.json()
        if body["status"] == "done":
            result = body["result"]
            break
        assert body["status"] in ("queued", "running"), body
        _time.sleep(0.1)
    assert result is not None
    assert result["draft_id"]
    assert client.get("/api/parse/jobs/nope", headers=auth_headers(owner["token"])).status_code == 404


def test_classification_override_ignore_excludes_sheet(owner):
    data = (SAMPLES / "01_inventory.xlsx").read_bytes()
    r = client.post("/api/parse", headers=auth_headers(owner["token"]),
                    files={"file": ("01_inventory.xlsx", data)})
    assert r.status_code == 200, r.text
    draft = r.json()
    for s in draft["sheets"]:
        if s["sheet_name"] == "Products":
            s["classification_override"] = "ignore"
    r = client.post("/api/apps/from-draft", headers=auth_headers(owner["token"]), json={
        "draft_id": draft["draft_id"], "app_name": "Override Test",
        "sheets": draft["sheets"], "relationships": draft["relationships"]})
    assert r.status_code == 200, r.text
    assert {t["table_name"] for t in r.json()["tables"]} == {"suppliers"}


def test_split_proposal_applied_on_create(owner):
    import io as _io
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.append(["Client Name", "Client Region", "Industry", "Project Name", "Start Date", "Contract Value"])
    for i in range(8):
        ws.append(["Acme", "EU", "Retail", f"P{i + 1}", f"2026-0{i + 1}-01", 100 * (i + 1)])
    for i in range(4):
        ws.append(["Globex", "US", "Tech", f"P{i + 9}", f"2026-{i + 1:02d}-01", 50 * (i + 1)])
    buf = _io.BytesIO()
    wb.save(buf)
    r = client.post("/api/parse", headers=auth_headers(owner["token"]),
                    files={"file": ("projects.xlsx", buf.getvalue())})
    assert r.status_code == 200, r.text
    draft = r.json()
    proposals = draft.get("split_proposals") or []
    assert proposals and proposals[0]["entity_table"] == "client"
    r = client.post("/api/apps/from-draft", headers=auth_headers(owner["token"]), json={
        "draft_id": draft["draft_id"], "app_name": "Split Test",
        "sheets": draft["sheets"], "relationships": draft["relationships"],
        "split_proposals": proposals})
    assert r.status_code == 200, r.text
    tables = {t["table_name"]: t for t in r.json()["tables"]}
    assert "client" in tables
    assert [c["name"] for c in tables["client"]["columns"]] == ["Client Name", "Client Region", "Industry"]
    source_cols = [c["name"] for c in next(t for t in tables.values() if t["table_name"] != "client")["columns"]]
    assert "Client Region" not in source_cols
    app_id = r.json()["id"]
    r = client.get(f"/api/apps/{app_id}/tables/client/records", headers=auth_headers(owner["token"]))
    assert r.json()["total"] == 2


def test_static_columns_use_excel_values(owner):
    # Workbook whose cached value for B2 (999) disagrees with the formula
    # (=A2*2 -> 2). Choosing "use Excel values" must import 999 statically.
    import io as _io
    import zipfile as _zipfile
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.append(["id", "val"])
    ws.append([1, "=A2*2"])
    ws.append([2, "=A3*2"])
    buf = _io.BytesIO()
    wb.save(buf)
    zin = _zipfile.ZipFile(_io.BytesIO(buf.getvalue()))
    items = {n: zin.read(n) for n in zin.namelist()}
    zin.close()
    xml = items["xl/worksheets/sheet1.xml"].decode()
    items["xl/worksheets/sheet1.xml"] = xml.replace("</f>", "</f><v>999</v>", 1).encode()
    out = _io.BytesIO()
    zout = _zipfile.ZipFile(out, "w", _zipfile.ZIP_DEFLATED)
    for nme, data in items.items():
        zout.writestr(nme, data)
    zout.close()
    r = client.post("/api/parse", headers=auth_headers(owner["token"]),
                    files={"file": ("mismatch.xlsx", out.getvalue())})
    assert r.status_code == 200, r.text
    draft = r.json()
    assert draft["sheets"][0]["mismatch_cells"]
    tname = draft["sheets"][0]["table_name"]
    r = client.post("/api/apps/from-draft", headers=auth_headers(owner["token"]), json={
        "draft_id": draft["draft_id"], "app_name": "Static Test",
        "sheets": draft["sheets"], "relationships": draft["relationships"],
        "static_columns": {tname: ["val"]}})
    assert r.status_code == 200, r.text
    table = r.json()["tables"][0]
    val_col = next(c for c in table["columns"] if c["name"] == "val")
    assert not val_col.get("is_calculated")
    app_id = r.json()["id"]
    r = client.get(f"/api/apps/{app_id}/tables/{tname}/records", headers=auth_headers(owner["token"]))
    assert r.status_code == 200, r.text
    vals = [row["data"]["val"] for row in r.json()["records"]]
    assert 999 in vals


def test_dashboard_chart_sums_measure_per_group(made_app):
    made, token = made_app
    r = client.get(f"/api/apps/{made['id']}/dashboard", headers=auth_headers(token))
    assert r.status_code == 200
    tables = {t["table_name"]: t for t in r.json()["tables"]}

    # Summary-style sheet: chart must sum "revenue" per city, not count rows (=1 each)
    summary = tables["summarybycity"]
    by_city = next(g for g in summary["group_counts"] if g["column"] == "city")
    assert by_city["agg"] == "sum"
    assert by_city["agg_label"] == "revenue"
    assert by_city["values"]["Austin"] == pytest.approx(1649.65, abs=0.01)

    # Detail sheet: chart sums line_total per status (Paid = O1001+O1003+O1005)
    orders = tables["orders"]
    by_status = next(g for g in orders["group_counts"] if g["column"] == "status")
    assert by_status["agg"] == "sum"
    assert by_status["values"]["Paid"] == pytest.approx(1855.65, abs=0.01)
