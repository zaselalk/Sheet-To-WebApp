"""Sheet To WebApp API: upload Excel -> review schema -> live dynamic system."""
from __future__ import annotations

import csv
import io
import json
import os
import time
import uuid
import zipfile
from concurrent.futures import ThreadPoolExecutor
from datetime import date, datetime
from pathlib import Path
from typing import Any

from fastapi import Depends, FastAPI, File, HTTPException, Query, Request, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import Response
from openpyxl import Workbook
from pydantic import BaseModel
from sqlalchemy import create_engine, select
from sqlalchemy.orm import Session, sessionmaker

from . import formula as fx
from .config import (APP_NAME, DATABASE_URL, INITIAL_ADMIN_EMAIL,
                     INITIAL_ADMIN_NAME, INITIAL_ADMIN_PASSWORD, MODE,
                     SEED_FILE, STANDALONE)
from .excel_engine import parse_workbook, slugify
from .exporter import export_app_zip
from .migrations import ensure_app_columns, run_migrations
from .models import App, AppMember, AppTable, Base, DraftParse, Record, User
from .security import create_token, decode_token, hash_password, verify_password

engine = create_engine(DATABASE_URL, connect_args={"check_same_thread": False}
                       if DATABASE_URL.startswith("sqlite") else {})
SessionLocal = sessionmaker(bind=engine, autoflush=False, expire_on_commit=False)
Base.metadata.create_all(engine)
ensure_app_columns(engine)
try:
    _mig_db = SessionLocal()
    try:
        run_migrations(_mig_db)
    finally:
        _mig_db.close()
except Exception as _mig_exc:  # never block startup on a migration hiccup
    print(f"[migrations] skipped: {_mig_exc}")


def seed_standalone_data(db: Session, seed: dict, admin: dict,
                         app_name_override: str = "") -> bool:
    """Import an exported system into an empty database. Idempotent."""
    if db.scalar(select(User)):
        return False
    user = User(name=admin.get("name") or "System Owner",
                email=(admin.get("email") or "").strip().lower(),
                hashed_password=hash_password(admin.get("password") or ""))
    db.add(user)
    db.flush()
    app_info = seed.get("app") or {}
    the_app = App(owner_id=user.id,
                  name=app_name_override or app_info.get("name") or "Standalone System",
                  source_filename=app_info.get("source_filename", ""),
                  macro_detected=bool(app_info.get("macro_detected")))
    db.add(the_app)
    db.flush()
    db.add(AppMember(app_id=the_app.id, user_id=user.id, role="owner"))
    for tseed in seed.get("tables") or []:
        t = AppTable(app_id=the_app.id, sheet_name=tseed.get("sheet_name", ""),
                     table_name=tseed.get("table_name", ""),
                     columns=tseed.get("columns") or [],
                     relationships=tseed.get("relationships") or [])
        db.add(t)
        db.flush()
        for data in tseed.get("records") or []:
            db.add(Record(app_table_id=t.id, data=data))
    db.commit()
    return True


def maybe_seed_standalone():
    if not SEED_FILE:
        return
    path = Path(SEED_FILE)
    if not path.exists():
        print(f"[standalone] seed file not found: {path}")
        # Never brick a standalone instance: if initial-admin env is present,
        # at least create that account so someone can sign in.
        if INITIAL_ADMIN_EMAIL and INITIAL_ADMIN_PASSWORD:
            db = SessionLocal()
            try:
                seed_standalone_data(
                    db, {"app": {"name": APP_NAME or "Standalone System"}, "tables": []},
                    {"name": INITIAL_ADMIN_NAME or "System Owner",
                     "email": INITIAL_ADMIN_EMAIL, "password": INITIAL_ADMIN_PASSWORD},
                    app_name_override=APP_NAME)
            except Exception as exc:
                db.rollback()
                print(f"[standalone] admin fallback failed: {exc}")
            finally:
                db.close()
        return
    try:
        seed = json.loads(path.read_text(encoding="utf-8"))
    except Exception as exc:
        print(f"[standalone] cannot read seed file: {exc}")
        return
    admin = dict(seed.get("admin") or {})
    if INITIAL_ADMIN_EMAIL and INITIAL_ADMIN_PASSWORD:
        admin = {"name": INITIAL_ADMIN_NAME or admin.get("name") or "System Owner",
                 "email": INITIAL_ADMIN_EMAIL, "password": INITIAL_ADMIN_PASSWORD}
    db = SessionLocal()
    try:
        if seed_standalone_data(db, seed, admin, app_name_override=APP_NAME):
            print("[standalone] seeded system from export package")
    except Exception as exc:
        db.rollback()
        print(f"[standalone] seeding failed: {exc}")
    finally:
        db.close()


maybe_seed_standalone()

app = FastAPI(title="Sheet To WebApp")
app.add_middleware(
    CORSMiddleware, allow_origins=["http://localhost:5173", "http://127.0.0.1:5173"],
    allow_credentials=True, allow_methods=["*"], allow_headers=["*"],
)

ROLE_RANK = {"viewer": 1, "editor": 2, "admin": 3, "owner": 4}


def get_db():
    db = SessionLocal()
    try:
        yield db
    finally:
        db.close()


# --------------------------------------------------------------------------- #
# Auth
# --------------------------------------------------------------------------- #
class AuthIn(BaseModel):
    name: str | None = None
    email: str
    password: str


async def current_user(request: Request, db: Session = Depends(get_db)) -> User:
    header = request.headers.get("authorization", "")
    if not header.lower().startswith("bearer "):
        raise HTTPException(401, "Missing token")
    try:
        payload = decode_token(header[7:])
    except Exception:
        raise HTTPException(401, "Invalid token")
    user = db.get(User, int(payload["sub"]))
    if not user:
        raise HTTPException(401, "User not found")
    return user


@app.get("/api/health")
def health():
    return {"status": "ok"}


@app.get("/api/config")
def public_config():
    """Public instance config so the frontend can adapt (standalone vs SaaS)."""
    return {"mode": MODE, "standalone": STANDALONE, "app_name": APP_NAME,
            "allow_registration": not STANDALONE}


@app.post("/api/auth/register")
def register(body: AuthIn, db: Session = Depends(get_db)):
    if STANDALONE:
        raise HTTPException(403, "Registration is disabled on this standalone system. Ask an admin for an account.")
    email = body.email.strip().lower()
    if db.scalar(select(User).where(User.email == email)):
        raise HTTPException(409, "An account with this email already exists")
    if not body.name or not body.password or len(body.password) < 6:
        raise HTTPException(400, "Name and a password of at least 6 characters are required")
    user = User(name=body.name.strip(), email=email, hashed_password=hash_password(body.password))
    db.add(user)
    db.commit()
    db.refresh(user)
    return {"token": create_token(user.id, user.email),
            "user": {"id": user.id, "name": user.name, "email": user.email}}


@app.post("/api/auth/login")
def login(body: AuthIn, db: Session = Depends(get_db)):
    email = body.email.strip().lower()
    user = db.scalar(select(User).where(User.email == email))
    if not user or not verify_password(body.password, user.hashed_password):
        raise HTTPException(401, "Invalid email or password")
    return {"token": create_token(user.id, user.email),
            "user": {"id": user.id, "name": user.name, "email": user.email}}


@app.get("/api/auth/me")
def me(user: User = Depends(current_user)):
    return {"id": user.id, "name": user.name, "email": user.email}


# --------------------------------------------------------------------------- #
# Helpers
# --------------------------------------------------------------------------- #
def get_access(db: Session, user: User, app_id: int, min_role: str = "viewer") -> tuple[App, str]:
    the_app = db.get(App, app_id)
    if not the_app:
        raise HTTPException(404, "System not found")
    role = "owner" if the_app.owner_id == user.id else None
    if role is None:
        member = db.scalar(select(AppMember).where(
            AppMember.app_id == app_id, AppMember.user_id == user.id))
        role = member.role if member else None
    if role is None or ROLE_RANK.get(role, 0) < ROLE_RANK[min_role]:
        raise HTTPException(403, "You don't have access to this system")
    return the_app, role


def get_table(db: Session, the_app: App, table_name: str) -> AppTable:
    t = db.scalar(select(AppTable).where(
        AppTable.app_id == the_app.id, AppTable.table_name == table_name))
    if not t:
        raise HTTPException(404, "Table not found")
    return t


def pk_column(table: AppTable) -> dict | None:
    return next((c for c in (table.columns or []) if c.get("is_pk")), None)


def table_count(db: Session, table: AppTable) -> int:
    return len(db.scalars(select(Record.id).where(Record.app_table_id == table.id)).all())


def serialize_app(db: Session, the_app: App, role: str | None = None) -> dict:
    if role is None:
        role = "owner" if the_app.owner_id else "viewer"
    tables = []
    for t in the_app.tables:
        tables.append({
            "id": t.id, "sheet_name": t.sheet_name, "table_name": t.table_name,
            "columns": t.columns, "relationships": t.relationships or [],
            "row_count": table_count(db, t),
        })
    return {"id": the_app.id, "name": the_app.name, "source_filename": the_app.source_filename,
            "role": role,
            "macro_detected": the_app.macro_detected, "created_at": the_app.created_at.isoformat(),
            "tables": tables}


def coerce_value(value: Any, col: dict) -> tuple[Any, str | None]:
    """Return (coerced, error). None passes through (nullable for MVP)."""
    if value is None or value == "":
        return None, None
    ctype = col.get("type", "text")
    try:
        if ctype == "integer":
            return int(float(str(value).replace(",", ""))), None
        if ctype == "number":
            return float(str(value).replace(",", "")), None
        if ctype == "boolean":
            if isinstance(value, bool):
                return value, None
            return str(value).strip().lower() in ("true", "1", "yes", "y"), None
        if ctype == "date":
            if isinstance(value, (date, datetime)):
                return value.date().isoformat() if isinstance(value, datetime) else value.isoformat(), None
            s = str(value).strip()
            # accept YYYY-MM-DD and common DD/MM/YYYY from messy sheets
            for fmt in ("%Y-%m-%d", "%Y-%m-%dT%H:%M:%S", "%d/%m/%Y", "%m/%d/%Y", "%d-%m-%Y", "%m-%d-%Y"):
                try:
                    return datetime.strptime(s, fmt).date().isoformat(), None
                except ValueError:
                    continue
            return None, f"'{value}' is not a valid date"
        if ctype == "enum":
            allowed = col.get("dropdown_values") or []
            if allowed and str(value) not in [str(a) for a in allowed]:
                return None, f"'{value}' is not one of: {', '.join(map(str, allowed))}"
            return str(value), None
        return str(value), None
    except (ValueError, TypeError):
        return None, f"'{value}' is not a valid {ctype}"


def cast_row(data: dict, table: AppTable, strict: bool) -> dict:
    out: dict[str, Any] = {}
    errors: list[str] = []
    for col in table.columns:
        name = col["name"]
        if name not in data:
            continue
        if col.get("is_calculated"):
            continue  # recomputed below / at import
        value, err = coerce_value(data[name], col)
        if err:
            if strict:
                errors.append(f"{col.get('label', name)}: {err}")
            else:
                value = data[name]
        out[name] = value
    if strict and errors:
        raise HTTPException(422, "; ".join(errors))
    return out


def compute_calculated(db: Session, the_app: App, table: AppTable, data: dict) -> dict:
    for col in table.columns:
        formula_text = col.get("formula")
        if not col.get("is_calculated") or not formula_text:
            continue
        by_letter = {}
        for c in table.columns:
            letter = c.get("letter")
            if letter:
                by_letter[letter] = data.get(c["name"])
        tables_ctx: dict[str, list[dict[str, Any]]] = {}
        for t in the_app.tables:
            recs = db.scalars(select(Record).where(
                Record.app_table_id == t.id).order_by(Record.id)).all()
            rows_ctx = []
            for idx, rec in enumerate(recs):
                bl = {c.get("letter"): rec.data.get(c["name"])
                      for c in t.columns if c.get("letter")}
                rows_ctx.append({"by_letter": bl, "excel_row": 1000 + idx})
            # include the row being computed for the current table
            if t.id == table.id:
                rows_ctx.append({"by_letter": by_letter, "excel_row": col.get("formula_base_row") or 2,
                                 "formulas_by_letter": {
                                     c.get("letter"): c.get("formula") for c in t.columns
                                     if c.get("letter") and c.get("is_calculated") and c.get("formula")}})
            tables_ctx[t.sheet_name] = rows_ctx
        ctx = {"by_letter": by_letter, "base_row": col.get("formula_base_row") or 2,
               "formulas_by_letter": {
                   c.get("letter"): c.get("formula") for c in table.columns
                   if c.get("letter") and c.get("is_calculated") and c.get("formula")},
               "current_table": table.sheet_name,
               "current_excel_row": col.get("formula_base_row") or 2, "tables": tables_ctx}
        data[col["name"]] = fx.first_scalar(fx.evaluate(formula_text, ctx))
    return data


def validate_pk_unique(db: Session, table: AppTable, data: dict, exclude_id: int | None = None):
    pk = pk_column(table)
    if not pk:
        return
    val = data.get(pk["name"])
    if val is None or val == "":
        raise HTTPException(422, f"{pk.get('label', pk['name'])} is required")
    for rec in db.scalars(select(Record).where(Record.app_table_id == table.id)).all():
        if exclude_id is not None and rec.id == exclude_id:
            continue
        if str(rec.data.get(pk["name"])) == str(val):
            raise HTTPException(409, f"A record with {pk['name']} = {val} already exists")


# --------------------------------------------------------------------------- #
# Parse & create
# --------------------------------------------------------------------------- #
ALLOWED_EXT = (".xlsx", ".xlsm", ".xls", ".xlsb", ".ods", ".csv")
MAX_UPLOAD_MB = int(os.environ.get("MAX_UPLOAD_MB", "100"))
MAX_UNCOMPRESSED_MB = int(os.environ.get("MAX_UNCOMPRESSED_MB", "500"))


def _check_upload_size(data: bytes, filename: str) -> None:
    """Guardrails (C7): reject oversized uploads and zip-bomb workbooks
    before the parser touches them."""
    if len(data) > MAX_UPLOAD_MB * 1024 * 1024:
        raise HTTPException(413, f"File is larger than the {MAX_UPLOAD_MB} MB upload limit")
    if filename.lower().endswith((".xlsx", ".xlsm", ".xlsb", ".ods")):
        try:
            with zipfile.ZipFile(io.BytesIO(data)) as zf:
                total = sum(info.file_size for info in zf.infolist())
        except Exception:
            return  # parser will surface a readable error below
        if total > MAX_UNCOMPRESSED_MB * 1024 * 1024:
            raise HTTPException(413, f"Workbook expands beyond the {MAX_UNCOMPRESSED_MB} MB safety limit")


def _process_parse(db: Session, user: User, data: bytes, filename: str) -> dict:
    try:
        parsed = parse_workbook(data, filename)
    except Exception as exc:  # corrupt / unsupported workbook
        raise HTTPException(400, f"Could not read this file: {exc}")
    draft = DraftParse(owner_id=user.id, filename=filename,
                       schema=parsed, rows={s["table_name"]: s["rows"] for s in parsed["sheets"]})
    db.add(draft)
    db.commit()
    db.refresh(draft)
    sheets = []
    for s in parsed["sheets"]:
        sheets.append({**{k: v for k, v in s.items() if k != "rows"},
                       "preview_rows": s["rows"][:20]})
    return {"draft_id": draft.id, "filename": parsed["filename"],
            "macro_detected": parsed["macro_detected"], "macros": parsed["macros"],
            "sheets": sheets, "relationships": parsed["relationships"],
            "split_proposals": parsed.get("split_proposals", []),
            "warnings": parsed.get("warnings", [])}


_parse_jobs: dict[str, dict] = {}
_parse_executor = ThreadPoolExecutor(max_workers=2)


def _run_parse_job(job_id: str, user_id: int, data: bytes, filename: str) -> None:
    job = _parse_jobs.get(job_id)
    if job is None:
        return
    job["status"] = "running"
    db = SessionLocal()
    try:
        user = db.get(User, user_id)
        result = _process_parse(db, user, data, filename)
        job.update(status="done", result=result, error=None)
    except Exception as exc:
        db.rollback()
        job.update(status="error", error=f"{type(exc).__name__}: {exc}"[:500])
    finally:
        db.close()


def _enqueue_parse(user: User, data: bytes, filename: str) -> str:
    now = time.time()
    for jid in [j for j, job in _parse_jobs.items()
                if job["status"] in ("done", "error") and now - job.get("created", now) > 3600]:
        _parse_jobs.pop(jid, None)
    job_id = uuid.uuid4().hex
    _parse_jobs[job_id] = {"status": "queued", "user_id": user.id, "filename": filename,
                           "created": now, "result": None, "error": None}
    _parse_executor.submit(_run_parse_job, job_id, user.id, data, filename)
    return job_id


@app.post("/api/parse")
async def parse_upload(file: UploadFile = File(...), user: User = Depends(current_user),
                       db: Session = Depends(get_db)):
    if STANDALONE:
        raise HTTPException(403, "Creating new systems is disabled on this standalone system (Excel re-import sync still works).")
    if not file.filename or not file.filename.lower().endswith(ALLOWED_EXT):
        raise HTTPException(400, "Please upload an .xlsx, .xlsm, .xls, .xlsb, .ods or .csv file")
    data = await file.read()
    _check_upload_size(data, file.filename)
    return _process_parse(db, user, data, file.filename)


@app.post("/api/parse/jobs", status_code=202)
async def parse_job_upload(file: UploadFile = File(...), user: User = Depends(current_user)):
    if STANDALONE:
        raise HTTPException(403, "Creating new systems is disabled on this standalone system (Excel re-import sync still works).")
    if not file.filename or not file.filename.lower().endswith(ALLOWED_EXT):
        raise HTTPException(400, "Please upload an .xlsx, .xlsm, .xls, .xlsb, .ods or .csv file")
    data = await file.read()
    _check_upload_size(data, file.filename)
    job_id = _enqueue_parse(user, data, file.filename)
    return {"job_id": job_id, "status": "queued"}


@app.get("/api/parse/jobs/{job_id}")
def parse_job_status(job_id: str, user: User = Depends(current_user)):
    job = _parse_jobs.get(job_id)
    if not job or job["user_id"] != user.id:
        raise HTTPException(404, "Parse job not found")
    return {"job_id": job_id, "status": job["status"], "error": job.get("error"),
            "result": job.get("result")}


@app.post("/api/apps/from-draft")
def create_from_draft(body: dict, user: User = Depends(current_user), db: Session = Depends(get_db)):
    if STANDALONE:
        raise HTTPException(403, "Creating new systems is disabled on this standalone system.")
    draft = db.get(DraftParse, body.get("draft_id", ""))
    if not draft or draft.owner_id != user.id:
        raise HTTPException(404, "Draft not found or expired — please upload again")
    name = (body.get("app_name") or "").strip() or draft.filename.rsplit(".", 1)[0]
    schema = draft.schema
    final_sheets = body.get("sheets") or []
    final_rels = body.get("relationships") or []
    def _sheet_included(s) -> bool:
        ov = s.get("classification_override")
        if ov == "ignore":
            return False
        if ov:
            return True
        return bool(s.get("suggested_include", True))

    included_tables = {s.get("table_name") for s in final_sheets if _sheet_included(s)}
    if not included_tables:
        raise HTTPException(400, "Select at least one sheet to create the system from")

    # Apply accepted split proposals (C5): extract a repeated entity group
    # (key + functionally-determined descriptors) into its own table.
    rows_by_table: dict[str, list[dict]] = {
        tname: [dict(r) for r in (draft.rows.get(tname) or [])] for tname in included_tables
    }
    for prop in body.get("split_proposals") or []:
        src_name = prop.get("source_table")
        key_name = prop.get("key_column")
        descs = prop.get("descriptor_columns") or []
        src_sheet = next((s for s in final_sheets if s.get("table_name") == src_name), None)
        if not src_sheet or src_name not in included_tables or not key_name or not descs:
            continue
        src_cols = {c["name"]: c for c in (src_sheet.get("columns") or [])}
        if key_name not in src_cols or any(d not in src_cols for d in descs):
            continue
        entity_rows: list[dict] = []
        seen_keys: set[str] = set()
        for r in rows_by_table.get(src_name, []):
            kv = r.get(key_name)
            if kv is None or str(kv) in seen_keys:
                continue
            seen_keys.add(str(kv))
            entity_rows.append({key_name: kv, **{d: r.get(d) for d in descs}})
        for r in rows_by_table.get(src_name, []):
            for d in descs:
                r.pop(d, None)
        src_sheet["columns"] = [c for c in src_sheet["columns"] if c["name"] not in descs]
        entity_table = prop.get("entity_table") or slugify(key_name)
        base_et, n_et = entity_table, 2
        while entity_table in included_tables or entity_table in rows_by_table:
            entity_table = f"{base_et}_{n_et}"
            n_et += 1
        entity_cols = []
        for cname in [key_name, *descs]:
            cc = dict(src_cols[cname])
            cc["is_pk"] = cname == key_name
            entity_cols.append(cc)
        final_sheets.append({
            "sheet_name": src_sheet.get("sheet_name", src_name),
            "table_name": entity_table, "columns": entity_cols,
            "suggested_include": True,
        })
        included_tables.add(entity_table)
        rows_by_table[entity_table] = entity_rows
        final_rels.append({
            "from_table": src_name, "from_column": key_name,
            "to_table": entity_table, "to_column": key_name,
            "reason": "Split proposal accepted in Review", "score": 1.0,
        })

    # C6: per-column choice "use Excel values (static)" for columns whose
    # evaluator results mismatch Excel's cached values. Values come from the
    # trusted draft schema (aligned lists), never from the client payload.
    static_columns = body.get("static_columns") or {}
    if isinstance(static_columns, dict) and static_columns:
        schema_sheets = {s.get("table_name"): s for s in (schema.get("sheets") or [])}
        for s in final_sheets:
            tname = s.get("table_name")
            wanted = set(static_columns.get(tname) or [])
            if not wanted or tname not in included_tables:
                continue
            ev_map = (schema_sheets.get(tname) or {}).get("excel_values") or {}
            table_rows = rows_by_table.get(tname) or []
            for col in s.get("columns") or []:
                cname = col.get("name")
                if cname not in wanted or cname not in ev_map:
                    continue
                aligned = ev_map[cname]
                for i, r in enumerate(table_rows):
                    if i < len(aligned) and aligned[i] is not None:
                        r[cname] = aligned[i]
                col["is_calculated"] = False
                col["formula"] = None
                col["formula_status"] = None

    the_app = App(owner_id=user.id, name=name, source_filename=draft.filename,
                  macro_detected=bool(schema.get("macro_detected")),
                  schema_version=int(schema.get("schema_version") or 2))
    db.add(the_app)
    db.flush()
    db.add(AppMember(app_id=the_app.id, user_id=user.id, role="owner"))

    tables_by_name: dict[str, AppTable] = {}
    for s in final_sheets:
        if s.get("table_name") not in included_tables:
            continue
        rels = [r for r in final_rels if r.get("from_table") == s["table_name"]]
        t = AppTable(app_id=the_app.id, sheet_name=s.get("sheet_name", s["table_name"]),
                     table_name=s["table_name"], columns=s.get("columns") or [],
                     relationships=rels)
        db.add(t)
        db.flush()
        tables_by_name[t.table_name] = t

    for tname, t in tables_by_name.items():
        for raw in (rows_by_table.get(tname) or []):
            data = cast_row(dict(raw), t, strict=False)
            # keep formula-evaluated values from import; cast_row skips calculated cols,
            # so merge them back from the parsed row
            for col in t.columns:
                if col.get("is_calculated") and col["name"] in raw:
                    v, err = coerce_value(raw[col["name"]], col) if col.get("type") != "number" else (raw[col["name"]], None)
                    data[col["name"]] = raw[col["name"]] if err else v
            db.add(Record(app_table_id=t.id, data=data))
    db.commit()
    db.refresh(the_app)
    return serialize_app(db, the_app)


# --------------------------------------------------------------------------- #
# Apps & members
# --------------------------------------------------------------------------- #
@app.get("/api/apps")
def list_apps(user: User = Depends(current_user), db: Session = Depends(get_db)):
    owned = db.scalars(select(App).where(App.owner_id == user.id).order_by(App.id.desc())).all()
    member_rows = db.scalars(select(AppMember).where(AppMember.user_id == user.id)).all()
    out = [serialize_app(db, a, "owner") for a in owned]
    seen = {a.id for a in owned}
    for m in member_rows:
        if m.app_id in seen:
            continue
        a = db.get(App, m.app_id)
        if a:
            out.append(serialize_app(db, a, m.role))
            seen.add(a.id)
    return out


@app.get("/api/apps/{app_id}")
def get_app(app_id: int, user: User = Depends(current_user), db: Session = Depends(get_db)):
    the_app, role = get_access(db, user, app_id)
    return serialize_app(db, the_app, role)


@app.delete("/api/apps/{app_id}")
def delete_app(app_id: int, user: User = Depends(current_user), db: Session = Depends(get_db)):
    the_app, role = get_access(db, user, app_id, "owner")
    db.delete(the_app)
    db.commit()
    return {"ok": True}


@app.post("/api/apps/{app_id}/export-standalone")
def export_standalone(app_id: int, user: User = Depends(current_user),
                      db: Session = Depends(get_db)):
    """Download this system as an independent standalone ZIP (owner only)."""
    the_app, _role = get_access(db, user, app_id, "owner")
    try:
        data_bytes, filename = export_app_zip(db, the_app, user)
    except Exception as exc:
        raise HTTPException(500, f"Export failed: {exc}")
    return Response(data_bytes, media_type="application/zip",
                    headers={"Content-Disposition": f'attachment; filename="{filename}"'})


@app.get("/api/apps/{app_id}/members")
def list_members(app_id: int, user: User = Depends(current_user), db: Session = Depends(get_db)):
    the_app, _ = get_access(db, user, app_id)
    out = []
    for m in the_app.members:
        u = db.get(User, m.user_id)
        out.append({"id": m.id, "user_id": m.user_id, "role": m.role,
                    "name": u.name if u else "?", "email": u.email if u else "?"})
    return out


@app.post("/api/apps/{app_id}/members")
def add_member(app_id: int, body: dict, user: User = Depends(current_user),
               db: Session = Depends(get_db)):
    get_access(db, user, app_id, "admin")
    email = (body.get("email") or "").strip().lower()
    role = body.get("role") if body.get("role") in ("admin", "editor", "viewer") else "viewer"
    target = db.scalar(select(User).where(User.email == email))
    if not target:
        # Admins may provision a brand-new account (needed in standalone mode,
        # where self-registration is disabled) by supplying a password.
        supplied_pw = body.get("password") or ""
        if email and len(supplied_pw) >= 6:
            target = User(name=(body.get("name") or email.split("@")[0]).strip(),
                          email=email, hashed_password=hash_password(supplied_pw))
            db.add(target)
            db.flush()
        else:
            raise HTTPException(404, "No registered user with that email yet — ask them to sign up first, or supply a password to create their account")
    existing = db.scalar(select(AppMember).where(
        AppMember.app_id == app_id, AppMember.user_id == target.id))
    if existing and existing.role == "owner":
        raise HTTPException(400, "That user is the owner")
    if existing:
        existing.role = role
    else:
        db.add(AppMember(app_id=app_id, user_id=target.id, role=role))
    db.commit()
    return list_members(app_id, user, db)


# --------------------------------------------------------------------------- #
# Records (generic CRUD over any generated table)
# --------------------------------------------------------------------------- #
def sort_key(v: Any):
    if v is None:
        return (2, "")
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return (0, float(v))
    return (1, str(v).lower())


@app.get("/api/apps/{app_id}/tables/{table_name}/records")
def list_records(app_id: int, table_name: str, user: User = Depends(current_user),
                 db: Session = Depends(get_db), search: str = "", page: int = 1,
                 page_size: int = Query(25, le=200), sort: str | None = None,
                 order: str = "asc"):
    the_app, _ = get_access(db, user, app_id)
    t = get_table(db, the_app, table_name)
    recs = db.scalars(select(Record).where(Record.app_table_id == t.id).order_by(Record.id)).all()
    if search:
        q = search.lower()
        recs = [r for r in recs if any(q in str(v).lower() for v in (r.data or {}).values() if v is not None)]
    if sort and any(c["name"] == sort for c in t.columns):
        recs.sort(key=lambda r: sort_key(r.data.get(sort)), reverse=(order == "desc"))
    total = len(recs)
    start = max(0, (page - 1) * page_size)
    page_recs = recs[start:start + page_size]
    return {"records": [{"id": r.id, "data": r.data} for r in page_recs],
            "total": total, "page": page, "page_size": page_size}


@app.post("/api/apps/{app_id}/tables/{table_name}/records")
def create_record(app_id: int, table_name: str, body: dict, user: User = Depends(current_user),
                  db: Session = Depends(get_db)):
    the_app, _ = get_access(db, user, app_id, "editor")
    t = get_table(db, the_app, table_name)
    data = cast_row(body.get("data") or {}, t, strict=True)
    validate_pk_unique(db, t, data)
    data = compute_calculated(db, the_app, t, data)
    rec = Record(app_table_id=t.id, data=data)
    db.add(rec)
    db.commit()
    db.refresh(rec)
    return {"id": rec.id, "data": rec.data}


@app.get("/api/apps/{app_id}/tables/{table_name}/records/{record_id}")
def get_record(app_id: int, table_name: str, record_id: int,
               user: User = Depends(current_user), db: Session = Depends(get_db)):
    the_app, _ = get_access(db, user, app_id)
    t = get_table(db, the_app, table_name)
    rec = db.get(Record, record_id)
    if not rec or rec.app_table_id != t.id:
        raise HTTPException(404, "Record not found")
    return {"id": rec.id, "data": rec.data}


@app.patch("/api/apps/{app_id}/tables/{table_name}/records/{record_id}")
def update_record(app_id: int, table_name: str, record_id: int, body: dict,
                  user: User = Depends(current_user), db: Session = Depends(get_db)):
    the_app, _ = get_access(db, user, app_id, "editor")
    t = get_table(db, the_app, table_name)
    rec = db.get(Record, record_id)
    if not rec or rec.app_table_id != t.id:
        raise HTTPException(404, "Record not found")
    merged = {**(rec.data or {}), **(body.get("data") or {})}
    data = cast_row(merged, t, strict=True)
    # preserve calculated values before recompute (cast_row drops them)
    for col in t.columns:
        if col.get("is_calculated") and col["name"] in merged:
            data[col["name"]] = merged[col["name"]]
    validate_pk_unique(db, t, data, exclude_id=rec.id)
    data = compute_calculated(db, the_app, t, data)
    rec.data = data
    db.commit()
    db.refresh(rec)
    return {"id": rec.id, "data": rec.data}


@app.delete("/api/apps/{app_id}/tables/{table_name}/records/{record_id}")
def delete_record(app_id: int, table_name: str, record_id: int,
                  user: User = Depends(current_user), db: Session = Depends(get_db)):
    the_app, _ = get_access(db, user, app_id, "editor")
    t = get_table(db, the_app, table_name)
    rec = db.get(Record, record_id)
    if not rec or rec.app_table_id != t.id:
        raise HTTPException(404, "Record not found")
    db.delete(rec)
    db.commit()
    return {"ok": True}


# --------------------------------------------------------------------------- #
# Export, dashboard, re-import
# --------------------------------------------------------------------------- #
@app.get("/api/apps/{app_id}/tables/{table_name}/export")
def export_records(app_id: int, table_name: str, format: str = "csv",
                   user: User = Depends(current_user), db: Session = Depends(get_db)):
    the_app, _ = get_access(db, user, app_id)
    t = get_table(db, the_app, table_name)
    recs = db.scalars(select(Record).where(Record.app_table_id == t.id).order_by(Record.id)).all()
    headers = [c.get("label") or c["name"] for c in t.columns]
    names = [c["name"] for c in t.columns]
    if format == "xlsx":
        wb = Workbook()
        ws = wb.active
        ws.title = t.table_name[:31]
        ws.append(headers)
        for r in recs:
            ws.append([(r.data or {}).get(n) for n in names])
        buf = io.BytesIO()
        wb.save(buf)
        return Response(buf.getvalue(),
                        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        headers={"Content-Disposition": f'attachment; filename="{t.table_name}.xlsx"'})
    buf = io.StringIO()
    w = csv.writer(buf)
    w.writerow(headers)
    for r in recs:
        w.writerow([(r.data or {}).get(n) for n in names])
    return Response(buf.getvalue(), media_type="text/csv",
                    headers={"Content-Disposition": f'attachment; filename="{t.table_name}.csv"'})


def _pick_measure_column(table):
    """Choose the numeric column group charts should sum.

    Priority: already-aggregated "Sum of X" columns (summary/pivot sheets),
    then sales/revenue/amount/total-style measures, then the first numeric
    non-key column. IDs and calendar fields (Year/Month) are never measures.
    """
    numeric = [c for c in table.columns if c.get("type") in ("integer", "number")]
    if not numeric:
        return None

    def label_of(c):
        return (c.get("label") or c["name"]).lower()

    for c in numeric:
        if label_of(c).startswith("sum of"):
            return c
    for hint in ("sales", "revenue", "amount", "total", "profit", "value", "price"):
        for c in numeric:
            lname = label_of(c)
            if "year" in lname or "month" in lname or lname.endswith("_id") or lname == "id":
                continue
            if hint in lname:
                return c
    for c in numeric:
        if not c.get("is_pk"):
            return c
    return numeric[0]


@app.get("/api/apps/{app_id}/dashboard")
def dashboard(app_id: int, user: User = Depends(current_user), db: Session = Depends(get_db)):
    the_app, _ = get_access(db, user, app_id)
    out = []
    for t in the_app.tables:
        recs = db.scalars(select(Record).where(Record.app_table_id == t.id)).all()
        numeric_summaries = []
        group_counts = []
        measure = _pick_measure_column(t)
        for col in t.columns:
            vals = [r.data.get(col["name"]) for r in recs if r.data.get(col["name"]) is not None]
            if col["type"] in ("integer", "number") and vals:
                nums = [float(v) for v in vals if isinstance(v, (int, float))]
                if nums:
                    numeric_summaries.append({
                        "column": col["name"], "label": col.get("label") or col["name"],
                        "sum": sum(nums), "avg": sum(nums) / len(nums), "count": len(nums)})
            if col["type"] in ("enum", "text", "boolean") and vals and len(set(map(str, vals))) <= 25:
                # Sum the measure per group when the table has one (so a
                # summary sheet like "Top Sales Makers" charts Sum of Sales
                # per State, not 1-per-state row counts); otherwise count rows.
                groups: dict[str, float] = {}
                for r in recs:
                    gv = r.data.get(col["name"])
                    if gv is None:
                        continue
                    key = str(gv)
                    if measure is not None:
                        mv = r.data.get(measure["name"])
                        add = float(mv) if isinstance(mv, (int, float)) and not isinstance(mv, bool) else 0.0
                    else:
                        add = 1.0
                    groups[key] = groups.get(key, 0.0) + add
                group_counts.append({"column": col["name"],
                                      "label": col.get("label") or col["name"],
                                      "agg": "sum" if measure is not None else "count",
                                      "agg_label": (measure.get("label") or measure["name"]) if measure else None,
                                      "values": groups})
        out.append({"table_name": t.table_name, "sheet_name": t.sheet_name,
                    "row_count": len(recs), "numeric_summaries": numeric_summaries,
                    "group_counts": group_counts})
    return {"tables": out}


@app.post("/api/apps/{app_id}/reimport")
async def reimport(app_id: int, file: UploadFile = File(...),
                   user: User = Depends(current_user), db: Session = Depends(get_db)):
    the_app, _ = get_access(db, user, app_id, "editor")
    if not file.filename or not file.filename.lower().endswith(ALLOWED_EXT):
        raise HTTPException(400, "Please upload an .xlsx, .xlsm, .xls, .xlsb, .ods or .csv file")
    data_bytes = await file.read()
    _check_upload_size(data_bytes, file.filename)
    try:
        parsed = parse_workbook(data_bytes, file.filename)
    except Exception as exc:
        raise HTTPException(400, f"Could not read this file: {exc}")

    report = {"inserted": 0, "updated": 0, "sheets": []}
    tables_by_sheet = {t.sheet_name: t for t in the_app.tables}
    tables_by_name = {t.table_name: t for t in the_app.tables}

    for sheet in parsed["sheets"]:
        t = tables_by_name.get(sheet["table_name"]) or tables_by_sheet.get(sheet["sheet_name"])
        if not t:
            report["sheets"].append({"sheet": sheet["sheet_name"], "status": "skipped — no matching table"})
            continue
        pk = pk_column(t)
        existing = {}
        if pk:
            for rec in db.scalars(select(Record).where(Record.app_table_id == t.id)).all():
                existing[str(rec.data.get(pk["name"]))] = rec
        # map new headers -> existing columns (exact name, else same position)
        col_by_index = {i: c for i, c in enumerate(t.columns)}
        new_cols = sheet["columns"]
        inserted = updated = 0
        for raw in sheet["rows"]:
            mapped: dict[str, Any] = {}
            for idx, ncol in enumerate(new_cols):
                target = next((c for c in t.columns if c["name"] == ncol["name"]), None) \
                    or col_by_index.get(idx)
                if target and ncol["name"] in raw:
                    mapped[target["name"]] = raw[ncol["name"]]
            if pk and str(mapped.get(pk["name"])) in existing and mapped.get(pk["name"]) is not None:
                rec = existing[str(mapped[pk["name"]])]
                merged = {**(rec.data or {}), **mapped}
                rec.data = cast_row(merged, t, strict=False) | {
                    c["name"]: merged[c["name"]] for c in t.columns
                    if c.get("is_calculated") and c["name"] in merged}
                updated += 1
            else:
                data = cast_row(mapped, t, strict=False)
                for c in t.columns:
                    if c.get("is_calculated") and c["name"] in mapped:
                        data[c["name"]] = mapped[c["name"]]
                db.add(Record(app_table_id=t.id, data=data))
                inserted += 1
        db.commit()
        report["inserted"] += inserted
        report["updated"] += updated
        report["sheets"].append({"sheet": sheet["sheet_name"], "status": "ok",
                                  "inserted": inserted, "updated": updated})
    return report


# Serve the built frontend in production when present (dev uses Vite on :5173)
from pathlib import Path as _Path  # noqa: E402

_dist = _Path(__file__).resolve().parent.parent.parent / "frontend" / "dist"
if _dist.exists():
    from fastapi.staticfiles import StaticFiles  # noqa: E402
    app.mount("/", StaticFiles(directory=str(_dist), html=True), name="frontend")

