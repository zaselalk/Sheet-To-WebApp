"""Phase 0 corpus collector: download a curated set of real Excel files,
hash them, probe their structural features, and emit a manifest +
feature-coverage matrix. Binaries are a local test asset (git-ignored);
the manifest (corpus/manifest.json) is the committed artifact.

Usage:  python tools/collect_corpus.py [--skip-download]
"""
from __future__ import annotations

import hashlib
import json
import re
import shutil
import sys
import urllib.parse
import urllib.request
import zipfile
from collections import Counter
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "corpus" / "files"
MANIFEST = ROOT / "corpus" / "manifest.json"
MATRIX = ROOT / "corpus" / "FEATURE_MATRIX.md"
SEED_DIR = ROOT / "samples_internet"

UA = {"User-Agent": "excel-to-system-corpus-collector/0.1"}


def gh(repo: str, branch: str, filename: str) -> str:
    return (f"https://raw.githubusercontent.com/{repo}/{branch}/"
            + urllib.parse.quote(filename, safe="()"))


# --- curated selection: (original filename, domain, tags) -------------------
SAVIO = "SavioSal/datasets"
savio = [
    ("AdventureWorks Sales.xlsx", "erp-sales", "stress,large"),
    ("Auto Supply Chain Data.xlsx", "supply-chain", ""),
    ("Catalog Marketing.xlsx", "marketing", ""),
    ("Coupon Effectiveness.xlsx", "marketing", "analysis"),
    ("Drugstore Sales.xlsx", "sales", "small"),
    ("EcommerceTransactions.xls", "ecommerce", "legacy-format,stress"),
    ("FlooddataMasterListrev.xlsx", "government", "messy"),
    ("House Sales.xlsx", "real-estate", ""),
    ("Inventory Data.xlsx", "inventory", "stress"),
    ("Loan Classification.xlsx", "finance", "analysis"),
    ("Overhead Costs.xlsx", "finance", "small"),
    ("Procurement Analysis Sample.xlsx", "procurement", "stress,large,analysis"),
    ("Questionnaire Data.xlsx", "survey", "messy"),
    ("RELIANCE  NS.xlsx", "finance", "stocks"),
    ("Refunds.xlsx", "retail", ""),
    ("Sales and Marketing Sample.xlsx", "sales", "stress,large"),
    ("Sample - Superstore.xls", "sales", "legacy-format,classic"),
    ("Smoking Drinking.xlsx", "health", "stats"),
    ("SupermarketTransactions.xlsx", "retail", "large"),
    ("Supplier Quality Analysis Sample.xlsx", "manufacturing-qc", "analysis,report"),
    ("Supply chain logisitcs problem.xlsx", "supply-chain", "analysis"),
    ("ToyRevenues.xlsx", "sales", "small"),
    ("World_Bank_CO2.xlsx", "government", "large"),
    ("Baseball Salaries 2011.xlsx", "sports", "stats"),
]
DS = "RiteshSencha/DS-660-Business-Analytics-using-MS-Excel"
ds660 = [
    ("Beverage Sales.xlsx", "sales", "small"),
    ("Bicycle Inventory.xlsx", "inventory", "formulas"),
    ("Cell Phone Survey.xlsx", "survey", "messy"),
    ("Census Education Data.xlsx", "education", "government"),
    ("China Trade Data.xlsx", "trade", "government"),
    ("Colleges and Universities.xlsx", "education", ""),
    ("Computer Repair Times.xlsx", "operations", "analysis"),
    ("Credit Risk Data (660 Week 2).xlsx", "finance", "analysis,formulas"),
    ("EEO Employment Report.xlsx", "hr", "report"),
    ("Energy Production & Consumption.xlsx", "energy", ""),
    ("Firm Data (660 Week 2).xlsx", "finance", "stats"),
    ("Gasoline Prices.xlsx", "energy", "timeseries"),
    ("Home Market Value.xlsx", "real-estate", "stats"),
    ("Monthly Product Sales.xlsx", "sales", "timeseries"),
    ("Outsourcing Decision Model - Monte Carlo Simulation.xlsx", "finance", "formulas,simulation"),
    ("President's Inn Guest Database (660 Week 2).xlsx", "hospitality", "database,relationships"),
    ("Purchase Orders.xlsx", "procurement", "formulas,stats,charts"),
    ("Sales Transactions.xlsx", "sales", "database,formulas"),
    ("Sklenka Skis -Linear Optimization.xlsx", "operations", "formulas,optimization"),
    ("Store and Regional Sales Database (660 Week 2).xlsx", "sales", "database,pivot"),
    ("Tablet Computer Sales.xlsx", "sales", ""),
    ("Freshman College Data.xlsx", "education", "stats"),
]
COD = "codense/sample-excel-sheet"
codense = [
    ("codense-employee-sheet.xlsx", "hr", "large"),
    ("codense-product-sheet-1.xlsx", "inventory", "small"),
    ("codense-product-sheet-2.xlsx", "inventory", "small"),
    ("codense-product-sheet-3.xlsx", "inventory", "small"),
    ("codense-salary-sheet-1.xlsx", "hr-payroll", "small"),
    ("codense-sales-sheet-1.xlsx", "sales", "small"),
    ("codense-sales-sheet-2.xlsx", "sales", "large"),
]
AADI = "AadiZoneBoy/Excel_Projects"
aadi = [
    ("ASSIGNMENT 10 ........xlsx", "business-project", "unknown-structure"),
    ("ASSIGNMENT 13.xlsx", "business-project", "unknown-structure"),
    ("ASSIGNMENT 14... (1).xlsx", "business-project", "unknown-structure"),
    ("ASSIGNMENT 16,17.xlsx", "business-project", "formulas,charts,pivot"),
    ("assignment 12...xlsx", "business-project", "unknown-structure"),
]
other_new = [
    ("Macro-enabled_workbook1.xlsm", gh("Parikshit-Hooda/VBA-excel-examples", "main", "Macro-enabled_workbook1.xlsm"), "vba-macros", "macro,detect-only"),
    ("Macros_Project1.xlsm", gh("Muskantayal02/Excel-Macros-VBA-Automation-Projects", "main", "Macros_Project1.xlsm"), "vba-macros", "macro,detect-only"),
    ("Nvidia DCF.xlsx", gh("Michael-Mattsson/nvidia-dcf-analysis-excel", "main", "Nvidia DCF.xlsx"), "finance", "dcf-model,formulas"),
    ("Goal-Seek-Example.xlsb", gh("andrewcharlesmoss/excel-files", "master", "Goal-Seek-Example.xlsb"), "analysis", "xlsb-format,goal-seek,formulas"),
    ("personal-finance-tracker.ods", gh("bjanderson/personal-finance-tracker", "master", "personal-finance-tracker.ods"), "personal-finance", "ods-format,macro-app"),
]

ENTRIES: list[dict] = []
for name, dom, tags in savio:
    ENTRIES.append({"original_name": name, "url": gh(SAVIO, "master", name), "domain": dom, "tags": [t for t in tags.split(",") if t]})
for name, dom, tags in ds660:
    ENTRIES.append({"original_name": name, "url": gh(DS, "main", name), "domain": dom, "tags": [t for t in tags.split(",") if t]})
for name, dom, tags in codense:
    ENTRIES.append({"original_name": name, "url": gh(COD, "main", name), "domain": dom, "tags": [t for t in tags.split(",") if t]})
for name, dom, tags in aadi:
    ENTRIES.append({"original_name": name, "url": gh(AADI, "main", name), "domain": dom, "tags": [t for t in tags.split(",") if t]})
for name, url, dom, tags in other_new:
    ENTRIES.append({"original_name": name, "url": url, "domain": dom, "tags": [t for t in tags.split(",") if t]})

# carry over the 14 already-downloaded seed files from samples_internet/
SEED_MANIFEST = SEED_DIR / "manifest.json"
seed_entries = {}
if SEED_MANIFEST.exists():
    for m in json.loads(SEED_MANIFEST.read_text(encoding="utf-8")):
        seed_entries[m["url"]] = m
for e in ENTRIES:
    if e["url"] in seed_entries:
        e["seed_local"] = seed_entries[e["url"]]["file"]
# seed files whose repos are not in ENTRIES above (pjfanning, Laura, excel.tv, dashboard)
KNOWN_URLS = {e["url"] for e in ENTRIES}
for url, m in seed_entries.items():
    if url not in KNOWN_URLS:
        ENTRIES.append({"original_name": Path(m["file"]).name, "url": url,
                        "domain": "seed-downloads", "tags": ["seed"],
                        "seed_local": m["file"]})


def slug(name: str) -> str:
    s = re.sub(r"[^A-Za-z0-9]+", "_", Path(name).stem).strip("_").lower()
    return s or "file"


FUNC_RE = re.compile(r"\b([A-Z][A-Z0-9_.]*)\s*\(")
SCAN_ROWS = 3000


def probe(path: Path) -> dict:
    ext = path.suffix.lower()
    info: dict = {"format": ext.lstrip("."), "macro_parts": []}
    data = path.read_bytes()[:8192]
    if ext in (".xlsx", ".xlsm", ".xlsb", ".ods"):
        if data[:2] != b"PK":
            info["probe_status"] = "error"
            info["probe_error"] = "not a zip package"
            return info
        if ext in (".xlsm",):
            try:
                with zipfile.ZipFile(path) as zf:
                    info["macro_parts"] = [n for n in zf.namelist() if "vbaProject" in n]
            except Exception:
                pass
    if ext == ".xls":
        info["probe_status"] = "unsupported-format"
        info["probe_error"] = "legacy BIFF .xls (openpyxl cannot read)"
        return info
    if ext not in (".xlsx", ".xlsm"):
        info["probe_status"] = "unsupported-format"
        info["probe_error"] = f"openpyxl cannot read {ext}"
        return info
    try:
        from openpyxl import load_workbook
        wb = load_workbook(path, data_only=False)
    except Exception as exc:
        info["probe_status"] = "error"
        info["probe_error"] = f"{type(exc).__name__}: {exc}"[:300]
        return info
    info["probe_status"] = "ok"
    try:
        info["defined_names"] = len(list(wb.defined_names.values()))
    except Exception:
        info["defined_names"] = 0
    try:
        info["external_links"] = len(getattr(wb, "_external_links", []) or [])
    except Exception:
        info["external_links"] = 0
    sheets = []
    functions: Counter = Counter()
    total_formulas = 0
    for ws in wb.worksheets:
        try:
            tables = list(ws.tables.keys())
        except Exception:
            tables = []
        try:
            n_valid = len(list(ws.data_validations.dataValidation))
        except Exception:
            n_valid = 0
        hidden_cols = sum(1 for d in ws.column_dimensions.values() if getattr(d, "hidden", False))
        formula_count = 0
        max_scan = min(ws.max_row or 0, SCAN_ROWS)
        if max_scan:
            for row in ws.iter_rows(min_row=1, max_row=max_scan, values_only=True):
                for v in row:
                    if isinstance(v, str) and v.startswith("="):
                        formula_count += 1
                        functions.update(FUNC_RE.findall(v.upper()))
        total_formulas += formula_count
        sheets.append({
            "sheet_name": ws.title, "state": ws.sheet_state,
            "max_row": ws.max_row, "max_col": ws.max_column,
            "tables": tables, "validations": n_valid,
            "charts": len(getattr(ws, "_charts", []) or []),
            "merged": len(list(ws.merged_cells.ranges)),
            "hidden_cols": hidden_cols,
            "formulas_scanned": formula_count,
            "scan_limited": (ws.max_row or 0) > SCAN_ROWS,
        })
    info["sheets"] = sheets
    info["formulas_scanned_total"] = total_formulas
    info["functions_sampled"] = dict(functions.most_common(40))
    return info


def sha256(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def main() -> int:
    OUT.mkdir(parents=True, exist_ok=True)
    MANIFEST.parent.mkdir(parents=True, exist_ok=True)
    existing = {}
    if MANIFEST.exists():
        try:
            for m in json.loads(MANIFEST.read_text(encoding="utf-8")):
                existing[m["file"]] = m
        except Exception:
            pass
    skip_download = "--skip-download" in sys.argv
    manifest = []
    used_names: set[str] = set()
    for i, e in enumerate(ENTRIES, start=1):
        ext = Path(e["original_name"]).suffix.lower()
        local_name = f"{i:02d}_{slug(e['original_name'])}{ext}"
        base, n = local_name, 2
        while local_name in used_names:
            local_name = f"{Path(base).stem}_{n}{ext}"
            n += 1
        used_names.add(local_name)
        dest = OUT / local_name
        status = "ok"
        if dest.exists() and dest.stat().st_size > 0:
            status = "cached"
        elif e.get("seed_local") and (SEED_DIR / e["seed_local"]).exists():
            shutil.copy2(SEED_DIR / e["seed_local"], dest)
            status = "copied-from-samples_internet"
        elif skip_download:
            status = "skipped"
        else:
            try:
                req = urllib.request.Request(e["url"], headers=UA)
                with urllib.request.urlopen(req, timeout=180) as r:
                    payload = r.read()
                if not payload:
                    raise ValueError("empty download")
                dest.write_bytes(payload)
                status = "downloaded"
            except Exception as exc:
                status = f"error: {exc}"
                print(f"ERR  {e['original_name']}: {exc}")
                manifest.append({**e, "file": local_name, "status": status,
                                 "size_bytes": 0, "sha256": None, "probe": {"probe_status": "download-error"}})
                continue
        size = dest.stat().st_size
        print(f"{status:28s} {local_name} ({size // 1024} KB)")
        prev = existing.get(local_name)
        if prev and prev.get("sha256") and size == prev.get("size_bytes"):
            probe_info = prev.get("probe") or probe(dest)
            digest = prev["sha256"]
        else:
            digest = sha256(dest)
            probe_info = probe(dest)
        manifest.append({
            "file": local_name, "original_name": e["original_name"],
            "source_url": e["url"], "domain": e["domain"], "tags": e["tags"],
            "status": status, "size_bytes": size, "sha256": digest,
            "format": ext.lstrip("."), "probe": probe_info,
        })

    MANIFEST.write_text(json.dumps(manifest, indent=2, ensure_ascii=False), encoding="utf-8")
    write_matrix(manifest)
    ok = sum(1 for m in manifest if m["status"] != "skipped" and m["size_bytes"] > 0)
    print(f"\nmanifest: {len(manifest)} entries ({ok} with files) -> {MANIFEST}")
    print(f"coverage matrix -> {MATRIX}")
    return 0


TARGETS = {
    "files_total_min": 60,
    "format_xlsx_min": 40,
    "format_xls_min": 2,
    "format_xlsb_min": 1,
    "format_ods_min": 1,
    "format_xlsm_min": 2,
    "sheets_with_validations_min": 8,
    "sheets_with_excel_tables_min": 3,
    "sheets_with_charts_min": 5,
    "sheets_with_merged_min": 5,
    "files_with_defined_names_min": 5,
    "files_with_macros_min": 2,
    "stress_tag_min": 5,
}


def write_matrix(manifest: list[dict]) -> None:
    have = [m for m in manifest if m.get("size_bytes", 0) > 0]
    by_format = Counter(m["format"] for m in have)
    by_domain = Counter(m["domain"] for m in have)
    tag_counts = Counter(t for m in have for t in m.get("tags", []))
    sheets = [s for m in have for s in (m.get("probe") or {}).get("sheets", [])]
    funcs: Counter = Counter()
    for m in have:
        funcs.update((m.get("probe") or {}).get("functions_sampled") or {})
    metrics = {
        "files_total_min": len(have),
        "format_xlsx_min": by_format.get("xlsx", 0),
        "format_xls_min": by_format.get("xls", 0),
        "format_xlsb_min": by_format.get("xlsb", 0),
        "format_ods_min": by_format.get("ods", 0),
        "format_xlsm_min": by_format.get("xlsm", 0),
        "sheets_with_validations_min": sum(1 for s in sheets if s["validations"] > 0),
        "sheets_with_excel_tables_min": sum(1 for s in sheets if s["tables"]),
        "sheets_with_charts_min": sum(1 for s in sheets if s["charts"] > 0),
        "sheets_with_merged_min": sum(1 for s in sheets if s["merged"] > 0),
        "files_with_defined_names_min": sum(1 for m in have if (m.get("probe") or {}).get("defined_names")),
        "files_with_macros_min": sum(1 for m in have if (m.get("probe") or {}).get("macro_parts")),
        "stress_tag_min": tag_counts.get("stress", 0),
    }
    lines = [
        "# Corpus feature-coverage matrix\n",
        f"Generated by `tools/collect_corpus.py` from {len(manifest)} manifest entries "
        f"({len(have)} files present, {sum(m['size_bytes'] for m in have) // (1024 * 1024)} MB).\n",
        "## Targets vs actual\n",
        "| Target | Required | Actual | Met |", "|---|---:|---:|---|",
    ]
    for key, req in TARGETS.items():
        actual = metrics[key]
        lines.append(f"| {key.removesuffix('_min')} | {req} | {actual} | {'✅' if actual >= req else '❌ gap'} |")
    lines += ["\n## Format", "| Format | Files |", "|---|---:|"]
    for k, v in by_format.most_common():
        lines.append(f"| {k} | {v} |")
    lines += ["\n## Domain", "| Domain | Files |", "|---|---:|"]
    for k, v in by_domain.most_common():
        lines.append(f"| {k} | {v} |")
    lines += ["\n## Tags", "| Tag | Files |", "|---|---:|"]
    for k, v in tag_counts.most_common():
        lines.append(f"| {k} | {v} |")
    lines += ["\n## Detected structure (probe)", "| Feature | Sheets/files |", "|---|---:|",
              f"| Sheets with data validations | {metrics['sheets_with_validations_min']} |",
              f"| Sheets with Excel Tables | {metrics['sheets_with_excel_tables_min']} |",
              f"| Sheets with charts | {metrics['sheets_with_charts_min']} |",
              f"| Sheets with merged cells | {metrics['sheets_with_merged_min']} |",
              f"| Sheets hidden | {sum(1 for s in sheets if s['state'] != 'visible')} |",
              f"| Sheets with hidden columns | {sum(1 for s in sheets if s['hidden_cols'] > 0)} |",
              f"| Files with external links | {sum(1 for m in have if (m.get('probe') or {}).get('external_links'))} |",
              f"| Files with macro parts | {metrics['files_with_macros_min']} |",
              f"| Files probe-ok (openpyxl) | {sum(1 for m in have if (m.get('probe') or {}).get('probe_status') == 'ok')} |",
              f"| Files probe-unsupported-format | {sum(1 for m in have if (m.get('probe') or {}).get('probe_status') == 'unsupported-format')} |",
              f"| Files probe-error | {sum(1 for m in have if (m.get('probe') or {}).get('probe_status') == 'error')} |"]
    lines += ["\n## Excel functions seen (sampled, first 3,000 rows/sheet)", "| Function | Occurrences |", "|---|---:|"]
    for k, v in funcs.most_common(50):
        lines.append(f"| {k} | {v} |")
    lines.append("")
    MATRIX.write_text("\n".join(lines), encoding="utf-8")


if __name__ == "__main__":
    raise SystemExit(main())
