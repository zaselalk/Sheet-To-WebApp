"""Phase 0 benchmark harness.

Runs the real converter (backend/app/excel_engine.parse_workbook) over every
file in corpus/files (see corpus/manifest.json), scores:
  * parse success / time / row & formula counts
  * formula agreement: our evaluated values vs Excel's own cached values
    (sampled, deterministic first-N formula cells per file)
  * golden-set accuracy vs corpus/annotations.json (header rows, sheet
    inclusion suggestions)
Each file runs in a subprocess worker so one crash/hang can't kill the run.

Usage:
  python tools/benchmark.py [--sample 2000] [--only SUBSTR] [--timeout 600]
Outputs: corpus/BASELINE_REPORT.md, corpus/benchmark_results.json
"""
from __future__ import annotations

import argparse
import json
import re
import subprocess
import sys
import time
import traceback
from collections import Counter
from datetime import date, datetime
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
FUNC_RE = re.compile(r"\b([A-Z][A-Z0-9_.]*)\s*\(")


# --------------------------------------------------------------------------- #
# Worker (one file)
# --------------------------------------------------------------------------- #
def _norm(v):
    if isinstance(v, datetime):
        return v.date().isoformat() if v.time() == datetime.min.time() else v.isoformat()
    if isinstance(v, date):
        return v.isoformat()
    return v


def _compare(cached, evaluated) -> str:
    """match | mismatch | none_when_cached | no_oracle.

    no_oracle: Excel stored no cached value for the formula cell (common in
    generator-produced templates) — agreement can't be scored either way.
    """
    if isinstance(cached, str) and cached.startswith("#"):
        return "match" if evaluated is None else "mismatch"
    if cached is None:
        return "no_oracle"
    if evaluated is None or evaluated == "":
        return "none_when_cached"
    if isinstance(cached, bool) or isinstance(evaluated, bool):
        return "match" if cached == evaluated else "mismatch"
    if isinstance(cached, (int, float)) and isinstance(evaluated, (int, float)):
        tol = 1e-6 * max(1.0, abs(float(cached)))
        return "match" if abs(float(cached) - float(evaluated)) <= tol else "mismatch"
    return "match" if str(_norm(cached)).strip() == str(_norm(evaluated)).strip() else "mismatch"


def worker(path: Path, sample_limit: int) -> dict:
    sys.path.insert(0, str(ROOT / "backend"))
    from openpyxl import load_workbook
    from openpyxl.utils import column_index_from_string, get_column_letter

    from app.excel_engine import _is_footnote_row, _is_formula, _is_repeated_header, _is_section_header, _is_totals_row, parse_workbook

    t0 = time.time()
    result: dict = {"file": path.name, "format": path.suffix.lower().lstrip(".")}
    try:
        parsed = parse_workbook(path.read_bytes(), path.name)
    except Exception as exc:
        result.update(status="error", error=f"{type(exc).__name__}: {exc}"[:300],
                      seconds=round(time.time() - t0, 2),
                      expected_unsupported=path.suffix.lower() not in (".xlsx", ".xlsm", ".csv"))
        return result
    result["seconds"] = round(time.time() - t0, 2)
    result["status"] = "ok"
    result["macro_detected"] = parsed["macro_detected"]
    sheets = []
    segments_by_sheet: dict[str, list[dict]] = {}
    for s in parsed["sheets"]:
        segments_by_sheet.setdefault(s["sheet_name"], []).append(s)
        sheets.append({
            "sheet_name": s["sheet_name"], "classification": s.get("classification", "data"),
            "segment_index": s.get("segment_index", 1), "range": s.get("range"),
            "hidden_columns": sum(1 for c in s["columns"] if c.get("hidden")),
            "header_row": s["header_row"],
            "row_count": s["row_count"], "columns_count": len(s["columns"]),
            "suggested_include": s["suggested_include"],
            "calc_columns": sum(1 for c in s["columns"] if c["is_calculated"]),
            "fallback_columns": sum(1 for c in s["columns"] if c.get("formula_status") == "cached_fallback"),
            "unsupported_columns": sum(1 for c in s["columns"] if c.get("formula_status") == "unsupported"),
            "enum_columns": sum(1 for c in s["columns"] if c["type"] == "enum"),
            "types": dict(Counter(c["type"] for c in s["columns"])),
        })
    result["sheets"] = sheets
    result["total_rows"] = sum(s["row_count"] for s in sheets)
    result["relationships"] = len(parsed["relationships"])
    result["relationship_list"] = [
        {"from_table": r["from_table"], "from_column": r["from_column"],
         "to_table": r["to_table"], "to_column": r["to_column"], "score": r.get("score")}
        for r in parsed["relationships"]]

    # ---- formula agreement vs Excel cached values -------------------------
    agreement = {"sampled": 0, "match": 0, "mismatch": 0, "none_when_cached": 0, "no_oracle": 0, "unmapped": 0}
    mismatch_funcs: Counter = Counter()
    examples = []
    formula_total_calc = sum(s["calc_columns"] for s in sheets)
    if formula_total_calc and path.suffix.lower() in (".xlsx", ".xlsm"):
        try:
            wb_f = load_workbook(path, data_only=False)
            wb_c = load_workbook(path, data_only=True)
        except Exception:
            wb_f = wb_c = None
        if wb_f is not None:
          for sheet_name, seg_list in segments_by_sheet.items():
            if sheet_name not in wb_f.sheetnames:
                continue
            ws = wb_f[sheet_name]
            wsc = wb_c[sheet_name]
            for psheet in seg_list:
                if agreement["sampled"] >= sample_limit:
                    break
                seg_m = re.match(r"([A-Z]+)(\d+):([A-Z]+)(\d+)", psheet.get("range") or "")
                if seg_m:
                    seg_c1 = column_index_from_string(seg_m.group(1))
                    seg_r1 = int(seg_m.group(2))
                    seg_c2 = column_index_from_string(seg_m.group(3))
                    seg_r2 = int(seg_m.group(4))
                else:
                    seg_c1, seg_r1, seg_c2, seg_r2 = 1, psheet["header_row"], ws.max_column or 0, ws.max_row or 0
                letter_to_col = {c.get("letter"): c["name"] for c in psheet["columns"] if c.get("letter")}
                # map excel_row -> parsed row dict, mirroring parser skip rules
                header_row = psheet["header_row"]
                n_cols = ws.max_column or 0
                row_map: dict[int, dict] = {}
                idx = 0
                prows = psheet["rows"]
                for r in range(header_row + 1, seg_r2 + 1):
                    values = [ws.cell(row=r, column=c).value for c in range(1, n_cols + 1)]
                    if all(v is None or (isinstance(v, str) and v.strip() == "") for v in values):
                        continue
                    if _is_totals_row(values, [_is_formula(v) for v in values]):
                        continue
                    dim = ws.row_dimensions.get(r) if hasattr(ws.row_dimensions, "get") else None
                    if dim and getattr(dim, "hidden", False):
                        continue
                    if idx >= 1 and _is_footnote_row(values, n_cols):
                        continue
                    _headers_lower = {c["name"].strip().lower() for c in psheet["columns"]}
                    if idx >= 1 and _is_repeated_header(values, _headers_lower, seg_c1, seg_c2):
                        continue
                    if idx >= 1 and _is_section_header(values, seg_c1, seg_c2):
                        continue
                    if idx < len(prows):
                        row_map[r] = prows[idx]
                    idx += 1
                cells = [c for c in ws._cells.values()
                         if isinstance(c.value, str) and c.value.startswith("=")
                         and seg_r1 <= c.row <= seg_r2 and seg_c1 <= c.column <= seg_c2]
                cells.sort(key=lambda c: (c.row, c.column))
                for cell in cells:
                    if agreement["sampled"] >= sample_limit:
                        break
                    col_name = letter_to_col.get(get_column_letter(cell.column))
                    prow = row_map.get(cell.row)
                    if col_name is None or prow is None:
                        agreement["unmapped"] += 1
                        continue
                    agreement["sampled"] += 1
                    cached = wsc.cell(row=cell.row, column=cell.column).value
                    evaluated = prow.get(col_name)
                    outcome = _compare(cached, evaluated)
                    agreement[outcome if outcome in agreement else "mismatch"] += 1
                    if outcome in ("mismatch", "none_when_cached"):
                        for fn in FUNC_RE.findall(cell.value.upper()):
                            mismatch_funcs[fn] += 1
                        if len(examples) < 5:
                            examples.append({"sheet": sheet_name, "cell": cell.coordinate,
                                             "formula": cell.value[:120],
                                             "cached": str(_norm(cached))[:60],
                                             "evaluated": str(_norm(evaluated))[:60]})
          wb_f.close()
          wb_c.close()
    result["agreement"] = agreement
    result["mismatch_functions"] = dict(mismatch_funcs.most_common(20))
    result["mismatch_examples"] = examples
    return result


# --------------------------------------------------------------------------- #
# Parent driver
# --------------------------------------------------------------------------- #
def golden_score(results_by_file: dict, annotations: dict) -> dict:
    header_ok = header_total = include_ok = include_total = 0
    rel_ok = rel_expected = rel_predicted = 0
    misses = []
    for fname, spec in annotations.items():
        if fname.startswith("_"):
            continue
        res = results_by_file.get(fname)
        parsed_sheets: dict[str, list[dict]] = {}
        if res and res.get("status") == "ok":
            for s in res.get("sheets", []):
                parsed_sheets.setdefault(s["sheet_name"], []).append(s)
        for sheet_name, exp in (spec.get("sheets") or {}).items():
            got_list = parsed_sheets.get(sheet_name, [])
            got = got_list[0] if got_list else None
            if "header_row" in exp:
                header_total += 1
                if any(g["header_row"] == exp["header_row"] for g in got_list):
                    header_ok += 1
                else:
                    misses.append(f"{fname} :: {sheet_name} header expected {exp['header_row']} got {got['header_row'] if got else 'missing'}")
            if "suggested_include" in exp:
                include_total += 1
                if any(g["suggested_include"] == exp["suggested_include"] for g in got_list):
                    include_ok += 1
                else:
                    misses.append(f"{fname} :: {sheet_name} include expected {exp['suggested_include']} got {got['suggested_include'] if got else 'missing'}")
        # Golden relationships (C5): expected is the complete ground-truth
        # link set for annotated files, so precision is meaningful there.
        if "relationships" in spec:
            expected = {tuple(x) for x in spec["relationships"]}
            got_rels = {(g["from_table"], g["from_column"], g["to_table"], g["to_column"])
                        for g in (res.get("relationship_list") if res and res.get("status") == "ok" else [])}
            rel_expected += len(expected)
            rel_predicted += len(got_rels)
            rel_ok += len(expected & got_rels)
            for missing in sorted(expected - got_rels):
                misses.append(f"{fname} :: missing relationship {missing}")
            for extra in sorted(got_rels - expected):
                misses.append(f"{fname} :: unexpected relationship {extra}")
    return {"header_ok": header_ok, "header_total": header_total,
            "include_ok": include_ok, "include_total": include_total,
            "rel_ok": rel_ok, "rel_expected": rel_expected, "rel_predicted": rel_predicted,
            "rel_precision": (rel_ok / rel_predicted if rel_predicted else None),
            "rel_recall": (rel_ok / rel_expected if rel_expected else None),
            "misses": misses}


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--sample", type=int, default=2000, help="formula cells sampled per file")
    ap.add_argument("--only", default="", help="substring filter on filename")
    ap.add_argument("--timeout", type=int, default=600, help="per-file worker timeout seconds")
    args = ap.parse_args()

    corpus_dir = ROOT / "corpus"
    manifest = json.loads((corpus_dir / "manifest.json").read_text(encoding="utf-8"))
    annotations = {}
    ann_path = corpus_dir / "annotations.json"
    if ann_path.exists():
        annotations = json.loads(ann_path.read_text(encoding="utf-8"))

    results = []
    for entry in manifest:
        fname = entry["file"]
        if args.only and args.only not in fname:
            continue
        path = corpus_dir / "files" / fname
        if not path.exists() or entry.get("size_bytes", 0) == 0:
            results.append({"file": fname, "format": entry.get("format"), "status": "missing", "seconds": 0})
            continue
        t0 = time.time()
        try:
            proc = subprocess.run(
                [sys.executable, str(Path(__file__).resolve()), "--worker", str(path),
                 "--sample", str(args.sample)],
                capture_output=True, text=True, timeout=args.timeout, cwd=str(ROOT))
            if proc.returncode != 0:
                tail = (proc.stderr.strip().splitlines() or [""])[-1][:300]
                results.append({"file": fname, "format": entry.get("format"), "status": "error",
                                "error": tail, "seconds": round(time.time() - t0, 1)})
                print(f"ERR  {fname}: {tail}")
            else:
                res = json.loads(proc.stdout.strip().splitlines()[-1])
                results.append(res)
                ag = res.get("agreement") or {}
                print(f"OK   {fname} ({res.get('seconds')}s) rows={res.get('total_rows', 0)} "
                      f"formulas {ag.get('match', 0)}/{ag.get('sampled', 0)} match")
        except subprocess.TimeoutExpired:
            results.append({"file": fname, "format": entry.get("format"), "status": "timeout",
                            "seconds": args.timeout})
            print(f"TIME {fname} (>{args.timeout}s)")

    by_file = {r["file"]: r for r in results}
    golden = golden_score(by_file, annotations)
    write_report(results, golden, corpus_dir, args.sample)
    (corpus_dir / "benchmark_results.json").write_text(
        json.dumps({"results": results, "golden": golden}, indent=2, default=str), encoding="utf-8")
    print(f"\nreport -> {corpus_dir / 'BASELINE_REPORT.md'}")
    return 0


def write_report(results: list[dict], golden: dict, corpus_dir: Path, sample: int) -> None:
    ok = [r for r in results if r.get("status") == "ok"]
    errors = [r for r in results if r.get("status") == "error"]
    timeouts = [r for r in results if r.get("status") == "timeout"]
    ag = Counter()
    funcs: Counter = Counter()
    for r in ok:
        a = r.get("agreement") or {}
        for k in ("sampled", "match", "mismatch", "none_when_cached", "no_oracle", "unmapped"):
            ag[k] += a.get(k, 0)
        funcs.update(r.get("mismatch_functions") or {})
    denom = ag["match"] + ag["mismatch"] + ag["none_when_cached"]
    agreement_pct = (100.0 * ag["match"] / denom) if denom else 0.0
    slowest = sorted(ok, key=lambda r: r.get("seconds", 0), reverse=True)[:8]

    lines = [
        "# Phase 0 baseline benchmark\n",
        f"Converter: `backend/app/excel_engine.py` + `formula.py` · formula agreement sampled at first **{sample}** formula cells per file vs Excel cached values · worker timeout per file applies.\n",
        "## Summary\n",
        f"- Files: {len(results)} total · **{len(ok)} parsed OK** · {len(errors)} errors · {len(timeouts)} timeouts",
        f"- Data rows parsed: {sum(r.get('total_rows', 0) for r in ok):,}",
        f"- Formula agreement: **{agreement_pct:.1f}%** ({ag['match']}/{denom} scorable sampled cells match Excel; {ag['none_when_cached']} empty-where-Excel-has-a-value, {ag['mismatch']} differing values, {ag['no_oracle']} unscorable (no Excel cached value), {ag['unmapped']} unmapped)",
        f"- Golden header accuracy: {golden['header_ok']}/{golden['header_total']}" +
        (f" ({100.0 * golden['header_ok'] / golden['header_total']:.0f}%)" if golden["header_total"] else ""),
        f"- Golden sheet-inclusion accuracy: {golden['include_ok']}/{golden['include_total']}",
        f"- Golden relationships: precision {golden['rel_ok']}/{golden['rel_predicted']}" +
        (f" ({100.0 * golden['rel_precision']:.0f}%)" if golden.get("rel_precision") is not None else "") +
        f" · recall {golden['rel_ok']}/{golden['rel_expected']}" +
        (f" ({100.0 * golden['rel_recall']:.0f}%)" if golden.get("rel_recall") is not None else ""),
        "", "## Per-file results\n",
        "| File |_fmt_ | Time | Sheets | Rows | Calc cols | Enums | Formula match | Status |",
        "|---|---:|---:|---:|---:|---:|---:|---|---|",
    ]
    for r in results:
        a = r.get("agreement") or {}
        status = r.get("status", "")
        if status != "ok":
            status += f" ({r.get('error', '')})" if r.get("error") else ""
        lines.append(
            f"| `{r['file']}` | {r.get('format','')} | {r.get('seconds', 0)}s | {len(r.get('sheets', []))} | "
            f"{r.get('total_rows', 0):,} | {sum(s.get('calc_columns', 0) for s in r.get('sheets', []))} | "
            f"{sum(s.get('enum_columns', 0) for s in r.get('sheets', []))} | "
            f"{a.get('match', 0)}/{a.get('sampled', 0)} | {status} |")
    lines += ["\n## Slowest files\n", "| File | Seconds | Rows |", "|---|---:|---:|"]
    for r in slowest:
        lines.append(f"| `{r['file']}` | {r.get('seconds')} | {r.get('total_rows', 0):,} |")
    lines += ["\n## Functions most associated with mismatches/empty results\n",
              "| Function | Count |", "|---|---:|"]
    for k, v in funcs.most_common(30):
        lines.append(f"| {k} | {v} |")
    if golden["misses"]:
        lines += ["\n## Golden misses\n"] + [f"- {m}" for m in golden["misses"]]
    lines += ["\n## Mismatch examples (first 5 per file, worst offenders)\n"]
    shown = 0
    for r in ok:
        for ex in (r.get("mismatch_examples") or [])[:2]:
            lines.append(f"- `{r['file']}` {ex['sheet']}!{ex['cell']} `{ex['formula']}` → ours `{ex['evaluated']}` vs Excel `{ex['cached']}`")
            shown += 1
            if shown >= 25:
                break
        if shown >= 25:
            break
    lines.append("")
    (corpus_dir / "BASELINE_REPORT.md").write_text("\n".join(lines), encoding="utf-8")


if __name__ == "__main__":
    if "--worker" in sys.argv:
        idx = sys.argv.index("--worker")
        path = Path(sys.argv[idx + 1])
        sample = 2000
        if "--sample" in sys.argv:
            sample = int(sys.argv[sys.argv.index("--sample") + 1])
        try:
            print(json.dumps(worker(path, sample), default=str))
        except Exception:
            traceback.print_exc()
            raise SystemExit(1)
    else:
        raise SystemExit(main())
