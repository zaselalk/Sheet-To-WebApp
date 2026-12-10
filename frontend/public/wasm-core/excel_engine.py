"""Excel (.xlsx/.xlsm/.csv-ish via openpyxl) -> schema + rows inference.

Pipeline: read workbook (formulas kept) -> per sheet find header row ->
clean headers -> collect raw rows -> evaluate formula cells with the
formula evaluator -> infer column types / dropdowns / PKs -> suggest
relationships -> flag macro presence and lookup-only sheets.
"""
from __future__ import annotations

import csv
import io
import os
import re
import zipfile
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string, get_column_letter, range_boundaries

from . import formula as fx

DATE_STR_RE = re.compile(r"^\d{4}-\d{2}-\d{2}([ T]\d{2}:\d{2}(:\d{2})?)?$")
DMY_RE = re.compile(r"^(\d{2})-(\d{2})-(\d{4})$")

# Parse-result schema version (additive changes only; bump on breaking changes)
SCHEMA_VERSION = 2


def detect_macros(data: bytes) -> list[str]:
    """Return macro-related parts inside the xlsx zip, if any."""
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as z:
            return [n for n in z.namelist()
                    if "vbaProject" in n or n.endswith(".bin") and "vba" in n.lower()]
    except Exception:
        return []


def slugify(name: str, fallback: str = "table") -> str:
    s = re.sub(r"[^a-zA-Z0-9]+", "_", str(name).strip().lower()).strip("_")
    return s or fallback


def _norm_value(v: Any) -> Any:
    if isinstance(v, datetime):
        return v.date().isoformat() if v.time() == datetime.min.time() else v.isoformat()
    if isinstance(v, date):
        return v.isoformat()
    if isinstance(v, str):
        s = v.strip()
        return s if s != "" else None
    return v


def _values_match(a, b) -> bool:
    """Compare an evaluated value against Excel's cached value."""
    na, nb = _norm_value(a), _norm_value(b)
    if isinstance(na, bool) or isinstance(nb, bool):
        return na == nb
    if isinstance(na, (int, float)) and isinstance(nb, (int, float)):
        return abs(float(na) - float(nb)) <= 1e-6 * max(1.0, abs(float(nb)))
    return str(na).strip() == str(nb).strip()


def _is_formula(v: Any) -> bool:
    return isinstance(v, str) and v.startswith("=")


def _find_header_row(ws, row_lo: int = 1, row_hi: int | None = None,
                     col_lo: int = 1, col_hi: int | None = None) -> tuple[int, bool]:
    """Best header row within bounds; returns (row, found_candidate)."""
    if row_hi is None:
        row_hi = ws.max_row or 1
    if col_hi is None:
        col_hi = ws.max_column or 0
    best_row, best_score, found = row_lo, -1, False
    max_scan = min(row_lo + 9, row_hi)
    for r in range(row_lo, max_scan + 1):
        text_cells = 0
        filled = 0
        for c in range(col_lo, col_hi + 1):
            v = ws.cell(row=r, column=c).value
            if v is None or (isinstance(v, str) and v.strip() == ""):
                continue
            filled += 1
            if isinstance(v, str) and not _is_formula(v):
                text_cells += 1
        # header row: at least 2 text cells, mostly text, prefer earliest on ties
        if text_cells >= 2 and filled and text_cells / filled >= 0.6:
            found = True
            score = text_cells * 10 - r
            if score > best_score:
                best_row, best_score = r, score
    return best_row, found


def _clean_headers(raw: list[Any], n_cols: int) -> list[str]:
    headers: list[str] = []
    seen: dict[str, int] = {}
    for i in range(n_cols):
        v = raw[i] if i < len(raw) else None
        name = str(v).strip() if v is not None and str(v).strip() else f"Column {get_column_letter(i + 1)}"
        key = name.lower()
        if key in seen:
            seen[key] += 1
            name = f"{name} ({seen[key]})"
        else:
            seen[key] = 1
        headers.append(name)
    return headers


def _is_totals_row(values: list[Any], formulas: list[bool]) -> bool:
    texts = [str(v).strip().lower() for v in values if isinstance(v, str) and not _is_formula(v)]
    if texts and any(t.startswith(("total", "grand total", "subtotal", "sum")) for t in texts[:2]):
        # totals label with nothing that looks like an identifier next to it
        if len(texts) <= 2:
            return True
    non_empty_formulas = [f for f, v in zip(formulas, values) if v is not None]
    if non_empty_formulas and sum(non_empty_formulas) >= 2 and all(non_empty_formulas):
        return True
    return False


def _is_footnote_row(values: list[Any], n_cols: int) -> bool:
    """A lone long-text cell in an otherwise blank row of a wide sheet:
    a footnote/notes line, not a data record."""
    if n_cols < 3:
        return False
    non_empty = [v for v in values if v is not None and not (isinstance(v, str) and v.strip() == "")]
    return (
        len(non_empty) == 1 and isinstance(non_empty[0], str)
        and len(non_empty[0].strip()) > 60
    )


def _is_section_header(values: list[Any], col_lo: int, col_hi: int) -> bool:
    """A lone short label (ALL-CAPS, trailing colon, or Section/Chapter/Part)
    spanning a block row — a section divider, not a record."""
    block_vals = [v for v in values[col_lo - 1:col_hi]
                  if v is not None and not (isinstance(v, str) and v.strip() == "")]
    if len(block_vals) != 1 or not isinstance(block_vals[0], str):
        return False
    text = block_vals[0].strip()
    if len(text) < 3 or not any(ch.isalpha() for ch in text):
        return False
    low = text.lower()
    return bool(text.isupper() or text.endswith(":")
                or low.startswith(("section ", "chapter ", "part ")))


def _is_repeated_header(values: list[Any], headers_lower: set[str],
                        col_lo: int, col_hi: int) -> bool:
    block_vals = values[col_lo - 1:col_hi]
    matches = sum(1 for v in block_vals
                  if isinstance(v, str) and v.strip().lower() in headers_lower)
    width = col_hi - col_lo + 1
    return matches >= 2 and matches >= 0.6 * width


def _apply_group_header(ws, header_row: int, headers: list[str]) -> list[str]:
    """Flatten a group header band above the main header row, when present.

    Handles (a) merged parent labels spanning column groups and (b) unmerged
    parent labels sitting over the first column of each group. Conservative:
    a merged span covering most of the sheet is a title, not a group header,
    and is left alone. Returns possibly-recombined headers (re-deduped).
    """
    if header_row < 2 or len(headers) < 4:
        return headers
    parent_row = header_row - 1
    n = len(headers)

    def _combine(parent_by_col: dict[int, str]) -> list[str]:
        out = list(headers)
        for ci, parent in parent_by_col.items():
            if 1 <= ci <= n:
                child = out[ci - 1]
                if child and not child.startswith("Column ") and parent.lower() not in child.lower():
                    out[ci - 1] = f"{parent}: {child}"
        return _clean_headers(out, n)

    # (a) merged parent labels
    try:
        ranges = list(ws.merged_cells.ranges)
    except Exception:
        ranges = []
    spans: dict[int, str] = {}
    for rng in ranges:
        if rng.min_row != parent_row or rng.max_col <= rng.min_col:
            continue
        span = rng.max_col - rng.min_col + 1
        if span > 0.8 * n:
            continue  # sheet title band, not a column group
        label = ws.cell(row=parent_row, column=rng.min_col).value
        if isinstance(label, str) and label.strip():
            for c in range(rng.min_col, rng.max_col + 1):
                spans[c] = label.strip()
    if spans:
        return _combine(spans)

    # (b) unmerged parent labels over column groups
    parent_vals = [ws.cell(row=parent_row, column=c).value for c in range(1, n + 1)]
    filled_child = sum(1 for h in headers if not h.startswith("Column "))
    if filled_child < 0.8 * n:
        return headers
    groups: list[tuple[str, int]] = []
    cur_label, cur_count = None, 0
    for v in parent_vals:
        if isinstance(v, str) and v.strip():
            if cur_label is not None:
                groups.append((cur_label, cur_count))
            cur_label, cur_count = v.strip(), 1
        elif cur_label is not None:
            cur_count += 1
    if cur_label is not None:
        groups.append((cur_label, cur_count))
    if sum(1 for _label, cnt in groups if cnt >= 2) < 2:
        return headers
    parent_by_col: dict[int, str] = {}
    current = None
    for i, v in enumerate(parent_vals, start=1):
        if isinstance(v, str) and v.strip():
            current = v.strip()
        if current:
            parent_by_col[i] = current
    return _combine(parent_by_col)


def _classify_sheet(sheet_name: str, columns: list[dict], rows: list[dict],
                    is_lookup: bool) -> str:
    """Conservative sheet classification for Review labelling/suggestions."""
    if is_lookup:
        return "lookup"
    if not rows:
        return "dashboard" if "dashboard" in sheet_name.strip().lower() else "empty"
    # Transposed form layout: short unique text labels in col 1, mixed-type
    # values in col 2 (a lookup table's second column is uniformly text).
    if len(columns) == 2 and len(rows) >= 5:
        first_name, second_name = columns[0]["name"], columns[1]["name"]
        first_vals = [r.get(first_name) for r in rows if r.get(first_name) is not None]
        second_vals = [r.get(second_name) for r in rows if r.get(second_name) is not None]
        first_strs = [v for v in first_vals if isinstance(v, str)]
        if (len(first_strs) >= 0.8 * max(1, len(first_vals))
                and len(set(map(str, first_strs))) >= 0.7 * max(1, len(first_strs))
                and (sum(len(t.strip()) for t in first_strs) / max(1, len(first_strs))) <= 40
                and (sum(len(t.strip()) for t in first_strs) / max(1, len(first_strs))) >= 8
                and sum(1 for t in first_strs if " " in t.strip()) >= 0.5 * len(first_strs)
                and len(second_vals) >= 0.7 * len(rows)
                and len({type(v).__name__ for v in second_vals}) >= 2):
            return "form"
    texts = [v for r in rows for v in list(r.values())[:3] if isinstance(v, str)]
    long_ratio = (sum(1 for t in texts if len(t.strip()) > 60) / len(texts)) if texts else 0.0
    name = sheet_name.strip().lower()
    notes_names = ("description", "instructions", "metadata", "notes", "readme", "info", "about")
    if (name in notes_names or name.startswith(notes_names)) and len(columns) <= 3 and long_ratio >= 0.3:
        return "notes"
    first_label = ((columns[0].get("label") or columns[0]["name"]).strip().lower() if columns else "")
    if first_label == "row labels" or "pivot" in name:
        return "report"
    if "dashboard" in name and len(columns) <= 2:
        return "dashboard"
    return "data"


def _parse_locale_number(v):
    """Parse a number written in common locale formats, or return None.

    Handles thousand separators (US `1,234.56` and EU `1.234,56`), decimal
    commas (`1,5`), currency symbols/codes, accounting parentheses for
    negatives, and trailing `%` (returned scaled to a fraction).
    """
    if isinstance(v, bool) or v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    if not isinstance(v, str):
        return None
    s = v.strip().replace("\u00a0", "").replace(" ", "")
    if not s:
        return None
    negative = False
    if s.startswith("(") and s.endswith(")"):
        negative = True
        s = s[1:-1]
    percent = s.endswith("%")
    if percent:
        s = s[:-1]
    s = re.sub(r"^(?:usd|eur|gbp|[$€£¥])+", "", s, flags=re.IGNORECASE)
    s = re.sub(r"(?:usd|eur|gbp|[$€£¥])+$", "", s, flags=re.IGNORECASE)
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        parts = s.split(",")
        if len(parts) == 2 and len(parts[1]) != 3:
            s = s.replace(",", ".")
        else:
            s = s.replace(",", "")
    try:
        out = float(s)
    except ValueError:
        return None
    if negative:
        out = -abs(out)
    return out / 100 if percent else out


def _format_kind(fmt) -> str:
    """Classify an Excel number_format: date | percent | currency | number | general."""
    if not fmt or fmt == "General":
        return "general"
    f = str(fmt).lower()
    if any(tok in f for tok in ("yyyy", "yy", "dd", "hh")) or ("mm" in f and ("yy" in f or "dd" in f)):
        return "date"
    if "%" in f:
        return "percent"
    if any(sym in f for sym in ("$", "€", "£", "¥")) or "accounting" in f or "currency" in f:
        return "currency"
    if any(ch in f for ch in "0#"):
        return "number"
    return "general"


def _is_date_like(v) -> bool:
    if isinstance(v, (datetime, date)):
        return True
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return 20000 < v < 80000
    if isinstance(v, str):
        s = v.strip()
        return bool(DATE_STR_RE.match(s) or DMY_RE.match(s))
    return False


_BOOL_STRINGS = {"true", "false", "yes", "no", "y", "n"}


def _column_confidence(ctype: str, vals: list, dropdown_values=None) -> float:
    """Share of non-empty values consistent with the inferred type (0..1)."""
    nn = [v for v in vals if v is not None and v != ""]
    if not nn:
        return 0.0
    if ctype == "enum":
        allowed = {str(x) for x in (dropdown_values or [])}
        if not allowed:
            return 0.0
        return round(sum(1 for v in nn if str(v) in allowed) / len(nn), 2)
    if ctype == "boolean":
        ok = sum(1 for v in nn if isinstance(v, bool)
                 or (isinstance(v, str) and v.strip().lower() in _BOOL_STRINGS))
    elif ctype == "integer":
        ok = sum(1 for v in nn if (p := _parse_locale_number(v)) is not None and float(p).is_integer())
    elif ctype == "number":
        ok = sum(1 for v in nn if _parse_locale_number(v) is not None)
    elif ctype == "date":
        ok = sum(1 for v in nn if _is_date_like(v))
    else:  # text: share that are actually strings
        ok = sum(1 for v in nn if isinstance(v, str))
    return round(ok / len(nn), 2)


def _infer_type(values: list[Any]) -> str:
    vals = [v for v in values if v is not None and v != ""]
    if not vals:
        return "text"
    if all(isinstance(v, bool)
           or (isinstance(v, str) and v.strip().lower() in _BOOL_STRINGS) for v in vals):
        return "boolean"
    if all(isinstance(v, int) and not isinstance(v, bool) for v in vals):
        return "integer"
    if all(isinstance(v, (int, float)) and not isinstance(v, bool) for v in vals):
        return "number"
    if all(isinstance(v, str) and (DATE_STR_RE.match(v.strip()) or DMY_RE.match(v.strip())) for v in vals):
        return "date"
    # numeric strings in any common locale format (messy sheet: salary as text)
    def _is_num(v):
        return _parse_locale_number(v) is not None

    if vals and all(_is_num(v) for v in vals):
        def _non_integral(v):
            p = _parse_locale_number(v)
            return p is not None and not float(p).is_integer()
        return "number" if any(_non_integral(v) for v in vals) else "integer"
    return "text"


def _validation_map(wb, ws) -> dict[int, list[str]]:
    """column index (1-based) -> dropdown values, from data validations."""
    result: dict[int, list[str]] = {}
    try:
        dvs = list(ws.data_validations.dataValidation)
    except Exception:
        return result
    defined = {}
    try:
        for name, dn in wb.defined_names.items():
            defined[name] = dn.attr_text or ""
    except Exception:
        pass

    for dv in dvs:
        f1 = (dv.formula1 or "").strip() if dv.formula1 else ""
        if not f1:
            continue
        values: list[str] = []
        if f1.startswith('"') and f1.endswith('"'):
            values = [v.strip() for v in f1.strip('"').split(",")]
        elif f1 in defined:
            values = _values_from_ref(wb, defined[f1])
        elif "!" in f1:
            values = _values_from_ref(wb, f1)
        if not values:
            continue
        for sq in str(dv.sqref).split():
            m = re.match(r"\$?([A-Z]+)\$?\d+(?::\$?([A-Z]+)\$?\d+)?", sq.strip())
            if not m:
                continue
            start_col = column_index_from_string(m.group(1))
            end_col = column_index_from_string(m.group(2)) if m.group(2) else start_col
            for ci in range(start_col, end_col + 1):
                result.setdefault(ci, values)
    return result


def _values_from_ref(wb, ref: str) -> list[str]:
    # e.g. Lists!$A$1:$A$4  or  'My Sheet'!$B$2:$B$9
    m = re.match(r"(?:'([^']+)'|([A-Za-z0-9_]+))!\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?", ref.strip())
    if not m:
        return []
    sheet = m.group(1) or m.group(2)
    ws = wb[sheet] if sheet in wb.sheetnames else None
    if ws is None:
        return []
    c1 = column_index_from_string(m.group(3))
    r1 = int(m.group(4))
    c2 = column_index_from_string(m.group(5)) if m.group(5) else c1
    r2 = int(m.group(6)) if m.group(6) else r1
    out = []
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            v = ws.cell(row=r, column=c).value
            if v is not None and str(v).strip():
                out.append(str(v).strip())
    return out


def _referenced_sheets(wb) -> set[str]:
    """Sheets referenced by defined names (dropdown sources etc.)."""
    refs: set[str] = set()
    try:
        for _name, dn in wb.defined_names.items():
            text = dn.attr_text or ""
            for sheet in wb.sheetnames:
                if sheet in text:
                    refs.add(sheet)
    except Exception:
        pass
    return refs


def _excel_table_blocks(ws) -> list[dict]:
    """Blocks from Excel Tables (ListObjects): authoritative ranges."""
    from openpyxl.utils import range_boundaries
    blocks = []
    try:
        names = list(ws.tables.keys())
    except Exception:
        return []
    for name in names:
        try:
            tbl = ws.tables[name]
        except Exception:
            continue
        ref = getattr(tbl, "ref", None) or (tbl if isinstance(tbl, str) else None)
        if not ref:
            continue
        try:
            min_col, min_row, max_col, max_row = range_boundaries(ref)
        except Exception:
            continue
        header_count = int(getattr(tbl, "headerRowCount", 1) or 1) if not isinstance(tbl, str) else 1
        totals = int(getattr(tbl, "totalsRowCount", 0) or 0) if not isinstance(tbl, str) else 0
        blocks.append({
            "min_row": min_row, "max_row": max_row - totals,
            "min_col": min_col, "max_col": max_col,
            "header_row": min_row + header_count - 1, "kind": "excel_table",
        })
    blocks.sort(key=lambda b: (b["min_row"], b["min_col"]))
    return blocks


def _vertical_blocks(ws, data_rows: list[int], n_cols: int) -> list[dict]:
    """Split a sheet into row bands separated by >=2 blank rows.

    Tiny bands (<3 data rows) merge into a neighbour; bands without a
    plausible header row merge into the previous band (or lead into the
    next). Falls back to one full-width block when nothing splits cleanly.
    """
    if not data_rows:
        return []
    bands: list[list[int]] = []
    start = prev = data_rows[0]
    for r in data_rows[1:]:
        if r - prev - 1 >= 2:
            bands.append([start, prev])
            start = r
        prev = r
    bands.append([start, prev])

    def _count(lo, hi):
        return sum(1 for r in data_rows if lo <= r <= hi)

    # merge tiny bands (<3 data rows) into a neighbour
    merged: list[list[int]] = []
    for lo, hi in bands:
        if merged and _count(lo, hi) < 3:
            merged[-1][1] = hi
        elif merged and _count(merged[-1][0], merged[-1][1]) < 3:
            merged[-1][0] = lo
            merged[-1][1] = hi
        else:
            merged.append([lo, hi])
    bands = merged

    blocks: list[dict] = []
    pending_start = None
    for lo, hi in bands:
        header_row, found = _find_header_row(ws, lo, hi, 1, n_cols)
        # A following band only starts a new table when its header sits at the
        # top of the band (title rows above it are already merged in). Bands
        # whose "header" appears deep inside are layout/model content, not
        # tables — if even the first band fails this, keep legacy behaviour.
        qualified = found and header_row - lo <= 2
        if not qualified:
            if not blocks and pending_start is None:
                hdr, _f = _find_header_row(ws, 1, ws.max_row or 1, 1, n_cols)
                return [{"min_row": data_rows[0], "max_row": data_rows[-1],
                         "min_col": 1, "max_col": n_cols,
                         "header_row": hdr, "kind": "vertical_band"}]
            if blocks:
                blocks[-1]["max_row"] = hi
            elif pending_start is None:
                pending_start = lo
            continue
        blocks.append({
            "min_row": pending_start if pending_start is not None else lo,
            "max_row": hi, "min_col": 1, "max_col": n_cols,
            "header_row": header_row, "kind": "vertical_band",
        })
        pending_start = None
    if not blocks:
        header_row, _found = _find_header_row(ws, 1, ws.max_row or 1, 1, n_cols)
        blocks = [{"min_row": data_rows[0], "max_row": data_rows[-1],
                   "min_col": 1, "max_col": n_cols,
                   "header_row": header_row, "kind": "vertical_band"}]
    return blocks


def _split_horizontal_blocks(ws, blocks: list[dict], entries_by_row: dict) -> list[dict]:
    """Split vertical bands side-by-side at fully-blank columns.

    Each resulting column segment needs its own header candidate in the
    band's top rows; single populated columns attach to a neighbouring
    segment instead of becoming tables of their own. Truly adjacent blocks
    (no blank separator) are handled afterwards by
    `_split_adjacent_blocks`.
    """
    out: list[dict] = []
    for block in blocks:
        if block.get("kind") != "vertical_band":
            out.append(block)
            continue
        lo_r, hi_r = block["min_row"], block["max_row"]
        c_lo, c_hi = block["min_col"], block["max_col"]
        used: set[int] = set()
        for r in range(lo_r, hi_r + 1):
            entry = entries_by_row.get(r)
            if not entry:
                continue
            for ci, v in enumerate(entry["values"], start=1):
                if c_lo <= ci <= c_hi and v is not None and not (isinstance(v, str) and v.strip() == ""):
                    used.add(ci)
        segments: list[tuple[int, int]] = []
        start = None
        for c in range(c_lo, c_hi + 2):
            if c in used and start is None:
                start = c
            elif c not in used and start is not None:
                segments.append((start, c - 1))
                start = None
        qualified = [sg for sg in segments if sg[1] - sg[0] + 1 >= 2]
        if len(qualified) < 2:
            out.append(block)
            continue
        finals: list[dict] = []
        pending_lo = None
        for seg_lo, seg_hi in segments:
            if seg_hi - seg_lo + 1 < 2:
                if finals:
                    finals[-1]["max_col"] = seg_hi
                elif pending_lo is None:
                    pending_lo = seg_lo
                continue
            header_row, found = _find_header_row(ws, lo_r, hi_r, seg_lo, seg_hi)
            if not found:
                if finals:
                    finals[-1]["max_col"] = seg_hi
                elif pending_lo is None:
                    pending_lo = seg_lo
                continue
            finals.append({
                **block,
                "min_col": pending_lo if pending_lo is not None else seg_lo,
                "max_col": seg_hi, "header_row": header_row,
            })
            pending_lo = None
        if len(finals) >= 2:
            out.extend(finals)
        else:
            out.append(block)
    return out


def _split_adjacent_blocks(ws, blocks: list[dict], entries_by_row: dict) -> list[dict]:
    """Split vertical bands side-by-side even without a blank separator or
    Excel Table (C1 remainder, e.g. purchase-order stats blocks sitting
    directly against the main table).

    Conservative signals only — a normal wide table must never split:
    - header rows at *different* depths for the two segments, with sparse
      title rows above the deeper segment and dense text headers; or
    - same header row, but each segment has its own title row above it AND
      one segment ends >=3 rows before the other (independent row counts).
    """

    def _texts(row, a, b):
        out = []
        for c in range(a, b + 1):
            v = ws.cell(row=row, column=c).value
            if isinstance(v, str) and v.strip() and not _is_formula(v):
                out.append(v.strip())
        return out

    def _seg_filled(row, a, b):
        entry = entries_by_row.get(row)
        if not entry:
            return False
        return any(entry["values"][c - 1] is not None
                   and not (isinstance(entry["values"][c - 1], str) and entry["values"][c - 1].strip() == "")
                   for c in range(a, b + 1))

    def _data_rows(lo_r, hi_r, a, b, header_row):
        return sum(1 for r in range(header_row + 1, hi_r + 1) if _seg_filled(r, a, b))

    def _tail_blank(lo_r, hi_r, a, b):
        n = 0
        for r in range(hi_r, lo_r - 1, -1):
            if _seg_filled(r, a, b):
                break
            n += 1
        return n

    def _best_split(block):
        lo_r, hi_r = block["min_row"], block["max_row"]
        c_lo, c_hi = block["min_col"], block["max_col"]
        if c_hi - c_lo + 1 < 5 or hi_r - lo_r + 1 < 6:
            return None
        scan_hi = min(hi_r, lo_r + 5)
        best = None  # (score_key, split_col, hL, hR)
        for split_c in range(c_lo + 2, c_hi):
            la, lb = c_lo, split_c - 1
            ra, rb = split_c, c_hi
            hL, foundL = _find_header_row(ws, lo_r, scan_hi, la, lb)
            hR, foundR = _find_header_row(ws, lo_r, scan_hi, ra, rb)
            if not foundL or not foundR:
                continue
            densL = len(_texts(hL, la, lb)) / max(1, lb - la + 1)
            densR = len(_texts(hR, ra, rb)) / max(1, rb - ra + 1)
            if densL < 0.67 or densR < 0.67:
                continue
            if _data_rows(lo_r, hi_r, la, lb, hL) < 3 or _data_rows(lo_r, hi_r, ra, rb, hR) < 3:
                continue
            tailL, tailR = _tail_blank(lo_r, hi_r, la, lb), _tail_blank(lo_r, hi_r, ra, rb)
            tail_signal = (tailL >= 3 and tailR == 0) or (tailR >= 3 and tailL == 0)
            if hL != hR:
                # rows above the deeper header must be sparse titles, not data
                deep_h, deep_a, deep_b = (hL, la, lb) if hL > hR else (hR, ra, rb)
                sparse = all(len(_texts(r, deep_a, deep_b)) + sum(
                    1 for c in range(deep_a, deep_b + 1)
                    if _is_formula(ws.cell(row=r, column=c).value)) <= 1
                    for r in range(lo_r, deep_h))
                if not sparse:
                    continue
                score = 10 + tail_signal
            else:
                h = hL
                tL = _texts(h - 1, la, lb) if h - 1 >= lo_r else []
                tR = _texts(h - 1, ra, rb) if h - 1 >= lo_r else []
                title_signal = (1 <= len(tL) <= 2 and 1 <= len(tR) <= 2
                                and not (set(tL) & set(tR)))
                dup = bool(set(map(str.lower, _texts(h, la, lb)))
                           & set(map(str.lower, _texts(h, ra, rb))))
                score = 2 * title_signal + 2 * tail_signal + 1 * dup
                if score < 4:
                    continue
            key = (score, min(lb - la + 1, rb - ra + 1))
            if best is None or key > best[0]:
                best = (key, split_c, hL, hR)
        return best

    def _process(block, depth):
        if block.get("kind") != "vertical_band" or depth >= 2:
            return [block]
        found = _best_split(block)
        if not found:
            return [block]
        _key, split_c, hL, hR = found
        left = {**block, "max_col": split_c - 1, "header_row": hL,
                "kind": "vertical_band", "adjacent_split": True}
        right = {**block, "min_col": split_c, "header_row": hR,
                 "kind": "vertical_band", "adjacent_split": True}
        return _process(left, depth + 1) + _process(right, depth + 1)

    out: list[dict] = []
    for block in blocks:
        out.extend(_process(block, 0))
    return out


def _build_warnings(sheets: list[dict], macros: list[str]) -> list[dict]:
    """Diagnostics for the Review screen (C6): every heuristic decision that
    dropped, excluded, or fell back on something is reported here."""
    warnings: list[dict] = []
    if macros:
        warnings.append({
            "code": "macros_detected", "severity": "warning",
            "message": f"Macros (VBA) detected and will not be executed: {', '.join(macros)}",
        })
    for s in sheets:
        sheet_label = s["sheet_name"]
        if s.get("segment_index", 1) > 1 and s.get("range"):
            sheet_label = f"{sheet_label} ({s['range']})"
        cls = s.get("classification", "data")
        if cls == "report":
            warnings.append({
                "code": "report_sheet", "severity": "info", "sheet": sheet_label,
                "message": f"'{sheet_label}' looks like a pivot/report output — review whether it should be an editable table",
            })
        elif not s.get("suggested_include", True) and cls in ("notes", "empty", "dashboard", "lookup"):
            warnings.append({
                "code": "sheet_suggested_excluded", "severity": "info", "sheet": sheet_label,
                "message": f"'{sheet_label}' classified as {cls} — suggested excluded (tick it back on to include)",
            })
        hidden = [c["name"] for c in s.get("columns", []) if c.get("hidden")]
        if hidden:
            warnings.append({
                "code": "hidden_columns", "severity": "info", "sheet": sheet_label,
                "message": f"{len(hidden)} hidden column(s) in '{sheet_label}': {', '.join(hidden[:5])}",
            })
        for c in s.get("columns", []):
            if c.get("warning"):
                warnings.append({
                    "code": "low_confidence", "severity": "warning",
                    "sheet": sheet_label, "column": c["name"], "message": c["warning"],
                })
            if c.get("formula_status") == "cached_fallback":
                warnings.append({
                    "code": "cached_fallback", "severity": "info",
                    "sheet": sheet_label, "column": c["name"],
                    "message": (f"{c.get('fallback_cells', 0)} cell(s) in '{c['name']}' use Excel cached values"
                                f" — recalculation limited ({c.get('formula')})"),
                })
            elif c.get("formula_status") == "unsupported":
                warnings.append({
                    "code": "unsupported_formula", "severity": "warning",
                    "sheet": sheet_label, "column": c["name"],
                    "message": (f"Formula in '{c['name']}' cannot be recalculated yet ({c.get('formula')})"
                                " — values may be empty or Excel-cached"),
                })
            if c.get("cached_mismatches"):
                warnings.append({
                    "code": "cached_mismatch", "severity": "warning",
                    "sheet": sheet_label, "column": c["name"],
                    "message": (f"{c['cached_mismatches']} cell(s) in '{c['name']}' differ from Excel's"
                                f" cached values — check the formula ({c.get('formula')})"),
                })
    return warnings


def _read_xls_rows(data: bytes) -> list[tuple[str, list[list]]]:
    import xlrd
    book = xlrd.open_workbook(file_contents=data)
    sheets = []
    for sh in book.sheets():
        rows = []
        for r in range(sh.nrows):
            row = []
            for c in range(sh.ncols):
                cell = sh.cell(r, c)
                if cell.ctype == xlrd.XL_CELL_DATE:
                    try:
                        row.append(xlrd.xldate_as_datetime(cell.value, book.datemode))
                    except Exception:
                        row.append(cell.value)
                elif cell.ctype == xlrd.XL_CELL_BOOLEAN:
                    row.append(bool(cell.value))
                elif cell.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_ERROR):
                    row.append(None)
                else:
                    v = cell.value
                    if isinstance(v, float) and v.is_integer() and abs(v) < 1e15:
                        v = int(v)
                    row.append(v)
            rows.append(row)
        sheets.append((sh.name, rows))
    return sheets


def _read_xlsb_rows(data: bytes) -> list[tuple[str, list[list]]]:
    import os
    import tempfile

    import pyxlsb
    sheets = []
    tmp = tempfile.NamedTemporaryFile(suffix=".xlsb", delete=False)
    try:
        tmp.write(data)
        tmp.close()
        with pyxlsb.open_workbook(tmp.name) as wb:
            for name in wb.sheets:
                ws = wb.get_sheet(name)
                rows = []
                for row in ws.rows():
                    vals = [getattr(c, "v", getattr(c, "value", c)) for c in row]
                    while vals and vals[-1] is None:
                        vals.pop()
                    rows.append(vals)
                sheets.append((name, rows))
    finally:
        try:
            os.unlink(tmp.name)
        except OSError:
            pass
    return sheets


def _odf_text(node) -> str:
    parts = []
    for child in getattr(node, "childNodes", []) or []:
        if getattr(child, "nodeType", None) == 3:
            parts.append(getattr(child, "data", None) or getattr(child, "nodeValue", None) or str(child))
        else:
            parts.append(_odf_text(child))
    return "".join(parts)


def _odf_attr(el, localname: str):
    """Namespace-agnostic odfpy attribute lookup (attrs are (ns, local) keys)."""
    candidates = []
    for (ns, local), value in getattr(el, "attributes", {}).items():
        if local == localname:
            candidates.append((ns, value))
    if not candidates:
        return None
    for ns, value in candidates:
        if ns.endswith(":office:1.0"):
            return value
    return candidates[0][1]


def _read_ods_rows(data: bytes) -> list[tuple[str, list[list]]]:
    import io as _io
    from odf.opendocument import load as _odf_load
    from odf.table import Table, TableCell, TableRow

    doc = _odf_load(_io.BytesIO(data))
    sheets = []
    for table in doc.getElementsByType(Table):
        rows: list[list] = []
        for row_el in table.getElementsByType(TableRow):
            repeated = int(_odf_attr(row_el, "number-rows-repeated") or 1)
            cells: list = []
            for cell_el in row_el.getElementsByType(TableCell):
                crep = int(_odf_attr(cell_el, "number-columns-repeated") or 1)
                vtype = _odf_attr(cell_el, "value-type")
                if vtype == "float" or vtype == "percentage":
                    try:
                        val = float(_odf_attr(cell_el, "value") or 0)
                    except (TypeError, ValueError):
                        val = None
                elif vtype == "date":
                    raw = (_odf_attr(cell_el, "date-value") or "").strip()
                    try:
                        val = datetime.fromisoformat(raw.replace("Z", "")).date() if "T" in raw \
                            else date.fromisoformat(raw[:10])
                    except ValueError:
                        val = raw or None
                elif vtype == "boolean":
                    val = (_odf_attr(cell_el, "boolean-value") or "").lower() == "true"
                elif _odf_attr(cell_el, "covered-table-cell") is not None or vtype is None and not _odf_text(cell_el).strip():
                    val = None
                else:
                    text = _odf_text(cell_el).strip()
                    val = text or None
                cells.extend([val] * min(crep, 200))
            # trim trailing Nones for compactness
            while cells and cells[-1] is None:
                cells.pop()
            all_blank = not cells
            for _ in range(min(repeated, 1000) if not all_blank else min(repeated, 3)):
                rows.append(list(cells))
        # trim trailing blank rows
        while rows and all(v is None for v in rows[-1]):
            rows.pop()
        if rows:
            sheets.append((str(_odf_attr(table, "name") or "Sheet"), rows))
    return sheets


_LEGACY_READERS = {
    ".xls": _read_xls_rows,
    ".xlsb": _read_xlsb_rows,
    ".ods": _read_ods_rows,
}


def _parse_legacy_values(data: bytes, filename: str, macros: list[str]) -> dict[str, Any]:
    """Values-only conversion for legacy formats (.xls/.xlsb/.ods).

    Reads cell values with a format-specific reader, rebuilds an in-memory
    .xlsx workbook, and runs the standard pipeline over it. Formulas,
    validations and formatting-specific features are not preserved (the
    readers return last-calculated values); this is reported as a warning.
    """
    ext = Path(filename).suffix.lower()
    reader = _LEGACY_READERS[ext]
    sheets_data = reader(data)
    if not sheets_data:
        raise ValueError(f"No sheets could be read from this {ext} file")
    from openpyxl import Workbook as _WB
    wb = _WB()
    wb.remove(wb.active)
    used_titles: set[str] = set()
    for sheet_name, rows in sheets_data:
        title = re.sub(r"[\[\]:*?/\\]", "_", str(sheet_name))[:31] or "Sheet"
        base_title, n = title, 2
        while title in used_titles:
            title = f"{base_title[:28]}_{n}"
            n += 1
        used_titles.add(title)
        ws = wb.create_sheet(title)
        for row in rows:
            ws.append(row)
    buf = io.BytesIO()
    wb.save(buf)
    result = parse_workbook(buf.getvalue(), filename + ".converted.xlsx")
    result["macros"] = macros
    result["macro_detected"] = bool(macros)
    warning = {
        "code": "legacy_format_values_only", "severity": "warning",
        "message": (f"'{filename}' was converted from {ext.upper()} format — values only; "
                    "formulas, validations and formatting are not preserved"),
    }
    result["warnings"] = [warning] + [w for w in result.get("warnings", []) if w["code"] != "macros_detected"]
    return result


def _split_proposals(sheets: list[dict]) -> list[dict]:
    """Propose splitting denormalised sheets: a repeated key column that
    functionally determines 2+ descriptor columns suggests an entity table."""
    proposals = []
    existing_names = {s["table_name"] for s in sheets}
    for s in sheets:
        if not s.get("suggested_include", True):
            continue
        rows = s.get("rows") or []
        cols = s.get("columns") or []
        if len(rows) < 8 or len(cols) < 6:
            continue
        best = None
        for key_col in cols:
            kname = key_col["name"]
            kvals = [r.get(kname) for r in rows if r.get(kname) is not None]
            if len(kvals) < 0.9 * len(rows):
                continue
            distinct = len(set(map(str, kvals)))
            if distinct < 2 or distinct > len(rows) * 0.5:
                continue
            descriptors = []
            for dc in cols:
                dname = dc["name"]
                if dname == kname:
                    continue
                mapping: dict[str, str] = {}
                covered = 0
                ok = True
                for r in rows:
                    k, v = r.get(kname), r.get(dname)
                    if k is None or v is None:
                        continue
                    covered += 1
                    ks = str(k)
                    if ks in mapping and mapping[ks] != str(v):
                        ok = False
                        break
                    mapping[ks] = str(v)
                if ok and covered >= 0.9 * len(rows):
                    descriptors.append(dname)
            if len(descriptors) >= 2 and len(descriptors) + 1 < len(cols):
                if best is None or len(descriptors) > len(best["descriptor_columns"]):
                    stem = re.sub(r"(_?name|_?id|_?code)$", "", slugify(kname)).strip("_") or slugify(kname)
                    entity = stem or "entity"
                    base, n = entity, 2
                    while entity in existing_names:
                        entity = f"{base}_{n}"
                        n += 1
                    best = {
                        "source_table": s["table_name"],
                        "entity_table": entity,
                        "key_column": kname,
                        "descriptor_columns": descriptors,
                        "estimated_rows": distinct,
                        "score": round(min(0.95, 0.5 + 0.1 * len(descriptors)), 2),
                    }
        if best:
            proposals.append(best)
            existing_names.add(best["entity_table"])
    return proposals


def _composite_key_candidates(columns: list[dict], rows: list[dict]) -> list[list[str]]:
    """First pair of columns that is jointly unique but neither alone is."""
    if not (10 <= len(rows) <= 5000) or len(columns) < 3:
        return []
    names = [c["name"] for c in columns[:8]]

    def _vals(name):
        return [r.get(name) for r in rows]

    def _all_unique(vals):
        nn = [v for v in vals if v is not None]
        return len(nn) == len(rows) and len(set(map(str, nn))) == len(nn)

    alone = {n: _all_unique(_vals(n)) for n in names}
    for i in range(len(names)):
        for j in range(i + 1, len(names)):
            a, b = names[i], names[j]
            if alone.get(a) or alone.get(b):
                continue
            pairs = [(str(r.get(a)), str(r.get(b))) for r in rows
                     if r.get(a) is not None and r.get(b) is not None]
            if len(pairs) >= 0.95 * len(rows) and len(set(pairs)) == len(pairs):
                return [[a, b]]
    return []


def _streaming_threshold_bytes() -> int:
    try:
        mb = float(os.environ.get("EXCEL_STREAMING_THRESHOLD_MB", "30"))
    except ValueError:
        mb = 30.0
    return int(mb * 1024 * 1024)


def _parse_streaming(data: bytes, filename: str, macros: list[str]) -> dict[str, Any]:
    """Large-workbook path (C4): openpyxl read-only streaming parse.

    One segment per sheet. Explicit degradations vs the standard path
    (reported via the `streaming_path` warning): no multi-table
    segmentation, group-header flattening, data validations, hidden
    row/column exclusion, merged-cell handling, Excel-Table boundaries or
    transposed-form conversion. Formula evaluation and cached-value
    fallback still run, using a second read-only pass for cached values.
    """
    wb = load_workbook(io.BytesIO(data), read_only=True, data_only=False)
    raw_sheets: list[dict[str, Any]] = []
    has_formulas = False
    try:
        for ws in wb.worksheets:
            entries: list[tuple[int, list, list]] = []
            max_col = 0
            for ri, row in enumerate(ws.iter_rows(), start=1):
                values = [c.value for c in row]
                formats = [c.number_format for c in row]
                max_col = max(max_col, len(values))
                if all(v is None or (isinstance(v, str) and v.strip() == "") for v in values):
                    continue
                entries.append((ri, values, formats))
                if any(_is_formula(v) for v in values):
                    has_formulas = True
            raw_sheets.append({"sheet_name": ws.title, "entries": entries, "max_col": max_col})
    finally:
        wb.close()

    cached_map: dict[str, dict[int, list]] = {}
    if has_formulas:
        wb_c = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
        try:
            for ws in wb_c.worksheets:
                per_row: dict[int, list] = {}
                for ri, row in enumerate(ws.iter_rows(), start=1):
                    per_row[ri] = [c.value for c in row]
                cached_map[ws.title] = per_row
        finally:
            wb_c.close()

    def _find_header(entries, n_cols):
        best_row, best_score, found = (entries[0][0] if entries else 1), -1, False
        for er, values, _fmts in entries[:10]:
            texts = sum(1 for v in values[:n_cols]
                        if isinstance(v, str) and v.strip() and not _is_formula(v))
            filled = sum(1 for v in values[:n_cols]
                         if v is not None and not (isinstance(v, str) and v.strip() == ""))
            if texts >= 2 and filled and texts / filled >= 0.6:
                found = True
                score = texts * 10 - er
                if score > best_score:
                    best_row, best_score = er, score
        return best_row, found

    tables_ctx: dict[str, list[dict[str, Any]]] = {}
    for rs in raw_sheets:
        tables_ctx[rs["sheet_name"]] = [
            {"by_letter": {get_column_letter(i + 1): v for i, v in enumerate(values)},
             "excel_row": er,
             "formulas_by_letter": {get_column_letter(i + 1): v
                                     for i, v in enumerate(values) if _is_formula(v)}}
            for er, values, _f in rs["entries"]]

    shared_eval_cache: dict = {}
    sheets_out: list[dict[str, Any]] = []
    used_table_names: set[str] = set()
    for rs in raw_sheets:
        entries, n_cols = rs["entries"], rs["max_col"]
        sheet_name = rs["sheet_name"]
        base_slug = slugify(sheet_name)
        tname, n = base_slug, 2
        while tname in used_table_names:
            tname = f"{base_slug}_{n}"
            n += 1
        used_table_names.add(tname)
        if not entries or n_cols == 0:
            sheets_out.append({
                "sheet_name": sheet_name, "segment_index": 1, "range": "A1:A1",
                "table_name": tname, "header_row": 1, "classification": "empty",
                "columns": [{"name": "Column A", "label": "Column A", "type": "text",
                             "letter": "A", "dropdown_values": [], "is_calculated": False,
                             "hidden": False, "formula": None, "formula_base_row": None,
                             "formula_status": None, "fallback_cells": 0,
                             "cached_mismatches": 0, "confidence": 1.0, "warning": None,
                             "is_pk": False}],
                "rows": [], "row_count": 0, "chart_count": 0,
                "suggested_include": False, "composite_key_candidates": [],
                "mismatch_cells": [], "excel_values": {}, "is_lookup_source": False,
            })
            continue
        header_row, _found = _find_header(entries, n_cols)
        header_vals = next((v for er, v, _f in entries if er == header_row), [])
        headers_all = _clean_headers(list(header_vals) + [None] * max(0, n_cols - len(header_vals)), n_cols)
        headers_lower = {h.strip().lower() for h in headers_all}
        cached_rows = cached_map.get(sheet_name) or {}
        rows: list[dict[str, Any]] = []
        mismatch_cells: list[dict[str, Any]] = []
        col_formula: dict[int, tuple[str, int]] = {}
        col_fallback: dict[int, int] = {}
        col_unsupported: dict[int, int] = {}
        col_mismatch: dict[int, int] = {}
        col_cached: dict[int, dict[int, Any]] = {}
        for er, values, _fmts in entries:
            if er <= header_row:
                continue
            padded = list(values) + [None] * max(0, n_cols - len(values))
            formulas_flags = [_is_formula(v) for v in padded]
            if rows and _is_totals_row(padded, formulas_flags):
                continue
            if rows and _is_footnote_row(padded, n_cols):
                continue
            if rows and _is_repeated_header(padded, headers_lower, 1, n_cols):
                continue
            if rows and _is_section_header(padded, 1, n_cols):
                continue
            ctx = {
                "by_letter": {get_column_letter(i + 1): v for i, v in enumerate(padded)},
                "formulas_by_letter": {get_column_letter(i + 1): v
                                        for i, v in enumerate(padded) if _is_formula(v)},
                "base_row": er, "current_table": sheet_name, "current_excel_row": er,
                "tables": tables_ctx, "defined_names": {}, "excel_tables": {},
                "_eval_cache": shared_eval_cache,
            }
            cached_vals = cached_rows.get(er) or []
            row: dict[str, Any] = {}
            for pos in range(n_cols):
                raw = padded[pos]
                if _is_formula(raw):
                    col_formula.setdefault(pos, (raw, er))
                    evaluated = fx.first_scalar(fx.evaluate(raw, ctx))
                    cached_val = cached_vals[pos] if pos < len(cached_vals) else None
                    has_cached = (cached_val is not None
                                  and not (isinstance(cached_val, str) and cached_val.startswith("#")))
                    if has_cached:
                        col_cached.setdefault(pos, {})[len(rows)] = _norm_value(cached_val)
                    if evaluated is None or (isinstance(evaluated, str) and evaluated.startswith("#")):
                        if has_cached:
                            evaluated = cached_val
                            col_fallback[pos] = col_fallback.get(pos, 0) + 1
                        else:
                            col_unsupported[pos] = col_unsupported.get(pos, 0) + 1
                    elif has_cached and not _values_match(evaluated, cached_val):
                        col_mismatch[pos] = col_mismatch.get(pos, 0) + 1
                        if len(mismatch_cells) < 500:
                            mismatch_cells.append({
                                "row_index": len(rows), "column": headers_all[pos],
                                "cached": _norm_value(cached_val),
                                "evaluated": _norm_value(evaluated)})
                    row[headers_all[pos]] = _norm_value(evaluated)
                else:
                    row[headers_all[pos]] = _norm_value(raw)
            rows.append(row)
        keep = [pos for pos in range(n_cols)
                if any(r.get(headers_all[pos]) is not None for r in rows)
                or (pos < len(header_vals) and header_vals[pos])]
        if not keep:
            keep = list(range(n_cols))
        headers = [headers_all[p] for p in keep]
        rows = [{h: r.get(h) for h in headers} for r in rows]
        provisional = [{"name": h, "label": h} for h in headers]
        classification = _classify_sheet(sheet_name, provisional, rows, False)
        columns: list[dict[str, Any]] = []
        for new_pos, pos in enumerate(keep):
            vals = [r[h] for r in rows for h in [headers[new_pos]]]
            ctype = _infer_type(vals)
            is_formula_col = pos in col_formula
            formula_text, base_row = col_formula.get(pos, (None, None))
            formula_status = (("unsupported" if col_unsupported.get(pos)
                               else "cached_fallback" if col_fallback.get(pos) else "evaluated")
                              if is_formula_col else None)
            confidence = _column_confidence(ctype, vals, None)
            columns.append({
                "name": headers[new_pos], "label": headers[new_pos], "type": ctype,
                "letter": get_column_letter(pos + 1), "dropdown_values": [],
                "is_calculated": bool(is_formula_col), "hidden": False,
                "formula": formula_text, "formula_base_row": base_row,
                "formula_status": formula_status,
                "fallback_cells": int(col_fallback.get(pos, 0)),
                "cached_mismatches": int(col_mismatch.get(pos, 0)),
                "confidence": confidence,
                "warning": (f"Only {round(confidence * 100)}% of values look like {ctype} — mixed data"
                            if rows and confidence < 0.8 else None),
                "is_pk": False,
            })
        pk_chosen = None
        for pos_c, c in enumerate(columns):
            vals = [r[c["name"]] for r in rows if r.get(c["name"]) is not None]
            if vals and len(set(map(str, vals))) == len(vals):
                if c["name"].strip().lower() == "id" or c["name"].strip().lower().endswith(("_id", " id")):
                    pk_chosen = pos_c
                    break
                if pk_chosen is None:
                    pk_chosen = pos_c
        if pk_chosen is not None:
            columns[pk_chosen]["is_pk"] = True
        is_junk = len(rows) == 0 or (len(columns) <= 1 and len(rows) <= 5)
        sheets_out.append({
            "sheet_name": sheet_name, "segment_index": 1,
            "range": f"A1:{get_column_letter(max(1, n_cols))}{entries[-1][0]}",
            "table_name": tname, "header_row": header_row, "classification": classification,
            "columns": columns, "rows": rows, "row_count": len(rows), "chart_count": 0,
            "suggested_include": (not is_junk and classification not in ("notes", "form", "dashboard")),
            "composite_key_candidates": _composite_key_candidates(columns, rows),
            "mismatch_cells": mismatch_cells,
            "excel_values": {
                headers_all[pos]: [col_cached.get(pos, {}).get(i) for i in range(len(rows))]
                for pos in col_cached if col_mismatch.get(pos)},
            "is_lookup_source": False,
        })

    relationships = suggest_relationships(sheets_out)
    warnings = _build_warnings(sheets_out, macros)
    warnings.insert(0, {
        "code": "streaming_path", "severity": "warning",
        "message": ("Large workbook parsed with the streaming reader: one table per sheet; "
                    "multi-table segmentation, group headers, dropdown validations, hidden "
                    "rows/columns and transposed-form conversion are unavailable on this path"),
    })
    return {
        "schema_version": SCHEMA_VERSION, "streaming": True,
        "filename": filename, "macro_detected": bool(macros), "macros": macros,
        "sheets": sheets_out, "relationships": relationships,
        "split_proposals": _split_proposals([s for s in sheets_out if len(s["rows"]) <= 5000]),
        "warnings": warnings,
    }


def parse_workbook(data: bytes, filename: str = "upload.xlsx") -> dict[str, Any]:
    macros = detect_macros(data)
    if filename.lower().endswith(".csv"):
        return _parse_csv(data, filename, macros)
    if Path(filename).suffix.lower() in _LEGACY_READERS:
        return _parse_legacy_values(data, filename, macros)
    if len(data) > _streaming_threshold_bytes():
        return _parse_streaming(data, filename, macros)

    wb = load_workbook(io.BytesIO(data), data_only=False)
    ref_sheets = _referenced_sheets(wb)
    defined_names: dict[str, str] = {}
    try:
        for _dn_name, _dn in wb.defined_names.items():
            if _dn is not None and getattr(_dn, "attr_text", None):
                defined_names[_dn_name] = _dn.attr_text
    except Exception:
        defined_names = {}
    # Excel Tables metadata for structured-reference resolution in formulas
    excel_tables: dict[str, dict] = {}
    for _ws in wb.worksheets:
        try:
            _tnames = list(_ws.tables.keys())
        except Exception:
            continue
        for _tname in _tnames:
            try:
                _tbl = _ws.tables[_tname]
            except Exception:
                continue
            _ref = getattr(_tbl, "ref", None) or (_tbl if isinstance(_tbl, str) else None)
            if not _ref:
                continue
            try:
                _min_col, _min_row, _max_col, _max_row = range_boundaries(_ref)
            except Exception:
                continue
            _hc = int(getattr(_tbl, "headerRowCount", 1) or 1) if not isinstance(_tbl, str) else 1
            _tot = int(getattr(_tbl, "totalsRowCount", 0) or 0) if not isinstance(_tbl, str) else 0
            _hdr = _min_row + _hc - 1
            excel_tables[str(_tname).upper()] = {
                "sheet": _ws.title, "min_col": _min_col, "max_col": _max_col,
                "header_row": _hdr, "data_start": _hdr + 1, "data_end": _max_row - _tot,
                "columns": [str(_ws.cell(row=_hdr, column=_c).value) if _ws.cell(row=_hdr, column=_c).value is not None else ""
                            for _c in range(_min_col, _max_col + 1)],
            }

    # ---- pass 1: raw sheets, segmented into blocks --------------------------
    raw_sheets: list[dict[str, Any]] = []
    has_formulas = False
    for ws in wb.worksheets:
        n_cols = ws.max_column or 0
        if n_cols == 0:
            continue
        validations = _validation_map(wb, ws)
        hidden_cols = {
            get_column_letter(ci) for ci in range(1, n_cols + 1)
            if getattr(ws.column_dimensions.get(get_column_letter(ci)), "hidden", False)
        }
        # Pre-scan every non-blank row once; blocks then share these entries.
        entries_by_row: dict[int, dict[str, Any]] = {}
        for r in range(1, (ws.max_row or 0) + 1):
            cells = [ws.cell(row=r, column=c) for c in range(1, n_cols + 1)]
            values = [c.value for c in cells]
            if all(v is None or (isinstance(v, str) and v.strip() == "") for v in values):
                continue
            entries_by_row[r] = {
                "excel_row": r,
                "by_letter": {get_column_letter(i + 1): v for i, v in enumerate(values)},
                "values": values,
                "formats": [c.number_format for c in cells],
                "formulas": [_is_formula(v) for v in values],
            }
            if any(entries_by_row[r]["formulas"]):
                has_formulas = True
        if not entries_by_row:
            # Chart-only / empty sheet: emit one empty segment so it stays
            # visible (and excludable) in Review instead of vanishing.
            blocks = [{"min_row": 1, "max_row": 1, "min_col": 1,
                       "max_col": max(1, n_cols), "header_row": 1, "kind": "empty"}]
            sheet_eval_rows: list[dict[str, Any]] = []
            header_vals = [ws.cell(row=1, column=c).value for c in range(1, n_cols + 1)]
            headers = _clean_headers(header_vals, n_cols)
            raw_sheets.append({
                "sheet_name": ws.title, "segment_index": 1,
                "range": f"A1:{get_column_letter(max(1, n_cols))}1",
                "header_row": 1, "headers_all": headers, "keep_idx": [0],
                "validations": validations, "raw_rows": [],
                "eval_rows": sheet_eval_rows,
                "chart_count": len(getattr(ws, "_charts", []) or []),
                "hidden_cols": hidden_cols,
                "is_lookup_source": False,
            })
            continue
        blocks = (_excel_table_blocks(ws)
                  or _split_adjacent_blocks(
                      ws,
                      _split_horizontal_blocks(ws, _vertical_blocks(ws, sorted(entries_by_row), n_cols), entries_by_row),
                      entries_by_row))
        sheet_eval_rows: list[dict[str, Any]] = []
        eval_seen: set[int] = set()
        for seg_idx, block in enumerate(blocks, start=1):
            header_row = block["header_row"]
            header_vals = [ws.cell(row=header_row, column=c).value for c in range(1, n_cols + 1)]
            headers = _clean_headers(header_vals, n_cols)
            # Blocks split from adjacent side-by-side layouts keep their own
            # plain headers — the row above is a block title, not a group header.
            if not block.get("adjacent_split"):
                headers = _apply_group_header(ws, header_row, headers)
            raw_rows: list[dict[str, Any]] = []
            headers_lower = {h.strip().lower() for h in headers}
            for r in range(header_row + 1, block["max_row"] + 1):
                entry = entries_by_row.get(r)
                if entry is None:
                    continue
                if r not in eval_seen:
                    eval_seen.add(r)
                    sheet_eval_rows.append(entry)
                dim = ws.row_dimensions.get(r) if hasattr(ws.row_dimensions, "get") else None
                hidden_row = bool(dim and getattr(dim, "hidden", False))
                footnote_row = len(raw_rows) >= 1 and _is_footnote_row(entry["values"], n_cols)
                repeated_row = len(raw_rows) >= 1 and _is_repeated_header(
                    entry["values"], headers_lower, block["min_col"], block["max_col"])
                section_row = len(raw_rows) >= 1 and _is_section_header(
                    entry["values"], block["min_col"], block["max_col"])
                if hidden_row or footnote_row or repeated_row or section_row or _is_totals_row(entry["values"], entry["formulas"]):
                    continue
                raw_rows.append(entry)
            # keep columns inside this block that have a header, data, or validation
            keep = []
            for ci in range(block["min_col"] - 1, block["max_col"]):
                has_val = any(rw["values"][ci] is not None for rw in raw_rows)
                has_header = bool(header_vals[ci]) if ci < len(header_vals) else False
                if has_val or has_header or (ci + 1) in validations:
                    keep.append(ci)
            if not keep:
                keep = list(range(block["min_col"] - 1, block["max_col"]))
            raw_sheets.append({
                "sheet_name": ws.title,
                "segment_index": seg_idx,
                "range": (f"{get_column_letter(block['min_col'])}{block['min_row']}:"
                          f"{get_column_letter(block['max_col'])}{block['max_row']}"),
                "header_row": header_row,
                "headers_all": headers,
                "keep_idx": keep,
                "validations": validations,  # 1-based col -> values
                "raw_rows": raw_rows,
                "eval_rows": sheet_eval_rows,
                "chart_count": len(getattr(ws, "_charts", []) or []),
                "hidden_cols": hidden_cols,
                "is_lookup_source": ws.title in ref_sheets and len(keep) <= 2,
            })

    # Cached-values workbook (C3.0 fallback): Excel's last-calculated results,
    # used only where our evaluator cannot compute a cell. Skipped entirely
    # for formula-free workbooks (avoids a second full load).
    wb_cached = None
    if has_formulas:
        try:
            wb_cached = load_workbook(io.BytesIO(data), data_only=True)
        except Exception:
            wb_cached = None

    # ---- pass 2: evaluate formulas -----------------------------------------
    tables_ctx: dict[str, list[dict[str, Any]]] = {}
    for rs in raw_sheets:
        lst = tables_ctx.setdefault(rs["sheet_name"], [])
        seen_rows = {rw["excel_row"] for rw in lst}
        for rw in rs.get("eval_rows") or rs["raw_rows"]:
            if rw["excel_row"] in seen_rows:
                continue
            seen_rows.add(rw["excel_row"])
            lst.append(
                {"by_letter": rw["by_letter"], "excel_row": rw["excel_row"],
                 "formulas_by_letter": {
                     get_column_letter(i + 1): v for i, v in enumerate(rw["values"]) if _is_formula(v)}}
            )

    sheets_out: list[dict[str, Any]] = []
    used_table_names: set[str] = set()
    # Shared across the whole parse: row-order evaluation means previous-row
    # formula cells are already cached when later rows reference them, so
    # long same-column chains (smoothing/recurrence columns) resolve in O(1)
    # instead of recursing to the depth cap and drifting.
    shared_eval_cache: dict = {}
    for rs in raw_sheets:
        keep = rs["keep_idx"]
        headers = [rs["headers_all"][i] for i in keep]
        letters = [get_column_letter(i + 1) for i in keep]
        rows: list[dict[str, Any]] = []
        formats_rows: list[list] = []
        col_formula: dict[int, tuple[str, int]] = {}  # keep_idx pos -> (formula, base_row)
        col_fallback: dict[int, int] = {}
        col_unsupported: dict[int, int] = {}
        col_mismatch: dict[int, int] = {}
        mismatch_cells: list[dict[str, Any]] = []
        col_cached: dict[int, dict[int, Any]] = {}
        cached_ws = (wb_cached[rs["sheet_name"]]
                     if wb_cached is not None and rs["sheet_name"] in wb_cached.sheetnames else None)
        for rw in rs["raw_rows"]:
            ctx = {
                "by_letter": rw["by_letter"],
                "formulas_by_letter": {
                    get_column_letter(i + 1): v
                    for i, v in enumerate(rw["values"]) if _is_formula(v)},
                "base_row": rw["excel_row"],
                "current_table": rs["sheet_name"],
                "current_excel_row": rw["excel_row"],
                "tables": tables_ctx,
                "defined_names": defined_names,
                "excel_tables": excel_tables,
                "_eval_cache": shared_eval_cache,
            }
            row: dict[str, Any] = {}
            for pos, ci in enumerate(keep):
                raw = rw["values"][ci]
                if _is_formula(raw):
                    col_formula.setdefault(pos, (raw, rw["excel_row"]))
                    # Array results scalarise to the anchor cell's top-left value.
                    evaluated = fx.first_scalar(fx.evaluate(raw, ctx))
                    cached_val = (cached_ws.cell(row=rw["excel_row"], column=ci + 1).value
                                  if cached_ws is not None else None)
                    has_cached = (cached_val is not None
                                  and not (isinstance(cached_val, str) and cached_val.startswith("#")))
                    if has_cached:
                        col_cached.setdefault(pos, {})[len(rows)] = _norm_value(cached_val)
                    if evaluated is None or (isinstance(evaluated, str) and evaluated.startswith("#")):
                        if has_cached:
                            evaluated = cached_val
                            col_fallback[pos] = col_fallback.get(pos, 0) + 1
                        else:
                            col_unsupported[pos] = col_unsupported.get(pos, 0) + 1
                    elif has_cached and not _values_match(evaluated, cached_val):
                        col_mismatch[pos] = col_mismatch.get(pos, 0) + 1
                        if len(mismatch_cells) < 500:
                            mismatch_cells.append({
                                "row_index": len(rows), "column": headers[pos],
                                "cached": _norm_value(cached_val),
                                "evaluated": _norm_value(evaluated),
                            })
                    row[headers[pos]] = _norm_value(evaluated)
                else:
                    row[headers[pos]] = _norm_value(raw)
            rows.append(row)
            formats_rows.append([rw["formats"][ci] if "formats" in rw else None for ci in keep])

        # Classification (provisional columns) + transposed-form conversion:
        # label/value sheets become a one-row table whose columns are the
        # labels and whose single record holds the values.
        provisional_cols = [{"name": h, "label": h} for h in headers]
        classification = _classify_sheet(rs["sheet_name"], provisional_cols, rows, rs["is_lookup_source"])
        converted_form = False
        if classification == "form" and len(headers) == 2:
            first_h, second_h = headers
            pairs = [(str(r.get(first_h)).strip(), r.get(second_h)) for r in rows
                     if isinstance(r.get(first_h), str) and str(r.get(first_h)).strip()]
            if len(pairs) >= 3:
                labels = [p[0] for p in pairs]
                headers = _clean_headers(labels, len(labels))
                rows = [{headers[i]: pairs[i][1] for i in range(len(pairs))}]
                letters = [""] * len(headers)
                keep = list(range(len(headers)))
                col_formula = {}
                col_mismatch = {}
                mismatch_cells = []
                col_cached = {}
                converted_form = True

        columns: list[dict[str, Any]] = []
        pk_chosen: int | None = None
        for pos, ci in enumerate(keep):
            col_1based = ci + 1
            dropdown = None if converted_form else rs["validations"].get(col_1based)
            vals = [r[headers[pos]] for r in rows]
            is_formula_col = pos in col_formula
            formula_text, base_row = col_formula.get(pos, (None, None))
            ctype = _infer_type(vals)
            fmt_kinds = ([_format_kind(formats_rows[ri][pos]) for ri in range(len(rows))]
                         if not converted_form and len(formats_rows) == len(rows) else [])
            _nn_idx = [i for i, v in enumerate(vals) if v is not None and v != ""]
            date_share = (sum(1 for i in _nn_idx if i < len(fmt_kinds) and fmt_kinds[i] == "date")
                          / len(_nn_idx)) if _nn_idx else 0.0
            # Mixed date representations in a date-named (or date-formatted) column:
            # Excel serial ints + ISO strings + DD-MM-YYYY text.
            # Normalise every value to ISO when the whole column converts.
            if not dropdown and ("date" in headers[pos].lower() or date_share >= 0.8):
                nn = [v for v in vals if v is not None]
                dash_fmt = "%d-%m-%Y"
                for v in nn:
                    if isinstance(v, str) and (m := DMY_RE.match(v.strip())):
                        if int(m.group(2)) > 12:
                            dash_fmt = "%m-%d-%Y"
                            break
                def _to_iso(v):
                    if isinstance(v, (int, float)) and not isinstance(v, bool) and 20000 < v < 80000:
                        return (date(1899, 12, 30) + timedelta(days=int(v))).isoformat()
                    if isinstance(v, str):
                        s = v.strip()
                        if DATE_STR_RE.match(s):
                            return s[:10]
                        if DMY_RE.match(s):
                            try:
                                return datetime.strptime(s, dash_fmt).date().isoformat()
                            except ValueError:
                                return None
                    return None

                if nn and all(_to_iso(v) is not None for v in nn):
                    for r in rows:
                        if r.get(headers[pos]) is not None:
                            r[headers[pos]] = _to_iso(r[headers[pos]])
                    ctype = "date"
            if not dropdown and ctype in ("integer", "number"):
                # Normalise locale-formatted numeric strings to real numbers
                # (leading-zero codes like "00123" are left untouched).
                for r in rows:
                    v = r.get(headers[pos])
                    if isinstance(v, str) and not re.fullmatch(r"-?0\d+", v.strip()):
                        parsed = _parse_locale_number(v)
                        if parsed is not None:
                            r[headers[pos]] = (int(parsed) if ctype == "integer"
                                                and float(parsed).is_integer() else parsed)
                vals = [r[headers[pos]] for r in rows]
            if dropdown:
                ctype = "enum"
            if is_formula_col:
                formula_status = ("unsupported" if col_unsupported.get(pos)
                                  else "cached_fallback" if col_fallback.get(pos) else "evaluated")
            else:
                formula_status = None
            confidence = _column_confidence(ctype, vals, dropdown)
            warning = (f"Only {round(confidence * 100)}% of values look like {ctype} — mixed data"
                       if rows and confidence < 0.8 else None)
            columns.append({
                "name": headers[pos],
                "label": headers[pos],
                "type": ctype,
                "letter": letters[pos],
                "dropdown_values": dropdown or [],
                "is_calculated": bool(is_formula_col),
                "hidden": get_column_letter(ci + 1) in (rs.get("hidden_cols") or set()),
                "formula": formula_text,
                "formula_base_row": base_row,
                "formula_status": formula_status,
                "fallback_cells": int(col_fallback.get(pos, 0)),
                "cached_mismatches": int(col_mismatch.get(pos, 0)),
                "confidence": confidence,
                "warning": warning,
                "is_pk": False,
            })
        # PK suggestion: *_id / id column that is unique & non-null, else first unique col
        candidates = []
        for pos, col in enumerate(columns):
            vals = [r[col["name"]] for r in rows if r.get(col["name"]) is not None]
            if vals and len(set(map(str, vals))) == len(vals):
                candidates.append(pos)
        for pos in candidates:
            lname = columns[pos]["name"].strip().lower()
            if lname == "id" or lname.endswith("_id") or lname.endswith(" id"):
                pk_chosen = pos
                break
        if pk_chosen is None and candidates:
            pk_chosen = candidates[0]
        if pk_chosen is not None:
            columns[pk_chosen]["is_pk"] = True

        base_slug = slugify(rs["sheet_name"])
        tname, n = base_slug, 2
        while tname in used_table_names:
            tname = f"{base_slug}_{n}"
            n += 1
        used_table_names.add(tname)

        # Sheets with no data rows, or a single stray column with a handful of
        # rows (Power View / dashboard / notes sheets), are almost never data
        # tables — suggest excluding them (user can still tick them back on).
        is_junk_sheet = len(rows) == 0 or (len(columns) <= 1 and len(rows) <= 5)
        # classification computed above (before optional form conversion)
        sheets_out.append({
            "sheet_name": rs["sheet_name"],
            "segment_index": rs.get("segment_index", 1),
            "range": rs.get("range"),
            "table_name": tname,
            "header_row": rs["header_row"],
            "classification": classification,
            "columns": columns,
            "rows": rows,
            "row_count": len(rows),
            "chart_count": rs["chart_count"],
            "suggested_include": (
                not rs["is_lookup_source"] and not is_junk_sheet
                and (classification not in ("notes", "form") or converted_form)
            ),
            "composite_key_candidates": _composite_key_candidates(columns, rows),
            "mismatch_cells": mismatch_cells,
            "excel_values": {
                headers[pos]: [col_cached.get(pos, {}).get(i) for i in range(len(rows))]
                for pos in col_cached if col_mismatch.get(pos)
            },
            "is_lookup_source": rs["is_lookup_source"],
        })

    relationships = suggest_relationships(sheets_out)
    return {
        "schema_version": SCHEMA_VERSION,
        "filename": filename,
        "macro_detected": bool(macros),
        "macros": macros,
        "sheets": sheets_out,
        "relationships": relationships,
        "split_proposals": _split_proposals(sheets_out),
        "warnings": _build_warnings(sheets_out, macros),
    }


def _parse_csv(data: bytes, filename: str, macros: list[str]) -> dict[str, Any]:
    try:
        text = data.decode("utf-8-sig")
    except UnicodeDecodeError:
        text = data.decode("latin-1")
    try:
        dialect = csv.Sniffer().sniff(text[:4096], delimiters=",;\t|")
    except csv.Error:
        dialect = csv.excel
    reader = list(csv.reader(io.StringIO(text), dialect))
    if not reader:
        return {"filename": filename, "macro_detected": False, "macros": [],
                "sheets": [], "relationships": [], "split_proposals": [], "warnings": [],
                "schema_version": SCHEMA_VERSION}
    headers = _clean_headers(reader[0], len(reader[0]))
    rows = []
    for raw in reader[1:]:
        if all(not c.strip() for c in raw):
            continue
        rows.append({headers[i]: _norm_value(raw[i] if i < len(raw) else None)
                     for i in range(len(headers))})
    columns = []
    pk_done = False
    for h in headers:
        vals = [r[h] for r in rows]
        is_pk = False
        if not pk_done and h.strip().lower().endswith("_id") and len(set(map(str, vals))) == len(vals) and vals:
            is_pk = pk_done = True
        csv_type = _infer_type(vals)
        if csv_type in ("integer", "number"):
            for r in rows:
                v = r.get(h)
                if isinstance(v, str) and not re.fullmatch(r"-?0\d+", v.strip()):
                    parsed_num = _parse_locale_number(v)
                    if parsed_num is not None:
                        r[h] = int(parsed_num) if csv_type == "integer" and float(parsed_num).is_integer() else parsed_num
            vals = [r[h] for r in rows]
        columns.append({"name": h, "label": h, "type": csv_type, "letter": "",
                        "dropdown_values": [], "is_calculated": False,
                        "formula": None, "formula_base_row": None,
                        "formula_status": None, "fallback_cells": 0, "cached_mismatches": 0,
                        "confidence": _column_confidence(csv_type, vals), "warning": None,
                        "is_pk": is_pk})
    sheet = {"sheet_name": "Sheet1", "table_name": "sheet1", "header_row": 1,
             "segment_index": 1, "range": None, "classification": "data",
             "columns": columns, "rows": rows, "row_count": len(rows),
             "chart_count": 0, "suggested_include": True, "is_lookup_source": False}
    return {"filename": filename, "macro_detected": bool(macros), "macros": macros,
            "sheets": [sheet], "relationships": [], "split_proposals": [],
            "schema_version": SCHEMA_VERSION,
            "warnings": _build_warnings([sheet], macros)}


def _singular(name: str) -> str:
    s = slugify(name)
    if s.endswith("ies"):
        return s[:-3] + "y"
    if s.endswith("s"):
        return s[:-1]
    return s


def _is_id_like(name: str) -> bool:
    s = slugify(name)
    return s == "id" or s.endswith("_id")


def _formula_key_column(formula: str, sheet: dict) -> str | None:
    """For =VLOOKUP(C2,...) / XLOOKUP(C2,...) return the header of the key column."""
    m = re.search(r"(?:VLOOKUP|XLOOKUP)\s*\(\s*\$?([A-Za-z]{1,3})\$?\d+", formula, re.IGNORECASE)
    if not m:
        return None
    letter = m.group(1).upper()
    for col in sheet["columns"]:
        if (col.get("letter") or "").upper() == letter:
            return col["name"]
    return None


def suggest_relationships(sheets: list[dict[str, Any]]) -> list[dict[str, Any]]:
    # index target PK columns + value sets
    targets: list[dict[str, Any]] = []
    for sh in sheets:
        if not sh["suggested_include"]:
            continue
        pk = next((c for c in sh["columns"] if c["is_pk"]), None)
        if pk:
            vals = {str(r.get(pk["name"])) for r in sh["rows"] if r.get(pk["name"]) is not None}
            targets.append({"table": sh["table_name"], "sheet": sh["sheet_name"],
                            "pk": pk["name"], "values": vals})

    rels: list[dict[str, Any]] = []
    seen: set[tuple] = set()

    def add(frm_t, frm_c, to_t, to_c, reason, score=0.8):
        key = (frm_t, frm_c, to_t, to_c)
        if key not in seen and frm_t != to_t:
            seen.add(key)
            rels.append({"from_table": frm_t, "from_column": frm_c,
                         "to_table": to_t, "to_column": to_c, "reason": reason,
                         "score": round(float(score), 2)})

    for sh in sheets:
        if not sh["suggested_include"]:
            continue
        for col in sh["columns"]:
            if col["is_pk"]:
                continue
            cname = col["name"]
            # formula-driven (VLOOKUP/XLOOKUP/INDEX+MATCH referencing another
            # sheet): the FK is the lookup-key column, not the result column.
            # Aggregate formulas (SUMIF/COUNTIF/...) are NOT relationships.
            if col.get("formula"):
                f = col["formula"]
                key_col = _formula_key_column(f, sh)
                m = re.search(r"MATCH\s*\(\s*\$?([A-Za-z]{1,3})\$?\d+", f, re.IGNORECASE)
                if key_col is None and m:
                    letter = m.group(1).upper()
                    key_col = next((c["name"] for c in sh["columns"]
                                    if (c.get("letter") or "").upper() == letter), None)
                if key_col:
                    for other in sheets:
                        if other["sheet_name"] != sh["sheet_name"] and other["sheet_name"] in f:
                            pk = next((c for c in other["columns"] if c["is_pk"]), other["columns"][0] if other["columns"] else None)
                            if pk:
                                add(sh["table_name"], key_col, other["table_name"], pk["name"],
                                    "Formula looks up this sheet", score=0.95)
            # name match with a target PK (id-like columns only, to avoid
            # matching shared dimension columns like "city")
            if _is_id_like(cname):
                for t in targets:
                    if cname == t["pk"]:
                        add(sh["table_name"], cname, t["table"], t["pk"], "Column name matches target key", score=0.9)
            # *_id naming matching a table name
            low = slugify(cname)
            if low.endswith("_id"):
                stem = low[:-3]
                for other in sheets:
                    if other["table_name"] == sh["table_name"]:
                        continue
                    if stem in (other["table_name"], _singular(other["table_name"]),
                                slugify(other["sheet_name"]), _singular(other["sheet_name"])):
                        pk = next((c for c in other["columns"] if c["is_pk"]), None)
                        if pk:
                            add(sh["table_name"], cname, other["table_name"], pk["name"],
                                "Name suggests a link to this table", score=0.8)
            # value-overlap inference (id-like columns only)
            if _is_id_like(cname):
                vals = {str(r.get(cname)) for r in sh["rows"] if r.get(cname) is not None}
                if len(vals) >= 2:
                    for t in targets:
                        if t["table"] == sh["table_name"] or not t["values"]:
                            continue
                        if not (_is_id_like(t["pk"]) or _is_id_like(cname)):
                            continue
                        overlap = len(vals & t["values"]) / len(vals)
                        if overlap >= 0.8:
                            add(sh["table_name"], cname, t["table"], t["pk"],
                                "Values match the target key", score=0.5 + 0.5 * overlap)
            # dropdown-source inference: enum values found in another table's
            # KEY column suggest a link (the enum stays usable as a static
            # list). Target must be the other table's PK or a fully-unique
            # column — peer fact tables sharing the same people dropdown
            # (projects.Owner vs tasks.Owner) are not FKs to each other.
            if col.get("type") == "enum" and col.get("dropdown_values"):
                enum_vals = {str(v) for v in col["dropdown_values"]}
                for other in sheets:
                    if other["table_name"] == sh["table_name"] or not other["suggested_include"]:
                        continue
                    for oc in other["columns"]:
                        oval_list = [r.get(oc["name"]) for r in other["rows"] if r.get(oc["name"]) is not None]
                        if not oval_list:
                            continue
                        oval = {str(v) for v in oval_list}
                        key_like = bool(oc.get("is_pk")) or len(oval) == len(oval_list)
                        if not key_like:
                            continue
                        coverage = len(enum_vals & oval) / len(enum_vals)
                        if coverage >= 0.8:
                            add(sh["table_name"], cname, other["table_name"], oc["name"],
                                "Dropdown values match this column", score=coverage)
    return rels
