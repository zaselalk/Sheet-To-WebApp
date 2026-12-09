"""Minimal, safe Excel-formula evaluator.

Supports the formulas found in typical business spreadsheets:
arithmetic, comparisons, IF/AND/OR/NOT, SUM/AVERAGE/MIN/MAX/COUNT over
ranges, ROUND (half-up), ABS, VLOOKUP / XLOOKUP (exact match),
INDEX+MATCH is translated at a basic level, text concatenation with &,
and same-row / other-row cell references.

Cell references are resolved through a context:

    ctx = {
        "by_letter": {"A": value, "B": value, ...},   # current row
        "base_row": 2,                                 # row of the formula template
        "tables": {sheet_name: [ {"by_letter": {...}, "excel_row": 2}, ... ]},
        "current_excel_row": 2,
    }

A reference whose row == base_row resolves against the current row; any
other single-cell reference resolves against the matching excel_row in
the relevant table. Ranges resolve against all rows of the table.
"""
from __future__ import annotations

import re
from datetime import date, datetime, timedelta
from decimal import ROUND_HALF_UP, Decimal
from typing import Any

CELL_RE = re.compile(r"(?:('[^']+'|[A-Za-z_][A-Za-z0-9_]*)!)?(\$?)([A-Za-z]{1,3})(\$?)(\d+)")
RANGE_RE = re.compile(
    r"(?:('[^']+'|[A-Za-z_][A-Za-z0-9_.]*)!)?"
    r"(\$?[A-Za-z]{1,3}\$?\d*):(\$?[A-Za-z]{1,3}\$?\d*)"
)
FUNC_RANGE_RE = re.compile(
    r"\b(SUM|AVERAGE|MIN|MAX|COUNT|STDEV\.S|STDEV|STDEVA)\s*\(([^()]*)\)", re.IGNORECASE
)


def _col_to_letter(col: str) -> str:
    return re.sub(r"\d+$", "", col.replace("$", "").upper())


def _num(v: Any) -> float:
    if v is None or v == "":
        return 0.0
    if isinstance(v, bool):
        return 1.0 if v else 0.0
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).replace(",", ""))
    except ValueError:
        return 0.0


def _if(cond, a, b=None):
    return a if cond else b


def _and(*args):
    return all(args)


def _or(*args):
    return any(args)


def _round_excel(x, digits=0):
    q = Decimal(1).scaleb(-int(digits))
    return float(Decimal(str(_num(x))).quantize(q, rounding=ROUND_HALF_UP))


def _to_date(v):
    """Excel date value -> date: datetime/date, ISO string, or serial number."""
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, (int, float)) and not isinstance(v, bool) and 20000 < v < 80000:
        return date(1899, 12, 30) + timedelta(days=int(v))
    if isinstance(v, str):
        s = v.strip()
        for fmt in ("%Y-%m-%d", "%Y-%m-%dT%H:%M:%S", "%Y-%m-%d %H:%M:%S", "%d/%m/%Y", "%d-%m-%Y", "%m-%d-%Y"):
            try:
                return datetime.strptime(s, fmt).date()
            except ValueError:
                continue
    return None


def _text_format(v, pattern):
    pattern = str(pattern)
    d = _to_date(v)
    if d is not None and re.search(r"[ymd]", pattern.lower()):
        out = pattern
        out = out.replace("mmmm", d.strftime("%B")).replace("mmm", d.strftime("%b"))
        out = out.replace("yyyy", f"{d.year:04d}").replace("yy", f"{d.year % 100:02d}")
        out = out.replace("mm", f"{d.month:02d}").replace("m", str(d.month))
        out = out.replace("dd", f"{d.day:02d}").replace("d", str(d.day))
        return out
    if re.fullmatch(r"[#0,.]+", pattern):
        decimals = len(pattern.split(".")[1]) if "." in pattern else 0
        return f"{_num(v):,.{decimals}f}"
    return str(v)


HELPERS = {
    "__builtins__": {},
    "_if": _if, "_and": _and, "_or": _or, "NOT": lambda x: not x,
    "ROUND": _round_excel, "ABS": lambda x: abs(_num(x)),
    "TRUE": True, "FALSE": False,
    "YEAR": lambda v: (_to_date(v).year if _to_date(v) else None),
    "MONTH": lambda v: (_to_date(v).month if _to_date(v) else None),
    "DAY": lambda v: (_to_date(v).day if _to_date(v) else None),
    "TEXT": _text_format,
    "MIN": lambda *a: min((_num(x) for x in a), default=0),
    "MAX": lambda *a: max((_num(x) for x in a), default=0),
    "N": _num,
    "STANDARDIZE": lambda x, mean, sd: ((_num(x) - _num(mean)) / _num(sd) if _num(sd) else None),
}


def _split_outside_strings(expr: str, sep: str = "&") -> list[str]:
    parts, buf, in_str = [], [], False
    for ch in expr:
        if ch == '"':
            in_str = not in_str
            buf.append(ch)
        elif ch == sep and not in_str:
            parts.append("".join(buf))
            buf = []
        else:
            buf.append(ch)
    parts.append("".join(buf))
    return parts


def _split_args(argstr: str) -> list[str]:
    args, buf, depth, in_str = [], [], 0, False
    for ch in argstr:
        if ch == '"':
            in_str = not in_str
        elif not in_str:
            if ch == "(":
                depth += 1
            elif ch == ")":
                depth -= 1
            elif ch == "," and depth == 0:
                args.append("".join(buf).strip())
                buf = []
                continue
        buf.append(ch)
    if buf:
        args.append("".join(buf).strip())
    return args


def _find_call(expr: str, name: str):
    """Return (start, end_exclusive, argstring) for first NAME(...) outside strings."""
    m = re.search(r"(?<![A-Za-z0-9_.])" + re.escape(name) + r"\s*\(", expr, re.IGNORECASE)
    if not m:
        return None
    i = m.end()
    depth, in_str, start = 1, False, i
    while i < len(expr):
        ch = expr[i]
        if ch == '"':
            in_str = not in_str
        elif not in_str:
            if ch == "(":
                depth += 1
            elif ch == ")":
                depth -= 1
                if depth == 0:
                    return m.start(), i + 1, expr[start:i]
        i += 1
    return None


def _sheet_name(token: str | None, current_table: str | None) -> str | None:
    if not token:
        return current_table
    return token.strip("'").strip('"')


def _maybe_eval_formula(value, subctx: dict, depth: int):
    if isinstance(value, str) and value.startswith("="):
        return evaluate(value, subctx, depth + 1)
    return value


def _row_formulas_ctx(ctx: dict, row: dict, sheet: str | None) -> dict:
    sub = dict(ctx)
    sub["by_letter"] = row.get("by_letter", {})
    sub["formulas_by_letter"] = row.get("formulas_by_letter", {})
    sub["base_row"] = row.get("excel_row", ctx.get("base_row"))
    sub["current_excel_row"] = row.get("excel_row", ctx.get("current_excel_row"))
    if sheet:
        sub["current_table"] = sheet
    return sub


def _cached_eval(ctx: dict, key, formula: str, subctx: dict, depth: int):
    """Evaluate a formula cell at most once per context tree (also guards
    against exponential re-evaluation of chained/range formulas)."""
    cache = ctx.setdefault("_eval_cache", {})
    if key in cache:
        return cache[key]
    val = evaluate(formula, subctx, depth + 1)
    cache[key] = val
    return val


def _row_bounds(range_text: str):
    """(sheet_token, col1, col2, row1|None, row2|None) for a range, or None."""
    m = RANGE_RE.fullmatch(range_text.strip())
    if not m:
        return None
    def _digits(s):
        dm = re.search(r"(\d+)$", s or "")
        return int(dm.group(1)) if dm else None
    return (m.group(1), _col_to_letter(m.group(2)), _col_to_letter(m.group(3)),
            _digits(m.group(2)), _digits(m.group(3)))


def _range_values(range_text: str, ctx: dict, depth: int = 0) -> list[Any]:
    parsed = _row_bounds(range_text)
    if not parsed:
        return []
    sheet_tok, c1, c2, r1, r2 = parsed
    sheet = _sheet_name(sheet_tok, ctx.get("current_table"))
    rows = ctx.get("tables", {}).get(sheet or "", [])
    values: list[Any] = []
    for r in rows:
        er = r.get("excel_row")
        if r1 is not None and er is not None and not (r1 <= er <= (r2 if r2 is not None else er)):
            continue
        by = r.get("by_letter", {})
        formulas = r.get("formulas_by_letter", {})
        for L in _letters_between(c1, c2):
            if L in formulas:
                values.append(_cached_eval(
                    ctx, (sheet, r.get("excel_row"), L), formulas[L],
                    _row_formulas_ctx(ctx, r, sheet), depth))
            elif L in by and by[L] is not None and by[L] != "":
                values.append(by[L])
    return values


def _resolve_range(range_text: str, ctx: dict, depth: int = 0) -> list[Any]:
    return _range_values(range_text, ctx, depth)


def _letters_between(c1: str, c2: str) -> list[str]:
    def idx(s):
        n = 0
        for ch in s:
            n = n * 26 + (ord(ch) - 64)
        return n

    def name(n):
        s = ""
        while n:
            n, r = divmod(n - 1, 26)
            s = chr(65 + r) + s
        return s

    a, b = idx(c1), idx(c2)
    if b < a:
        a, b = b, a
    return [name(i) for i in range(a, b + 1)]


def _values_for_col_range(range_text: str, ctx: dict, depth: int = 0) -> list[float]:
    return [_num(v) for v in _resolve_range(range_text, ctx, depth)]


def _eval_lookup(func: str, argstr: str, ctx: dict, depth: int) -> Any:
    args = _split_args(argstr)
    if func.upper() == "VLOOKUP" and len(args) >= 3:
        key = evaluate(args[0], ctx, depth + 1)
        rng = args[1].strip()
        col_idx = int(_num(evaluate(args[2], ctx, depth + 1)))
        m = RANGE_RE.fullmatch(rng)
        rows = []
        sheet = ctx.get("current_table")
        c1 = c2 = None
        if m:
            sheet = _sheet_name(m.group(1), sheet)
            c1, c2 = _col_to_letter(m.group(2)), _col_to_letter(m.group(3))
        if not m:
            return None
        all_rows = ctx.get("tables", {}).get(sheet or "", [])
        if sheet not in ctx.get("tables", {}):
            return None

        def _in_bounds(r, _m=m):
            er = r.get("excel_row")
            if er is None:
                return True
            lo_m = re.search(r"(\d+)$", _m.group(2) or "")
            hi_m = re.search(r"(\d+)$", _m.group(3) or "")
            lo = int(lo_m.group(1)) if lo_m else None
            hi = int(hi_m.group(1)) if hi_m else None
            return lo is None or lo <= er <= (hi if hi is not None else er)

        rows = [r for r in all_rows if _in_bounds(r)]
        letters = _letters_between(c1, c2) if c1 else []
        for r in rows:
            by = r.get("by_letter", {})
            r_formulas = r.get("formulas_by_letter", {}) or {}

            def rv(letter, r=r, by=by, r_formulas=r_formulas):
                if letter in r_formulas:
                    return _cached_eval(ctx, (sheet, r.get("excel_row"), letter),
                                        r_formulas[letter],
                                        _row_formulas_ctx(ctx, r, sheet), depth)
                return by.get(letter)

            first = rv(letters[0]) if letters else None
            if str(first) == str(key) or first == key:
                target = letters[col_idx - 1] if 1 <= col_idx <= len(letters) else None
                return rv(target) if target else None
        return None
    if func.upper() == "XLOOKUP" and len(args) >= 2:
        key = evaluate(args[0], ctx, depth + 1)
        rng = args[1].strip()
        m = RANGE_RE.fullmatch(rng)
        sheet = ctx.get("current_table")
        c1 = c2 = None
        if m:
            sheet = _sheet_name(m.group(1), sheet)
            c1, c2 = _col_to_letter(m.group(2)), _col_to_letter(m.group(3))
        if not m:
            return None
        all_rows = ctx.get("tables", {}).get(sheet or "", [])
        if sheet not in ctx.get("tables", {}):
            return None

        def _in_bounds(r, _m=m):
            er = r.get("excel_row")
            if er is None:
                return True
            lo_m = re.search(r"(\d+)$", _m.group(2) or "")
            hi_m = re.search(r"(\d+)$", _m.group(3) or "")
            lo = int(lo_m.group(1)) if lo_m else None
            hi = int(hi_m.group(1)) if hi_m else None
            return lo is None or lo <= er <= (hi if hi is not None else er)

        rows = [r for r in all_rows if _in_bounds(r)]
        letters = _letters_between(c1, c2) if c1 else []
        for r in rows:
            by = r.get("by_letter", {})
            r_formulas = r.get("formulas_by_letter", {}) or {}

            def rv2(letter, r=r, by=by, r_formulas=r_formulas):
                if letter in r_formulas:
                    return _cached_eval(ctx, (sheet, r.get("excel_row"), letter),
                                        r_formulas[letter],
                                        _row_formulas_ctx(ctx, r, sheet), depth)
                return by.get(letter)

            first = rv2(letters[0]) if letters else None
            if str(first) == str(key) or first == key:
                return rv2(letters[1]) if len(letters) > 1 else first
        return None
    return None


def _cell_value(sheet_tok, col_letter, row_num, ctx, depth: int = 0) -> Any:
    sheet = _sheet_name(sheet_tok, ctx.get("current_table"))
    current_formulas = ctx.get("formulas_by_letter", {}) or {}
    cur_key = (sheet, ctx.get("current_excel_row") or ctx.get("base_row"), col_letter)
    # same-row reference to a formula cell -> evaluate it first (chained calcs)
    if sheet == ctx.get("current_table") and row_num == ctx.get("base_row"):
        if col_letter in current_formulas:
            return _cached_eval(ctx, cur_key, current_formulas[col_letter], ctx, depth)
        return ctx.get("by_letter", {}).get(col_letter)
    # other-row reference
    for r in ctx.get("tables", {}).get(sheet or "", []):
        if r.get("excel_row") == row_num:
            r_formulas = r.get("formulas_by_letter", {}) or {}
            if col_letter in r_formulas:
                return _cached_eval(ctx, (sheet, row_num, col_letter),
                                    r_formulas[col_letter],
                                    _row_formulas_ctx(ctx, r, sheet), depth)
            return r.get("by_letter", {}).get(col_letter)
    if row_num == ctx.get("current_excel_row"):
        if col_letter in current_formulas:
            return _cached_eval(ctx, cur_key, current_formulas[col_letter], ctx, depth)
        return ctx.get("by_letter", {}).get(col_letter)
    if sheet == ctx.get("current_table"):
        # Fallback for freshly computed rows (no excel_row identity): the
        # reference is to the row being computed.
        if col_letter in current_formulas:
            return _cached_eval(ctx, cur_key, current_formulas[col_letter], ctx, depth)
        return ctx.get("by_letter", {}).get(col_letter)
    return None


def _criteria_match(val, crit) -> bool:
    if isinstance(crit, str) and "*" in crit and not crit.startswith(("<", ">", "=")):
        pat = "^" + re.escape(crit).replace(r"\*", ".*") + "$"
        return re.match(pat, str(val or ""), re.IGNORECASE) is not None
    if isinstance(crit, str):
        m = re.match(r"^(<=|>=|<>|<|>|=)(.+)$", crit)
        if m:
            op, rhs = m.group(1), m.group(2)
            # date comparison when both sides parse as dates
            vd, rd = _to_date(val), _to_date(rhs)
            if vd is not None and rd is not None:
                left, right = vd, rd
            else:
                try:
                    left, right = float(val), float(rhs)
                except (TypeError, ValueError):
                    left, right = str(val), rhs
            return {"<": left < right, "<=": left <= right, ">": left > right,
                    ">=": left >= right, "<>": left != right, "=": left == right}[op]
    if isinstance(val, (int, float)) and isinstance(crit, (int, float)):
        return float(val) == float(crit)
    return str(val) == str(crit)


def _literal(v: Any) -> str:
    if isinstance(v, str):
        return repr(v)
    if v is None:
        return "0"
    if isinstance(v, bool):
        return "True" if v else "False"
    return repr(v)


def evaluate(formula: str, ctx: dict, _depth: int = 0) -> Any:
    """Evaluate one Excel formula (with or without leading '=') in ctx."""
    if _depth > 6:
        return None
    expr = formula.strip()
    if expr.startswith("="):
        expr = expr[1:]
    expr = expr.replace("_xlfn.", "").replace("_xlpm.", "")

    # VLOOKUP / XLOOKUP first (consume whole calls, replace with literal)
    for fname in ("VLOOKUP", "XLOOKUP"):
        while True:
            found = _find_call(expr, fname)
            if not found:
                break
            s, e, argstr = found
            val = _eval_lookup(fname, argstr, ctx, _depth)
            expr = expr[:s] + _literal(val) + expr[e:]

    # INDEX(range, MATCH(...)) basic translation
    found = _find_call(expr, "INDEX")
    if found:
        s, e, argstr = found
        args = _split_args(argstr)
        if len(args) >= 2:
            mv = _find_call(args[1], "MATCH")
            if mv:
                # extract MATCH argstring directly
                _, _, m_argstr = mv
                mparts = _split_args(m_argstr)
                key = evaluate(mparts[0], ctx, _depth + 1)
                vals = _resolve_range(mparts[1].strip(), ctx, _depth) if len(mparts) > 1 else []
                pos = next((i for i, v in enumerate(vals) if str(v) == str(key)), None)
                res_vals = _resolve_range(args[0].strip(), ctx, _depth)
                val = res_vals[pos] if pos is not None and pos < len(res_vals) else None
                expr = expr[:s] + _literal(val) + expr[e:]

    # IFERROR / IFNA: evaluate first arg; fall back when it errors (-> None)
    for fname in ("IFERROR", "IFNA"):
        while True:
            found = _find_call(expr, fname)
            if not found:
                break
            s, e, argstr = found
            eargs = _split_args(argstr)
            val = evaluate(eargs[0], ctx, _depth + 1) if eargs else None
            if val is None and len(eargs) > 1:
                val = evaluate(eargs[1], ctx, _depth + 1)
            expr = expr[:s] + _literal(val) + expr[e:]

    # COUNTIFS / SUMIFS: pairs of (range, criteria)
    for fname in ("COUNTIFS", "SUMIFS"):
        while True:
            found = _find_call(expr, fname)
            if not found:
                break
            s, e, argstr = found
            cargs = _split_args(argstr)
            pairs = []
            start = 1 if fname == "SUMIFS" else 0
            idx = start
            ok = len(cargs) > start + 1 and (len(cargs) - start) % 2 == 0
            if ok:
                for i in range(idx, len(cargs), 2):
                    crit = evaluate(cargs[i + 1], ctx, _depth + 1)
                    pairs.append((_range_values(cargs[i].strip(), ctx, _depth), crit))
            if not ok or not pairs:
                expr = expr[:s] + "0" + expr[e:]
                continue
            n = min(len(v) for v, _c in pairs)
            def _all_match(row_i):
                return all(_criteria_match(vals[row_i], crit) for vals, crit in pairs)
            if fname == "COUNTIFS":
                expr = expr[:s] + repr(sum(1 for i in range(n) if _all_match(i))) + expr[e:]
            else:
                sum_vals = _range_values(cargs[0].strip(), ctx, _depth)
                total = sum(_num(sum_vals[i]) for i in range(min(n, len(sum_vals))) if _all_match(i))
                expr = expr[:s] + repr(total) + expr[e:]

    # COUNTIF / SUMIF over ranges (criteria may be a cell ref or literal)
    for fname in ("COUNTIF", "SUMIF"):
        while True:
            found = _find_call(expr, fname)
            if not found:
                break
            s, e, argstr = found
            cargs = _split_args(argstr)
            if len(cargs) < 2:
                expr = expr[:s] + "0" + expr[e:]
                continue
            crit = evaluate(cargs[1], ctx, _depth + 1)
            crit_vals = _range_values(cargs[0].strip(), ctx, _depth)
            if fname == "COUNTIF":
                n = sum(1 for v in crit_vals if _criteria_match(v, crit))
                expr = expr[:s] + repr(n) + expr[e:]
            else:
                sum_vals = (_range_values(cargs[2].strip(), ctx, _depth)
                            if len(cargs) > 2 else crit_vals)
                total = sum(_num(sum_vals[i]) for i, v in enumerate(crit_vals)
                            if i < len(sum_vals) and _criteria_match(v, crit))
                expr = expr[:s] + repr(total) + expr[e:]

    # Aggregate functions over simple ranges: SUM(F4:F97) -> literal total.
    # (Regex match spans the whole call; nested-paren arguments are left for
    # the scalar helpers, e.g. MAX(1, MAX(0, x)).)
    def agg_repl(m: re.Match) -> str:
        fname = m.group(1).upper()
        argstr = m.group(2)
        if ":" not in argstr:
            return m.group(0)
        vals = _values_for_col_range(argstr.strip(), ctx, _depth)
        if fname == "SUM":
            return repr(sum(vals))
        if fname == "COUNT":
            return repr(len([v for v in vals if v != 0]))
        if fname == "AVERAGE":
            return repr(sum(vals) / len(vals)) if vals else "0"
        if fname == "MIN":
            return repr(min(vals)) if vals else "0"
        if fname == "MAX":
            return repr(max(vals)) if vals else "0"
        if fname.startswith("STDEV"):
            if len(vals) < 2:
                return "0"
            mean = sum(vals) / len(vals)
            var = sum((v - mean) ** 2 for v in vals) / (len(vals) - 1)
            return repr(var ** 0.5)
        return "0"

    expr = FUNC_RANGE_RE.sub(agg_repl, expr)

    # Function renames
    expr = re.sub(r"\bIF\s*\(", "_if(", expr, flags=re.IGNORECASE)
    expr = re.sub(r"\bAND\s*\(", "_and(", expr, flags=re.IGNORECASE)
    expr = re.sub(r"\bOR\s*\(", "_or(", expr, flags=re.IGNORECASE)
    expr = re.sub(r"\bNOT\s*\(", "_not(", expr, flags=re.IGNORECASE)
    HELPERS["_not"] = lambda x: not x

    # String concatenation & -> + (outside string literals)
    expr = "+".join(_split_outside_strings(expr, "&")) if "&" in expr else expr

    # Comparison operators: <> -> !=, lone = -> ==
    # (skip contents of string literals by splitting on quotes)
    chunks = expr.split('"')
    for i in range(0, len(chunks), 2):
        c = chunks[i]
        c = c.replace("<>", "!=")
        c = re.sub(r"(?<![<>=!])=(?!=)", "==", c)
        chunks[i] = c
    expr = '"'.join(chunks)

    expr = expr.replace("^", "**")
    expr = re.sub(r"\bTRUE\b", "True", expr, flags=re.IGNORECASE)
    expr = re.sub(r"\bFALSE\b", "False", expr, flags=re.IGNORECASE)

    # Cell references -> literals (outside string literals)
    chunks = expr.split('"')
    for i in range(0, len(chunks), 2):
        def cell_repl(m: re.Match) -> str:
            sheet_tok, _d1, col, _d2, row = m.groups()
            val = _cell_value(sheet_tok, col.upper(), int(row), ctx, _depth)
            return _literal(val)
        chunks[i] = CELL_RE.sub(cell_repl, chunks[i])
    expr = '"'.join(chunks)

    try:
        result = eval(expr, HELPERS, {})  # noqa: S307 - literals & helpers only
    except Exception:
        return None
    # Normalise Excel-ish results
    if isinstance(result, float) and result == int(result) and abs(result) < 1e15:
        # keep floats that came from money-ish calcs as float; ints stay int-like
        return result
    return result
