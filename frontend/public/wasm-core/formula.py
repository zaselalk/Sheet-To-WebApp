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

import calendar
import math
import re
import statistics
from datetime import date, datetime, timedelta
from decimal import ROUND_HALF_UP, Decimal
from typing import Any

CELL_RE = re.compile(r"(?:('[^']+'|[A-Za-z_][A-Za-z0-9_]*)!)?(\$?)([A-Za-z]{1,3})(\$?)(\d+)")
RANGE_RE = re.compile(
    r"(?:('[^']+'|[A-Za-z_][A-Za-z0-9_.]*)!)?"
    r"(\$?[A-Za-z]{1,3}\$?\d*):(\$?[A-Za-z]{1,3}\$?\d*)"
)
FUNC_RANGE_RE = re.compile(
    r"\b(SUM|AVERAGE|MIN|MAX|COUNT|STDEV\.S|STDEV\.P|STDEVP|STDEV|STDEVA|MEDIAN|LARGE|SMALL|PERCENTILE\.INC|PERCENTILE|VAR\.S|VAR\.P|VARP|VAR)\s*\(([^()]*)\)", re.IGNORECASE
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


def _excel_str(v) -> str:
    if v is None:
        return ""
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v)


def _shift_months(d: date, months: int) -> date:
    total = (d.year * 12 + (d.month - 1)) + int(months)
    year, month0 = divmod(total, 12)
    month = month0 + 1
    day = min(d.day, calendar.monthrange(year, month)[1])
    return date(year, month, day)


def _edate(v, months):
    d = _to_date(v)
    return _shift_months(d, int(_num(months))).isoformat() if d else None


def _eomonth(v, months):
    d = _to_date(v)
    if not d:
        return None
    shifted = _shift_months(date(d.year, d.month, 1), int(_num(months)))
    last = calendar.monthrange(shifted.year, shifted.month)[1]
    return date(shifted.year, shifted.month, last).isoformat()


def _networkdays(a, b):
    da, db = _to_date(a), _to_date(b)
    if not da or not db:
        return None
    sign = 1
    if db < da:
        da, db = db, da
        sign = -1
    count = 0
    cur = da
    while cur <= db:
        if cur.weekday() < 5:
            count += 1
        cur += timedelta(days=1)
    return sign * count


def _workday(start, days):
    d = _to_date(start)
    if not d:
        return None
    n = int(_num(days))
    step = 1 if n >= 0 else -1
    remaining = abs(n)
    cur = d
    while remaining:
        cur += timedelta(days=step)
        if cur.weekday() < 5:
            remaining -= 1
    return cur.isoformat()


def _log_excel(x, base=10):
    try:
        return math.log(_num(x), _num(base))
    except (ValueError, ZeroDivisionError):
        return None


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
    # text functions
    "LEFT": lambda s, n=1: _excel_str(s)[:int(_num(n))],
    "RIGHT": lambda s, n=1: (_excel_str(s)[-int(_num(n)):] if int(_num(n)) > 0 else ""),
    "MID": lambda s, start, n: _excel_str(s)[max(0, int(_num(start)) - 1): max(0, int(_num(start)) - 1) + int(_num(n))],
    "LEN": lambda s: len(_excel_str(s)),
    "UPPER": lambda s: _excel_str(s).upper(),
    "LOWER": lambda s: _excel_str(s).lower(),
    "TRIM": lambda s: re.sub(r"\s+", " ", _excel_str(s)).strip(),
    "CONCAT": lambda *a: "".join(_excel_str(x) for x in a),
    "CONCATENATE": lambda *a: "".join(_excel_str(x) for x in a),
    # date functions
    "EDATE": _edate,
    "EOMONTH": _eomonth,
    "NETWORKDAYS": lambda a, b, *rest: _networkdays(a, b),
    "WORKDAY": _workday,
    "TODAY": lambda: date.today().isoformat(),
    "NOW": lambda: datetime.now().isoformat(timespec="seconds"),
    # math / stats scalar helpers
    "ROUNDUP": lambda x, d=0: float(Decimal(str(_num(x))).quantize(Decimal(1).scaleb(-int(d)), rounding="ROUND_UP")),
    "ROUNDDOWN": lambda x, d=0: float(Decimal(str(_num(x))).quantize(Decimal(1).scaleb(-int(d)), rounding="ROUND_DOWN")),
    "INT": lambda x: math.floor(_num(x)),
    "MOD": lambda x, y: (_num(x) - _num(y) * math.floor(_num(x) / _num(y))) if _num(y) else None,
    "LOG": _log_excel,
    "LN": lambda x: (math.log(_num(x)) if _num(x) > 0 else None),
    "EXP": lambda x: math.exp(_num(x)),
    "SQRT": lambda x: (math.sqrt(_num(x)) if _num(x) >= 0 else None),
    "NORM.S.INV": lambda p: statistics.NormalDist().inv_cdf(_num(p)),
    "NORM.INV": lambda x, mean, sd: _num(mean) + _num(sd) * statistics.NormalDist().inv_cdf(_num(x)),
    "_norm_s_inv": lambda p: statistics.NormalDist().inv_cdf(_num(p)),
    "_norm_inv": lambda x, mean, sd: _num(mean) + _num(sd) * statistics.NormalDist().inv_cdf(_num(x)),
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

    # TEXTJOIN(delimiter, ignore_empty, range-or-values...)
    while True:
        found = _find_call(expr, "TEXTJOIN")
        if not found:
            break
        s, e, argstr = found
        targs = _split_args(argstr)
        if len(targs) < 3:
            expr = expr[:s] + _literal("") + expr[e:]
            continue
        delim = _excel_str(evaluate(targs[0], ctx, _depth + 1))
        ignore_empty = bool(evaluate(targs[1], ctx, _depth + 1))
        joined_vals: list = []
        for a in targs[2:]:
            if ":" in a:
                joined_vals.extend(_range_values(a.strip(), ctx, _depth))
            else:
                joined_vals.append(evaluate(a, ctx, _depth + 1))
        texts = [_excel_str(v) for v in joined_vals
                 if not (ignore_empty and (v is None or v == ""))]
        expr = expr[:s] + _literal(delim.join(texts)) + expr[e:]

    # SUMPRODUCT(range, range, ...) — range arguments only; anything else is
    # left untouched so the final eval fails soft (None -> cached fallback).
    while True:
        found = _find_call(expr, "SUMPRODUCT")
        if not found:
            break
        s, e, argstr = found
        pargs = _split_args(argstr)
        if len(pargs) < 2 or not all(":" in a for a in pargs):
            break
        lists = [_range_values(a.strip(), ctx, _depth) for a in pargs]
        n_prod = min(len(lst) for lst in lists)
        total_prod = sum(math.prod(_num(lst[i]) for lst in lists) for i in range(n_prod))
        expr = expr[:s] + repr(total_prod) + expr[e:]

    # RANK.EQ(x, range, [order]) / RANK(...)
    for fname in ("RANK.EQ", "RANK"):
        while True:
            found = _find_call(expr, fname)
            if not found:
                break
            s, e, argstr = found
            rargs = _split_args(argstr)
            if len(rargs) < 2:
                expr = expr[:s] + "0" + expr[e:]
                continue
            x_val = _num(evaluate(rargs[0], ctx, _depth + 1))
            range_nums = [_num(v) for v in _range_values(rargs[1].strip(), ctx, _depth)
                          if isinstance(v, (int, float)) and not isinstance(v, bool)]
            order = _num(evaluate(rargs[2], ctx, _depth + 1)) if len(rargs) > 2 else 0
            if order == 1:
                rank = 1 + sum(1 for v in range_nums if v < x_val)
            else:
                rank = 1 + sum(1 for v in range_nums if v > x_val)
            expr = expr[:s] + repr(rank) + expr[e:]

    # COUNTIFS / SUMIFS / AVERAGEIFS / MAXIFS / MINIFS: (range, criteria) pairs
    for fname in ("COUNTIFS", "SUMIFS", "AVERAGEIFS", "MAXIFS", "MINIFS"):
        while True:
            found = _find_call(expr, fname)
            if not found:
                break
            s, e, argstr = found
            cargs = _split_args(argstr)
            pairs = []
            start = 0 if fname == "COUNTIFS" else 1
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
                target_vals = _range_values(cargs[0].strip(), ctx, _depth)
                matched_nums = [
                    _num(target_vals[i]) for i in range(min(n, len(target_vals)))
                    if _all_match(i) and isinstance(target_vals[i], (int, float))
                    and not isinstance(target_vals[i], bool)
                ]
                if fname == "SUMIFS":
                    agg_val = sum(matched_nums)
                elif fname == "AVERAGEIFS":
                    agg_val = (sum(matched_nums) / len(matched_nums)) if matched_nums else 0
                elif fname == "MAXIFS":
                    agg_val = max(matched_nums) if matched_nums else 0
                else:  # MINIFS
                    agg_val = min(matched_nums) if matched_nums else 0
                expr = expr[:s] + repr(agg_val) + expr[e:]

    # COUNTIF / SUMIF / AVERAGEIF over ranges (criteria may be a cell ref or literal)
    for fname in ("COUNTIF", "SUMIF", "AVERAGEIF"):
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
                matched = [_num(sum_vals[i]) for i, v in enumerate(crit_vals)
                           if i < len(sum_vals) and _criteria_match(v, crit)
                           and isinstance(sum_vals[i], (int, float)) and not isinstance(sum_vals[i], bool)]
                if fname == "AVERAGEIF":
                    agg_val = (sum(matched) / len(matched)) if matched else 0
                else:
                    agg_val = sum(matched)
                expr = expr[:s] + repr(agg_val) + expr[e:]

    # Aggregate functions over simple ranges: SUM(F4:F97) -> literal total.
    # (Regex match spans the whole call; nested-paren arguments are left for
    # the scalar helpers, e.g. MAX(1, MAX(0, x)).)
    def agg_repl(m: re.Match) -> str:
        fname = m.group(1).upper()
        argstr = m.group(2)
        if ":" not in argstr:
            return m.group(0)
        parts = _split_args(argstr)
        vals = _values_for_col_range(parts[0].strip(), ctx, _depth)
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
        if fname in ("LARGE", "SMALL") and len(parts) > 1:
            k = int(_num(evaluate(parts[1], ctx, _depth + 1)))
            ordered = sorted(vals, reverse=True) if fname == "LARGE" else sorted(vals)
            return repr(ordered[k - 1]) if 1 <= k <= len(ordered) else "0"
        if fname.startswith("PERCENTILE") and len(parts) > 1:
            if not vals:
                return "0"
            p = _num(evaluate(parts[1], ctx, _depth + 1))
            ordered = sorted(vals)
            rank = p * (len(ordered) - 1)
            lo = int(math.floor(rank))
            hi = min(lo + 1, len(ordered) - 1)
            frac = rank - lo
            return repr(ordered[lo] + (ordered[hi] - ordered[lo]) * frac)
        if fname == "MEDIAN":
            if not vals:
                return "0"
            ordered = sorted(vals)
            mid = len(ordered) // 2
            return repr(ordered[mid] if len(ordered) % 2 else (ordered[mid - 1] + ordered[mid]) / 2)
        if fname.startswith("VAR") or fname.startswith("STDEV"):
            if fname in ("VARP", "VAR.P", "STDEV.P", "STDEVP"):
                if not vals:
                    return "0"
                mean = sum(vals) / len(vals)
                var = sum((v - mean) ** 2 for v in vals) / len(vals)
            else:  # sample variants: VAR.S / VAR / STDEV.S / STDEV
                if len(vals) < 2:
                    return "0"
                mean = sum(vals) / len(vals)
                var = sum((v - mean) ** 2 for v in vals) / (len(vals) - 1)
            return repr(var ** 0.5) if fname.startswith("STDEV") else repr(var)
        return "0"

    expr = FUNC_RANGE_RE.sub(agg_repl, expr)

    # Function renames
    expr = re.sub(r"\bNORM\.S\.INV\s*\(", "_norm_s_inv(", expr, flags=re.IGNORECASE)
    expr = re.sub(r"\bNORM\.INV\s*\(", "_norm_inv(", expr, flags=re.IGNORECASE)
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
