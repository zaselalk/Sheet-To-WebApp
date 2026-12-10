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


def _datedif(a, b, unit):
    d1, d2 = _to_date(a), _to_date(b)
    if not d1 or not d2:
        return None
    u = str(unit).strip().upper()
    if u == "D":
        return (d2 - d1).days
    if u == "Y":
        years = d2.year - d1.year - (1 if (d2.month, d2.day) < (d1.month, d1.day) else 0)
        return years
    if u in ("M", "YM"):
        months = (d2.year - d1.year) * 12 + (d2.month - d1.month)
        if d2.day < d1.day:
            months -= 1
        return months if u == "M" else months % 12
    if u == "MD":
        if d2.day >= d1.day:
            return d2.day - d1.day
        prev_y, prev_m = (d2.year, d2.month - 1) if d2.month > 1 else (d2.year - 1, 12)
        return calendar.monthrange(prev_y, prev_m)[1] + d2.day - d1.day
    if u == "YD":
        def _anniv(y):
            return date(y, d1.month, min(d1.day, calendar.monthrange(y, d1.month)[1]))
        anchor = _anniv(d2.year)
        if anchor > d2:
            anchor = _anniv(d2.year - 1)
        return (d2 - anchor).days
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
    "DATEDIF": _datedif,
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
        return first_scalar(evaluate(value, subctx, depth + 1))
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
                values.append(first_scalar(_cached_eval(
                    ctx, (sheet, r.get("excel_row"), L), formulas[L],
                    _row_formulas_ctx(ctx, r, sheet), depth)))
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


def _cell_value(sheet_tok, col_letter, row_num, ctx, depth: int = 0, raw: bool = False) -> Any:
    """Cell value; formula cells are evaluated (scalarised unless raw=True,
    which preserves array results for spill references)."""
    def _ret(v):
        return v if raw else first_scalar(v)

    sheet = _sheet_name(sheet_tok, ctx.get("current_table"))
    current_formulas = ctx.get("formulas_by_letter", {}) or {}
    cur_key = (sheet, ctx.get("current_excel_row") or ctx.get("base_row"), col_letter)
    # same-row reference to a formula cell -> evaluate it first (chained calcs)
    if sheet == ctx.get("current_table") and row_num == ctx.get("base_row"):
        if col_letter in current_formulas:
            return _ret(_cached_eval(ctx, cur_key, current_formulas[col_letter], ctx, depth))
        return ctx.get("by_letter", {}).get(col_letter)
    # other-row reference
    for r in ctx.get("tables", {}).get(sheet or "", []):
        if r.get("excel_row") == row_num:
            r_formulas = r.get("formulas_by_letter", {}) or {}
            if col_letter in r_formulas:
                return _ret(_cached_eval(ctx, (sheet, row_num, col_letter),
                                         r_formulas[col_letter],
                                         _row_formulas_ctx(ctx, r, sheet), depth))
            return r.get("by_letter", {}).get(col_letter)
    if row_num == ctx.get("current_excel_row"):
        if col_letter in current_formulas:
            return _ret(_cached_eval(ctx, cur_key, current_formulas[col_letter], ctx, depth))
        return ctx.get("by_letter", {}).get(col_letter)
    if sheet == ctx.get("current_table"):
        # Fallback for freshly computed rows (no excel_row identity): the
        # reference is to the row being computed.
        if col_letter in current_formulas:
            return _ret(_cached_eval(ctx, cur_key, current_formulas[col_letter], ctx, depth))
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



class _EvalError(Exception):
    pass


_TOKEN_RE = re.compile(
    r"""\s*(?:
      (?P<num>\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?
    | (?P<str>"(?:[^"]|"")*")
    | (?P<qsheet>'(?:[^']|'')*')
    | (?P<ident>\$?[A-Za-z_\\][A-Za-z0-9_.$]*)
    | (?P<op><=|>=|<>|[+\-*/^&(),:!<>=\[\]#@%{};])
    )""",
    re.VERBOSE,
)
_CELL_TOKEN_RE = re.compile(r"^\$?([A-Za-z]{1,3})\$?(\d+)$")
_COL_TOKEN_RE = re.compile(r"^\$?([A-Za-z]{1,3})$")


def _tokenize(expr: str):
    tokens = []
    pos = 0
    while pos < len(expr):
        m = _TOKEN_RE.match(expr, pos)
        if not m or m.end() == pos:
            raise _EvalError(f"cannot tokenise at {expr[pos:pos + 12]!r}")
        pos = m.end()
        kind = m.lastgroup
        tokens.append((kind, m.group(kind)))
    tokens.append(("end", ""))
    return tokens


class _Parser:
    def __init__(self, tokens):
        self.toks = tokens
        self.i = 0

    def peek(self, ahead=0):
        j = min(self.i + ahead, len(self.toks) - 1)
        return self.toks[j]

    def next(self):
        tok = self.toks[self.i]
        if self.i < len(self.toks) - 1:
            self.i += 1
        return tok

    def expect_op(self, op):
        tok = self.next()
        if tok != ("op", op):
            raise _EvalError(f"expected {op!r}, got {tok!r}")

    def parse(self):
        node = self.parse_comparison(0)
        if self.peek()[0] != "end":
            raise _EvalError("trailing tokens")
        return node

    def parse_comparison(self, depth):
        node = self.parse_concat(depth)
        while self.peek()[0] == "op" and self.peek()[1] in ("=", "<>", "<=", ">=", "<", ">"):
            op = self.next()[1]
            rhs = self.parse_concat(depth)
            node = ("binop", op, node, rhs)
        return node

    def parse_concat(self, depth):
        node = self.parse_addsub(depth)
        while self.peek() == ("op", "&"):
            self.next()
            node = ("binop", "&", node, self.parse_addsub(depth))
        return node

    def parse_addsub(self, depth):
        node = self.parse_muldiv(depth)
        while self.peek()[0] == "op" and self.peek()[1] in ("+", "-"):
            op = self.next()[1]
            node = ("binop", op, node, self.parse_muldiv(depth))
        return node

    def parse_muldiv(self, depth):
        node = self.parse_power(depth)
        while self.peek()[0] == "op" and self.peek()[1] in ("*", "/"):
            op = self.next()[1]
            node = ("binop", op, node, self.parse_power(depth))
        return node

    def parse_power(self, depth):
        node = self.parse_unary(depth)
        while self.peek() == ("op", "^"):
            self.next()
            node = ("binop", "^", node, self.parse_unary(depth))
        return node

    def parse_unary(self, depth):
        if depth > 100:
            raise _EvalError("expression too deeply nested")
        tok = self.peek()
        if tok == ("op", "@"):
            self.next()
            return ("implicit", self.parse_unary(depth + 1))
        if tok[0] == "op" and tok[1] in ("-", "+"):
            self.next()
            return ("unary", tok[1], self.parse_unary(depth + 1))
        return self.parse_postfix(depth)

    def parse_postfix(self, depth):
        node = self.parse_primary(depth)
        while self.peek() in (("op", "%"), ("op", "#")):
            op = self.next()[1]
            if op == "#":
                if node[0] not in ("cell", "range"):
                    raise _EvalError("spill reference needs a cell/range anchor")
                node = ("spill", node)
            else:
                node = ("percent", node)
        return node

    def _cell_from_token(self, tok):
        m = _CELL_TOKEN_RE.match(tok)
        if not m:
            return None
        return m.group(1).upper(), int(m.group(2))

    def _col_from_token(self, tok):
        m = _COL_TOKEN_RE.match(tok)
        return m.group(1).upper() if m else None

    def _parse_ref_target(self, sheet):
        """Cell or range after an optional sheet prefix."""
        tok = self.next()
        if tok[0] == "ident":
            cell = self._cell_from_token(tok[1])
            if cell:
                col, row = cell
                if self.peek() == ("op", ":"):
                    self.next()
                    end_tok = self.next()
                    # optional sheet prefix on the end part (rare)
                    if self.peek() == ("op", "!"):
                        self.next()
                        end_tok = self.next()
                    end_cell = self._cell_from_token(end_tok[1]) if end_tok[0] == "ident" else None
                    if not end_cell:
                        raise _EvalError("bad range end")
                    return ("range", sheet, col, row, end_cell[0], end_cell[1])
                return ("cell", sheet, col, row)
            col = self._col_from_token(tok[1])
            if col and self.peek() == ("op", ":"):
                self.next()
                end_tok = self.next()
                if self.peek() == ("op", "!"):
                    self.next()
                    end_tok = self.next()
                end_col = self._col_from_token(end_tok[1]) if end_tok[0] == "ident" else None
                if not end_col:
                    raise _EvalError("bad column range end")
                return ("range", sheet, col, None, end_col, None)
        raise _EvalError("expected cell reference")

    def parse_primary(self, depth):
        kind, val = self.next()
        if kind == "num":
            if self.peek() == ("op", ":"):
                raise _EvalError("row ranges are unsupported")
            return ("num", float(val) if ("." in val or "e" in val.lower()) else int(val))
        if kind == "str":
            return ("str", val[1:-1].replace('""', '"'))
        if kind == "op" and val == "(":
            node = self.parse_comparison(depth + 1)
            self.expect_op(")")
            return node
        if kind == "op" and val == "{":
            rows_nodes: list[list] = []
            row_nodes: list = []
            while True:
                if self.peek() == ("op", "}"):
                    break
                if self.peek()[0] == "end":
                    raise _EvalError("unterminated array constant")
                row_nodes.append(self.parse_comparison(depth + 1))
                if self.peek() == ("op", ","):
                    self.next()
                    continue
                if self.peek() == ("op", ";"):
                    self.next()
                    rows_nodes.append(row_nodes)
                    row_nodes = []
                    continue
                break
            self.expect_op("}")
            rows_nodes.append(row_nodes)
            return ("arraylit", rows_nodes)
        if kind == "qsheet":
            self.expect_op("!")
            return self._parse_ref_target(val[1:-1].replace("''", "'"))
        if kind == "ident":
            # sheet-qualified reference?
            if self.peek() == ("op", "!"):
                self.next()
                return self._parse_ref_target(val)
            # function call?
            if self.peek() == ("op", "("):
                self.next()
                args = []
                if self.peek() != ("op", ")"):
                    while True:
                        if self.peek() in (("op", ","), ("op", ")")):
                            args.append(("blank",))
                        else:
                            args.append(self.parse_comparison(depth + 1))
                        if self.peek() == ("op", ","):
                            self.next()
                            continue
                        break
                self.expect_op(")")
                return ("call", val.upper(), args)
            # structured reference? Table[Column] / Table[[#Data],[Column]] / Table[@Column]
            if self.peek() == ("op", "["):
                self.next()
                segments: list[str] = []
                cur_parts: list[str] = []
                depth_b = 1
                while True:
                    k2, v2 = self.next()
                    if k2 == "end":
                        raise _EvalError("unterminated structured reference")
                    if (k2, v2) == ("op", "["):
                        depth_b += 1
                        cur_parts.append("[")
                    elif (k2, v2) == ("op", "]"):
                        depth_b -= 1
                        if depth_b == 0:
                            break
                        cur_parts.append("]")
                    elif (k2, v2) == ("op", ",") and depth_b == 1:
                        segments.append("".join(cur_parts))
                        cur_parts = []
                    else:
                        if cur_parts and k2 in ("ident", "num", "str", "qsheet") and cur_parts[-1] not in ("[", "#", "@"):
                            cur_parts.append(" ")
                        cur_parts.append(v2[1:-1].replace("''", "'") if k2 == "qsheet" else v2)
                segments.append("".join(cur_parts))
                return ("structured", val, segments)
            upper = val.upper().lstrip("$")
            if upper == "TRUE":
                return ("bool", True)
            if upper == "FALSE":
                return ("bool", False)
            cell = self._cell_from_token(val)
            if cell:
                self.i -= 1  # _parse_ref_target re-reads this token
                return self._parse_ref_target(None)
            col = self._col_from_token(val)
            if col and self.peek() == ("op", ":"):
                self.i -= 1
                return self._parse_ref_target(None)
            return ("name", val)
        raise _EvalError(f"unexpected token {(kind, val)!r}")


def _range_text(node) -> str:
    _kind, sheet, c1, r1, c2, r2 = node
    def part(col, row):
        return f"{col}{row if row is not None else ''}"
    rng = f"{part(c1, r1)}:{part(c2, r2)}"
    if not sheet:
        return rng
    if re.fullmatch(r"[A-Za-z_][A-Za-z0-9_.]*", sheet):
        return f"{sheet}!{rng}"
    return "'" + sheet.replace("'", "''") + f"'!{rng}"


def _to_serial(v):
    d = _to_date(v)
    if d is None:
        raise _EvalError("not a date")
    return float((d - date(1899, 12, 30)).days)


def _arith_num(v) -> float:
    if isinstance(v, bool):
        return 1.0 if v else 0.0
    if isinstance(v, (int, float)):
        return float(v)
    if isinstance(v, (datetime, date)):
        return _to_serial(v)
    if v is None:
        return 0.0
    if isinstance(v, str):
        s = v.strip()
        if s.endswith("%"):
            try:
                return float(s[:-1].replace(",", "")) / 100
            except ValueError:
                raise _EvalError("text in arithmetic")
        try:
            return float(s.replace(",", ""))
        except ValueError:
            raise _EvalError("text in arithmetic")
    raise _EvalError("non-numeric operand")


def _type_rank(v) -> int:
    if isinstance(v, bool):
        return 2
    if isinstance(v, (int, float)):
        return 0
    return 1


def _compare_vals(a, b) -> int:
    """Excel comparison ordering: numbers < text < logicals."""
    if isinstance(a, bool) or isinstance(b, bool):
        if isinstance(a, bool) and isinstance(b, bool):
            return (a > b) - (a < b)
        ra, rb = _type_rank(a), _type_rank(b)
        return (ra > rb) - (ra < rb)
    a_num = b_num = None
    try:
        a_num = _arith_num(a) if not isinstance(a, (datetime, date)) else _to_serial(a)
    except _EvalError:
        a_num = None
    try:
        b_num = _arith_num(b) if not isinstance(b, (datetime, date)) else _to_serial(b)
    except _EvalError:
        b_num = None
    # numeric strings only compare numerically against numbers, not text
    if a_num is not None and b_num is not None and not (isinstance(a, str) and isinstance(b, str)):
        return (a_num > b_num) - (a_num < b_num)
    if isinstance(a, str) and isinstance(b, str):
        la, lb = a.lower(), b.lower()
        return (la > lb) - (la < lb)
    ra, rb = _type_rank(a), _type_rank(b)
    if ra != rb:
        return (ra > rb) - (ra < rb)
    return 0


def _truthy(v) -> bool:
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float)):
        return v != 0
    if v is None:
        return False
    if isinstance(v, str):
        low = v.strip().lower()
        if low == "true":
            return True
        if low == "false":
            return False
    raise _EvalError("not a logical value")


def first_scalar(v):
    """Scalar (top-left) value of a possibly-array result — what a single
    cell shows when its formula spills."""
    while isinstance(v, list):
        if not v:
            return None
        v = v[0]
    return v


def _flat_values(v):
    if isinstance(v, list):
        out: list[Any] = []
        for x in v:
            out.extend(_flat_values(x))
        return out
    return [v]


def _values_of_arg(node, ctx, depth):
    """Flat values of a range-like argument (range / array constant / spill /
    array-returning call). Raises _EvalError for plain scalars."""
    if node[0] == "range":
        return _range_values(_range_text(node), ctx, depth)
    v = _eval_node(node, ctx, depth)
    if isinstance(v, list):
        return _flat_values(v)
    raise _EvalError("expected a range")


def _as_matrix(node, ctx, depth):
    """Argument as a list-of-rows matrix (ranges keep blank alignment)."""
    if node[0] == "range":
        sheet, rows, letters = _bounded_rows(node, ctx)
        return [[_row_cell_value(r, letter, ctx, sheet, depth) for letter in letters]
                for r in rows]
    if node[0] == "structured":
        return _as_matrix(_resolve_structured(node, ctx), ctx, depth)
    v = _eval_node(node, ctx, depth)
    if isinstance(v, list):
        if v and all(isinstance(x, list) for x in v):
            return [list(x) for x in v]
        return [[x] for x in v]
    return [[v]]


def _matrix_result(matrix):
    if not matrix:
        return []
    if len(matrix[0]) == 1:
        return [row[0] for row in matrix]
    return matrix


def _flatten_tagged(args, ctx, depth):
    """Evaluate argument nodes to (value, from_range) pairs."""
    out = []
    for a in args:
        if a[0] == "structured":
            resolved = _resolve_structured(a, ctx)
            if resolved[0] == "range":
                for v in _range_values(_range_text(resolved), ctx, depth):
                    out.append((v, True))
            else:
                out.append((_eval_node(resolved, ctx, depth), False))
            continue
        if a[0] == "name":
            defined = {str(k).upper(): v for k, v in (ctx.get("defined_names") or {}).items()}
            target = defined.get(str(a[1]).replace("$", "").upper())
            if target:
                sub = _Parser(_tokenize(str(target))).parse()
                if sub[0] == "range":
                    for v in _range_values(_range_text(sub), ctx, depth):
                        out.append((v, True))
                    continue
        if a[0] == "range":
            for v in _range_values(_range_text(a), ctx, depth):
                out.append((v, True))
        elif a[0] in ("arraylit", "spill"):
            for v in _flat_values(_eval_node(a, ctx, depth)):
                out.append((v, True))
        elif a[0] == "blank":
            continue
        else:
            v = _eval_node(a, ctx, depth)
            if isinstance(v, list):
                for x in _flat_values(v):
                    out.append((x, False))
            else:
                out.append((v, False))
    return out


def _bounded_rows(range_node, ctx):
    _kind, sheet_tok, c1, r1, c2, r2 = range_node
    sheet = _sheet_name(sheet_tok, ctx.get("current_table"))
    tables = ctx.get("tables", {})
    if sheet not in tables:
        raise _EvalError(f"unknown sheet {sheet!r}")
    rows = []
    for r in tables[sheet]:
        er = r.get("excel_row")
        if r1 is not None and er is not None and not (r1 <= er <= (r2 if r2 is not None else er)):
            continue
        rows.append(r)
    letters = _letters_between(c1, c2) if c2 else [c1]
    return sheet, rows, letters


def _row_cell_value(row, letter, ctx, sheet, depth):
    formulas = row.get("formulas_by_letter", {}) or {}
    if letter in formulas:
        return first_scalar(_cached_eval(ctx, (sheet, row.get("excel_row"), letter),
                            formulas[letter], _row_formulas_ctx(ctx, row, sheet), depth))
    return row.get("by_letter", {}).get(letter)


def _numeric_values(tagged, ctx, depth):
    nums = []
    for v, from_range in tagged:
        if isinstance(v, bool):
            if not from_range:
                nums.append(1.0 if v else 0.0)
        elif isinstance(v, (int, float)):
            nums.append(float(v))
        elif isinstance(v, str) and not from_range:
            try:
                nums.append(float(v.strip().replace(",", "")))
            except ValueError:
                continue
    return nums


def _eval_call(name: str, args: list, ctx: dict, depth: int):
    name = name.upper()
    if name.startswith("_XLFN."):
        name = name[len("_XLFN."):]
    # Lazy / special forms first
    if name == "IF":
        if len(args) < 2:
            raise _EvalError("IF needs at least 2 args")
        if _truthy(_eval_node(args[0], ctx, depth)):
            return _eval_node(args[1], ctx, depth)
        return _eval_node(args[2], ctx, depth) if len(args) > 2 else False
    if name in ("IFERROR", "IFNA"):
        if not args:
            raise _EvalError("IFERROR needs args")
        try:
            val = _eval_node(args[0], ctx, depth)
        except _EvalError:
            val = None
        if val is None and len(args) > 1:
            return _eval_node(args[1], ctx, depth)
        return val
    # Resolve structured references for all remaining handlers
    args = [_resolve_structured(a, ctx) if a[0] == "structured" else a for a in args]
    # ---- dynamic-array functions (C3): results are lists/matrices; a single
    # cell shows the top-left element (see first_scalar at import sites).
    if name == "RANDARRAY":
        raise _EvalError("volatile RANDARRAY unsupported (cached fallback)")
    if name == "FILTER":
        if len(args) < 2:
            raise _EvalError("FILTER needs at least 2 args")
        mat = _as_matrix(args[0], ctx, depth)
        inc = _as_matrix(args[1], ctx, depth)
        inc_flat = [row[0] if row else None for row in inc]
        if len(inc_flat) == len(mat):
            out_rows = [row for i, row in enumerate(mat) if _truthy(inc_flat[i])]
        elif mat and len(inc) == 1 and len(inc[0]) == len(mat[0]):
            keep = [_truthy(v) for v in inc[0]]
            out_rows = [[v for j, v in enumerate(row) if keep[j]] for row in mat]
        elif mat and len(inc_flat) == len(mat[0]):
            keep = [_truthy(v) for v in inc_flat]
            out_rows = [[v for j, v in enumerate(row) if keep[j]] for row in mat]
        else:
            raise _EvalError("FILTER include size mismatch")
        if not out_rows:
            if len(args) > 2 and args[2][0] != "blank":
                return _eval_node(args[2], ctx, depth)
            raise _EvalError("FILTER produced no rows")
        return _matrix_result(out_rows)
    if name == "UNIQUE":
        if not args:
            raise _EvalError("UNIQUE needs an array")
        mat = _as_matrix(args[0], ctx, depth)
        by_col = len(args) > 1 and args[1][0] != "blank" and _truthy(_eval_node(args[1], ctx, depth))
        exactly_once = len(args) > 2 and args[2][0] != "blank" and _truthy(_eval_node(args[2], ctx, depth))

        def _transpose(m):
            return [list(col) for col in zip(*m)] if m else []

        work = _transpose(mat) if by_col else mat
        counts: dict[tuple, int] = {}
        order: list[tuple] = []
        sig_rows: dict[tuple, list] = {}
        for row in work:
            sig = tuple(str(v) for v in row)
            if sig not in counts:
                order.append(sig)
                sig_rows[sig] = row
            counts[sig] = counts.get(sig, 0) + 1
        picked = [sig_rows[s] for s in order if counts[s] == 1] if exactly_once \
            else [sig_rows[s] for s in order]
        return _transpose(picked) if by_col else _matrix_result(picked)
    if name == "SORT":
        if not args:
            raise _EvalError("SORT needs an array")
        mat = _as_matrix(args[0], ctx, depth)
        sort_index = 1
        if len(args) > 1 and args[1][0] != "blank":
            sort_index = int(_num(_eval_node(args[1], ctx, depth)))
        descending = len(args) > 2 and args[2][0] != "blank" and _num(_eval_node(args[2], ctx, depth)) < 0
        by_col = len(args) > 3 and args[3][0] != "blank" and _truthy(_eval_node(args[3], ctx, depth))

        def _transpose(m):
            return [list(col) for col in zip(*m)] if m else []

        work = _transpose(mat) if by_col else mat
        idx = max(0, sort_index - 1)
        from functools import cmp_to_key

        def _cmp(a, b):
            av = a[idx] if idx < len(a) else None
            bv = b[idx] if idx < len(b) else None
            r = _compare_vals(av, bv)
            return -r if descending else r

        sorted_rows = sorted(work, key=cmp_to_key(_cmp))
        return _transpose(sorted_rows) if by_col else _matrix_result(sorted_rows)
    if name == "SORTBY":
        if len(args) < 3:
            raise _EvalError("SORTBY needs array + key(s)")
        mat = _as_matrix(args[0], ctx, depth)
        keys = []
        for i in range(1, len(args) - 1, 2):
            kvals = [row[0] if row else None for row in _as_matrix(args[i], ctx, depth)]
            order_v = _num(_eval_node(args[i + 1], ctx, depth)) if args[i + 1][0] != "blank" else 1
            keys.append((kvals, order_v < 0))
        from functools import cmp_to_key

        def _cmp_by(a_i, b_i):
            for kvals, desc in keys:
                av = kvals[a_i] if a_i < len(kvals) else None
                bv = kvals[b_i] if b_i < len(kvals) else None
                r = _compare_vals(av, bv)
                if r:
                    return -r if desc else r
            return 0

        order_idx = sorted(range(len(mat)), key=cmp_to_key(_cmp_by))
        return _matrix_result([mat[i] for i in order_idx])
    if name == "SEQUENCE":
        if not args or args[0][0] == "blank":
            raise _EvalError("SEQUENCE needs rows")
        n_rows = int(_num(_eval_node(args[0], ctx, depth)))
        n_cols = int(_num(_eval_node(args[1], ctx, depth))) if len(args) > 1 and args[1][0] != "blank" else 1
        start_v = _num(_eval_node(args[2], ctx, depth)) if len(args) > 2 and args[2][0] != "blank" else 1
        step_v = _num(_eval_node(args[3], ctx, depth)) if len(args) > 3 and args[3][0] != "blank" else 1
        vals = []
        for i in range(max(0, n_rows) * max(0, n_cols)):
            v = start_v + step_v * i
            vals.append(int(v) if float(v).is_integer() else v)
        matrix = [vals[r * n_cols:(r + 1) * n_cols] for r in range(max(0, n_rows))]
        return _matrix_result(matrix)
    if name in ("TAKE", "DROP"):
        if len(args) < 2:
            raise _EvalError(f"{name} needs array + count")
        mat = _as_matrix(args[0], ctx, depth)
        n_take = int(_num(_eval_node(args[1], ctx, depth)))
        if name == "TAKE":
            out_rows = mat[:n_take] if n_take >= 0 else mat[n_take:]
        else:
            out_rows = mat[n_take:] if n_take >= 0 else mat[:n_take]
        if len(args) > 2 and args[2][0] != "blank":
            n_cols_take = int(_num(_eval_node(args[2], ctx, depth)))
            if n_cols_take >= 0:
                out_rows = [row[:n_cols_take] for row in out_rows]
            else:
                out_rows = [row[n_cols_take:] for row in out_rows]
        return _matrix_result(out_rows)
    if name == "TRANSPOSE":
        if not args:
            raise _EvalError("TRANSPOSE needs an array")
        mat = _as_matrix(args[0], ctx, depth)
        return [list(col) for col in zip(*mat)] if mat else []
    if name == "TRUE":
        return True
    if name == "FALSE":
        return False
    if name in ("AND", "OR"):
        vals = []
        for v, from_range in _flatten_tagged(args, ctx, depth):
            if v is None or v == "":
                continue
            if isinstance(v, str) and from_range:
                continue
            vals.append(_truthy(v))
        if not vals:
            raise _EvalError("no logical values")
        return all(vals) if name == "AND" else any(vals)
    if name == "NOT":
        return not _truthy(_eval_node(args[0], ctx, depth))
    if name == "TEXTJOIN":
        if len(args) < 3:
            raise _EvalError("TEXTJOIN needs at least 3 args")
        delim = _excel_str(_eval_node(args[0], ctx, depth))
        ignore = _truthy(_eval_node(args[1], ctx, depth))
        texts = []
        for v, _fr in _flatten_tagged(args[2:], ctx, depth):
            if ignore and (v is None or v == ""):
                continue
            texts.append(_excel_str(v))
        return delim.join(texts)
    if name == "SUMPRODUCT":
        if len(args) < 2:
            raise _EvalError("SUMPRODUCT needs range arguments")
        lists = [_values_of_arg(a, ctx, depth) for a in args]
        n = min(len(lst) for lst in lists)
        return sum(math.prod(_num(lst[i]) for lst in lists) for i in range(n))
    if name in ("COUNTIF", "SUMIF", "AVERAGEIF"):
        if len(args) < 2:
            raise _EvalError(f"{name} needs a criteria range")
        crit = _eval_node(args[1], ctx, depth)
        crit_vals = _values_of_arg(args[0], ctx, depth)
        if name == "COUNTIF":
            return sum(1 for v in crit_vals if _criteria_match(v, crit))
        target = (_values_of_arg(args[2], ctx, depth)
                  if len(args) > 2 and args[2][0] in ("range", "arraylit", "spill", "call") else crit_vals)
        matched = [_num(target[i]) for i, v in enumerate(crit_vals)
                   if i < len(target) and _criteria_match(v, crit)
                   and isinstance(target[i], (int, float)) and not isinstance(target[i], bool)]
        if name == "SUMIF":
            return sum(matched)
        return (sum(matched) / len(matched)) if matched else 0
    if name in ("COUNTIFS", "SUMIFS", "AVERAGEIFS", "MAXIFS", "MINIFS"):
        start = 0 if name == "COUNTIFS" else 1
        if len(args) < start + 2 or (len(args) - start) % 2:
            raise _EvalError(f"{name} malformed")
        pairs = []
        for i in range(start, len(args), 2):
            pairs.append((_values_of_arg(args[i], ctx, depth),
                          _eval_node(args[i + 1], ctx, depth)))

        def _matches(row_i):
            return all(_criteria_match(vals[row_i], crit) for vals, crit in pairs)
        n = min(len(v) for v, _c in pairs)
        if name == "COUNTIFS":
            return sum(1 for i in range(n) if _matches(i))
        target = _values_of_arg(args[0], ctx, depth)
        matched = [_num(target[i]) for i in range(min(n, len(target)))
                   if _matches(i) and isinstance(target[i], (int, float)) and not isinstance(target[i], bool)]
        if name == "SUMIFS":
            return sum(matched)
        if name == "AVERAGEIFS":
            return (sum(matched) / len(matched)) if matched else 0
        if name == "MAXIFS":
            return max(matched) if matched else 0
        return min(matched) if matched else 0
    if name in ("VLOOKUP", "HLOOKUP"):
        if len(args) < 3 or args[1][0] != "range":
            raise _EvalError(f"{name} needs a lookup range")
        key = _eval_node(args[0], ctx, depth)
        idx = int(_num(_eval_node(args[2], ctx, depth)))
        sheet, rows, letters = _bounded_rows(args[1], ctx)
        if not (1 <= idx <= len(letters)):
            raise _EvalError("lookup column out of range")
        if name == "VLOOKUP":
            for r in rows:
                first = _row_cell_value(r, letters[0], ctx, sheet, depth)
                if first == key or str(first) == str(key):
                    return _row_cell_value(r, letters[idx - 1], ctx, sheet, depth)
        else:
            # HLOOKUP: first row is the key row
            if not rows:
                return None
            first_row = rows[0]
            for li, letter in enumerate(letters):
                first = _row_cell_value(first_row, letter, ctx, sheet, depth)
                if first == key or str(first) == str(key):
                    if idx > len(rows):
                        raise _EvalError("lookup row out of range")
                    return _row_cell_value(rows[idx - 1], letter, ctx, sheet, depth)
        return None
    if name == "XLOOKUP":
        if len(args) < 3 or args[1][0] != "range" or args[2][0] != "range":
            raise _EvalError("XLOOKUP needs lookup and return ranges")
        key = _eval_node(args[0], ctx, depth)
        look_vals = _range_values(_range_text(args[1]), ctx, depth)
        ret_vals = _range_values(_range_text(args[2]), ctx, depth)
        for i, v in enumerate(look_vals):
            if v == key or str(v) == str(key):
                return ret_vals[i] if i < len(ret_vals) else None
        return None
    if name == "INDEX":
        if len(args) < 2 or args[0][0] != "range":
            raise _EvalError("INDEX needs a range")
        _sheet, rows_b, letters_b = _bounded_rows(args[0], ctx)
        if len(args) >= 3:
            row_idx = int(_num(_eval_node(args[1], ctx, depth)))
            col_idx = int(_num(_eval_node(args[2], ctx, depth)))
            flat_idx = (row_idx - 1) * len(letters_b) + (col_idx - 1)
        else:
            flat_idx = int(_num(_eval_node(args[1], ctx, depth))) - 1
            if len(rows_b) == 1:
                pass  # single-row range: index is the column
            elif len(letters_b) == 1:
                pass  # single-column range: index is the row
            else:
                raise _EvalError("INDEX row form needs a single-row/column range")
        flat = _range_values(_range_text(args[0]), ctx, depth)
        return flat[flat_idx] if 0 <= flat_idx < len(flat) else None
    if name == "MATCH":
        if len(args) < 2 or args[1][0] != "range":
            raise _EvalError("MATCH needs a range")
        key = _eval_node(args[0], ctx, depth)
        vals = _range_values(_range_text(args[1]), ctx, depth)
        mtype = int(_num(_eval_node(args[2], ctx, depth))) if len(args) > 2 else 1
        if mtype == 0:
            for i, v in enumerate(vals):
                if v == key or str(v) == str(key):
                    return i + 1
            return None
        best = None
        for i, v in enumerate(vals):
            cmp_r = _compare_vals(v, key)
            if mtype > 0 and cmp_r <= 0:
                best = i
            elif mtype < 0 and cmp_r >= 0:
                best = i
        return best + 1 if best is not None else None
    if name in ("RANK.EQ", "RANK"):
        if len(args) < 2 or args[1][0] != "range":
            raise _EvalError("RANK needs a range")
        x_val = _num(_eval_node(args[0], ctx, depth))
        range_nums = [_num(v) for v in _range_values(_range_text(args[1]), ctx, depth)
                      if isinstance(v, (int, float)) and not isinstance(v, bool)]
        order = _num(_eval_node(args[2], ctx, depth)) if len(args) > 2 else 0
        if order == 1:
            return 1 + sum(1 for v in range_nums if v < x_val)
        return 1 + sum(1 for v in range_nums if v > x_val)
    if name == "OFFSET":
        if len(args) < 3:
            raise _EvalError("OFFSET needs at least 3 args")
        base = args[0]
        if base[0] == "cell":
            _bk, b_sheet, b_col, b_row = base
            base = ("range", b_sheet, b_col, b_row, b_col, b_row)
        if base[0] != "range":
            raise _EvalError("OFFSET needs a range base")
        _k, sheet, c1, r1, c2, r2 = base
        rows_n = int(_num(_eval_node(args[1], ctx, depth)))
        cols_n = int(_num(_eval_node(args[2], ctx, depth)))
        def _shift_col(c):
            if c is None:
                return None
            idx = 0
            for ch in c:
                idx = idx * 26 + (ord(ch) - 64)
            idx += cols_n
            out = ""
            while idx > 0:
                idx, rem = divmod(idx - 1, 26)
                out = chr(65 + rem) + out
            return out or "A"
        shifted = ("range", sheet, _shift_col(c1),
                   (r1 + rows_n if r1 is not None else None),
                   _shift_col(c2), (r2 + rows_n if r2 is not None else None))
        vals_off = _range_values(_range_text(shifted), ctx, depth)
        return vals_off[0] if vals_off else None
    if name in ("SUM", "AVERAGE", "MIN", "MAX", "COUNT", "COUNTA", "MEDIAN",
                "STDEV.S", "STDEV", "STDEVA", "STDEV.P", "STDEVP",
                "VAR.S", "VAR", "VAR.P", "VARP",
                "LARGE", "SMALL", "PERCENTILE.INC", "PERCENTILE"):
        tagged = _flatten_tagged(args, ctx, depth)
        if name == "COUNTA":
            return sum(1 for v, _fr in tagged if v is not None and v != "")
        if name in ("LARGE", "SMALL") or name.startswith("PERCENTILE"):
            # the k/p second argument must not pollute the numeric pool
            tagged = _flatten_tagged(args[:1], ctx, depth)
        nums = _numeric_values(tagged, ctx, depth)
        if name == "SUM":
            return sum(nums)
        if name == "COUNT":
            return len(nums)
        if name == "AVERAGE":
            if not nums:
                raise _EvalError("AVERAGE of empty")
            return sum(nums) / len(nums)
        if name == "MIN":
            return min(nums) if nums else 0
        if name == "MAX":
            return max(nums) if nums else 0
        if name == "MEDIAN":
            if not nums:
                raise _EvalError("MEDIAN of empty")
            ordered = sorted(nums)
            mid = len(ordered) // 2
            return ordered[mid] if len(ordered) % 2 else (ordered[mid - 1] + ordered[mid]) / 2
        if name in ("LARGE", "SMALL"):
            if len(args) < 2:
                raise _EvalError("LARGE/SMALL needs k")
            k = int(_num(_eval_node(args[1], ctx, depth)))
            ordered = sorted(nums, reverse=True) if name == "LARGE" else sorted(nums)
            return ordered[k - 1] if 1 <= k <= len(ordered) else 0
        if name.startswith("PERCENTILE"):
            if not nums or len(args) < 2:
                raise _EvalError("PERCENTILE needs values")
            p = _num(_eval_node(args[1], ctx, depth))
            ordered = sorted(nums)
            rank = p * (len(ordered) - 1)
            lo = int(math.floor(rank))
            hi = min(lo + 1, len(ordered) - 1)
            return ordered[lo] + (ordered[hi] - ordered[lo]) * (rank - lo)
        # VAR/STDEV family
        population = name in ("VARP", "VAR.P", "STDEV.P", "STDEVP")
        if population:
            if not nums:
                return 0
            mean = sum(nums) / len(nums)
            var = sum((v - mean) ** 2 for v in nums) / len(nums)
        else:
            if len(nums) < 2:
                return 0
            mean = sum(nums) / len(nums)
            var = sum((v - mean) ** 2 for v in nums) / (len(nums) - 1)
        return var ** 0.5 if name.startswith("STDEV") else var
    # Scalar helpers from HELPERS (ROUND, LEFT, YEAR, ...)
    helper = HELPERS.get(name)
    if helper is not None and callable(helper):
        scalar_args = []
        for a in args:
            if a[0] == "range":
                raise _EvalError(f"{name} does not accept a range here")
            scalar_args.append(_eval_node(a, ctx, depth) if a[0] != "blank" else None)
        try:
            return helper(*scalar_args)
        except _EvalError:
            raise
        except Exception as exc:
            raise _EvalError(str(exc)) from exc
    raise _EvalError(f"unsupported function {name}")


def _index_to_letter(idx: int) -> str:
    out = ""
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        out = chr(65 + rem) + out
    return out or "A"


def _resolve_structured(node, ctx):
    """Resolve a structured reference node to a cell/range node via the
    workbook's Excel Tables metadata in ctx['excel_tables']."""
    _k, table_name, segments = node
    meta = (ctx.get("excel_tables") or {}).get(str(table_name).upper())
    if not meta:
        raise _EvalError(f"unknown table {table_name!r}")
    this_row = False
    col_seg = None
    for seg in segments:
        s = str(seg).strip().strip("[]").strip()
        if s == "@" or s.startswith("@"):
            this_row = True
            s = s[1:].strip("[] ").strip()
            if not s:
                continue
        if s.startswith("#"):
            continue
        if s:
            col_seg = s.strip("'").strip()
    if not col_seg:
        raise _EvalError("structured reference has no column")
    cols = meta.get("columns") or []
    idx = next((i for i, label in enumerate(cols)
                if str(label).strip().lower() == col_seg.lower()), None)
    if idx is None:
        raise _EvalError(f"unknown table column {col_seg!r}")
    letter = _index_to_letter(meta["min_col"] + idx)
    if this_row:
        cur = ctx.get("current_excel_row") or ctx.get("base_row")
        if cur is None:
            raise _EvalError("this-row reference outside a row")
        return ("cell", meta["sheet"], letter, int(cur))
    return ("range", meta["sheet"], letter, meta["data_start"], letter, meta["data_end"])


def _apply_binop(op, left, right):
    if op == "&":
        return _excel_str(left) + _excel_str(right)
    if op in ("=", "<>", "<", ">", "<=", ">="):
        cmp_r = _compare_vals(left, right) if op != "=" else (0 if _compare_vals(left, right) == 0 else 1)
        return {"=": cmp_r == 0, "<>": cmp_r != 0, "<": cmp_r < 0,
                ">": cmp_r > 0, "<=": cmp_r <= 0, ">=": cmp_r >= 0}[op]
    ln = _to_serial(left) if isinstance(left, (datetime, date)) else _arith_num(left)
    rn = _to_serial(right) if isinstance(right, (datetime, date)) else _arith_num(right)
    if op == "+":
        return ln + rn
    if op == "-":
        return ln - rn
    if op == "*":
        return ln * rn
    if op == "/":
        if rn == 0:
            raise _EvalError("division by zero")
        return ln / rn
    if op == "^":
        return ln ** rn
    raise _EvalError(f"bad operator {op}")


def _eval_node(node, ctx, depth):
    kind = node[0]
    if kind in ("num", "str", "bool"):
        return node[1]
    if kind == "blank":
        return None
    if kind == "cell":
        _k, sheet, col, row = node
        return _cell_value(sheet, col, row, ctx, depth)
    if kind == "structured":
        resolved = _resolve_structured(node, ctx)
        if resolved[0] == "cell":
            return _eval_node(resolved, ctx, depth)
        _rk, r_sheet, c1, r1, c2, r2 = resolved
        cur = ctx.get("current_excel_row") or ctx.get("base_row")
        if c1 == c2 and r1 is not None and cur is not None and r1 <= cur <= r2:
            return _cell_value(r_sheet, c1, cur, ctx, depth)
        raise _EvalError("range used as a scalar")
    if kind == "range":
        raise _EvalError("range used as a scalar")
    if kind == "name":
        defined = {str(k).upper(): v for k, v in (ctx.get("defined_names") or {}).items()}
        target = defined.get(str(node[1]).replace("$", "").upper())
        if not target:
            raise _EvalError(f"unknown name {node[1]}")
        sub = _Parser(_tokenize(str(target))).parse()
        return _eval_node(sub, ctx, depth)
    if kind == "percent":
        v = _eval_node(node[1], ctx, depth)
        if isinstance(v, list):
            return [_arith_num(x) / 100 for x in _flat_values(v)]
        return _arith_num(v) / 100
    if kind == "unary":
        v = _eval_node(node[2], ctx, depth)
        if isinstance(v, list):
            return [(-_arith_num(x) if node[1] == "-" else _arith_num(x))
                    for x in _flat_values(v)]
        if isinstance(v, (datetime, date)):
            num = _to_serial(v)
        else:
            num = _arith_num(v)
        return -num if node[1] == "-" else num
    if kind == "arraylit":
        rows_nodes = node[1]
        matrix = [[first_scalar(_eval_node(c, ctx, depth)) for c in row] for row in rows_nodes]
        if len(matrix) == 1:
            return list(matrix[0])
        return matrix
    if kind == "spill":
        base = node[1]
        if base[0] == "cell":
            _k, b_sheet, b_col, b_row = base
            v = _cell_value(b_sheet, b_col, b_row, ctx, depth, raw=True)
            if isinstance(v, list):
                return v
            return [v] if v is not None else []
        if base[0] == "range":
            return _range_values(_range_text(base), ctx, depth)
        v = _eval_node(base, ctx, depth)
        return v if isinstance(v, list) else [v]
    if kind == "implicit":
        operand = node[1]
        if operand[0] == "range":
            _k, _s, c1, r1, c2, _r2 = operand
            vals = _range_values(_range_text(operand), ctx, depth)
            cur = ctx.get("current_excel_row") or ctx.get("base_row")
            if r1 is not None and cur is not None:
                width = len(_letters_between(c1, c2)) if c2 else 1
                idx = (cur - r1) * width
                if 0 <= idx < len(vals):
                    return vals[idx]
                raise _EvalError("implicit intersection out of range")
            return first_scalar(vals)
        return first_scalar(_eval_node(operand, ctx, depth))
    if kind == "binop":
        op = node[1]

        def _operand(n):
            if n[0] == "range":
                return _range_values(_range_text(n), ctx, depth)
            if n[0] == "structured":
                resolved = _resolve_structured(n, ctx)
                if resolved[0] == "range":
                    return _range_values(_range_text(resolved), ctx, depth)
            return _eval_node(n, ctx, depth)

        left = _operand(node[2])
        right = _operand(node[3])
        if isinstance(left, list) or isinstance(right, list):
            lf = _flat_values(left) if isinstance(left, list) else None
            rf = _flat_values(right) if isinstance(right, list) else None
            if lf is not None and rf is not None:
                if len(lf) == len(rf):
                    n_el = len(lf)
                elif len(lf) == 1:
                    n_el = len(rf)
                elif len(rf) == 1:
                    n_el = len(lf)
                else:
                    raise _EvalError("array size mismatch")
            elif lf is not None:
                n_el = len(lf)
            else:
                n_el = len(rf)
            out = []
            for i in range(n_el):
                lv = lf[i % len(lf)] if lf else left
                rv = rf[i % len(rf)] if rf else right
                out.append(_apply_binop(op, lv, rv))
            return out
        return _apply_binop(op, left, right)
    if kind == "call":
        return _eval_call(node[1], node[2], ctx, depth)
    raise _EvalError(f"bad node {kind}")


def evaluate(formula: str, ctx: dict, _depth: int = 0) -> Any:
    """Evaluate one Excel formula (with or without leading '=') in ctx.

    Tokenizer + AST parser (C3.1) — no string rewriting, no eval()."""
    if _depth > 50:
        return None
    try:
        expr = formula.strip()
        if expr.startswith("="):
            expr = expr[1:]
        expr = expr.replace("_xlfn.", "").replace("_xlpm.", "")
        if not expr:
            return None
        node = _Parser(_tokenize(expr)).parse()
        return _eval_node(node, ctx, _depth)
    except _EvalError:
        return None
    except RecursionError:
        return None
    except Exception:
        return None
