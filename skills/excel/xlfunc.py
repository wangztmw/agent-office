"""Excel 函数库：注册表 ``FUNCS`` + 具体实现。

约定
----
* 普通函数签名 ``fn(args: list) -> value``，其中 ``args`` 是**已求值**的参数，
  区域参数是二维列表。
* 需要惰性求值的函数（IF / IFERROR / AND / OR）不放进 ``FUNCS``，由
  ``formula.Book._call_lazy`` 处理（见 ``LAZY``）。
* 不认识的函数由 ``Book`` 记日志 ``unsupported:FN`` 并返回 ``#NAME?``。
"""

from __future__ import annotations

import datetime as _dt
import math
import re

from .xlval import (
    Err,
    as_grid,
    compare,
    date_to_serial,
    err,
    excel_text_format,
    first_err,
    flat,
    is_err,
    iter_values,
    scalar,
    serial_to_date,
    to_bool,
    to_date,
    to_num,
    to_text,
)

FUNCS: dict[str, object] = {}
LAZY = {"IF", "IFERROR", "IFNA", "AND", "OR"}


def func(*names: str):
    """注册函数名（可多个别名）。"""

    def deco(fn):
        for n in names:
            FUNCS[n] = fn
        return fn

    return deco


# --------------------------------------------------------------------------- #
# 参数辅助
# --------------------------------------------------------------------------- #


def A(args, i, default=None):
    """取第 i 个参数并降为标量。"""
    return scalar(args[i]) if len(args) > i else default


def N(args, i, default=0.0):
    """取第 i 个参数并转数字。"""
    return to_num(A(args, i, default))


def _nums(args):
    """数字序列（忽略文本/布尔/空），有错误值则返回错误。"""
    e = first_err(args)
    if e is not None:
        return e
    out = []
    for v in iter_values(args):
        if v is None or v == "" or isinstance(v, bool):
            continue
        if isinstance(v, (int, float)):
            out.append(float(v))
        elif isinstance(v, str):
            n = to_num(v)
            if not is_err(n):
                out.append(n)
    return out


def _is_blank(v) -> bool:
    return v is None or (isinstance(v, str) and v.strip() == "")


# --------------------------------------------------------------------------- #
# 数学
# --------------------------------------------------------------------------- #


@func("SUM")
def _sum(args):
    ns = _nums(args)
    return ns if is_err(ns) else float(sum(ns))


@func("PRODUCT")
def _product(args):
    ns = _nums(args)
    if is_err(ns):
        return ns
    p = 1.0
    for x in ns:
        p *= x
    return p


@func("AVERAGE")
def _average(args):
    ns = _nums(args)
    if is_err(ns):
        return ns
    return float(sum(ns) / len(ns)) if ns else err("#DIV/0!")


@func("MEDIAN")
def _median(args):
    ns = _nums(args)
    if is_err(ns):
        return ns
    if not ns:
        return err("#NUM!")
    s = sorted(ns)
    m = len(s) // 2
    return float(s[m]) if len(s) % 2 else float((s[m - 1] + s[m]) / 2)


@func("MIN")
def _min(args):
    ns = _nums(args)
    if is_err(ns):
        return ns
    return float(min(ns)) if ns else 0.0


@func("MAX")
def _max(args):
    ns = _nums(args)
    if is_err(ns):
        return ns
    return float(max(ns)) if ns else 0.0


def _round_half_up(x: float, nd: int) -> float:
    nd = int(nd)
    sign = -1.0 if x < 0 else 1.0
    if nd >= 0:
        m = 10.0 ** nd
        return math.floor(abs(x) * m + 0.5 + 1e-12) / m * sign
    m = 10.0 ** (-nd)
    return math.floor(abs(x) / m + 0.5 + 1e-12) * m * sign


@func("ROUND")
def _round(args):
    x, n = N(args, 0), N(args, 1, 0)
    if is_err(x) or is_err(n):
        return err("#VALUE!")
    return _round_half_up(x, n)


@func("ROUNDUP")
def _roundup(args):
    x, n = N(args, 0), N(args, 1, 0)
    if is_err(x) or is_err(n):
        return err("#VALUE!")
    m = 10.0 ** int(n)
    sign = -1.0 if x < 0 else 1.0
    return math.ceil(abs(x) * m - 1e-12) / m * sign


@func("ROUNDDOWN", "TRUNC")
def _rounddown(args):
    x, n = N(args, 0), N(args, 1, 0)
    if is_err(x) or is_err(n):
        return err("#VALUE!")
    m = 10.0 ** int(n)
    sign = -1.0 if x < 0 else 1.0
    return math.floor(abs(x) * m + 1e-12) / m * sign


@func("ABS")
def _abs(args):
    x = N(args, 0)
    return x if is_err(x) else abs(x)


@func("SQRT")
def _sqrt(args):
    x = N(args, 0)
    if is_err(x):
        return x
    return math.sqrt(x) if x >= 0 else err("#NUM!")


@func("MOD")
def _mod(args):
    a, b = N(args, 0), N(args, 1)
    if is_err(a) or is_err(b):
        return err("#VALUE!")
    return err("#DIV/0!") if b == 0 else a - b * math.floor(a / b)


@func("INT")
def _int(args):
    x = N(args, 0)
    return x if is_err(x) else float(math.floor(x))


@func("POWER")
def _power(args):
    from .xlval import arith

    return arith("^", A(args, 0), A(args, 1))


# --------------------------------------------------------------------------- #
# 逻辑
# --------------------------------------------------------------------------- #


@func("NOT")
def _not(args):
    v = to_bool(A(args, 0))
    return v if is_err(v) else (not v)


@func("TRUE")
def _true(args):
    return True


@func("FALSE")
def _false(args):
    return False


@func("ISBLANK")
def _isblank(args):
    return _is_blank(A(args, 0))


@func("ISNUMBER")
def _isnumber(args):
    v = A(args, 0)
    return isinstance(v, (int, float)) and not isinstance(v, bool)


@func("ISERROR")
def _iserror(args):
    return is_err(A(args, 0))


@func("NA")
def _na(args):
    return err("#N/A")


# --------------------------------------------------------------------------- #
# 计数 / 条件统计
# --------------------------------------------------------------------------- #


def crit_fn(crit):
    """条件（``">100"`` / 100 / ``"a*"``）→ 判定函数；非法条件返回 None。"""
    if is_err(crit):
        return None
    op, target = "=", crit
    if isinstance(crit, str):
        m = re.match(r"^\s*(<>|>=|<=|=|<|>)\s*(.*)$", crit)
        if m:
            op, target = m.group(1), m.group(2)
        if re.fullmatch(r"\s*-?[\d.,]+%?\s*", str(target)):
            target = to_num(target)
        elif any(ch in str(target) for ch in "*?"):
            pat = re.compile(
                "^" + re.escape(str(target)).replace(r"\*", ".*").replace(r"\?", ".") + "$",
                re.I)
            return lambda v: (not is_err(v)) and (not _is_blank(v)) and bool(pat.match(str(v)))
        else:
            target = str(target).lower()

    def match(v):
        if is_err(v):
            return False
        if op == "=" and (target is None or target == ""):
            return _is_blank(v)
        if _is_blank(v):
            return False
        if isinstance(target, float):
            n = to_num(v)
            return False if is_err(n) else compare(op, n, target) is True
        return compare(op, to_text(v).lower() if isinstance(v, str) else v, target) is True

    return match


@func("COUNT")
def _count(args):
    e = first_err(args)
    if e is not None:
        return e
    n = 0
    for v in iter_values(args):
        if isinstance(v, bool):
            continue
        if isinstance(v, (int, float)):
            n += 1
        elif isinstance(v, str) and not is_err(to_num(v)):
            n += 1
    return float(n)


@func("COUNTA")
def _counta(args):
    return float(sum(1 for v in iter_values(args) if not _is_blank(v)))


@func("COUNTBLANK")
def _countblank(args):
    return float(sum(1 for v in iter_values(args) if _is_blank(v)))


@func("COUNTIF")
def _countif(args):
    fn = crit_fn(A(args, 1))
    if fn is None:
        return err("#VALUE!")
    return float(sum(1 for v in flat(args[0] if args else None) if fn(v)))


@func("SUMIF")
def _sumif(args):
    rng = flat(args[0] if args else None)
    fn = crit_fn(A(args, 1))
    if fn is None:
        return err("#VALUE!")
    sum_rng = args[2] if len(args) > 2 else None
    vals = flat(sum_rng) if sum_rng is not None and not is_err(sum_rng) else rng
    total = 0.0
    for i, v in enumerate(rng):
        if fn(v):
            n = to_num(vals[i] if i < len(vals) else v)
            if not is_err(n):
                total += n
    return total


def _ifs_pairs(args, start: int):
    """SUMIFS/AVERAGEIFS 的 (range, crit) 对；条件非法返回 None。"""
    pairs = []
    for i in range(start, len(args) - 1, 2):
        fn = crit_fn(A(args, i + 1))
        if fn is None:
            return None
        pairs.append((flat(args[i]), fn))
    return pairs


def _ifs_select(args, pick):
    sums = flat(args[0] if args else None)
    pairs = _ifs_pairs(args, 1)
    if pairs is None:
        return err("#VALUE!")
    out = []
    for i, v in enumerate(sums):
        if all(i < len(rng) and fn(rng[i]) for rng, fn in pairs):
            out.append(v)
    return out


@func("SUMIFS")
def _sumifs(args):
    picked = _ifs_select(args, None)
    if is_err(picked):
        return picked
    total = 0.0
    for v in picked:
        n = to_num(v)
        if not is_err(n):
            total += n
    return total


@func("AVERAGEIFS")
def _averageifs(args):
    picked = _ifs_select(args, None)
    if is_err(picked):
        return picked
    ns = [to_num(v) for v in picked if not is_err(to_num(v))]
    return float(sum(ns) / len(ns)) if ns else err("#DIV/0!")


def _maxminifs(pick):
    def impl(args):
        picked = _ifs_select(args, None)
        if is_err(picked):
            return picked
        ns = [to_num(v) for v in picked if not is_err(to_num(v))]
        return float(pick(ns)) if ns else 0.0

    return impl


FUNCS["MAXIFS"] = _maxminifs(max)
FUNCS["MINIFS"] = _maxminifs(min)


@func("AVERAGEIF")
def _averageif(args):
    rng = flat(args[0] if args else None)
    fn = crit_fn(A(args, 1))
    if fn is None:
        return err("#VALUE!")
    avg_rng = args[2] if len(args) > 2 else None
    vals = flat(avg_rng) if avg_rng is not None and not is_err(avg_rng) else rng
    picked = []
    for i, v in enumerate(rng):
        if fn(v):
            n = to_num(vals[i] if i < len(vals) else v)
            if not is_err(n):
                picked.append(n)
    return float(sum(picked) / len(picked)) if picked else err("#DIV/0!")


@func("SUMPRODUCT")
def _sumproduct(args):
    arrays = [a for a in args if isinstance(a, list)]
    if not arrays:
        ns = _nums(args)
        return ns if is_err(ns) else float(sum(ns))
    grids = [as_grid(a) for a in arrays]
    rows = min(len(g) for g in grids)
    cols = min(len(g[0]) for g in grids)
    total = 0.0
    for i in range(rows):
        for j in range(cols):
            p = 1.0
            for g in grids:
                n = to_num(g[i][j])
                p *= 0.0 if is_err(n) else n
            total += p
    return total


@func("SUMSQ")
def _sumsq(args):
    ns = _nums(args)
    return ns if is_err(ns) else float(sum(x * x for x in ns))


@func("STDEV", "STDEV.S")
def _stdev(args):
    ns = _nums(args)
    if is_err(ns):
        return ns
    if len(ns) < 2:
        return err("#DIV/0!")
    m = sum(ns) / len(ns)
    return math.sqrt(sum((x - m) ** 2 for x in ns) / (len(ns) - 1))


# --------------------------------------------------------------------------- #
# 查找
# --------------------------------------------------------------------------- #


@func("VLOOKUP")
def _vlookup(args):
    look = A(args, 0)
    table = as_grid(args[1] if len(args) > 1 else None)
    ci = to_num(A(args, 2))
    approx = True if len(args) < 4 else bool(to_bool(A(args, 3)))
    if is_err(ci):
        return err("#VALUE!")
    ci = int(ci)
    if ci < 1 or (table and ci > len(table[0])):
        return err("#REF!")
    best = None
    for row in table:
        key = row[0] if row else None
        if is_err(key):
            return key
        if compare("=", key, look) is True:
            return row[ci - 1] if ci - 1 < len(row) else None
        if approx and compare("<=", key, look) is True:
            best = row
    if best is not None:
        return best[ci - 1] if ci - 1 < len(best) else None
    return err("#N/A")


@func("HLOOKUP")
def _hlookup(args):
    look = A(args, 0)
    table = as_grid(args[1] if len(args) > 1 else None)
    ri = to_num(A(args, 2))
    approx = True if len(args) < 4 else bool(to_bool(A(args, 3)))
    if is_err(ri):
        return err("#VALUE!")
    ri = int(ri)
    if not table or ri < 1 or ri > len(table):
        return err("#REF!")
    header = table[0]
    best = None
    for j, key in enumerate(header):
        if compare("=", key, look) is True:
            return table[ri - 1][j] if j < len(table[ri - 1]) else None
        if approx and compare("<=", key, look) is True:
            best = j
    if best is not None:
        return table[ri - 1][best] if best < len(table[ri - 1]) else None
    return err("#N/A")


@func("INDEX")
def _index(args):
    grid = as_grid(args[0] if args else None)
    r = to_num(A(args, 1)) if len(args) > 1 else None
    c = to_num(A(args, 2)) if len(args) > 2 else None
    if r is not None and is_err(r):
        return err("#VALUE!")
    if c is not None and is_err(c):
        return err("#VALUE!")
    if len(grid) == 1 and c is None:
        r, c = 1, r
    if r is None:
        r = 1
    if c is None:
        c = 1
    ri, ci = int(r), int(c)
    if ri < 1 or ci < 1 or ri > len(grid) or ci > len(grid[0]):
        return err("#REF!")
    return grid[ri - 1][ci - 1]


@func("MATCH")
def _match(args):
    look = A(args, 0)
    vals = flat(args[1] if len(args) > 1 else None)
    typ = int(N(args, 2, 1.0)) if len(args) > 2 else 1
    for i, v in enumerate(vals):
        if compare("=", v, look) is True:
            return float(i + 1)
    if typ == 0:
        return err("#N/A")
    idx = None
    for i, v in enumerate(vals):
        hit = compare("<=", v, look) if typ == 1 else compare(">=", v, look)
        if hit is True:
            idx = i + 1
    return float(idx) if idx else err("#N/A")


# --------------------------------------------------------------------------- #
# 文本
# --------------------------------------------------------------------------- #


@func("LEN")
def _len(args):
    v = A(args, 0)
    return v if is_err(v) else float(len(to_text(v)))


@func("LEFT")
def _left(args):
    s = to_text(A(args, 0, ""))
    n = int(N(args, 1, 1))
    return s[: max(0, n)]


@func("RIGHT")
def _right(args):
    s = to_text(A(args, 0, ""))
    n = int(N(args, 1, 1))
    return s[-n:] if n > 0 else ""


@func("MID")
def _mid(args):
    s = to_text(A(args, 0, ""))
    st, ln = N(args, 1, 1), N(args, 2, 1)
    if is_err(st) or is_err(ln):
        return err("#VALUE!")
    st, ln = int(st), int(ln)
    if st < 1 or ln < 0:
        return err("#VALUE!")
    return s[st - 1: st - 1 + ln]


@func("CONCAT", "CONCATENATE")
def _concat(args):
    return "".join(to_text(v) for v in iter_values(args))


@func("TRIM")
def _trim(args):
    return re.sub(r"\s+", " ", to_text(A(args, 0, ""))).strip()


@func("UPPER")
def _upper(args):
    return to_text(A(args, 0, "")).upper()


@func("LOWER")
def _lower(args):
    return to_text(A(args, 0, "")).lower()


@func("TEXT")
def _text(args):
    return excel_text_format(A(args, 0), to_text(A(args, 1, "")))


@func("VALUE")
def _value(args):
    return to_num(A(args, 0))


@func("FIND")
def _find(args):
    needle, hay = to_text(A(args, 0, "")), to_text(A(args, 1, ""))
    start = int(N(args, 2, 1))
    pos = hay.find(needle, max(0, start - 1))
    return float(pos + 1) if pos >= 0 else err("#VALUE!")


@func("SUBSTITUTE")
def _substitute(args):
    s = to_text(A(args, 0, ""))
    old = to_text(A(args, 1, ""))
    new = to_text(A(args, 2, ""))
    if not old:
        return s
    return s.replace(old, new)


# --------------------------------------------------------------------------- #
# 日期
# --------------------------------------------------------------------------- #


@func("TODAY")
def _today(args):
    return _dt.date.today()


@func("NOW")
def _now(args):
    return _dt.datetime.now().replace(microsecond=0)


@func("YEAR")
def _year(args):
    d = to_date(A(args, 0))
    return float(d.year) if d else err("#VALUE!")


@func("MONTH")
def _month(args):
    d = to_date(A(args, 0))
    return float(d.month) if d else err("#VALUE!")


@func("DAY")
def _day(args):
    d = to_date(A(args, 0))
    return float(d.day) if d else err("#VALUE!")


@func("DATE")
def _date(args):
    y, m, d = N(args, 0, 1), N(args, 1, 1), N(args, 2, 1)
    if any(is_err(x) for x in (y, m, d)):
        return err("#VALUE!")
    try:
        return _dt.date(int(y), int(m), int(d))
    except ValueError:
        return err("#NUM!")


@func("EOMONTH")
def _eomonth(args):
    d = to_date(A(args, 0))
    add = int(N(args, 1, 0))
    if d is None:
        return err("#VALUE!")
    y, m = d.year, d.month + add
    while m > 12:
        m -= 12
        y += 1
    while m < 1:
        m += 12
        y -= 1
    nxt = _dt.date(y + (m == 12), (m % 12) + 1, 1)
    return nxt - _dt.timedelta(days=1)


@func("DAYS")
def _days(args):
    a, b = to_date(A(args, 0)), to_date(A(args, 1))
    if not a or not b:
        return err("#VALUE!")
    return float((a - b).days)


# --------------------------------------------------------------------------- #
# 财务
# --------------------------------------------------------------------------- #


def pmt(rate, nper, pv, fv=0.0, typ=0):
    if nper == 0:
        return err("#DIV/0!")
    if abs(rate) < 1e-12:
        return -(pv + fv) / nper
    k = (1 + rate) ** nper
    return -(rate * (pv * k + fv)) / ((k - 1) * (1 + rate * typ))


@func("PMT")
def _pmt(args):
    vals = [N(args, i, 0) for i in range(5)]
    if any(is_err(v) for v in vals):
        return err("#VALUE!")
    return float(pmt(*vals))


@func("FV")
def _fv(args):
    vals = [N(args, i, 0) for i in range(5)]
    if any(is_err(v) for v in vals):
        return err("#VALUE!")
    rate, nper, p, pv, typ = vals
    if abs(rate) < 1e-12:
        return -(pv + p * nper)
    k = (1 + rate) ** nper
    return -(pv * k + p * (1 + rate * typ) * (k - 1) / rate)


@func("PV")
def _pv(args):
    vals = [N(args, i, 0) for i in range(5)]
    if any(is_err(v) for v in vals):
        return err("#VALUE!")
    rate, nper, p, fv, typ = vals
    if abs(rate) < 1e-12:
        return -(fv + p * nper)
    k = (1 + rate) ** nper
    return -(fv + p * (1 + rate * typ) * (k - 1) / rate) / k


@func("NPV")
def _npv(args):
    rate = N(args, 0)
    if is_err(rate):
        return err("#VALUE!")
    flows = [n for n in (to_num(v) for v in iter_values(args[1:])) if not is_err(n)]
    return sum(cf / (1 + rate) ** (i + 1) for i, cf in enumerate(flows))


@func("IRR")
def _irr(args):
    flows = [n for n in (to_num(v) for v in flat(args[0] if args else None)) if not is_err(n)]
    if len(flows) < 2:
        return err("#NUM!")

    def npv(r):
        return sum(cf / (1 + r) ** i for i, cf in enumerate(flows))

    lo, hi = -0.9999, 10.0
    flo, fhi = npv(lo), npv(hi)
    if flo * fhi > 0:
        return err("#NUM!")
    for _ in range(200):
        mid = (lo + hi) / 2
        fmid = npv(mid)
        if flo * fmid <= 0:
            hi, fhi = mid, fmid
        else:
            lo, flo = mid, fmid
        if hi - lo < 1e-10:
            break
    return (lo + hi) / 2
