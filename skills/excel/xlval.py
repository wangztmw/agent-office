"""Excel 值模型：错误值、地址工具、类型转换、广播与比较规则。

被 ``formula.py``（解析/求值）与 ``xlfunc.py``（函数库）共用，避免循环导入。
"""

from __future__ import annotations

import datetime as _dt
import re
from typing import Any

# --------------------------------------------------------------------------- #
# 错误值
# --------------------------------------------------------------------------- #

ERR_CODES = ("#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#N/A", "#NUM!", "#NULL!")


class Err:
    """Excel 错误值（值对象，参与比较并在表达式中传播）。"""

    __slots__ = ("code",)

    def __init__(self, code: str = "#VALUE!"):
        self.code = code

    def __repr__(self) -> str:
        return self.code

    __str__ = __repr__

    def __eq__(self, other: object) -> bool:
        return isinstance(other, Err) and other.code == self.code

    def __hash__(self) -> int:
        return hash(self.code)


def is_err(v: Any) -> bool:
    return isinstance(v, Err)


def err(code: str = "#VALUE!") -> Err:
    return Err(code)


# --------------------------------------------------------------------------- #
# 地址工具
# --------------------------------------------------------------------------- #

_REF_RE = re.compile(r"^\$?([A-Za-z]{1,3})\$?(\d+)$")


def col_to_idx(letters: str) -> int:
    n = 0
    for ch in letters.upper():
        n = n * 26 + (ord(ch) - 64)
    return n


def idx_to_col(idx: int) -> str:
    out = ""
    n = int(idx)
    while n > 0:
        n, r = divmod(n - 1, 26)
        out = chr(65 + r) + out
    return out


def ref_to_rc(ref: str) -> tuple[int, int]:
    m = _REF_RE.match(str(ref).strip().replace("$", ""))
    if not m:
        raise ValueError(f"非法单元格地址: {ref!r}")
    return int(m.group(2)), col_to_idx(m.group(1))


def rc_to_ref(row: int, col: int) -> str:
    return f"{idx_to_col(col)}{int(row)}"


def norm_ref(ref: str) -> str:
    """``$a$1`` → ``A1``。"""
    return str(ref).replace("$", "").strip().upper()


def split_sheet_ref(text: str, default_sheet: str | None = None) -> tuple[str | None, str]:
    """``'Sheet 1'!A1`` → ('Sheet 1', 'A1')。"""
    t = str(text or "").strip()
    if "!" in t:
        sh, ref = t.rsplit("!", 1)
        sh = sh.strip()
        if sh.startswith("'") and sh.endswith("'"):
            sh = sh[1:-1].replace("''", "'")
        return sh, norm_ref(ref)
    return default_sheet, norm_ref(t)


# --------------------------------------------------------------------------- #
# 日期
# --------------------------------------------------------------------------- #

EXCEL_EPOCH = _dt.date(1899, 12, 30)


def date_to_serial(d) -> float:
    if isinstance(d, _dt.datetime):
        d = d.date()
    if not isinstance(d, _dt.date):
        return 0.0
    return float((d - EXCEL_EPOCH).days)


def serial_to_date(x: float):
    try:
        return EXCEL_EPOCH + _dt.timedelta(days=int(x))
    except (OverflowError, ValueError):
        return None


# --------------------------------------------------------------------------- #
# 类型转换
# --------------------------------------------------------------------------- #


def to_num(v: Any) -> Any:
    """转数字；失败返回 Err。空白 → 0。"""
    if is_err(v):
        return v
    if v is None:
        return 0.0
    if isinstance(v, bool):
        return 1.0 if v else 0.0
    if isinstance(v, (int, float)):
        return float(v)
    if isinstance(v, (_dt.date, _dt.datetime)):
        return date_to_serial(v)
    if isinstance(v, str):
        s = v.strip().replace(",", "").replace("，", "")
        if not s:
            return 0.0
        if s.endswith("%"):
            try:
                return float(s[:-1]) / 100.0
            except ValueError:
                return err("#VALUE!")
        try:
            return float(s)
        except ValueError:
            return err("#VALUE!")
    return err("#VALUE!")


def to_text(v: Any) -> str:
    if is_err(v):
        return v.code
    if v is None:
        return ""
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, float):
        if abs(v - round(v)) < 1e-12:
            return str(int(round(v)))
        return f"{v:.15g}"
    if isinstance(v, (_dt.date, _dt.datetime)):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, list):
        return to_text(scalar(v))
    return str(v)


def to_bool(v: Any) -> Any:
    if is_err(v):
        return v
    if v is None or v == "":
        return False
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float)):
        return abs(v) > 1e-15
    if isinstance(v, str):
        if v.strip().upper() == "TRUE":
            return True
        if v.strip().upper() == "FALSE":
            return False
        return True
    return bool(v)


def to_date(v: Any):
    if isinstance(v, _dt.datetime):
        return v.date()
    if isinstance(v, _dt.date):
        return v
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return serial_to_date(float(v))
    if isinstance(v, str):
        s = v.strip()
        for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y年%m月%d日", "%m/%d/%Y", "%Y%m%d"):
            try:
                return _dt.datetime.strptime(s, fmt).date()
            except ValueError:
                continue
    return None


def scalar(v: Any) -> Any:
    """数组 → 左上角元素（标量上下文）。"""
    if isinstance(v, list):
        if not v:
            return None
        return scalar(v[0])
    return v


def as_grid(v: Any) -> list[list]:
    """任意值 → 二维列表。"""
    if isinstance(v, list):
        return [r if isinstance(r, list) else [r] for r in v]
    return [[v]]


def flat(v: Any) -> list:
    out = []
    for row in as_grid(v):
        out.extend(row)
    return out


def iter_values(args) -> list:
    out = []
    for a in args:
        out.extend(flat(a))
    return out


def first_err(args) -> Err | None:
    for v in iter_values(args):
        if is_err(v):
            return v
    return None


# --------------------------------------------------------------------------- #
# 比较与广播
# --------------------------------------------------------------------------- #


def cmp_key(v: Any):
    """Excel 排序规则：数字 < 文本 < 布尔。"""
    if isinstance(v, bool):
        return (2, 1 if v else 0)
    if isinstance(v, (int, float)):
        return (0, float(v))
    if v is None:
        return (0, 0.0)
    if isinstance(v, (_dt.date, _dt.datetime)):
        return (0, date_to_serial(v))
    return (1, str(v).lower())


def compare(op: str, a: Any, b: Any) -> Any:
    ka, kb = cmp_key(a), cmp_key(b)
    if op == "=":
        return ka == kb
    if op == "<>":
        return ka != kb
    if op == "<":
        return ka < kb
    if op == ">":
        return ka > kb
    if op == "<=":
        return ka <= kb
    if op == ">=":
        return ka >= kb
    return err("#VALUE!")


def broadcast(a: Any, b: Any, fn) -> Any:
    """标量与二维数组参与运算时的隐式广播。"""
    a_arr, b_arr = isinstance(a, list), isinstance(b, list)
    if not a_arr and not b_arr:
        return fn(a, b)
    if a_arr and not b_arr:
        return [[fn(x, b) for x in row] for row in as_grid(a)]
    if b_arr and not a_arr:
        return [[fn(a, x) for x in row] for row in as_grid(b)]
    ga, gb = as_grid(a), as_grid(b)
    ra, ca = len(ga), len(ga[0]) if ga else 0
    rb, cb = len(gb), len(gb[0]) if gb else 0
    if ra == rb and ca == cb:
        return [[fn(ga[i][j], gb[i][j]) for j in range(ca)] for i in range(ra)]
    if ra == 1 and rb > 1 and ca == cb:
        return [[fn(ga[0][j], gb[i][j]) for j in range(cb)] for i in range(rb)]
    if rb == 1 and ra > 1 and ca == cb:
        return [[fn(ga[i][j], gb[0][j]) for j in range(ca)] for i in range(ra)]
    if ca == 1 and cb > 1 and ra == rb:
        return [[fn(ga[i][0], gb[i][j]) for j in range(cb)] for i in range(ra)]
    if cb == 1 and ca > 1 and ra == rb:
        return [[fn(ga[i][j], gb[i][0]) for j in range(ca)] for i in range(ra)]
    return err("#VALUE!")


def arith(op: str, a: Any, b: Any) -> Any:
    x, y = to_num(a), to_num(b)
    if is_err(x):
        return x
    if is_err(y):
        return y
    if op == "+":
        return x + y
    if op == "-":
        return x - y
    if op == "*":
        return x * y
    if op == "/":
        return err("#DIV/0!") if y == 0 else x / y
    if op == "^":
        try:
            return float(x ** y)
        except (OverflowError, ValueError, ZeroDivisionError):
            return err("#NUM!")
    return err("#VALUE!")


def negate(v: Any) -> Any:
    n = to_num(v)
    return n if is_err(n) else -n


def percent(v: Any) -> Any:
    n = to_num(v)
    return n if is_err(n) else n / 100.0


# --------------------------------------------------------------------------- #
# TEXT 格式化
# --------------------------------------------------------------------------- #


def excel_text_format(value: Any, fmt: str) -> Any:
    """实现常用的 TEXT 格式：数字/千分位/百分比/货币/日期。"""
    if is_err(value):
        return value
    f = str(fmt or "")
    if not f:
        return to_text(value)
    if re.search(r"[yYdD]", f) and not re.search(r"[#0]", f):
        d = to_date(value)
        if d is None:
            return err("#VALUE!")
        out = f
        for k, v in (("yyyy", f"{d.year:04d}"), ("yy", f"{d.year % 100:02d}"),
                     ("mm", f"{d.month:02d}"), ("dd", f"{d.day:02d}"),
                     ("m", str(d.month)), ("d", str(d.day))):
            out = re.sub(k, v, out, flags=re.I)
        return out
    n = to_num(value)
    if is_err(n):
        return n
    pct = "%" in f
    if pct:
        n *= 100
    m = re.search(r"0(?:\.(0+))?", f)
    dec = len(m.group(1)) if m and m.group(1) else 0
    s = f"{n:,.{dec}f}" if "#,##" in f else f"{n:.{dec}f}"
    if pct:
        s += "%"
    if "¥" in f or "￥" in f:
        return "¥" + s
    if "$" in f:
        return "$" + s
    return s


# --------------------------------------------------------------------------- #
# 数字格式化（build 写 numfmt 时判断用）
# --------------------------------------------------------------------------- #


def numfmt_dtype(numfmt: str | None) -> str | None:
    """由 number_format 猜 dtype：percent / currency / date / None。"""
    f = str(numfmt or "")
    if not f or f == "General":
        return None
    if "%" in f:
        return "percent"
    low = f.lower()
    if any(ch in f for ch in "¥￥$€£") or "currency" in low:
        return "currency"
    if re.search(r"[ymd]", low) and not re.search(r"[#0]", low):
        return "date"
    return None


def format_value(v: Any, numfmt: str | None) -> Any:
    """把值渲染成显示字符串（报告用）。"""
    if v is None:
        return ""
    if is_err(v):
        return v.code
    kind = numfmt_dtype(numfmt)
    if kind == "percent":
        dec = _decimals(numfmt)
        return f"{float(v or 0) * 100:.{dec}f}%"
    if kind == "currency":
        dec = _decimals(numfmt)
        return f"¥{float(v or 0):,.{dec}f}"
    if isinstance(v, float):
        return to_text(v)
    if isinstance(v, (_dt.date, _dt.datetime)):
        return v.strftime("%Y-%m-%d")
    return v


def _decimals(numfmt: str | None) -> int:
    m = re.search(r"\.(0+)", str(numfmt or ""))
    return len(m.group(1)) if m else 2
