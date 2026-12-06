"""Excel 公式：词法 → 递归下降语法树 → 求值。

依赖 ``xlval``（值模型/转换/广播）与 ``xlfunc``（函数库）。
"""

from __future__ import annotations

import re
from typing import Any

from .xlfunc import FUNCS, LAZY
from .xlval import (
    Err,
    arith,
    as_grid,
    broadcast,
    compare,
    err,
    is_err,
    negate,
    norm_ref,
    percent,
    rc_to_ref,
    ref_to_rc,
    scalar,
    to_bool,
    to_num,
    to_text,
)

__all__ = ["Book", "parse_formula", "deps_of", "topo_sort", "shift_formula",
           "parse_refs", "Err", "err", "is_err"]

_CMP_OPS = ("=", "<>", "<", ">", "<=", ">=")

# --------------------------------------------------------------------------- #
# 词法
# --------------------------------------------------------------------------- #

_TOKEN_RE = re.compile(
    r"""
      (?P<ws>\s+)
    | (?P<num>(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?)
    | (?P<str>"(?:[^"]|"")*")
    | (?P<sq>'(?:[^']|'')+'!)
    | (?P<uq>[A-Za-z_\u4e00-\u9fff][A-Za-z0-9_.\u4e00-\u9fff]*!)
    | (?P<ref>\$?[A-Za-z]{1,3}\$?\d+)
    | (?P<id>[A-Za-z_\u4e00-\u9fff][A-Za-z0-9_.\u4e00-\u9fff]*)
    | (?P<op><>|<=|>=|\*\*|[-+*/^&%(),:<>=])
    | (?P<bad>.)
    """,
    re.VERBOSE,
)


def tokenize(text: str) -> list[tuple[str, str]]:
    toks: list[tuple[str, str]] = []
    i, n = 0, len(text)
    while i < n:
        m = _TOKEN_RE.match(text, i)
        if not m:
            raise ValueError(f"公式无法解析(位置 {i}): {text!r}")
        i = m.end()
        kind = m.lastgroup or "bad"
        val = m.group()
        if kind == "ws":
            continue
        if kind == "sq":
            toks.append(("sheet", val[1:-2].replace("''", "'")))
        elif kind == "uq":
            toks.append(("sheet", val[:-1]))
        elif kind == "str":
            toks.append(("str", val[1:-1].replace('""', '"')))
        elif kind == "num":
            toks.append(("num", val))
        elif kind == "ref":
            toks.append(("ref", val.replace("$", "").upper()))
        elif kind == "id":
            toks.append(("id", val))
        elif kind == "op":
            toks.append(("op", "^" if val == "**" else val))
        else:
            raise ValueError(f"公式含非法字符 {val!r}: {text!r}")
    toks.append(("eof", ""))
    return toks


# --------------------------------------------------------------------------- #
# 语法分析
# --------------------------------------------------------------------------- #


class Parser:
    """优先级：比较 < & < +- < */ < ^ < 一元 < % < 原子（与 Excel 一致）。"""

    def __init__(self, toks):
        self.toks = toks
        self.i = 0

    def peek(self, k: int = 0):
        j = self.i + k
        return self.toks[j] if j < len(self.toks) else ("eof", "")

    def next(self):
        t = self.peek()
        self.i += 1
        return t

    def accept(self, kind, value=None):
        t = self.peek()
        if t[0] == kind and (value is None or t[1] == value):
            self.i += 1
            return t
        return None

    def expect(self, kind, value=None):
        t = self.accept(kind, value)
        if t is None:
            raise ValueError(f"公式语法错误: 期望 {value or kind}，实际 {self.peek()[1]!r}")
        return t

    def parse(self):
        node = self.cmp()
        if self.peek()[0] != "eof":
            raise ValueError(f"公式语法错误: 多余记号 {self.peek()[1]!r}")
        return node

    def cmp(self):
        node = self.concat()
        while self.peek()[0] == "op" and self.peek()[1] in _CMP_OPS:
            node = ("bin", self.next()[1], node, self.concat())
        return node

    def concat(self):
        node = self.add()
        while self.peek() == ("op", "&"):
            self.next()
            node = ("bin", "&", node, self.add())
        return node

    def add(self):
        node = self.mul()
        while self.peek()[0] == "op" and self.peek()[1] in ("+", "-"):
            node = ("bin", self.next()[1], node, self.mul())
        return node

    def mul(self):
        node = self.pow()
        while self.peek()[0] == "op" and self.peek()[1] in ("*", "/"):
            node = ("bin", self.next()[1], node, self.pow())
        return node

    def pow(self):
        node = self.unary()
        while self.peek() == ("op", "^"):
            self.next()
            node = ("bin", "^", node, self.unary())
        return node

    def unary(self):
        t = self.peek()
        if t[0] == "op" and t[1] in ("+", "-"):
            self.next()
            inner = self.unary()
            return ("neg", inner) if t[1] == "-" else ("pos", inner)
        return self.postfix()

    def postfix(self):
        node = self.primary()
        while self.peek() == ("op", "%"):
            self.next()
            node = ("pct", node)
        return node

    def args(self):
        out = []
        if self.accept("op", ")"):
            return out
        while True:
            if self.peek() in (("op", ","), ("op", ")")):
                out.append(("empty",))
            else:
                out.append(self.cmp())
            t = self.peek()
            if t == ("op", ","):
                self.next()
                continue
            if t == ("op", ")"):
                self.next()
                return out
            raise ValueError(f"公式参数分隔错误: {t[1]!r}")

    def ref_range(self, sheet):
        kind, ref = self.next()
        if kind != "ref":
            raise ValueError(f"公式语法错误: 期望地址，实际 {ref!r}")
        if self.peek() == ("op", ":") and self.peek(1)[0] == "ref":
            self.next()
            return ("range", sheet, ref.upper(), self.next()[1].upper())
        return ("ref", sheet, ref.upper())

    def primary(self):
        kind, val = self.peek()
        if kind == "num":
            self.next()
            return ("num", float(val))
        if kind == "str":
            self.next()
            return ("str", val)
        if kind == "sheet":
            self.next()
            if self.peek()[0] != "ref":
                raise ValueError(f"跨表引用缺少地址: {val}!{self.peek()[1]}")
            return self.ref_range(val)
        if kind == "ref":
            return self.ref_range(None)
        if kind == "id":
            self.next()
            up = val.upper()
            if self.peek() == ("op", "("):
                self.next()
                return ("call", up, self.args())
            if up == "TRUE":
                return ("bool", True)
            if up == "FALSE":
                return ("bool", False)
            return ("name", val)
        if kind == "op" and val == "(":
            self.next()
            if self.accept("op", ")"):
                return ("num", 0.0)
            node = self.cmp()
            self.expect("op", ")")
            return ("paren", node)
        raise ValueError(f"公式语法错误: 意外记号 {val!r}")


def parse_formula(text: str):
    t = str(text or "").strip()
    if t.startswith("="):
        t = t[1:]
    if not t:
        return ("num", 0.0)
    return Parser(tokenize(t)).parse()


# --------------------------------------------------------------------------- #
# 工作簿
# --------------------------------------------------------------------------- #


class Book:
    """多 sheet 单元格表；按需求值 + memo + 环检测。"""

    def __init__(self, names: dict | None = None, default_sheet: str = "Sheet1"):
        self.sheets: dict[str, dict[str, dict]] = {}
        self.names = {str(k).upper(): v for k, v in (names or {}).items()}
        self.default_sheet = default_sheet
        self.memo: dict[tuple[str, str], Any] = {}
        self.stack: list[tuple[str, str]] = []
        self.logs: list[str] = []
        self._logged: set[str] = set()
        self.add_sheet(default_sheet)

    # -- 结构 ---------------------------------------------------------- #
    def add_sheet(self, name: str) -> str:
        key = str(name).strip() or "Sheet"
        self.sheets.setdefault(key, {})
        return key

    def resolve_sheet(self, name):
        target = (name or self.default_sheet or "").strip()
        if not target:
            return None
        if target in self.sheets:
            return target
        low = target.lower()
        for k in self.sheets:
            if k.lower() == low:
                return k
        return None

    def set_cell(self, sheet: str, ref: str, value=None, formula: str | None = None,
                 numfmt: str | None = None):
        sk = self.add_sheet(sheet)
        key = norm_ref(ref)
        self.sheets[sk][key] = {"value": value, "formula": formula, "numfmt": numfmt}
        self.memo.pop((sk, key), None)

    def log(self, msg: str):
        if msg not in self._logged:
            self._logged.add(msg)
            self.logs.append(msg)

    # -- 取值 ---------------------------------------------------------- #
    def get(self, sheet, ref) -> Any:
        sk = self.resolve_sheet(sheet)
        if sk is None:
            return err("#REF!")
        key = norm_ref(ref)
        ck = (sk, key)
        if ck in self.memo:
            return self.memo[ck]
        cell = self.sheets[sk].get(key)
        if cell is None:
            return None
        f = cell.get("formula")
        if not f:
            return cell.get("value")
        if ck in self.stack:
            chain = " → ".join(f"{s}!{r}" for s, r in self.stack + [ck])
            raise ValueError(f"检测到循环引用: {chain}")
        self.stack.append(ck)
        try:
            val = self.eval_formula(f, sk)
        finally:
            self.stack.pop()
        self.memo[ck] = val
        return val

    def range_values(self, sheet, a, b) -> list[list]:
        r1, c1 = ref_to_rc(a)
        r2, c2 = ref_to_rc(b)
        r1, r2 = min(r1, r2), max(r1, r2)
        c1, c2 = min(c1, c2), max(c1, c2)
        return [[self.get(sheet, rc_to_ref(r, c)) for c in range(c1, c2 + 1)]
                for r in range(r1, r2 + 1)]

    # -- 求值 ---------------------------------------------------------- #
    def eval_formula(self, formula, sheet=None) -> Any:
        text = str(formula or "").strip()
        if text.startswith("="):
            text = text[1:]
        if not text:
            return None
        try:
            ast = Parser(tokenize(text)).parse()
        except ValueError:
            self.log(f"parse_error:{text[:60]}")
            return err("#VALUE!")
        return self.eval_node(sheet, ast)

    def eval_node(self, sheet, node) -> Any:
        kind = node[0]
        if kind == "num":
            return node[1]
        if kind in ("str", "bool"):
            return node[1]
        if kind == "empty":
            return None
        if kind == "paren":
            return self.eval_node(sheet, node[1])
        if kind == "ref":
            return self.get(node[1] or sheet, node[2])
        if kind == "range":
            return self.range_values(node[1] or sheet, node[2], node[3])
        if kind == "name":
            raw = self.names.get(node[1].upper())
            if raw is None:
                self.log(f"unsupported_name:{node[1]}")
                return err("#NAME?")
            return self.eval_formula(raw, sheet)
        if kind == "neg":
            return broadcast(self.eval_node(sheet, node[1]), 0.0, lambda a, _b: negate(a))
        if kind == "pos":
            return self.eval_node(sheet, node[1])
        if kind == "pct":
            return broadcast(self.eval_node(sheet, node[1]), 0.0, lambda a, _b: percent(a))
        if kind == "bin":
            return self._binop(sheet, node[1], node[2], node[3])
        if kind == "call":
            return self._call(sheet, node[1], node[2])
        raise ValueError(f"未知 AST 节点: {kind}")

    def _binop(self, sheet, op, lnode, rnode):
        a = self.eval_node(sheet, lnode)
        b = self.eval_node(sheet, rnode)
        if is_err(a):
            return a
        if is_err(b):
            return b
        if op == "&":
            return broadcast(a, b, lambda x, y: to_text(x) + to_text(y))
        if op in _CMP_OPS:
            # 比较同样支持数组（SUMPRODUCT((A1:A3>5)*B1:B3) 依赖此行为）
            return broadcast(a, b, lambda x, y: compare(op, x, y))
        return broadcast(a, b, lambda x, y: arith(op, x, y))

    def _call(self, sheet, name, nodes):
        fn = FUNCS.get(name)
        if fn is None and name not in LAZY:
            self.log(f"unsupported:{name}")
            return err("#NAME?")
        if name in LAZY:
            return self._lazy(sheet, name, nodes)
        args = [self.eval_node(sheet, n) for n in nodes]
        try:
            return fn(args)
        except ZeroDivisionError:
            return err("#DIV/0!")
        except (ValueError, TypeError, OverflowError, IndexError):
            return err("#VALUE!")

    def _lazy(self, sheet, name, nodes):
        if name == "IF":
            cond = to_bool(self.eval_node(sheet, nodes[0])) if nodes else False
            if is_err(cond):
                return cond
            if cond:
                return self.eval_node(sheet, nodes[1]) if len(nodes) > 1 else True
            return self.eval_node(sheet, nodes[2]) if len(nodes) > 2 else False
        if name in ("IFERROR", "IFNA"):
            v = self.eval_node(sheet, nodes[0]) if nodes else None
            if is_err(v) and (name == "IFERROR" or v.code == "#N/A"):
                return self.eval_node(sheet, nodes[1]) if len(nodes) > 1 else ""
            return v
        # AND / OR 需要展平区域
        vals: list = []

        def collect(v):
            if isinstance(v, list):
                for row in as_grid(v):
                    for x in row:
                        vals.append(x)
            else:
                vals.append(v)

        for nd in nodes:
            if nd[0] == "empty":
                continue
            collect(self.eval_node(sheet, nd))
        flags = []
        for v in vals:
            if v is None or v == "":
                continue
            b = to_bool(v)
            if is_err(b):
                return b
            flags.append(b)
        if not flags:
            return err("#VALUE!")
        return all(flags) if name == "AND" else any(flags)


# --------------------------------------------------------------------------- #
# 依赖分析
# --------------------------------------------------------------------------- #

_REF_SCAN = re.compile(
    r"(?:(?P<sheet>'(?:[^']|'')+'|[A-Za-z_\u4e00-\u9fff][A-Za-z0-9_.\u4e00-\u9fff]*)!)?"
    r"(?P<a>\$?[A-Za-z]{1,3}\$?\d+)(?::(?P<b>\$?[A-Za-z]{1,3}\$?\d+))?"
)


def strip_strings(formula: str) -> str:
    """去掉字符串字面量，避免把 "A1" 误判为引用。"""
    return re.sub(r'"(?:[^"]|"")*"', '""', formula or "")


def parse_refs(formula: str, default_sheet=None):
    """公式 → [(sheet|None, start, end|None)]。"""
    text = strip_strings(formula)
    if text.startswith("="):
        text = text[1:]
    out = []
    for m in _REF_SCAN.finditer(text):
        if m.end() < len(text) and text[m.end()] == "(":
            continue
        sh = m.group("sheet")
        if sh:
            sh = sh.strip()
            if sh.startswith("'") and sh.endswith("'"):
                sh = sh[1:-1].replace("''", "'")
        out.append((sh or default_sheet, norm_ref(m.group("a")),
                    norm_ref(m.group("b")) if m.group("b") else None))
    return out


def deps_of(formula: str, default_sheet=None, expand: bool = True, limit: int = 5000):
    """公式 → 依赖单元格列表（``Sheet!A1`` 形式，区域已展开）。"""
    deps, seen = [], set()
    for sh, a, b in parse_refs(formula, default_sheet):
        refs = [a]
        if b:
            if expand:
                r1, c1 = ref_to_rc(a)
                r2, c2 = ref_to_rc(b)
                refs = [rc_to_ref(r, c) for r in range(min(r1, r2), max(r1, r2) + 1)
                        for c in range(min(c1, c2), max(c1, c2) + 1)][:limit]
            else:
                refs = [f"{a}:{b}"]
        for ref in refs:
            key = f"{sh}!{ref}" if sh else ref
            if key not in seen:
                seen.add(key)
                deps.append(key)
    return deps


def topo_sort(nodes: list[str], deps: dict[str, list[str]]) -> list[str]:
    """拓扑排序（依赖先行）；有环抛 ValueError。"""
    order, state = [], {}

    def visit(n, path):
        st = state.get(n, 0)
        if st == 2:
            return
        if st == 1:
            raise ValueError("检测到循环依赖: " + " → ".join(path + [n]))
        state[n] = 1
        for d in deps.get(n, []):
            if d in deps:
                visit(d, path + [n])
        state[n] = 2
        order.append(n)

    for n in nodes:
        visit(n, [])
    return order


def shift_formula(formula: str, row_map: dict[int, int]) -> str:
    """按行映射平移公式中的行号（字符串字面量内不动）。"""
    pat = re.compile(
        r"(?P<sheet>'(?:[^']|'')+'|[A-Za-z_\u4e00-\u9fff][A-Za-z0-9_.\u4e00-\u9fff]*!)?"
        r"(?P<dc>\$?)(?P<col>[A-Za-z]{1,3})(?P<dr>\$?)(?P<row>\d+)(?![\d(])"
    )

    def repl(m):
        row = int(m.group("row"))
        return (f"{m.group('sheet') or ''}{m.group('dc')}{m.group('col')}"
                f"{m.group('dr')}{row_map.get(row, row)}")

    out = []
    for part in re.split(r'("(?:[^"]|"")*")', formula or ""):
        out.append(part if part.startswith('"') else pat.sub(repl, part))
    return "".join(out)
