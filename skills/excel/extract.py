"""xlsx → skill spec：识别输入维度 / 输出 / 公式依赖 / 格式。

用 openpyxl 读两遍：``data_only=False`` 拿公式原文，``data_only=True`` 拿缓存值
（只用于 dtype / 默认值参考，公式字段永远保留原始 Excel 语法）。
"""

from __future__ import annotations

import datetime as _dt
import re
import sys
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from core.util import rel_path
from .formula import deps_of, parse_refs
from .xlval import norm_ref, numfmt_dtype, ref_to_rc, rc_to_ref, split_sheet_ref

# --------------------------------------------------------------------------- #
# 中文标签 → 英文 key（业务常用词，命中即用英文；否则拼音；再不济 in_<cell>）
# --------------------------------------------------------------------------- #

EN_MAP = {
    "单价": "unit_price", "价格": "price", "成本": "cost", "成本价": "cost_price",
    "数量": "quantity", "件数": "quantity", "数目": "count", "折扣": "discount",
    "折扣率": "discount_rate", "税率": "tax_rate", "利率": "interest_rate",
    "金额": "amount", "总额": "amount", "税后": "after_tax", "税前": "before_tax",
    "税额": "tax", "合计": "total", "总计": "total", "小计": "subtotal",
    "预算": "budget", "实际": "actual", "执行率": "burn_rate", "差异": "variance",
    "收入": "revenue", "营收": "revenue", "支出": "expense", "费用": "expense",
    "利润": "profit", "毛利": "gross_profit", "净利": "net_profit",
    "销售": "sales", "销售额": "revenue", "提成": "commission", "提成额": "commission",
    "工资": "salary", "薪金": "salary", "奖金": "bonus", "净额": "net_amount",
    "月份": "month", "月份数": "months", "日期": "date", "部门": "department",
    "项目": "project", "名称": "name", "产品": "product", "等级": "grade",
    "类别": "category", "单位": "unit", "备注": "note", "人数": "headcount",
    "单价（元）": "unit_price", "数量（个）": "quantity", "折扣率(%)": "discount_rate",
    "介绍": "intro", "说明": "desc", "供应商": "vendor", "客户": "customer",
    "投资": "investment", "回报": "return", "期间": "period", "年限": "periods",
    "税后合计": "total_after_tax", "含税": "with_tax", "不含税": "without_tax",
    "提成比例": "commission_rate", "提成额": "commission", "执行率": "burn_rate",
    "差异": "variance", "产品": "product", "预算": "budget", "实际": "actual",
}

# 拼音表：覆盖业务表格常见汉字（够用即可，未知字回退 in_<cell>）
PINYIN = {
    "单": "dan", "价": "jia", "数": "shu", "量": "liang", "折": "zhe", "扣": "kou",
    "税": "shui", "率": "lv", "金": "jin", "额": "e", "合": "he", "计": "ji",
    "小": "xiao", "预": "yu", "算": "suan", "实": "shi", "际": "ji", "执": "zhi",
    "行": "xing", "差": "cha", "异": "yi", "收": "shou", "入": "ru", "支": "zhi",
    "出": "chu", "费": "fei", "用": "yong", "利": "li", "润": "run", "毛": "mao",
    "净": "jing", "销": "xiao", "售": "shou", "提": "ti", "成": "cheng",
    "工": "gong", "资": "zi", "奖": "jiang", "月": "yue", "份": "fen",
    "日": "ri", "期": "qi", "部": "bu", "门": "men", "项": "xiang", "目": "mu",
    "名": "ming", "称": "cheng", "产": "chan", "品": "pin", "等": "deng",
    "级": "ji", "类": "lei", "别": "bie", "位": "wei", "备": "bei", "注": "zhu",
    "人": "ren", "总": "zong", "前": "qian", "后": "hou", "净": "jing",
    "供": "gong", "应": "ying", "商": "shang", "客": "ke", "户": "hu",
    "投": "tou", "回": "hui", "报": "bao", "年": "nian", "限": "xian",
    "比": "bi", "例": "li", "编": "bian", "号": "hao", "序": "xu", "号": "hao",
    "个": "ge", "元": "yuan", "万": "wan", "千": "qian", "百": "bai",
    "增": "zeng", "长": "zhang", "占": "zhan", "余": "yu", "初": "chu",
    "始": "shi", "末": "mo", "新": "xin", "旧": "jiu", "均": "jun", "值": "zhi",
}

# 汇总类标签：认定为 output（即使被别处引用）
SUMMARY_WORDS = ("合计", "总计", "总额", "小计", "利润", "税后", "净额", "销售额",
                 "提成额", "回报", "净利", "毛利", "total", "sum")

_HEADER_HINT = re.compile(r"^(序号|项目|名称|月份|日期|部门|产品|类别|单价|数量|"
                          r"折扣|税率|金额|收入|支出|预算|实际|成本|利润|备注)$")


def _slug(text: str) -> str:
    """标签 → snake_case ASCII key（英文直通 / 词表 / 拼音）。"""
    raw = str(text or "").strip()
    raw = raw.replace("（", "(").replace("）", ")")
    raw = re.sub(r"\([^)]*\)", "", raw).strip()
    if not raw:
        return ""
    if raw in EN_MAP:
        return EN_MAP[raw]
    # 英文标签
    if re.fullmatch(r"[A-Za-z][A-Za-z0-9 _\-]*", raw):
        return re.sub(r"[^a-z0-9]+", "_", raw.lower()).strip("_")
    # 逐字拼音
    parts = []
    for ch in raw:
        if ch in PINYIN:
            parts.append(PINYIN[ch])
        elif ch.isdigit():
            parts.append(ch)
        elif re.fullmatch(r"[A-Za-z]", ch):
            parts.append(ch.lower())
        else:
            return ""  # 有不认识的汉字 → 交给调用方回退
    key = "_".join(parts)
    return re.sub(r"_+", "_", key).strip("_")


def _uniq(base: str, used: set, fallback: str) -> str:
    key = base or fallback
    if key not in used:
        used.add(key)
        return key
    i = 2
    while f"{key}_{i}" in used:
        i += 1
    key = f"{key}_{i}"
    used.add(key)
    return key


# --------------------------------------------------------------------------- #
# 读写辅助
# --------------------------------------------------------------------------- #

def _is_formula(v) -> bool:
    return isinstance(v, str) and v.startswith("=")


def _is_blank(v) -> bool:
    return v is None or (isinstance(v, str) and not v.strip())


def _fill_hex(cell) -> str | None:
    f = cell.fill
    if f is None or getattr(f, "patternType", None) in (None, "none"):
        return None
    rgb = getattr(f.start_color, "rgb", None)
    if isinstance(rgb, str) and len(rgb) == 8:
        rgb = rgb[2:]
    if isinstance(rgb, str) and re.fullmatch(r"[0-9A-Fa-f]{6}", rgb):
        if rgb.upper() == "FFFFFF":
            return None
        return "#" + rgb.upper()
    if getattr(f.start_color, "theme", None) is not None:
        return None
    return None


def _font_info(cell) -> dict:
    f = cell.font
    out = {}
    if f is None:
        return out
    if f.bold:
        out["bold"] = True
    if f.italic:
        out["italic"] = True
    if f.size and abs(float(f.size) - 11.0) > 0.01:
        out["size"] = float(f.size)
    if f.name and f.name not in ("Calibri", "宋体", "等线"):
        out["font"] = f.name
    rgb = getattr(f.color, "rgb", None) if f.color else None
    if isinstance(rgb, str) and len(rgb) == 8:
        rgb = rgb[2:]
    if isinstance(rgb, str) and re.fullmatch(r"[0-9A-Fa-f]{6}", rgb) and rgb.upper() != "000000":
        out["color"] = "#" + rgb.upper()
    return out


def _border_info(cell) -> str | None:
    b = cell.border
    if b is None:
        return None
    styles = {getattr(s, "style", None) for s in (b.left, b.right, b.top, b.bottom)}
    styles.discard(None)
    if not styles:
        return None
    return "thin" if "thin" in styles else sorted(styles)[0]


def _style_of(cell) -> dict:
    st = _font_info(cell)
    fill = _fill_hex(cell)
    if fill:
        st["fill"] = fill
    al = cell.alignment
    if al is not None and al.horizontal:
        st["align"] = al.horizontal
    if al is not None and al.vertical and al.vertical != "bottom":
        st["valign"] = al.vertical
    if al is not None and al.wrap_text:
        st["wrap"] = True
    bd = _border_info(cell)
    if bd:
        st["border"] = bd
    return st


def _dtype(value, numfmt) -> str:
    kind = numfmt_dtype(numfmt)
    if kind:
        return kind
    if isinstance(value, bool):
        return "bool"
    if isinstance(value, (_dt.date, _dt.datetime)):
        return "date"
    if isinstance(value, (int, float)):
        return "number"
    if value is None:
        return "number"
    return "text"


def _clean_value(v):
    """转成可 JSON 序列化的值。"""
    if isinstance(v, _dt.datetime):
        return v.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(v, _dt.date):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, _dt.time):
        return v.strftime("%H:%M:%S")
    return v


def _label_for(ws, row: int, col: int, merges, header_row: int | None = None) -> str:
    """表头行同列文本 → 左邻文本 → 上方文本（Excel 表格的列标题最可靠）。"""

    def text_at(r, c):
        if r < 1 or c < 1:
            return ""
        cell = ws.cell(row=r, column=c)
        v = cell.value
        if isinstance(v, str) and not v.startswith("=") and v.strip():
            return v.strip()
        return ""

    if header_row and row > header_row:
        head = text_at(header_row, col)
        if head:
            return head
    left = text_at(row, col - 1)
    if not left and col >= 2 and text_at(row, col - 2):
        left = text_at(row, col - 2)
    if left:
        return left
    up = text_at(row - 1, col)
    if up:
        return up
    return ""


def _summary_left(ws, row: int, col: int, header_row: int | None) -> str:
    """同一行往左找汇总词（合计/小计/总计…），找不到返回 ""。"""
    for c in range(max(1, col - 1), 0, -1):
        v = ws.cell(row=row, column=c).value
        if isinstance(v, str) and not v.startswith("=") and v.strip():
            t = v.strip()
            if header_row and row <= header_row:
                return ""
            return t if any(w in t for w in SUMMARY_WORDS) else ""
    return ""


def _header_row(ws, options) -> int:
    """猜表头行：文本最密集、且下一行有数值的一组里的第一行。"""
    if options and options.get("header_row"):
        return int(options["header_row"])
    best, best_score = 1, -1
    limit = min(ws.max_row or 1, 12)
    ncols = ws.max_column or 1
    for r in range(1, limit + 1):
        vals = [ws.cell(row=r, column=c).value for c in range(1, ncols + 1)]
        texts = [v for v in vals if isinstance(v, str) and not v.startswith("=") and v.strip()]
        nums = [v for v in vals if isinstance(v, (int, float))]
        if len(texts) >= 2 and len(texts) >= len(nums):
            score = len(texts) * 10 + len(nums)
            if score > best_score:
                best, best_score = r, score
    return best


# --------------------------------------------------------------------------- #
# 主入口
# --------------------------------------------------------------------------- #


def extract_spec(xlsx_path: str, name: str, sheet: str | None = None,
                 options: dict | None = None) -> dict:
    """解析 xlsx → spec dict（不保存，调用方负责 save）。"""
    path = Path(xlsx_path)
    if not path.exists():
        raise ValueError(f"文件不存在: {xlsx_path}")
    try:
        wb = load_workbook(path, data_only=False)
        wbv = load_workbook(path, data_only=True)
    except Exception as exc:  # noqa: BLE001
        raise ValueError(f"无法读取 xlsx: {xlsx_path} ({exc})") from exc

    if sheet:
        if sheet not in wb.sheetnames:
            raise ValueError(f"工作表不存在: {sheet}（可选: {', '.join(wb.sheetnames)}）")
        ws = wb[sheet]
    else:
        ws = wb[wb.sheetnames[0]]
    wsv = wbv[ws.title]
    sname = ws.title

    max_row = ws.max_row or 1
    max_col = ws.max_column or 1
    merges = [str(m) for m in ws.merged_cells.ranges]

    # ---- 1. 采集单元格 ------------------------------------------------- #
    raw: dict[str, dict] = {}
    for row in range(1, max_row + 1):
        for col in range(1, max_col + 1):
            cell = ws.cell(row=row, column=col)
            if _is_blank(cell.value):
                continue
            ref = rc_to_ref(row, col)
            formula = cell.value if _is_formula(cell.value) else None
            value = None if formula else _clean_value(cell.value)
            cached = _clean_value(wsv.cell(row=row, column=col).value)
            raw[ref] = {"ref": ref, "row": row, "col": col, "value": value,
                        "formula": formula, "cached": cached,
                        "numfmt": cell.number_format, "style": _style_of(cell)}

    # ---- 2. 引用关系 --------------------------------------------------- #
    referenced: dict[str, list[str]] = {}
    all_deps: set[str] = set()
    for ref, info in raw.items():
        if not info["formula"]:
            continue
        deps = deps_of(info["formula"], sname)
        local = []
        for d in deps:
            sh, cell_ref = split_sheet_ref(d, sname)
            if sh and sh != sname:
                continue
            local.append(cell_ref)
            referenced.setdefault(cell_ref, []).append(ref)
            all_deps.add(cell_ref)
        info["deps"] = local

    # ---- 3. 输入维度 --------------------------------------------------- #
    header_row = _header_row(ws, options)
    inputs: list[dict] = []
    used_keys: set[str] = set()
    param_bucket: dict[str, dict] = {}

    const_refs = [r for r, i in raw.items()
                  if not i["formula"] and r in all_deps and not _is_blank(raw[r]["value"])]
    const_refs.sort(key=lambda r: (raw[r]["row"], raw[r]["col"]))

    grouped: dict[str, list[str]] = {}   # col letter -> consecutive refs
    for ref in const_refs:
        grouped.setdefault(get_column_letter(raw[ref]["col"]), []).append(ref)

    # 数据区最后一行（多成员连续段的最大行），用来区分「表格列」与「表外单值」
    # 数据区 = 最长的一段连续输入行（表外的孤立单值行不算）
    best_run: list[str] = []
    for col_letter, refs in grouped.items():
        cur = [refs[0]]
        for prev, nxt in zip(refs, refs[1:]):
            if raw[nxt]["row"] == raw[prev]["row"] + 1:
                cur.append(nxt)
            else:
                if len(cur) > len(best_run):
                    best_run = cur
                cur = [nxt]
        if len(cur) > len(best_run):
            best_run = cur
    band_last = raw[best_run[-1]]["row"] if best_run else 0
    band_first = raw[best_run[0]]["row"] if best_run else 0

    def row_left_text(row: int) -> str:
        """同一行最左侧的文本格（表外单值行用它当 label，如「提成比例」）。"""
        for c in range(1, (ws.max_column or 1) + 1):
            v = ws.cell(row=row, column=c).value
            if isinstance(v, str) and not v.startswith("=") and v.strip():
                return v.strip()
        return ""

    for col_letter, refs in grouped.items():
        # 按列切分连续行段
        runs, cur = [], [refs[0]]
        for prev, nxt in zip(refs, refs[1:]):
            if raw[nxt]["row"] == raw[prev]["row"] + 1 and raw[nxt]["col"] == raw[prev]["col"]:
                cur.append(nxt)
            else:
                runs.append(cur)
                cur = [nxt]
        runs.append(cur)

        for run in runs:
            first = run[0]
            label = _label_for(ws, raw[first]["row"], raw[first]["col"], merges, header_row)
            # 表外单值行（如合计行下方的「提成比例」）用行首文本做 label
            if len(run) == 1 and raw[first]["row"] > band_last:
                alt = row_left_text(raw[first]["row"])
                if alt:
                    label = alt
            dtype = _dtype(raw[first]["value"], raw[first]["numfmt"])
            base = _slug(label)
            if len(run) == 1:
                key = _uniq(base, used_keys, f"in_{first.lower()}")
                inputs.append({
                    "key": key, "label": label or key, "cell": first,
                    "dtype": dtype, "default": raw[first]["value"],
                    "numfmt": raw[first]["numfmt"], "required": True,
                })
            else:
                key = _uniq(base, used_keys, f"in_{first.lower()}")
                members = []
                for i, ref in enumerate(run, 1):
                    mkey = _uniq(f"{key}_{i}", used_keys, f"in_{ref.lower()}")
                    members.append({"cell": ref, "key": mkey, "index": i,
                                    "default": raw[ref]["value"]})
                inputs.append({
                    "key": key, "label": label or key, "cell": first,
                    "range": f"{first}:{run[-1]}", "dtype": dtype,
                    "default": [raw[r]["value"] for r in run],
                    "numfmt": raw[first]["numfmt"], "required": True,
                    "members": members,
                })
            # 率/比例类常量同时登记为 params（便于 --param 全局覆盖）
            if label and re.search(r"(率|比例|系数|rate)", label, re.I) \
                    and not isinstance(inputs[-1]["default"], list):
                pkey = inputs[-1]["key"]
                param_bucket[pkey] = {
                    "value": inputs[-1]["default"], "label": label,
                    "numfmt": raw[first]["numfmt"], "cell": first,
                }

    # ---- 4. 输出 ------------------------------------------------------- #
    formula_refs = [r for r, i in raw.items() if i["formula"]]
    formula_refs.sort(key=lambda r: (raw[r]["row"], raw[r]["col"]))
    outputs: list[dict] = []
    out_keys: set[str] = set()
    for ref in formula_refs:
        info = raw[ref]
        is_leaf = ref not in referenced
        head = _label_for(ws, info["row"], info["col"], merges, header_row)
        # 汇总行：同行左侧的「合计/小计」比列标题更能说明这格是什么
        summary = _summary_left(ws, info["row"], info["col"], header_row)
        is_summary = bool(summary)
        if not (is_leaf or is_summary):
            continue
        if summary:
            # 该行最右一个公式格 → summary 自己的 key（如 total）；
            # 其余用 summary_列名 区分（如 total_amount）
            row_cols = [raw[r]["col"] for r in formula_refs if raw[r]["row"] == info["row"]]
            last_col = max(row_cols) if row_cols else info["col"]
            base = _slug(summary) if info["col"] == last_col else \
                f"{_slug(summary)}_{_slug(head) or info['col']}"
            label = summary
        else:
            base = _slug(head)
            label = head
        key = _uniq(base, out_keys, f"out_{ref.lower()}")
        outputs.append({
            "key": key, "label": label or key, "cell": ref,
            "dtype": _dtype(info["cached"], info["numfmt"]),
            "numfmt": info["numfmt"],
        })
    # 同名多行输出（如 税后 3 行）用 _2/_3 区分已由 _uniq 处理

    # ---- 5. cells 清单 ------------------------------------------------- #
    input_cells = {m["cell"] for i in inputs for m in (i.get("members") or [{"cell": i["cell"]}])}
    output_cells = {o["cell"] for o in outputs}
    cells = []
    for ref in sorted(raw, key=lambda r: (raw[r]["row"], raw[r]["col"])):
        info = raw[ref]
        if info["formula"]:
            role = "output" if ref in output_cells else "formula"
        elif ref in input_cells:
            role = "input"
        elif isinstance(info["value"], str):
            role = "header" if info["row"] <= header_row else "label"
        else:
            role = "const"
        entry = {"ref": ref, "role": role}
        if info["formula"]:
            entry["formula"] = info["formula"]
            out = next((o["key"] for o in outputs if o["cell"] == ref), None)
            if out:
                entry["output"] = out
        else:
            entry["value"] = info["value"]
        if info["numfmt"] and info["numfmt"] != "General":
            entry["numfmt"] = info["numfmt"]
        if info["style"]:
            entry["style"] = info["style"]
        cells.append(entry)

    formulas = [{"ref": ref, "formula": raw[ref]["formula"],
                 "deps": raw[ref].get("deps", []),
                 "output": next((c["output"] for c in cells
                                 if c["ref"] == ref and c.get("output")), None)}
                for ref in formula_refs]

    # ---- 6. layout ----------------------------------------------------- #
    col_widths = {}
    for col_letter, dim in (ws.column_dimensions or {}).items():
        if dim and dim.width:
            col_widths[col_letter] = round(float(dim.width), 2)
    row_heights = {}
    for row_idx, dim in (ws.row_dimensions or {}).items():
        if dim and dim.height:
            row_heights[str(row_idx)] = round(float(dim.height), 2)
    freeze = None
    if ws.freeze_panes:
        freeze = str(ws.freeze_panes)

    notes = []
    for ref, info in raw.items():
        if isinstance(info["value"], str) and len(info["value"]) > 12 and info["row"] > header_row:
            notes.append(info["value"])
    if not notes:
        notes = [f"{sname} 模板（自动解析）"]

    # 数据区（供 build 扩行用）：取最长连续输入段
    band = {"first_row": band_first or (header_row + 1),
            "last_row": band_last or (header_row + 1)}

    spec = {
        "kind": "excel-calculation",
        "name": name,
        "version": 1,
        "source": {"file": rel_path(path), "sheet": sname,
                   "learned_at": _dt.datetime.now().replace(microsecond=0).isoformat()},
        "inputs": inputs,
        "outputs": outputs,
        "cells": cells,
        "formulas": formulas,
        "layout": {"rows": max_row, "cols": max_col, "merges": merges,
                   "col_widths": col_widths, "row_heights": row_heights,
                   "freeze": freeze, "header_row": header_row, "band": band},
        "params": param_bucket,
        "names": {},
        "notes": " | ".join(notes[:5]),
    }
    _sanity(spec)
    return spec


def _sanity(spec: dict):
    """基本自检：至少要认出点东西，否则说明是空表。"""
    if not spec["cells"]:
        raise ValueError("工作表是空的，没有可识别的单元格")
    if not spec["inputs"] and not spec["formulas"]:
        print("[excel.learn] 未识别到输入或公式，生成的技能可能不可用", file=sys.stderr)


def manual_spec_check(spec: dict) -> dict:
    """给 demo / 测试用：统计识别结果，供断言。"""
    return {
        "inputs": len(spec.get("inputs") or []),
        "input_cells": sum(len(i.get("members") or [i]) for i in spec.get("inputs") or []),
        "outputs": len(spec.get("outputs") or []),
        "formulas": len(spec.get("formulas") or []),
        "merges": len((spec.get("layout") or {}).get("merges") or []),
        "cells": len(spec.get("cells") or []),
    }
