"""spec + inputs → xlsx（openpyxl 落盘样式/合并/列宽/公式）+ 自检。

``build`` 负责单表；``write_spec_sheet`` 供 ``compose`` 往同一个 workbook 里
追加 sheet。
"""

from __future__ import annotations

import sys
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import column_index_from_string, get_column_letter

from .formula import shift_formula
from .xlval import ref_to_rc, split_sheet_ref

INPUT_FILL = "FFF2CC"          # 输入单元格浅黄底（原表无填充时用）


def log(msg: str):
    print(msg, file=sys.stderr)


# --------------------------------------------------------------------------- #
# 输入解析
# --------------------------------------------------------------------------- #


def spec_sheet(spec: dict) -> str:
    return (spec.get("source") or {}).get("sheet") or "Sheet1"


def spec_name(spec: dict, fallback: str = "Sheet") -> str:
    nm = spec.get("name") or fallback
    nm = str(nm).replace(":", "-").replace("/", "-").replace("\\", "-")
    nm = nm.replace("*", "-").replace("?", "-").replace("[", "(").replace("]", ")")
    return nm[:31] or fallback


def resolve_inputs(spec: dict, inputs: dict | None) -> tuple[dict, list[str]]:
    """把 CLI 的 ``--in k=v`` 解析成 {cell: value}，并对 range 做顺序展开。

    支持三种写法：``unit_price=120``（标量→首个成员）、
    ``unit_price=[1,2,3]``（列表→逐行）、``unit_price_2=5``（单成员直指）。
    """
    inputs = dict(inputs or {})
    values: dict = {}
    warnings: list[str] = []
    for item in spec.get("inputs") or []:
        key = item.get("key")
        members = item.get("members") or [{"cell": item.get("cell"), "key": key,
                                           "default": item.get("default")}]
        # 1) 整组（列表 / 标量）
        if key in inputs:
            v = inputs.pop(key)
            if isinstance(v, (list, tuple)):
                for m, x in zip(members, v):
                    values[m["cell"]] = x
                if len(v) > len(members):
                    # 多出的值靠扩行承载（build 里处理）
                    values.setdefault("__extra__", {})[key] = list(v[len(members):])
                if len(v) < len(members):
                    warnings.append(f"{key} 只给了 {len(v)} 个值，其余沿用默认值")
            else:
                values[members[0]["cell"]] = v
        # 2) 单成员（key_1 / key_2 …）
        for m in members:
            mk = m.get("key")
            if mk and mk in inputs and mk != key:
                values[m["cell"]] = inputs.pop(mk)
    for k, v in inputs.items():
        if k.startswith("_"):
            continue
        warnings.append(f"未知输入 {k}（技能里没有这个 key，已忽略）")
    return values, warnings


def apply_params(spec: dict, values: dict):
    """params 里的全局常量（税率等）写到对应 cell。"""
    for key, p in (spec.get("params") or {}).items():
        if isinstance(p, dict) and p.get("cell"):
            values[p["cell"]] = p.get("value")


# --------------------------------------------------------------------------- #
# 样式
# --------------------------------------------------------------------------- #


def _argb(hex_color: str | None) -> str | None:
    """'#1F3864' → 'FF1F3864'（openpyxl 要求 aRGB）。"""
    if not hex_color:
        return None
    h = str(hex_color).strip().lstrip("#").upper()
    if len(h) == 3:
        h = "".join(ch * 2 for ch in h)
    if len(h) != 6:
        return None
    return "FF" + h


def _apply_style(cell, style: dict | None):
    st = style or {}
    font = Font(
        bold=bool(st.get("bold")),
        italic=bool(st.get("italic")),
        size=st.get("size") or 11,
        name=st.get("font") or "等线",
        color=_argb(st.get("color")),
    )
    cell.font = font
    fill = _argb(st.get("fill"))
    if fill:
        cell.fill = PatternFill("solid", start_color=fill, end_color=fill)
    if st.get("border"):
        side = Side(style=st["border"] if st["border"] in
                    ("thin", "medium", "thick", "dashed", "dotted", "double") else "thin")
        cell.border = Border(left=side, right=side, top=side, bottom=side)
    cell.alignment = Alignment(
        horizontal=st.get("align") or None,
        vertical=st.get("valign") or None,
        wrap_text=bool(st.get("wrap")),
    )


def _est_width(text) -> float:
    """按内容估算列宽（中文按 2 个字符宽度）。"""
    s = str(text if text is not None else "")
    units = sum(2 if ord(ch) > 0x2E80 else 1 for ch in s)
    return min(48.0, max(8.0, units * 1.15 + 2))


# --------------------------------------------------------------------------- #
# 行扩展
# --------------------------------------------------------------------------- #


def extend_rows(spec: dict, inputs: dict, warnings: list[str]) -> tuple[list[dict], dict]:
    """模板行数固定时按需扩行：复制数据区末行并平移公式。

    返回 (cells, row_map)。尽力而为，无法安全扩展时只给 warning。
    """
    cells = [dict(c) for c in spec.get("cells") or []]
    layout = spec.get("layout") or {}
    band = layout.get("band") or {}
    first, last = band.get("first_row"), band.get("last_row")
    if not first or not last:
        return cells, {}

    want = int(inputs.get("_rows") or 0)
    for item in spec.get("inputs") or []:
        if not item.get("members"):
            continue
        v = inputs.get(item["key"])
        if isinstance(v, (list, tuple)):
            want = max(want, len(v))
    cur = last - first + 1
    if want <= cur:
        return cells, {}

    extra = want - cur
    row_map = {r: r + extra for r in range(last + 1, layout.get("rows", last) + 1)}
    shift_map = dict(row_map)
    tpl_row = last
    tpl_cells = [c for c in cells if ref_to_rc(c["ref"])[0] == tpl_row]

    added = []
    for i in range(1, extra + 1):
        new_row = last + i
        m = dict(shift_map)
        m[tpl_row] = new_row
        for c in tpl_cells:
            _, col = ref_to_rc(c["ref"])
            nc = dict(c)
            nc["ref"] = f"{get_column_letter(col)}{new_row}"
            nc.pop("output", None)
            if c.get("formula"):
                nc["formula"] = shift_formula(c["formula"], m)
            if nc.get("role") == "output":
                nc["role"] = "formula"
            added.append(nc)

    # 数据区下方的公式整体下移
    for c in cells:
        r, _ = ref_to_rc(c["ref"])
        if r > last:
            c["ref"] = f"{get_column_letter(ref_to_rc(c['ref'])[1])}{row_map[r]}"
            if c.get("formula"):
                c["formula"] = shift_formula(c["formula"], row_map)

    cells.extend(added)
    cells.sort(key=lambda c: ref_to_rc(c["ref"]))
    warnings.append(f"已按输入行数 {want} 扩展数据区（{cur} → {want} 行），"
                    f"公式与样式按末行复制")
    return cells, row_map


# --------------------------------------------------------------------------- #
# 写 sheet
# --------------------------------------------------------------------------- #


def write_spec_sheet(wb: Workbook, spec: dict, inputs: dict | None, sheet_name: str,
                     options: dict | None = None,
                     links: dict | None = None) -> dict:
    """把 spec 渲染成一个 sheet。返回 {"warnings"}。"""
    opts = options or {}
    cells, values, warnings = prepare(spec, inputs, opts)
    sheet = spec_sheet(spec)
    layout = spec.get("layout") or {}
    ws = wb.create_sheet(title=sheet_name[:31])

    for c in cells:
        ref = c["ref"]
        try:
            row, col = ref_to_rc(ref)
        except ValueError:
            warnings.append(f"跳过非法地址 {ref}")
            continue
        cell = ws.cell(row=row, column=col)
        if ref in values and (c.get("role") in ("input", "const") or c.get("formula")):
            cell.value = values[ref]
        elif c.get("formula"):
            cell.value = c["formula"]
        elif "value" in c:
            cell.value = c["value"]
        if c.get("numfmt"):
            cell.number_format = c["numfmt"]
        _apply_style(cell, c.get("style"))
        if c.get("role") == "input" and not (c.get("style") or {}).get("fill") \
                and opts.get("mark_inputs", True):
            cell.fill = PatternFill("solid", start_color=_argb(INPUT_FILL), end_color=_argb(INPUT_FILL))

    known = {x["ref"] for x in cells}
    for ref, v in values.items():
        if ref in known:
            continue
        try:
            row, col = ref_to_rc(split_sheet_ref(ref, sheet)[1])
        except ValueError:
            continue
        ws.cell(row=row, column=col).value = v
        warnings.append(f"输入 {ref} 不在模板结构中，已直接写入")

    for ref, src in (links or {}).items():
        try:
            row, col = ref_to_rc(ref)
        except ValueError:
            continue
        ws.cell(row=row, column=col).value = f"={src}"
        warnings.append(f"{ref} 写为跨表公式 {src}")

    for rng in layout.get("merges") or []:
        try:
            ws.merge_cells(rng)
        except (ValueError, AttributeError) as exc:
            warnings.append(f"合并 {rng} 失败: {exc}")
    widths = layout.get("col_widths") or {}
    max_col = max([ref_to_rc(c["ref"])[1] for c in cells] or [layout.get("cols") or 1])
    for col in range(1, max_col + 1):
        letter = get_column_letter(col)
        if letter in widths:
            ws.column_dimensions[letter].width = float(widths[letter])
        else:
            texts = [c.get("value") for c in cells
                     if ref_to_rc(c["ref"])[1] == col and not c.get("formula")]
            ws.column_dimensions[letter].width = max([_est_width(t) for t in texts] or [10])
    for r, h in (layout.get("row_heights") or {}).items():
        ws.row_dimensions[int(r)].height = float(h)
    if layout.get("freeze"):
        ws.freeze_panes = layout["freeze"]
    return {"warnings": warnings}


# --------------------------------------------------------------------------- #
# build 主流程
# --------------------------------------------------------------------------- #


def build_workbook(spec: dict, inputs: dict, out_path: str,
                   options: dict | None = None) -> dict:
    """单技能 → 一个 xlsx。"""
    from .formula import Book  # 延迟导入避免循环

    opts = dict(options or {})
    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    wb.remove(wb.active)

    sheet_name = opts.get("sheet_name") or spec_sheet(spec)
    res = write_spec_sheet(wb, spec, inputs, sheet_name, opts)

    # 求值（用于报告与 attach_report）
    result = _eval_for_spec(spec, inputs)
    if opts.get("attach_report"):
        ws = wb.create_sheet(title="计算结果")
        ws.cell(row=1, column=1, value="输出项").font = Font(bold=True)
        ws.cell(row=1, column=2, value="数值").font = Font(bold=True)
        row = 2
        for k, v in (result.get("outputs") or {}).items():
            ws.cell(row=row, column=1, value=k)
            ws.cell(row=row, column=2, value=v)
            row += 1
        ws.column_dimensions["A"].width = 22
        ws.column_dimensions["B"].width = 16
        res["warnings"].append("已追加「计算结果」sheet（options.attach_report）")

    wb.save(out)

    checks: list[str] = []
    warns = list(res["warnings"]) + list(result.get("logs") or [])
    if opts.get("selfcheck", True):
        checks = _selfcheck(out, spec, sheet_name)
        warns.extend([c for c in checks if c.startswith("FAIL")])
    return {"outputs": result.get("outputs") or {}, "warnings": warns,
            "path": str(out), "cells": result.get("cells") or {}, "checks": checks}


def _eval_for_spec(spec: dict, inputs: dict | None) -> dict:
    """build/compose 内部复用 evaluate（在 api 里定义，避免循环导入）。"""
    from . import api

    return api.evaluate(spec, inputs or {})


def _selfcheck(path: Path, spec: dict, sheet_name: str) -> list[str]:
    """重新打开生成的文件，核对合并/列宽/numfmt/公式串。"""
    out: list[str] = []
    try:
        wb = load_workbook(path, data_only=False)
    except Exception as exc:  # noqa: BLE001
        return [f"FAIL 重新打开失败: {exc}"]
    ws = wb[sheet_name] if sheet_name in wb.sheetnames else wb[wb.sheetnames[0]]
    layout = spec.get("layout") or {}
    want_merges = sorted(str(m) for m in layout.get("merges") or [])
    got_merges = sorted(str(m) for m in ws.merged_cells.ranges)
    out.append(("OK" if want_merges == got_merges else "FAIL") +
               f" 合并 {len(got_merges)}/{len(want_merges)}")
    widths = layout.get("col_widths") or {}
    bad = [k for k, v in widths.items()
           if abs(float(ws.column_dimensions[k].width or 0) - float(v)) > 0.5]
    out.append(("OK" if not bad else "FAIL") + f" 列宽 {len(widths) - len(bad)}/{len(widths)}")
    mismatched = []
    for c in spec.get("cells") or []:
        if not c.get("formula"):
            continue
        try:
            row, col = ref_to_rc(c["ref"])
        except ValueError:
            continue
        got = ws.cell(row=row, column=col).value
        if not (isinstance(got, str) and got.startswith("=")):
            mismatched.append(c["ref"])
    out.append(("OK" if not mismatched else "FAIL") +
               f" 公式串 {len(spec.get('cells') or []) and ''}"
               f"{_count_formulas(spec) - len(mismatched)}/{_count_formulas(spec)}")
    fmt_bad = [c["ref"] for c in spec.get("cells") or []
               if c.get("numfmt") and ref_to_rc(c["ref"]) and
               ws.cell(row=ref_to_rc(c["ref"])[0],
                       column=ref_to_rc(c["ref"])[1]).number_format != c["numfmt"]]
    out.append(("OK" if not fmt_bad else "FAIL") + f" 数字格式 {len(fmt_bad)} 处不一致")
    return out


def _count_formulas(spec: dict) -> int:
    return sum(1 for c in spec.get("cells") or [] if c.get("formula"))


# --------------------------------------------------------------------------- #
# 输入 → 单元格值（含按需扩行）
# --------------------------------------------------------------------------- #


def prepare(spec: dict, inputs: dict | None, options: dict | None = None):
    """spec + inputs → (cells, values, warnings)。

    ``values`` 是 {cell_ref: value} 的覆盖表；超出模板行数的列表值按
    ``layout.band.first_row`` 顺序落到扩展出来的行上。
    """
    opts = options or {}
    raw_inputs = dict(inputs or {})
    warnings: list[str] = []
    band = (spec.get("layout") or {}).get("band") or {}
    first = int(band.get("first_row") or 0)
    values: dict = {}

    for item in spec.get("inputs") or []:
        key = item.get("key")
        members = item.get("members")
        if not members:
            members = [{"cell": item.get("cell"), "key": key,
                        "default": item.get("default")}]
        members = sorted(members, key=lambda m: ref_to_rc(m["cell"])[0])
        given = raw_inputs.get(key, _MISSING)
        # 单成员覆盖 key_1 / key_2 ...
        for m in members:
            if m.get("key") in raw_inputs and m["key"] != key:
                values[m["cell"]] = raw_inputs[m["key"]]
        if given is _MISSING:
            continue
        if isinstance(given, (list, tuple)):
            col = ref_to_rc(members[0]["cell"])[1]
            base_row = ref_to_rc(members[0]["cell"])[0]
            for i, v in enumerate(given):
                row = first + i if (first and i >= len(members)) else base_row + i
                values[f"{get_column_letter(col)}{row}"] = v
            if first and len(given) > len(members):
                warnings.append(f"{key} 给了 {len(given)} 行，模板 {len(members)} 行 → 扩行")
        else:
            values[members[0]["cell"]] = given

    for k in raw_inputs:
        if k.startswith("_") or k in {i.get("key") for i in spec.get("inputs") or []}:
            continue
        if any(k == m.get("key") for i in spec.get("inputs") or [] for m in
               (i.get("members") or [])):
            continue
        warnings.append(f"未知输入 {k}（技能里没有这个 key，已忽略）")

    cells = [dict(c) for c in spec.get("cells") or []]
    row_map: dict[int, int] = {}
    if opts.get("auto_extend_rows", True):
        cells, row_map = extend_rows(spec, raw_inputs, warnings)

    # params（税率/提成比例等）单元格：扩行后行号需要跟着平移
    for key, p in (spec.get("params") or {}).items():
        if not isinstance(p, dict) or not p.get("cell") or isinstance(p.get("value"), list):
            continue
        ref = p["cell"]
        try:
            row, col = ref_to_rc(ref)
        except ValueError:
            continue
        new_row = row_map.get(row, row)
        values[f"{get_column_letter(col)}{new_row}"] = p.get("value")
    return cells, values, warnings


_MISSING = object()
