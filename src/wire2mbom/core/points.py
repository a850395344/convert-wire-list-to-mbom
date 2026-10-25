# -*- coding: utf-8 -*-
"""点位表：压接线点位 + 搭铁线点位（用户上传，可选）。

作用：
1. 识别压接点（焊点）与搭铁点，不依赖源表是否标了 R/L；
2. 给备注焊点线提供方向（R/L/R&L）；
3. 给压接点指定看板级别（2/3），优先于“线径≥2.5/含双绞屏蔽”的自动判据；
4. 没上传点位表时，完全退回现有自动识别逻辑。

点位表模板由本模块生成（write_template），字段容错（别名/大小写/空格）。
"""
from __future__ import annotations

import os
from dataclasses import dataclass, field
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


class PointsError(Exception):
    """点位表读取失败。"""


# 表头别名（归一化后匹配）
_WELD_ALIASES = {
    "code": ["点位编号", "焊点代号", "点位", "编号", "焊点", "点号"],
    "name": ["点位名称", "名称", "描述", "说明"],
    "dir": ["方向", "焊点方向", "侧", "左右"],
    "level": ["看板级别", "看板号级别", "级别", "看板"],
    "note": ["备注", "备注说明"],
}
_GROUND_ALIASES = {
    "code": ["点位编号", "搭铁点", "搭铁点编号", "编号", "点位", "点号"],
    "name": ["点位名称", "名称", "描述", "说明"],
    "gauge": ["线径", "规格"],
    "note": ["备注", "备注说明"],
}

_DIR_MAP = {"R": "R", "右": "R", "L": "L", "左": "L",
            "R&L": "R&L", "R/L": "R&L", "双": "R&L", "双向": "R&L",
            "RL": "R&L"}


def _norm(v) -> str:
    return str(v or "").strip().replace(" ", "").replace("\u3000", "")


def _pick(row: dict, aliases: list[str]) -> str:
    for a in aliases:
        if a in row:
            return str(row[a] or "").strip()
    return ""


def _sheet_rows(ws) -> list[dict]:
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return []
    # 找表头行（前 8 行、至少 2 个非空单元格、且含“点位/编号/焊点”）
    header_idx = None
    for i, r in enumerate(rows[:8]):
        cells = [_norm(c) for c in r]
        txt = " ".join(cells)
        strong = any(k in txt for k in ("点位编号", "编号", "点号", "焊点代号"))
        if strong or (sum(1 for c in cells if c) >= 2 and ("点位" in txt or "焊点" in txt)):
            header_idx = i
            break
    if header_idx is None:
        return []
    header = [_norm(c) for c in rows[header_idx]]
    out = []
    for r in rows[header_idx + 1:]:
        if not any(_norm(c) for c in r):
            continue
        out.append({header[j]: r[j] for j in range(min(len(header), len(r))) if header[j]})
    return out


@dataclass
class PointsTable:
    weld: dict[str, dict] = field(default_factory=dict)     # code -> {name, dir, level, note}
    ground: dict[str, dict] = field(default_factory=dict)   # code -> {name, gauge, note}
    source_path: str = ""
    duplicates: list[str] = field(default_factory=list)     # 重复点位编号

    @property
    def weld_codes(self) -> set[str]:
        return set(self.weld)

    @property
    def ground_codes(self) -> set[str]:
        return set(self.ground)

    def summary(self) -> str:
        txt = "压接 %d 个 · 搭铁 %d 个" % (len(self.weld), len(self.ground))
        if self.duplicates:
            txt += " · 重复编号 %d 个" % len(self.duplicates)
        return txt


def load_points(path: str | os.PathLike) -> PointsTable:
    p = Path(path)
    if not p.exists():
        raise PointsError("点位表不存在：%s" % p)
    if p.suffix.lower() == ".xls":
        raise PointsError("点位表只支持 .xlsx。请在 Excel/WPS 里把这份表「另存为 .xlsx」后再上传。")
    try:
        wb = load_workbook(str(p), data_only=True)
    except Exception as e:
        raise PointsError("点位表打开失败：%s\n%s" % (p.name, e)) from e
    table = PointsTable(source_path=str(p))
    found_sheet = False
    for ws in wb.worksheets:
        name = ws.title
        if "搭铁" in name:
            target, aliases = table.ground, _GROUND_ALIASES
        elif "压接" in name or "焊点" in name:
            target, aliases = table.weld, _WELD_ALIASES
        else:
            # 单表模式：有“类型”列则按类型分
            rows = _sheet_rows(ws)
            if not rows:
                continue
            first = rows[0]
            type_key = next((k for k in first if "类型" in k), "")
            if not type_key:
                # 没类型列：按编号前缀推断，GB 等搭铁标识→搭铁点，其余→压接点
                try:
                    from ..config import loader as _loader

                    marks = [str(x).upper() for x in
                             ((_loader.load_rules().get("validation") or {}).get("ground_marks") or ["GB"])]
                except Exception:
                    marks = ["GB"]
                for row in rows:
                    code = _pick(row, _WELD_ALIASES["code"])
                    if not code:
                        continue
                    code = code.upper()
                    if any(code.startswith(m) for m in marks):
                        table.ground[code] = {"name": _pick(row, _GROUND_ALIASES["name"]),
                                              "gauge": _pick(row, _GROUND_ALIASES["gauge"]),
                                              "note": _pick(row, _GROUND_ALIASES["note"])}
                    else:
                        d = _pick(row, _WELD_ALIASES["dir"]).upper()
                        table.weld[code] = {
                            "name": _pick(row, _WELD_ALIASES["name"]),
                            "dir": _DIR_MAP.get(d, d),
                            "level": _norm(row.get(next((k for k in first if "看板" in k or "级别" in k), ""), "")),
                            "note": _pick(row, _WELD_ALIASES["note"]),
                        }
                found_sheet = True
                continue
            for row in rows:
                code = _pick(row, _WELD_ALIASES["code"])
                if not code:
                    continue
                code = code.upper()
                typ = _norm(row.get(type_key))
                if "搭铁" in typ or "地" in typ:
                    table.ground[code] = {"name": _pick(row, _GROUND_ALIASES["name"]),
                                          "gauge": _pick(row, _GROUND_ALIASES["gauge"]),
                                          "note": _pick(row, _GROUND_ALIASES["note"])}
                else:
                    d = _pick(row, _WELD_ALIASES["dir"]).upper()
                    table.weld[code] = {
                        "name": _pick(row, _WELD_ALIASES["name"]),
                        "dir": _DIR_MAP.get(d, d),
                        "level": _norm(row.get(next((k for k in first if "看板" in k or "级别" in k), ""), "")),
                        "note": _pick(row, _WELD_ALIASES["note"]),
                    }
            found_sheet = True
            continue
        rows = _sheet_rows(ws)
        for row in rows:
            code = _pick(row, aliases["code"])
            if not code:
                continue
            key = code.upper()
            if key in target:
                table.duplicates.append(key)
            if target is table.weld:
                d = _pick(row, aliases["dir"]).upper()
                target[key] = {
                    "name": _pick(row, aliases["name"]),
                    "dir": _DIR_MAP.get(d, d),
                    "level": _norm(row.get(next((k for k in row if "看板" in k or "级别" in k), ""), "")),
                    "note": _pick(row, aliases["note"]),
                }
            else:
                target[key] = {"name": _pick(row, aliases["name"]),
                               "gauge": _pick(row, aliases["gauge"]),
                               "note": _pick(row, aliases["note"])}
        if rows:
            found_sheet = True
    wb.close()
    if not found_sheet or (not table.weld and not table.ground):
        raise PointsError("没有从点位表读到数据。请使用「下载模板」里的表头（压接线点位 / 搭铁线点位）。")
    return table


def write_template(path: str | os.PathLike) -> str:
    """生成点位表模板（压接线点位 / 搭铁线点位 / 填写说明）。"""
    wb = Workbook()
    head_fill = PatternFill("solid", fgColor="E8F6EF")
    head_font = Font(bold=True)
    note_font = Font(color="8F959E")

    ws = wb.active
    ws.title = "压接线点位"
    weld_headers = ["点位编号", "备注"]
    ws.append(weld_headers)
    ws.append(["BDS018", "示例：BDS018 压接点，可删"])
    ws.append(["BDS137", ""])
    for c in range(1, len(weld_headers) + 1):
        cell = ws.cell(1, c)
        cell.fill = head_fill
        cell.font = head_font
        cell.alignment = Alignment(horizontal="center")
        ws.column_dimensions[get_column_letter(c)].width = [16, 60][c - 1]
    ws.freeze_panes = "A2"

    ws2 = wb.create_sheet("搭铁线点位")
    ground_headers = ["点位编号", "备注"]
    ws2.append(ground_headers)
    ws2.append(["GB10", "示例：GB10 搭铁点，可删"])
    for c in range(1, len(ground_headers) + 1):
        cell = ws2.cell(1, c)
        cell.fill = head_fill
        cell.font = head_font
        cell.alignment = Alignment(horizontal="center")
        ws2.column_dimensions[get_column_letter(c)].width = [16, 60][c - 1]
    ws2.freeze_panes = "A2"

    ws3 = wb.create_sheet("填写说明")
    lines = [
        "点位表填写说明",
        "",
        "1. 「压接线点位」：填点位编号（如 BDS018）、备注（可选）。",
        "2. 「搭铁线点位」：填点位编号（如 GB10/GB04）、备注（可选）。",
        "3. 方向/看板级别不在这张表里填：方向由源表孔位 R/L 判断，看板级别按现有规则自动判断。",
        "4. 填了的会优先使用；点位表不修改线表，只用于识别。",
        "5. 示例行可删可改；点位编号必填，其它列可空。",
    ]
    for i, line in enumerate(lines, start=1):
        ws3.cell(i, 1, line)
        if i == 1:
            ws3.cell(i, 1).font = Font(bold=True, size=14)
        elif i > 2:
            ws3.cell(i, 1).font = note_font
    ws3.column_dimensions["A"].width = 110

    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(path))
    return str(path)
