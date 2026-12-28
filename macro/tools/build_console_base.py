# -*- coding: utf-8 -*-
"""Build the styled console base workbook for the wire2mbom macro workbook.

openpyxl paints the static Calm Precision workbench; COM injector adds VBA and shape buttons.
"""
from __future__ import annotations

import json
import os
import re
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.cell.cell import Cell
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import column_index_from_string, get_column_letter

FONT = "Microsoft YaHei"
CANVAS = "F4F6F9"
WHITE = "FFFFFF"
ALT = "EEF2F6"
BAND = "F8FAFC"
TRACK = "E2E8F0"
PRIMARY = "1E3A5F"
SOFT = "EBF1F6"
TEXT = "1E293B"
SECOND = "475569"
WEAK = "7C8B9E"
BORDER = "DDE3EA"
STRONG = "CBD5E1"
INFO = "1D4ED8"
DANGER = "B91C1C"
TAB_SLATE = "334E68"
AUTHOR_HOME = "https://dream.learnpro.com.cn"
GITEE_REPO = "https://gitee.com/yangchenzhao1/convert-wire-list-to-mbom"
GITHUB_REPO = "https://github.com/a850395344/convert-wire-list-to-mbom"

THIN_EDGE = Side(style="thin", color=BORDER)
STRONG_EDGE = Side(style="thin", color=STRONG)


def fill(color):
    return PatternFill("solid", fgColor=color)


def align(h="left", v="center", wrap=False, indent=0):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap, indent=indent)


def style_cells(ws, rng, *, bg=None, font=None, align=None, border=None):
    cells = ws[rng]
    if isinstance(cells, Cell):
        cells = [[cells]]
    for row in cells:
        for c in row:
            if bg is not None:
                c.fill = fill(bg)
            if font is not None:
                c.font = font
            if align is not None:
                c.alignment = align
            if border is not None:
                c.border = border


def box_border(ws, rng, side=THIN_EDGE):
    cells = ws[rng]
    if isinstance(cells, Cell):
        cells = [[cells]]
    rows = len(cells)
    cols = len(cells[0])
    for ri, row in enumerate(cells):
        for ci, c in enumerate(row):
            c.border = Border(
                left=side if ci == 0 else None,
                right=side if ci == cols - 1 else None,
                top=side if ri == 0 else None,
                bottom=side if ri == rows - 1 else None,
            )


def grid_border(ws, rng, side=STRONG_EDGE):
    cells = ws[rng]
    if isinstance(cells, Cell):
        cells = [[cells]]
    b = Border(left=side, right=side, top=side, bottom=side)
    for row in cells:
        for c in row:
            c.border = b


def edge_border(ws, rng, *, left=None, right=None, top=None, bottom=None):
    cells = ws[rng]
    if isinstance(cells, Cell):
        cells = [[cells]]
    for row in cells:
        for c in row:
            old = c.border
            c.border = Border(
                left=left if left is not None else old.left,
                right=right if right is not None else old.right,
                top=top if top is not None else old.top,
                bottom=bottom if bottom is not None else old.bottom,
            )


def put(ws, rng, value=None, *, bg=None, font=None, align=None, merge=True):
    if bg is not None or font is not None or align is not None:
        style_cells(ws, rng, bg=bg, font=font, align=align)
    if merge and ":" in rng:
        ws.merge_cells(rng)
    if value is not None:
        ws[rng.split(":")[0]] = value


def put_link(ws, rng, url: str, *, bg=WHITE, font_size=9.5, h="left", indent=1):
    top_left = rng.split(":")[0]
    style_cells(
        ws, rng, bg=bg,
        font=Font(name=FONT, size=font_size, color=INFO, underline="single"),
        align=align(h, "center", indent=indent),
    )
    if ":" in rng:
        ws.merge_cells(rng)
    c = ws[top_left]
    c.value = url
    c.hyperlink = url


def _clean_inline(text: str) -> str:
    s = re.sub(r"\*\*([^*]+)\*\*", r"\1", text)
    s = re.sub(r"`([^`]+)`", r"\1", s)
    return s.strip()


def _parse_changelog(changelog_file: Path) -> list[tuple[str, str, str, str]]:
    """Parse CHANGELOG.md into (version, date, theme, details) structured records."""
    if not changelog_file.exists():
        return [("未找到", "-", "CHANGELOG.md 缺失", "请检查仓库 CHANGELOG.md")]
    lines = changelog_file.read_text(encoding="utf-8").splitlines()
    entries: list[dict] = []
    cur: dict | None = None
    cur_sub: str = ""
    item_num = 0

    for raw in lines:
        s = raw.strip()
        if s.startswith("# ") and not s.startswith("## "):
            continue
        if s.startswith("## "):
            if cur is not None:
                entries.append(cur)
            heading = _clean_inline(s[3:])
            if "—" in heading:
                left, dt = [x.strip() for x in heading.rsplit("—", 1)]
            else:
                left, dt = heading, "-"
            ver = left.replace("表格宏 ", "")
            cur = {"ver": ver, "date": dt, "themes": [], "bullets": []}
            cur_sub = ""
            item_num = 0
        elif s.startswith("### ") and cur is not None:
            sub = _clean_inline(s[4:])
            cur_sub = sub
            if sub not in ("回归", "回归与验收", "交付物", "交付", "回归与工程卫生"):
                cur["themes"].append(sub)
        elif s.startswith("- ") and cur is not None:
            item_num += 1
            body = _clean_inline(s[2:])
            prefix = f"[{cur_sub}] " if cur_sub in ("回归", "回归与验收", "交付物") else ""
            cur["bullets"].append(f"{item_num}. {prefix}{body}")
        elif raw.startswith("  ") and s and cur is not None and cur["bullets"]:
            cur["bullets"][-1] += " " + _clean_inline(s)

    if cur is not None:
        entries.append(cur)

    out: list[tuple[str, str, str, str]] = []
    for e in entries:
        theme = " / ".join(e["themes"][:2]) if e["themes"] else "功能与体验更新"
        details = "\n".join(e["bullets"]) if e["bullets"] else "-"
        out.append((e["ver"], e["date"], theme, details))
    return out


def _est_lines(text: str, capacity: int) -> int:
    total = 0
    for para in text.splitlines() or [""]:
        width = 0.0
        for ch in para:
            width += 2.0 if ord(ch) > 255 else 1.0
        total += max(1, int((width + capacity - 1) // capacity))
    return max(1, total)


def main() -> None:
    stage = Path(os.environ.get("TEMP", ".")) / "w2m_build"
    stage.mkdir(parents=True, exist_ok=True)
    target = Path(sys.argv[1]) if len(sys.argv) > 1 else stage / "console_base.xlsx"

    wb = Workbook()
    ws = wb.active
    ws.title = "操作台"
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = PRIMARY

    widths = {
        "A": 2.2, "B": 1.8, "C": 25, "D": 14, "E": 14, "F": 13, "G": 13,
        "H": 13, "I": 13, "J": 13, "K": 15.5, "L": 15.5, "M": 1.8,
    }
    for col, w in widths.items():
        ws.column_dimensions[col].width = w
    for idx in range(column_index_from_string("N"), column_index_from_string("AB") + 1):
        ws.column_dimensions[get_column_letter(idx)].hidden = True

    heights = {
        1: 8, 2: 18, 3: 34, 4: 2.5, 5: 10,
        6: 26, 7: 6, 8: 18, 9: 19, 10: 18, 11: 8,
        12: 18, 13: 19, 14: 18, 15: 8,
        16: 18, 17: 19, 18: 18, 19: 6,
        20: 10,
        21: 26, 22: 6, 23: 18, 24: 18, 25: 18, 26: 6,
        27: 10,
        28: 26, 29: 6, 30: 24, 31: 6, 32: 19, 33: 24, 34: 8, 35: 4, 36: 20, 37: 20, 38: 8,
        39: 10,
        40: 26, 41: 6, 42: 19, 43: 19, 44: 18, 45: 6,
        46: 10,
        47: 24, 48: 20, 49: 20, 50: 20, 51: 6, 52: 8,
    }
    for r, h in heights.items():
        ws.row_dimensions[r].height = h

    style_cells(ws, "A1:M52", bg=CANVAS)

    f_title = Font(name=FONT, size=22, bold=True, color=TEXT)
    f_kicker = Font(name=FONT, size=9, bold=True, color=SECOND)
    f_section = Font(name=FONT, size=12.5, bold=True, color=PRIMARY)
    f_section_sub = Font(name=FONT, size=9, color=SECOND)
    f_label = Font(name=FONT, size=11, bold=True, color=TEXT)
    f_tag_req = Font(name=FONT, size=9, bold=True, color=PRIMARY)
    f_tag_opt = Font(name=FONT, size=9, color=SECOND)
    f_value = Font(name=FONT, size=10, color=SECOND)
    f_hint = Font(name=FONT, size=9, color=WEAK)

    # ---- Top Header (Rows 2-4) ----
    put(ws, "B2:J2", "LOOP SHEET-TO-MBOM CONVERSION PROJECT", font=f_kicker, align=align("left", "center"))
    put(ws, "K2:L2", "等待导入", bg=ALT, font=Font(name=FONT, size=9, bold=True, color=SECOND),
        align=align("center", "center"))
    box_border(ws, "K2:L2")
    put(ws, "B3:H3", "回路表转MBOM", font=f_title, align=align("left", "center"))
    put(ws, "I3:L3", "纯 VBA 表格宏  ·  离线工作底稿", font=Font(name=FONT, size=9, color=WEAK),
        align=align("right", "bottom"))
    for col in "BCDEFGHIJKLM":
        ws[f"{col}4"].fill = fill(PRIMARY)

    # ---- Card 01: 数据源 · 文件导入 (Rows 6-19) ----
    style_cells(ws, "B6:M19", bg=WHITE)
    box_border(ws, "B6:M19")
    put(ws, "C6:E6", "01  数据源 · 文件导入", font=f_section, align=align("left", "center"))
    put(ws, "F6:J6", "支持 .xlsx / .xlsm / .xls  ·  多工作表导入时可手动指定", font=f_section_sub,
        align=align("left", "center"))
    edge_border(ws, "C6:L6", bottom=THIN_EDGE)

    put(ws, "C8:C8", "线表", font=f_label, align=align("left", "center"), merge=False)
    put(ws, "D8:J8", "必选  ·  仅在本机只读解析，不修改源文件", font=f_tag_req, align=align("left", "center"))
    put(ws, "C9:J9", "尚未选择线表文件", font=Font(name=FONT, size=10.5, color=SECOND), align=align("left", "center"))
    put(ws, "C10:J10", "点击右侧「选择线表…」选择回路表", font=f_hint, align=align("left", "center"))

    put(ws, "C12:C12", "EBOM", font=f_label, align=align("left", "center"), merge=False)
    put(ws, "D12:J12", "可选  ·  支持 A型/B型 双格式  ·  补导线客户号/Jetty/端子/雨塞/工艺", font=f_tag_opt,
        align=align("left", "center"))
    put(ws, "C13:J13", "未导入  ·  允许直接生成 MBOM，对应列保持 “-”", font=f_value, align=align("left", "center"))
    put(ws, "C14:J14", "导入后自动识别 A 型（横向矩阵）/ B 型（纵向堆叠）", font=f_hint, align=align("left", "center"))

    put(ws, "C16:C16", "点位表", font=f_label, align=align("left", "center"), merge=False)
    put(ws, "D16:H16", "可选  ·  启用搭铁连通分组，不做 GB 前缀兜底", font=f_tag_opt,
        align=align("left", "center"))
    put(ws, "C17:H17", "未导入  ·  仅在需要搭铁连通分组时添加", font=f_value, align=align("left", "center"))
    put(ws, "C18:H18", "右侧可下载标准三页签模板（压接 / 搭铁 / 填写说明）", font=f_hint,
        align=align("left", "center"))

    # ---- Card 02: 复制粘贴输入 (Rows 21-26) ----
    style_cells(ws, "B21:M26", bg=WHITE)
    box_border(ws, "B21:M26")
    put(ws, "C21:E21", "02  复制粘贴输入", font=f_section, align=align("left", "center"))
    put(ws, "F21:L21", "格式与真实回路表 / 双格式 EBOM 一致  ·  支持整表从 A1 覆盖或粘到示例表头下方",
        font=f_section_sub, align=align("right", "center"))
    edge_border(ws, "C21:L21", bottom=THIN_EDGE)

    put(ws, "C23:E23", "粘贴线表  ·  直通生成", font=Font(name=FONT, size=10.5, bold=True, color=TEXT),
        align=align("left", "center"))
    put(ws, "C24:E24", "整表粘到「粘贴线表」A1 起（或保留表头粘 A5）", font=f_section_sub,
        align=align("left", "center"))
    put(ws, "C25:E25", "未触发  ·  支持标准 19 列回路表及任意别名模板", font=f_hint, align=align("left", "center"))
    edge_border(ws, "G23:G25", right=THIN_EDGE)

    put(ws, "H23:J23", "粘贴 EBOM  ·  可选", font=Font(name=FONT, size=10.5, bold=True, color=TEXT),
        align=align("left", "center", indent=1))
    put(ws, "H24:J24", "粘到「粘贴EBOM」A1 起（或保留表头粘 A4）", font=f_section_sub,
        align=align("left", "center", indent=1))
    put(ws, "H25:J25", "未载入  ·  自动识别 A型/B型，保留可多次复用", font=f_hint,
        align=align("left", "center", indent=1))

    # ---- Card 03: 项目、初始看板与生成 (Rows 28-38) ----
    style_cells(ws, "B28:M38", bg=WHITE)
    box_border(ws, "B28:M38")
    put(ws, "C28:E28", "03  项目、初始看板与生成", font=f_section, align=align("left", "center"))
    put(ws, "F28:L28", "请分别填写 W1 / W2 / W3 完整初始看板号  ·  生成时以所填编号为起点顺延递增",
        font=f_section_sub, align=align("right", "center"))
    edge_border(ws, "C28:L28", bottom=THIN_EDGE)

    put(ws, "C30:C30", "项目名称", font=f_label, align=align("left", "center"), merge=False)
    put(ws, "D30:I30", "自动取图纸号 / 车型，可手动修改", bg=CANVAS,
        font=Font(name=FONT, size=10, color=WEAK), align=align("left", "center", indent=1), merge=False)
    box_border(ws, "D30:I30", STRONG_EDGE)
    ws.merge_cells("D30:I30")
    put(ws, "J30:L30", "≤31 字符 · 自动去非法字符", font=f_hint, align=align("left", "center", indent=1))

    primary_edge = Side(style="thin", color=PRIMARY)
    put(ws, "C32:C32", "初始看板（必填）", font=f_label, align=align("left", "center"), merge=False)
    put(ws, "C33:C33", "以所填完整号为起点依次递增", font=f_hint, align=align("left", "center"), merge=False)
    kb_specs = [
        ("D32:F32", "D33:F33", "W1 初始看板（必选 · 单线 / 下料）", "必填 · 如 W1T09Y1100001"),
        ("G32:I32", "G33:I33", "W2 初始看板（必选 · 手动压接）", "必填 · 如 W2T09Y1100001"),
        ("J32:L32", "J33:L33", "W3 初始看板（必选 · 复杂焊接）", "必填 · 如 W3T09Y1100001"),
    ]
    for lbl_rng, inp_rng, lbl_txt, ph_txt in kb_specs:
        put(ws, lbl_rng, lbl_txt, bg=SOFT,
            font=Font(name=FONT, size=9, bold=True, color=PRIMARY),
            align=align("center", "center"), merge=False)
        box_border(ws, lbl_rng, THIN_EDGE)
        ws.merge_cells(lbl_rng)
        put(ws, inp_rng, ph_txt, bg=WHITE,
            font=Font(name=FONT, size=10, color=WEAK),
            align=align("center", "center"), merge=False)
        box_border(ws, inp_rng, primary_edge)
        ws.merge_cells(inp_rng)
        ws[inp_rng.split(":")[0]].number_format = "@"

    style_cells(ws, "E35:L35", bg=WHITE)
    ws.merge_cells("C36:D37")
    put(ws, "E36:J37", "○  等待导入  ·  先选择或粘贴线表，并填好初始看板（右侧「矩阵MBOM转横版MBOM」仅手动点击执行）", bg=ALT,
        font=Font(name=FONT, size=9.5, color=SECOND), align=align("left", "center", indent=1, wrap=True), merge=False)
    box_border(ws, "E36:J37", THIN_EDGE)
    ws.merge_cells("E36:J37")
    ws.merge_cells("K36:L37")

    # ---- Card 04: 核对摘要 (Rows 40-45) ----
    style_cells(ws, "B40:M45", bg=WHITE)
    box_border(ws, "B40:M45")
    put(ws, "C40:E40", "04  核对摘要", font=f_section, align=align("left", "center"))
    put(ws, "F40:L40", "待核对  ·  非投产放行  ·  同步生成 6 个校验辅助页（保留版本日志）",
        font=Font(name=FONT, size=9, color=WEAK), align=align("right", "center"))
    edge_border(ws, "C40:L40", bottom=THIN_EDGE)

    put(ws, "C42:L42", "尚未生成 MBOM。", font=Font(name=FONT, size=10, bold=True, color=SECOND),
        align=align("left", "center"))
    put(ws, "C43:L43", "导入或粘贴线表并填写 W1 / W2 / W3 完整初始看板后即可生成；校验与源表全量可追溯。",
        font=Font(name=FONT, size=10, color=SECOND), align=align("left", "center"))
    put(ws, "C44:L44", "结果页以「待核对」命名，仅作为核对底稿，不表示已批准投产。",
        font=f_hint, align=align("left", "center"))

    # ---- Card 05: 作者主页与开源信息 (Rows 47-51, aligned with 导通表 V4.6) ----
    style_cells(ws, "B47:M51", bg=WHITE)
    box_border(ws, "B47:M51")
    put(ws, "C47:E47", "05  作者主页与开源信息", font=Font(name=FONT, size=11.5, bold=True, color=PRIMARY),
        align=align("left", "center"))
    put(ws, "F47:J47", "GNU GPL-3.0 开源协议  ·  版本记录见「版本日志」",
        font=f_hint, align=align("right", "center"))
    ws.merge_cells("K47:L47")
    edge_border(ws, "C47:L47", bottom=THIN_EDGE)

    meta_rows = [
        (48, "作者主页", "Dream 个人主页与线束工艺作品集", AUTHOR_HOME),
        (49, "Gitee 仓库", "国内高速 · 源码与发行版下载", GITEE_REPO),
        (50, "GitHub 仓库", "国际镜像 · 源码与 Releases", GITHUB_REPO),
    ]
    for mr, lbl, desc, url in meta_rows:
        put(ws, f"C{mr}:C{mr}", lbl, bg=ALT, font=Font(name=FONT, size=9.5, bold=True, color=TEXT),
            align=align("left", "center", indent=1), merge=False)
        put(ws, f"D{mr}:F{mr}", desc, bg=WHITE, font=Font(name=FONT, size=9.5, color=SECOND),
            align=align("left", "center", indent=1))
        put_link(ws, f"G{mr}:L{mr}", url, bg=WHITE, font_size=9.5, h="left", indent=1)
        grid_border(ws, f"C{mr}:L{mr}", THIN_EDGE)

    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A3
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.print_area = "A1:M52"

    for r, label in enumerate(["wirelist", "ebom", "points", "lastStatus", "wirelistSheet", "ebomSheet", "pointsSheet"], start=1):
        ws[f"AB{r}"] = label
        ws[f"AA{r}"] = ""
    ws["AA1"].number_format = "@"

    # ---- Sheet 2: 粘贴线表（与真实回路表 19 固定列 + 配置列完全一致）----
    ws_in = wb.create_sheet("粘贴线表")
    ws_in.sheet_view.showGridLines = True
    ws_in.sheet_properties.tabColor = TAB_SLATE
    put(
        ws_in,
        "A1:W1",
        "↓ 回路表粘贴区（与真实回路表 19 固定列+配置列完全一致）：可直接从完整回路表 A1 整表覆盖粘贴，或保留第 4 行表头从 A5 起粘贴数据（第 5~6 行为示例，用前覆盖或删除）",
        bg=ALT,
        font=Font(name=FONT, size=9.5, bold=True, color=TEXT),
        align=align("left", "center", indent=1),
    )
    edge_border(ws_in, "A1:W1", bottom=STRONG_EDGE)
    ws_in.row_dimensions[1].height = 24
    ws_in.row_dimensions[2].height = 18
    ws_in.row_dimensions[3].height = 18
    ws_in.row_dimensions[4].height = 24

    ws_in.cell(2, 2, "回路表").font = Font(name=FONT, size=10, bold=True, color=SECOND)
    meta_cells = [(1, "车型："), (2, "F57A"), (4, "编制："), (7, "审核："), (13, "批准："), (17, "日期："), (18, "2026-03-19")]
    for mc, mv in meta_cells:
        c = ws_in.cell(3, mc, mv)
        c.font = Font(name=FONT, size=9.5, bold=(mc in (1, 4, 7, 13, 17)), color=SECOND)
        c.number_format = "@"

    wl_headers = [
        ("图纸号", 13), ("基线号", 10), ("回路号", 11), ("绞合线", 10), ("线径", 8),
        ("颜色", 8), ("线种", 10), ("供应商零件号", 18), ("备注", 14),
        ("左标号", 12), ("左孔位", 9), ("左端子", 13), ("左防水栓", 11),
        ("右标号", 12), ("右孔位", 9), ("右端子", 13), ("右防水栓", 11),
        ("净长度", 9), ("配置", 9),
        ("配置1", 12), ("配置2", 12), ("配置3", 12), ("配置4", 12),
    ]
    wl_examples = [
        ["8320131FJ1", "A2BGA", "A2BGA", "", "0.35", "L", "FLRY-A", "FLRY-A0.35L", "",
         "Z201C5", "12", "TM-001", "左雨塞", "SP100", "R", "TM-002", "-", "300", "ALL", "X", "X", "X", "X"],
        ["8320131FJ1", "CC002A", "CC002A", "TW12", "0.5", "R", "FLRY-A", "FLRY-A0.5R", "",
         "SP100", "R", "TM-002", "-", "SP200", "L", "TM-003", "右雨塞", "250", "L2A", "-", "X", "X", "-"],
    ]
    for c, (h, w) in enumerate(wl_headers, 1):
        cell = ws_in.cell(4, c, h)
        cell.font = Font(name=FONT, size=9.5, bold=True, color=PRIMARY)
        cell.fill = fill(SOFT)
        cell.alignment = align("center", "center")
        cell.border = Border(left=THIN_EDGE, right=THIN_EDGE, top=STRONG_EDGE, bottom=STRONG_EDGE)
        cell.number_format = "@"
        ws_in.column_dimensions[get_column_letter(c)].width = w
    for ri, ex in enumerate(wl_examples, 5):
        ws_in.row_dimensions[ri].height = 19
        for c, v in enumerate(ex, 1):
            cell = ws_in.cell(ri, c, v)
            cell.font = Font(name=FONT, size=9.5, italic=True, color=WEAK)
            cell.fill = fill("FBFCFE")
            cell.border = Border(left=THIN_EDGE, right=THIN_EDGE, top=THIN_EDGE, bottom=THIN_EDGE)
            cell.number_format = "@"
            cell.alignment = align("center" if c >= 19 else "left", "center")
    ws_in.freeze_panes = "A5"

    # ---- Sheet 3: 粘贴EBOM（对标 EBOM生成领料单_v3.0.2 的 EBOM粘贴区，支持 A型/B型 双格式）----
    ws_eb = wb.create_sheet("粘贴EBOM")
    ws_eb.sheet_view.showGridLines = True
    ws_eb.sheet_properties.tabColor = SECOND
    put(
        ws_eb,
        "A1:Z1",
        "↓ EBOM 手动粘贴区（支持 A型横向矩阵 / B型纵向堆叠）：可直接从真实 EBOM 的 A1 整表覆盖粘贴，或保留第 1~3 行从 A4 起粘贴数据（第 4~7 行为示例，用前覆盖或删除）",
        bg=PRIMARY,
        font=Font(name=FONT, size=9.5, bold=True, color=WHITE),
        align=align("left", "center", indent=1),
    )
    ws_eb.row_dimensions[1].height = 26
    ws_eb.row_dimensions[2].height = 26
    ws_eb.row_dimensions[3].height = 32

    eb_cols = [
        ("B型填各配置号；A型填主模块号", "模块号/Harness Family Part No.", 18),
        ("选填：线束名称", "模块名称/Harness Family Name", 15),
        ("必填：品类(电线/端子/防水塞/胶带)", "材料名称/Part Name", 18),
        ("选填：英文描述", "Description", 12),
        ("必填：回路号/点位(如 A2BGA/SP100)", "图纸号/Drawing ID", 18),
        ("选填：图纸捷翼号", "捷翼号/Jetty No.(图纸)", 16),
        ("选填：顾客号(图纸)", "顾客号/Customer Part No.(图纸)", 18),
        ("选填：厂家号(图纸)", "厂家号/Supplier Part No.（图纸）", 18),
        ("选填：厂家(图纸)", "厂家/Supplier(图纸)", 14),
        ("选填：线径/MC(如 MC2646)", "规格/Spec.", 12),
        ("必填：生产捷翼号(如 1FL/1TM/1TP)", "捷翼号/Jetty No.(生产)", 19),
        ("必填：生产厂家号(SPN)", "厂家号/SPN(生产）", 18),
        ("选填：生产厂家", "厂家/Supplier(生产）", 15),
        ("选填：单车图纸用量", "图纸用量/Design Quantity", 14),
        ("选填：工艺余量", "工艺余量/Process Allowance", 12),
        ("选填：总用量", "总用量/Total Quantity", 12),
        ("选填：单位(mm/p)", "单位/Unit（mm、p、g）", 14),
        ("选填：单价", "单价/Unit Price", 10),
        ("选填：价格汇总", "价格汇总/Total Price", 10),
        ("选填：理论铜重", "理论铜重/Copper Weight", 10),
        ("选填：备注", "备注/Notes", 14),
        ("A型标简码；B型留空", "配置", 10),
        ("预留列", "", 8),
        ("预留列", "", 8),
        ("A型配置列1(写配置号)", "8320131FJ1", 13),
        ("A型配置列2(写配置号)", "8320132FJ1", 13),
    ]
    for c, (hint, hdr, w) in enumerate(eb_cols, 1):
        ch = ws_eb.cell(2, c, hint)
        ch.font = Font(name=FONT, size=8.5, color=SECOND)
        ch.fill = fill(ALT)
        ch.alignment = align("center", "center", wrap=True)
        ch.border = Border(left=THIN_EDGE, right=THIN_EDGE, top=THIN_EDGE, bottom=THIN_EDGE)

        c3 = ws_eb.cell(3, c, hdr)
        c3.font = Font(name=FONT, size=9.5, bold=True, color=PRIMARY)
        c3.fill = fill(SOFT)
        c3.alignment = align("center", "center", wrap=True)
        c3.border = Border(left=THIN_EDGE, right=THIN_EDGE, top=STRONG_EDGE, bottom=STRONG_EDGE)
        c3.number_format = "@"
        ws_eb.column_dimensions[get_column_letter(c)].width = w

    eb_examples = [
        ["8320131FJ1", "地板线束总成", "电线", "Wire", "A2BGA", "1FL-00249", "FLRY-A0.35L", "FLRY-A0.35L", "莱尼", "",
         "1FL-05169", "FLRY-A0.35L", "广州电缆", "100", "", "", "mm", "", "", "", "", "ALL", "", "", "X", "X"],
        ["8320131FJ1", "地板线束总成", "端子", "Terminal", "SP100", "", "", "", "", "",
         "1TM-00101", "TM-001001", "众志", "1", "", "", "p", "", "", "", "", "ALL", "", "", "X", "X"],
        ["8320131FJ1", "地板线束总成", "防水塞", "Seal", "Z201C5", "", "", "", "", "",
         "1TM-00202", "YS-002", "好帮手", "1", "", "", "p", "", "", "", "", "ALL", "", "", "X", "X"],
        ["8320131FJ1", "地板线束总成", "胶带", "Tape", "SP100", "", "", "", "", "",
         "1TP-00352", "CH268-38*50m-R", "凯密科", "60", "", "", "mm", "", "", "", "焊点胶带", "ALL", "", "", "X", "X"],
    ]
    for ri, ex in enumerate(eb_examples, 4):
        ws_eb.row_dimensions[ri].height = 19
        for c, v in enumerate(ex, 1):
            cell = ws_eb.cell(ri, c, v)
            cell.font = Font(name=FONT, size=9.5, italic=True, color=WEAK)
            cell.fill = fill("FBFCFE")
            cell.border = Border(left=THIN_EDGE, right=THIN_EDGE, top=THIN_EDGE, bottom=THIN_EDGE)
            cell.number_format = "@"
            cell.alignment = align("left", "center")
    ws_eb.freeze_panes = "A4"

    # ---- Sheet 4: MBOM（未生成前也默认展示标准 43 列表头与使用引导）----
    rules_path = Path(os.environ.get("W2M_RULES_JSON") or (Path(__file__).resolve().parent.parent.parent / "config" / "business_rules.json"))
    rules_json = json.loads(rules_path.read_text(encoding="utf-8"))
    mbom_cols = list(rules_json.get("mbom_output", {}).get("columns") or [])
    mbom_widths = dict(rules_json.get("mbom_output", {}).get("column_widths") or {})
    ws_mbom = wb.create_sheet("MBOM")
    ws_mbom.sheet_view.showGridLines = True
    ws_mbom.sheet_properties.tabColor = PRIMARY
    ws_mbom.row_dimensions[1].height = 30
    ws_mbom.row_dimensions[2].height = 28
    for c_idx, col_name in enumerate(mbom_cols, 1):
        cell = ws_mbom.cell(1, c_idx, col_name)
        cell.fill = fill(PRIMARY)
        cell.font = Font(name=FONT, size=10, bold=True, color=WHITE)
        cell.alignment = align("center", "center", wrap=True)
        cell.border = Border(left=STRONG_EDGE, right=STRONG_EDGE, top=STRONG_EDGE, bottom=STRONG_EDGE)
        ws_mbom.column_dimensions[get_column_letter(c_idx)].width = float(mbom_widths.get(col_name, 12))
    put(
        ws_mbom,
        f"A2:{get_column_letter(len(mbom_cols))}2",
        "尚未生成 MBOM — 请返回「操作台」选择/粘贴线表并填写 W1/W2/W3 初始看板后点击「生成 MBOM」自动填充正式结果；也可直接在本表 A1 粘贴已有矩阵 MBOM（AR 列起放配置列，标记 X/x/1）后点击「矩阵MBOM转横版MBOM」。",
        bg=SOFT,
        font=Font(name=FONT, size=9.5, italic=True, color=SECOND),
        align=align("left", "center", indent=1),
    )
    box_border(ws_mbom, f"A2:{get_column_letter(len(mbom_cols))}2", THIN_EDGE)
    ws_mbom.freeze_panes = "A2"
    ws_mbom.page_setup.orientation = ws_mbom.ORIENTATION_LANDSCAPE
    ws_mbom.page_setup.paperSize = ws_mbom.PAPERSIZE_A3
    ws_mbom.page_setup.scale = 65
    ws_mbom.sheet_properties.pageSetUpPr.fitToPage = False
    ws_mbom.print_title_rows = "1:1"
    ws_mbom.print_area = f"A1:{get_column_letter(len(mbom_cols))}2"

    # ---- Sheet 5: 版本日志（100% 对标 导通表排序重写V4.6.xlsm 的「更新日志」样式）----
    ws_cl = wb.create_sheet("版本日志")
    ws_cl.sheet_view.showGridLines = False
    ws_cl.sheet_properties.tabColor = STRONG
    ws_cl.column_dimensions["A"].width = 18
    ws_cl.column_dimensions["B"].width = 14
    ws_cl.column_dimensions["C"].width = 34
    ws_cl.column_dimensions["D"].width = 96

    put(ws_cl, "A1:D1", "Loop Sheet-to-MBOM Conversion Project — 开源项目声明与版本更新日志",
        bg=PRIMARY, font=Font(name=FONT, size=14, bold=True, color=WHITE),
        align=align("center", "center"))
    ws_cl.row_dimensions[1].height = 32
    ws_cl.row_dimensions[2].height = 8

    put(ws_cl, "A3:D3", "项目性质声明与开源仓库（GNU GPL-3.0 协议开源）",
        bg=SOFT, font=Font(name=FONT, size=10.5, bold=True, color=PRIMARY),
        align=align("left", "center", indent=1))
    grid_border(ws_cl, "A3:D3", STRONG_EDGE)
    ws_cl.row_dimensions[3].height = 24

    info_rows = [
        (4, "项目定位", "Loop Sheet-to-MBOM Conversion Project（GPL-3.0）", "汽车线束回路表转标准 43+N 列 MBOM 表格宏；已停止维护 .exe 桌面版，现仅保留与维护本表格宏（兼容 WPS 与 Excel）", False),
        (5, "作者主页", "Dream 个人主页与作品集", AUTHOR_HOME, True),
        (6, "Gitee 开源", "国内高速 · 源码与成品发行版", GITEE_REPO, True),
        (7, "GitHub 开源", "国际镜像 · 源码与 Releases", GITHUB_REPO, True),
    ]
    for ir, k_txt, desc_txt, val_txt, is_link in info_rows:
        ws_cl.row_dimensions[ir].height = 32 if ir == 4 else 24
        put(ws_cl, f"A{ir}:B{ir}", k_txt, bg=ALT, font=Font(name=FONT, size=10, bold=True, color=TEXT),
            align=align("left", "center", indent=1))
        put(ws_cl, f"C{ir}:C{ir}", desc_txt, bg=WHITE, font=Font(name=FONT, size=9.5, color=SECOND),
            align=align("left", "center", indent=1), merge=False)
        if is_link:
            put_link(ws_cl, f"D{ir}:D{ir}", val_txt, bg=WHITE, font_size=9.5, h="left", indent=1)
        else:
            put(ws_cl, f"D{ir}:D{ir}", val_txt, bg=WHITE, font=Font(name=FONT, size=9.5, color=TEXT),
                align=align("left", "center", wrap=True, indent=1), merge=False)
        grid_border(ws_cl, f"A{ir}:D{ir}", STRONG_EDGE)

    ws_cl.row_dimensions[8].height = 10
    put(ws_cl, "A9:D9", "版本迭代与修改优化记录（按版本号合并归档）",
        bg=SOFT, font=Font(name=FONT, size=10.5, bold=True, color=PRIMARY),
        align=align("left", "center", indent=1))
    grid_border(ws_cl, "A9:D9", STRONG_EDGE)
    ws_cl.row_dimensions[9].height = 24

    cl_hdrs = ["版本号", "发布日期", "版本主题", "修改与优化详情"]
    for c_idx, ch in enumerate(cl_hdrs, 1):
        cell = ws_cl.cell(10, c_idx, ch)
        cell.fill = fill(PRIMARY)
        cell.font = Font(name=FONT, size=10, bold=True, color=WHITE)
        cell.alignment = align("center", "center")
        cell.border = Border(left=STRONG_EDGE, right=STRONG_EDGE, top=STRONG_EDGE, bottom=STRONG_EDGE)
    ws_cl.row_dimensions[10].height = 24

    changelog_file = Path(os.environ.get("W2M_CHANGELOG_MD") or (Path(__file__).resolve().parent.parent.parent / "CHANGELOG.md"))
    records = _parse_changelog(changelog_file)
    for idx, (ver, dt, theme, details) in enumerate(records):
        r = 11 + idx
        row_bg = WHITE if idx % 2 == 0 else BAND
        c1 = ws_cl.cell(r, 1, ver)
        c1.font = Font(name=FONT, size=10, bold=True, color=PRIMARY)
        c1.alignment = align("center", "center", wrap=True)

        c2 = ws_cl.cell(r, 2, dt)
        c2.font = Font(name=FONT, size=9.5, color=SECOND)
        c2.alignment = align("center", "center")
        c2.number_format = "@"

        c3 = ws_cl.cell(r, 3, theme)
        c3.font = Font(name=FONT, size=9.5, bold=True, color=TEXT)
        c3.alignment = align("left", "center", wrap=True, indent=1)

        c4 = ws_cl.cell(r, 4, details)
        c4.font = Font(name=FONT, size=9.5, color=TEXT)
        c4.alignment = align("left", "center", wrap=True, indent=1)

        style_cells(ws_cl, f"A{r}:D{r}", bg=row_bg)
        grid_border(ws_cl, f"A{r}:D{r}", STRONG_EDGE)
        n_lines = max(_est_lines(details, 88), _est_lines(theme, 28))
        ws_cl.row_dimensions[r].height = max(28, n_lines * 16 + 10)

    ws_cl.freeze_panes = "A11"
    ws_cl.page_setup.orientation = ws_cl.ORIENTATION_LANDSCAPE
    ws_cl.page_setup.paperSize = ws_cl.PAPERSIZE_A3
    ws_cl.sheet_properties.pageSetUpPr.fitToPage = True
    ws_cl.page_setup.fitToWidth = 1
    ws_cl.page_setup.fitToHeight = 0

    wb.save(target)
    print("saved", target)


if __name__ == "__main__":
    main()
