# -*- coding: utf-8 -*-
"""Build the styled console base workbook for the wire2mbom macro workbook.

openpyxl paints the static Calm Precision workbench; COM injector adds VBA and shape buttons.
"""
from __future__ import annotations

import os
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.cell.cell import Cell
from openpyxl.utils import column_index_from_string, get_column_letter

FONT = "Microsoft YaHei"
CANVAS = "F7F9FC"
WHITE = "FFFFFF"
ALT = "F3F6FA"
PRIMARY = "0F5C63"
SOFT = "E8F4F4"
TEXT = "0F172A"
SECOND = "52606D"
WEAK = "8A97A8"
BORDER = "E2E8F0"
STRONG = "CBD5E1"
INFO = "2563EB"
DANGER = "D14343"
SUCCESS = "10B981"
WARN = "F59E0B"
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
    # ws[rng] returns a Cell for single-cell refs (e.g. "A1"); normalize to rows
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


def put(ws, rng, value=None, *, bg=None, font=None, align=None, merge=True):
    if bg is not None or font is not None or align is not None:
        style_cells(ws, rng, bg=bg, font=font, align=align)
    if merge and ":" in rng:
        ws.merge_cells(rng)
    if value is not None:
        ws[rng.split(":")[0]] = value


def main() -> None:
    stage = Path(os.environ.get("TEMP", ".")) / "w2m_build"
    stage.mkdir(parents=True, exist_ok=True)
    target = Path(sys.argv[1]) if len(sys.argv) > 1 else stage / "console_base.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "操作台"
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = PRIMARY
    widths = {"A": 2.3, "B": 1.8, "C": 25, "D": 14, "E": 14, "F": 12, "G": 12,
              "H": 12, "I": 12, "J": 12, "K": 13, "L": 13, "M": 1.8}
    for col, w in widths.items():
        ws.column_dimensions[col].width = w
    for idx in range(column_index_from_string("N"), column_index_from_string("AB") + 1):
        ws.column_dimensions[get_column_letter(idx)].hidden = True
    heights = {1: 6, 2: 16, 3: 38, 4: 2, 5: 24, 6: 4, 7: 18, 8: 18, 9: 18, 10: 5,
               11: 18, 12: 18, 13: 18, 14: 5, 15: 18, 16: 18, 17: 18, 18: 4,
               19: 28, 20: 24, 21: 28, 22: 24, 23: 16, 24: 8, 25: 22, 26: 22, 27: 4,
               28: 10, 29: 24, 30: 4, 31: 18, 32: 18, 33: 18, 34: 4, 35: 6, 36: 18, 37: 14}
    # Row 19 also hosts the points-template download button (between the two cards).
    for r, h in heights.items():
        ws.row_dimensions[r].height = h
    # Canvas background.
    style_cells(ws, "A1:M37", bg=CANVAS)
    base = Font(name=FONT, size=10, color=TEXT)
    f_title = Font(name=FONT, size=24, bold=True, color=TEXT)
    f_kicker = Font(name=FONT, size=9, bold=True, color=SECOND)
    f_section = Font(name=FONT, size=13, bold=True, color=PRIMARY)
    f_sub = Font(name=FONT, size=10, bold=False, color=SECOND)
    f_weak = Font(name=FONT, size=9, color=WEAK)
    f_label = Font(name=FONT, size=12, bold=True, color=TEXT)
    f_value = Font(name=FONT, size=11, color=SECOND)
    f_hint = Font(name=FONT, size=9, color=WEAK)
    # Header.
    put(ws, "B2:J2", "WIRE2MBOM    /    TABLE MACRO WORKBENCH", font=f_kicker, align=align("left", "center"))
    put(ws, "K2:L2", "等待导入", bg=ALT, font=Font(name=FONT, size=9, bold=True, color=SECOND),
        align=align("center", "center"))
    box_border(ws, "K2:L2")
    put(ws, "B3:I3", "线表转 MBOM", font=f_title, align=align("left", "center"))
    put(ws, "J3:L3", "表格宏  ·  离线工作底稿", font=Font(name=FONT, size=9, color=WEAK),
        align=align("right", "bottom"))
    for col in "BCDEFGHIJKLM":
        ws[f"{col}4"].fill = fill(PRIMARY)
    # Card 1: data sources.
    style_cells(ws, "B5:M18", bg=WHITE)
    box_border(ws, "B5:M18")
    put(ws, "C5:F5", "01   数据源", font=f_section, align=align("left", "center"))
    put(ws, "G5:J5", "线表必选  ·  EBOM 与点位表可选", font=Font(name=FONT, size=9, color=SECOND),
        align=align("right", "top"))
    # Wirelist entry rows 7-9; button sits over K7:L9.
    put(ws, "C7:F7", "线表  ·  必选", font=f_label, align=align("left", "center"))
    put(ws, "C8:J8", "尚未选择线表文件", font=f_value, align=align("left", "center"))
    put(ws, "C9:J9", "点击右侧「选择线表…」· 仅在本机只读解析，不修改源文件", font=Font(name=FONT, size=9, color=WEAK),
        align=align("left", "center"))
    put(ws, "C11:D11", "EBOM", font=f_label, align=align("left", "center"))
    put(ws, "E11:J11", "补全端子、Jetty、雨塞与工艺", font=Font(name=FONT, size=9, color=WEAK),
        align=align("left", "center"))
    put(ws, "C12:J12", "未导入  ·  允许直接生成 MBOM，对应列保持 “-”", font=f_value, align=align("left", "center"))
    put(ws, "C13:J13", "可选  ·  导入后按生产列自动补全端子 / Jetty 码 / 雨塞 / 处理方式 / 绝缘方式", font=f_hint,
        align=align("left", "center"))
    put(ws, "C15:F15", "点位表  ·  可选", font=f_label, align=align("left", "center"))
    put(ws, "C16:J16", "未导入  ·  不启用搭铁连通分组，不按 GB 前缀兜底", font=f_value, align=align("left", "center"))
    put(ws, "C17:J17", "可选  ·  导入后识别压接点、搭铁点、方向与看板级别", font=f_hint, align=align("left", "center"))
    # Card 2: project + action.
    style_cells(ws, "B20:M27", bg=WHITE)
    box_border(ws, "B20:M27")
    put(ws, "C20:F20", "02   项目与生成", font=f_section, align=align("left", "center"))
    put(ws, "G20:L20", "项目名称可修改  ·  生成结果写入工作表 2", font=Font(name=FONT, size=9, color=SECOND),
        align=align("right", "center"))
    put(ws, "C22:D22", "项目名称", font=Font(name=FONT, size=11, bold=True, color=TEXT), align=align("left", "center"))
    put(ws, "E22:J22", "自动取图纸号 / 车型，可手动修改", font=Font(name=FONT, size=10, color=WEAK),
        align=align("left", "center", indent=1), merge=False)
    box_border(ws, "E22:J22", STRONG_EDGE)
    for r in range(22, 23):
        for c in range(column_index_from_string("E"), column_index_from_string("J") + 1):
            ws.cell(r, c).fill = fill(CANVAS)
    ws.merge_cells("E22:J22")
    put(ws, "C23:L23", "命名规则：项目名称 + “MBOM待核对”  ·  自动去除非法字符  ·  总长不超过 31 字符", font=f_hint,
        align=align("left", "center"))
    put(ws, "C25:D26", "生成 MBOM", bg=PRIMARY, font=Font(name=FONT, size=14, bold=True, color=WHITE),
        align=align("center", "center", wrap=True))
    put(ws, "E25:L26", "○  等待导入      先选择线表；EBOM 与点位表按需添加", bg=ALT,
        font=Font(name=FONT, size=10, color=SECOND), align=align("left", "center", indent=1))
    # Card 3: review digest.
    style_cells(ws, "B29:M34", bg=WHITE)
    box_border(ws, "B29:M34")
    put(ws, "C29:F29", "03   核对摘要", font=f_section, align=align("left", "center"))
    put(ws, "G29:L29", "待核对  ·  非投产放行", font=Font(name=FONT, size=9, color=WEAK),
        align=align("right", "center"))
    put(ws, "C31:L31", "尚未生成 MBOM。", font=Font(name=FONT, size=10, bold=True, color=SECOND),
        align=align("left", "center"))
    put(ws, "C32:L32", "选择线表后可生成；校验信息会与源线表、输出行保持可追溯。", font=Font(name=FONT, size=10, color=SECOND),
        align=align("left", "center"))
    put(ws, "C33:L33", "结果页以「待核对」命名，仅作为核对底稿，不表示已批准投产。", font=f_hint, align=align("left", "center"))
    # Footer: author + public repositories (plain text, easy to copy; no hyperlink prompts in WPS).
    put(ws, "B36:H36", "作者：Dream  ·  主页 " + AUTHOR_HOME, font=Font(name=FONT, size=8.5, color=WEAK),
        align=align("left", "center"))
    put(ws, "I36:L36", "Gitee  " + GITEE_REPO, font=Font(name=FONT, size=8.5, color=WEAK),
        align=align("right", "center"))
    put(ws, "B37:L37", "GitHub  " + GITHUB_REPO + "  ·  wire2mbom 表格宏  ·  Calm Precision", font=Font(name=FONT, size=8.5, color=WEAK),
        align=align("left", "center"))
    # Internal state cells (hidden columns AA:AB).
    for r, label in enumerate(["wirelist", "ebom", "points", "lastStatus"], start=1):
        ws[f"AB{r}"] = label
        ws[f"AA{r}"] = ""
    ws["AA1"].number_format = "@"
    # ---- Card 4: paste input (reference continuity-table V4.6 style) ----
    style_cells(ws, "B39:M50", bg=WHITE)
    box_border(ws, "B39:M50")
    put(ws, "C39:F39", "04   复制粘贴输入", font=f_section, align=align("left", "center"))
    put(ws, "G39:L39", "无需文件 · 直接从 Excel/WPS 复制粘贴数据", font=Font(name=FONT, size=9, color=SECOND),
        align=align("right", "top"))
    put(ws, "C41:F41", "粘贴线表", font=f_label, align=align("left", "center"))
    put(ws, "C42:J42", "1.  切换到「粘贴线表」工作表（下方标签栏）", font=f_value, align=align("left", "center"))
    put(ws, "C43:J43", "2.  把 Excel/WPS 里的线表区域（含表头行）复制粘贴到 A1", font=f_value, align=align("left", "center"))
    put(ws, "C44:J44", "3.  回到操作台点「粘贴线表并生成」→ 自动识别表头并生成 MBOM", font=f_value, align=align("left", "center"))
    put(ws, "C45:J45", "支持任意模板：回路号、左/右标号、左/右孔位、左/右端子、颜色、配置等；缺列按 “-” 处理", font=f_hint,
        align=align("left", "center"))
    put(ws, "C47:F47", "粘贴 EBOM", font=f_label, align=align("left", "center"))
    put(ws, "C48:J48", "1.  切换到「粘贴EBOM」工作表 → 把 EBOM 数据粘贴到 A1", font=f_value, align=align("left", "center"))
    put(ws, "C49:J49", "2.  回到操作台点「粘贴 EBOM」→ 生成时补全端子 / Jetty / 雨塞 / 工艺", font=f_value, align=align("left", "center"))
    put(ws, "C50:J50", "要求：材料名称/Part Name、图纸号/Drawing ID、捷翼号、厂家号在前 23 列内；粘贴后保留不删，下次生成可继续用", font=f_hint,
        align=align("left", "center"))
    for r in range(38, 51):
        ws.row_dimensions[r].height = 16
    # ---- Paste wirelist sheet (reference continuity-table input sheet) ----
    ws_in = wb.create_sheet("粘贴线表")
    ws_in.sheet_view.showGridLines = True
    ws_in.sheet_properties.tabColor = INFO
    put(ws_in, "A1:R1", "↓ 把线表数据（含表头行）复制粘贴到第 3 行（A3 下方）· 支持中英文别名与双行表头；示例行可删可改",
        font=Font(name=FONT, size=9, bold=True, color=SECOND), align=align("left", "center"))
    ws_in.row_dimensions[1].height = 20
    # 表头 + 示例行
    wl_headers = ["回路号", "左标号", "左孔位", "左端子", "左防水栓", "右标号", "右孔位", "右端子", "右防水栓",
                  "绞合线", "线径", "颜色", "线种", "净长度", "备注", "配置"]
    wl_examples = [
        ["CC001A", "Z201C5", "12", "TM-001", "左雨塞", "SP100", "R", "TM-002", "-", "", "0.5", "红", "FLRY-A", "300", "", "ALL"],
        ["CC002A", "SP100", "R", "TM-002", "-", "SP200", "L", "TM-003", "右雨塞", "TW12", "0.5", "红", "FLRY-A", "250", "", "L2A"],
    ]
    for c, h in enumerate(wl_headers, 1):
        cell = ws_in.cell(2, c, h)
        cell.font = Font(name=FONT, size=9, bold=True, color=PRIMARY)
        cell.fill = fill(SOFT)
        cell.alignment = align("center", "center")
        cell.number_format = "@"
        ws_in.column_dimensions[get_column_letter(c)].width = 12
    for ri, ex in enumerate(wl_examples, 3):
        for c, v in enumerate(ex, 1):
            cell = ws_in.cell(ri, c, v)
            cell.number_format = "@"
            cell.alignment = align("left", "center")
    ws_in.freeze_panes = "A3"

    # ---- Paste EBOM sheet ----
    ws_eb = wb.create_sheet("粘贴EBOM")
    ws_eb.sheet_view.showGridLines = True
    ws_eb.sheet_properties.tabColor = DANGER
    put(ws_eb, "A1:N1", "↓ 把 EBOM 数据（含表头，前 23 列 A..W）复制粘贴到第 3 行（A3 下方）· 示例行可删可改",
        font=Font(name=FONT, size=9, bold=True, color=SECOND), align=align("left", "center"))
    ws_eb.row_dimensions[1].height = 20
    # 表头 + 示例行（与桌面 Python EB_Load 一致的生产列）
    eb_headers = ["材料名称", "图纸号", "捷翼号", "厂家号", "厂家"]
    eb_examples = [
        ["端子", "SP100", "1TM-00101", "TM-001001", "众志"],
        ["防水塞", "Z201C5", "1TM-00202", "YS-002", "好帮手"],
    ]
    for c, h in enumerate(eb_headers, 1):
        cell = ws_eb.cell(2, c, h)
        cell.font = Font(name=FONT, size=9, bold=True, color=PRIMARY)
        cell.fill = fill(SOFT)
        cell.alignment = align("center", "center")
        cell.number_format = "@"
        ws_eb.column_dimensions[get_column_letter(c)].width = 16
    for ri, ex in enumerate(eb_examples, 3):
        for c, v in enumerate(ex, 1):
            cell = ws_eb.cell(ri, c, v)
            cell.number_format = "@"
            cell.alignment = align("left", "center")
    ws_eb.freeze_panes = "A3"

    # ---- 版本日志（静态工作表，构建时从 CHANGELOG.md 生成，不走宏）----
    ws_cl = wb.create_sheet("版本日志")
    ws_cl.sheet_view.showGridLines = False
    ws_cl.sheet_properties.tabColor = PRIMARY
    ws_cl.column_dimensions["A"].width = 14
    ws_cl.column_dimensions["B"].width = 14
    ws_cl.column_dimensions["C"].width = 36
    ws_cl.column_dimensions["D"].width = 100
    put(ws_cl, "A1:D1", "wire2mbom 版本日志", font=Font(name=FONT, size=16, bold=True, color=PRIMARY),
        align=align("left", "center"))
    put(ws_cl, "A2:D2", "来源：CHANGELOG.md（成品同目录）· 实时更新：每次重新构建自动同步",
        font=Font(name=FONT, size=8, color=WEAK), align=align("left", "center"))
    ws_cl.row_dimensions[1].height = 26
    ws_cl.row_dimensions[2].height = 14
    changelog_file = Path(__file__).resolve().parent.parent.parent / "CHANGELOG.md"
    if changelog_file.exists():
        cl_lines = changelog_file.read_text(encoding="utf-8").splitlines()
        for i, line in enumerate(cl_lines):
            r = i + 4
            cell = ws_cl.cell(r, 1)
            if line.startswith("## "):
                ws_cl.merge_cells(f"A{r}:D{r}")
                cell.value = line[3:]
                cell.font = Font(name=FONT, size=11, bold=True, color=PRIMARY)
                ws_cl.row_dimensions[r].height = 20
            elif line.startswith("### "):
                ws_cl.merge_cells(f"A{r}:D{r}")
                cell.value = line[4:]
                cell.font = Font(name=FONT, size=10, bold=True, color=TEXT)
                ws_cl.row_dimensions[r].height = 16
            elif line.strip():
                ws_cl.merge_cells(f"A{r}:D{r}")
                cell.value = line
                cell.font = Font(name=FONT, size=9, color=SECOND)
                cell.alignment = align("left", "top", wrap=True)
                est_h = max(14, (len(line) // 110 + 1) * 12)
                ws_cl.row_dimensions[r].height = est_h
            else:
                ws_cl.row_dimensions[r].height = 6
    else:
        put(ws_cl, "A4:D4", "（CHANGELOG.md 未找到）", font=Font(name=FONT, size=9, color=DANGER))
    ws_cl.freeze_panes = "A3"
    wb.save(target)
    print("saved", target)


if __name__ == "__main__":
    main()
