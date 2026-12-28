# -*- coding: utf-8 -*-
"""导出：教程版 43 列 MBOM（A..AQ + 变体列）+ 6 个辅助页。"""
from __future__ import annotations

import os
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import get_column_letter

from .models import ConvertResult
from .rules import category, display_material_name
from .transform import group_key

NULL = "-"


def _side(rules: dict) -> Side:
    st = rules.get("mbom_output", {}).get("style", {})
    return Side(style="thin", color=st.get("border_color", "7F7F7F"))


def _font(rules: dict, size: int | None = None, bold: bool = False) -> Font:
    st = rules.get("mbom_output", {}).get("style", {})
    return Font(name=st.get("font", "微软雅黑"),
                size=size or int(st.get("font_size", 11)), bold=bold)


def export_mbom(result: ConvertResult, out_path: str | os.PathLike, rules: dict) -> str:
    """把转换结果写成 Excel，返回实际保存路径（文件被占用时自动改名）。"""
    cfg = rules.get("mbom_output", {})
    names = cfg.get("sheet_names", {})
    columns = list(cfg.get("columns") or [])
    widths = cfg.get("column_widths", {})
    style = cfg.get("style", {})
    border = Border(left=_side(rules), right=_side(rules), top=_side(rules), bottom=_side(rules))
    hdr_font = _font(rules, bold=True)
    body_font = _font(rules)

    wb = Workbook()
    ws = wb.active
    ws.title = names.get("mbom", "MBOM")
    hdr = columns + list(result.variants)
    ncol = len(hdr)

    # ---------------- MBOM 主表
    for j, h in enumerate(hdr, start=1):
        c = ws.cell(row=1, column=j, value=h)
        c.font = hdr_font
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border
    ws.row_dimensions[1].height = 30

    r = 1
    prev_cat = prev_grp = None
    sep_cfg = style.get("separator_row", {})
    date_col = int(sep_cfg.get("date_column", 4))
    sep_fill = str(sep_cfg.get("fill", NULL))
    for row in result.rows:
        is_aux = bool(row.get("_is_aux"))
        if not is_aux:
            grp = group_key(row, rules)
            cat = str(grp[0]) if grp is not None else category(row["材料名称"], rules)
            new_section = prev_cat is not None and cat != prev_cat
            new_group = grp is not None and prev_grp is not None and grp != prev_grp
            if new_section or new_group:
                r += 1
                for j in range(1, ncol + 1):
                    v = result.meta.get("日期") if j == date_col else sep_fill
                    c = ws.cell(row=r, column=j, value=v if v else sep_fill)
                    c.font = body_font
                    c.alignment = Alignment(horizontal="center", vertical="center")
                    c.border = border
            prev_cat = cat
            prev_grp = grp if grp is not None else prev_grp
        r += 1
        vals = [
            (display_material_name(row.get(k, NULL), rules) if k == "材料名称" and not is_aux
             else (row.get(k, NULL) if str(row.get(k, "")) != "" else NULL))
            for k in columns
        ]
        row_variants = list(row.get("_variants") or [])
        if len(row_variants) < len(result.variants):
            row_variants += [NULL] * (len(result.variants) - len(row_variants))
        vals += row_variants[:len(result.variants)]
        for j, v in enumerate(vals, start=1):
            c = ws.cell(row=r, column=j, value=v)
            c.font = body_font
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = border
    last = r

    for j, h in enumerate(hdr, start=1):
        ws.column_dimensions[get_column_letter(j)].width = widths.get(h, 12)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = "A1:%s%d" % (get_column_letter(ncol), last)
    pr = style.get("print", {})
    ws.page_setup.orientation = pr.get("orientation", "landscape")
    ws.page_setup.paperSize = ws.PAPERSIZE_A3 if str(pr.get("paper_size", "A3")).upper() == "A3" else ws.PAPERSIZE_A4
    ws.page_setup.scale = int(pr.get("scale", 65))
    ws.sheet_properties.pageSetUpPr.fitToPage = False
    ws.print_title_rows = pr.get("title_rows", "1:1")
    ws.print_area = "A1:%s%d" % (get_column_letter(len(columns)), last)

    # ---------------- 缺项清单
    ws2 = wb.create_sheet(names.get("missing", "缺项清单"))
    ws2["A1"] = "缺项清单（按 43 列统计填充情况）"
    ws2["A1"].font = _font(rules, size=12, bold=True)
    for j, h in enumerate(["列", "本次填充数", "缺口数", "说明 / 需要的数据源"], start=1):
        c = ws2.cell(row=3, column=j, value=h)
        c.font = _font(rules, bold=True)
        c.border = border
        c.alignment = Alignment(horizontal="center")
    reasons = cfg.get("missing_reasons", {})
    r2 = 4
    wire_rows = [row for row in result.rows if not row.get("_is_aux")]
    total = len(wire_rows)
    for col in columns:
        filled = sum(1 for row in wire_rows if str(row.get(col, NULL)) not in (NULL, ""))
        vals = [col, filled, total - filled, reasons.get(col, "自动填充")]
        for j, v in enumerate(vals, start=1):
            c = ws2.cell(row=r2, column=j, value=v)
            c.font = _font(rules, size=10)
            c.border = border
            c.alignment = Alignment(horizontal="left" if j in (1, 4) else "center",
                                    vertical="center", wrap_text=(j == 4))
        r2 += 1
    for col, w in (("A", 18), ("B", 12), ("C", 10), ("D", 60)):
        ws2.column_dimensions[col].width = w

    # ---------------- 合压待确认
    ws4 = wb.create_sheet(names.get("crimp", "合压待确认"))
    ws4["A1"] = ("同一连接器孔位出现多根线（同 护套+孔位+端子），但配置不同——可能是「配置互斥的替代线」，"
                 "也可能是真合压，需人工确认；未自动改写，见下方清单")
    ws4["A1"].font = _font(rules, size=10, bold=True)
    heads4 = ["侧", "护套", "孔位", "端子", "回路", "配置", "行号"]
    for j, h in enumerate(heads4, start=1):
        c = ws4.cell(row=3, column=j, value=h)
        c.font = _font(rules, size=10, bold=True)
        c.border = border
        c.alignment = Alignment(horizontal="center")
    rr = 4
    for s in result.stats.get("suspects", []):
        for j, h in enumerate(heads4, start=1):
            c = ws4.cell(row=rr, column=j, value=s.get(h, NULL))
            c.font = _font(rules, size=10)
            c.border = border
            c.alignment = Alignment(horizontal="left" if h in ("回路", "配置") else "center",
                                    vertical="center")
        rr += 1
    for col, w in (("A", 9), ("B", 12), ("C", 7), ("D", 20), ("E", 40), ("F", 55), ("G", 26)):
        ws4.column_dimensions[col].width = w

    # ---------------- 源数据缺项
    ws5 = wb.create_sheet(names.get("source_gaps", "源数据缺项"))
    ws5["A1"] = "源数据缺项（回路表本身缺内容，不是生成规则问题，需要工艺/设计补齐）"
    ws5["A1"].font = _font(rules, size=10, bold=True)
    heads5 = ["回路号", "材料名称", "缺失字段", "说明", "源表行号"]
    for j, h in enumerate(heads5, start=1):
        c = ws5.cell(row=3, column=j, value=h)
        c.font = _font(rules, size=10, bold=True)
        c.border = border
        c.alignment = Alignment(horizontal="center")
    rr = 4
    for g in result.stats.get("source_gaps", []):
        for j, h in enumerate(heads5, start=1):
            c = ws5.cell(row=rr, column=j, value=g.get(h, NULL))
            c.font = _font(rules, size=10)
            c.border = border
            c.alignment = Alignment(horizontal="left" if h == "说明" else "center")
        rr += 1
    for col, w in (("A", 14), ("B", 16), ("C", 10), ("D", 40), ("E", 10)):
        ws5.column_dimensions[col].width = w

    # ---------------- 物料汇总（相同物料聚合）
    ws6 = wb.create_sheet(names.get("material_summary", "物料汇总"))
    ws6["A1"] = "相同物料聚合（口径：%s；数量 = 根数）" % " + ".join(
        rules.get("aggregation", {}).get("keys", []))
    ws6["A1"].font = _font(rules, size=11, bold=True)
    heads6 = list(rules.get("aggregation", {}).get("keys", [])) + ["数量", "单位", "回路号", "源表行号"]
    for j, h in enumerate(heads6, start=1):
        c = ws6.cell(row=3, column=j, value=h)
        c.font = _font(rules, size=10, bold=True)
        c.border = border
        c.alignment = Alignment(horizontal="center")
    rr = 4
    for b in result.aggregation:
        for j, h in enumerate(heads6, start=1):
            c = ws6.cell(row=rr, column=j, value=b.get(h, NULL))
            c.font = _font(rules, size=10)
            c.border = border
            c.alignment = Alignment(horizontal="left" if h in ("回路号", "源表行号") else "center")
        rr += 1
    for j, h in enumerate(heads6, start=1):
        ws6.column_dimensions[get_column_letter(j)].width = 40 if h in ("回路号", "源表行号") else 14

    # ---------------- 来源追溯
    ws7 = wb.create_sheet(names.get("trace", "来源追溯"))
    ws7["A1"] = "输出行 → 源表行追溯（复制行、分组、看板号）"
    ws7["A1"].font = _font(rules, size=11, bold=True)
    heads7 = ["输出行号", "源表行号", "回路号", "材料名称", "焊点代号", "配置组", "看板号2", "看板号1"]
    for j, h in enumerate(heads7, start=1):
        c = ws7.cell(row=3, column=j, value=h)
        c.font = _font(rules, size=10, bold=True)
        c.border = border
        c.alignment = Alignment(horizontal="center")
    rr = 4
    for t in result.trace:
        for j, h in enumerate(heads7, start=1):
            c = ws7.cell(row=rr, column=j, value=t.get(h, NULL))
            c.font = _font(rules, size=10)
            c.border = border
            c.alignment = Alignment(horizontal="center")
        rr += 1
    for j, h in enumerate(heads7, start=1):
        ws7.column_dimensions[get_column_letter(j)].width = 22 if h == "配置组" else 12

    # ---------------- 生成说明
    ws3 = wb.create_sheet(names.get("notes", "生成说明"))
    st = result.stats
    gs = st.get("组数", {})
    ebom = st.get("ebom") or {}
    lines = [
        ("数据源", os.path.basename(result.src_path)),
        ("模板", result.template_id),
        ("导线行数（输出）", "%d" % len(result.rows)),
        ("车型 / 版本 / 图号 / 日期", "%s / %s / %s / %s" % (
            result.meta.get("车型", NULL), result.meta.get("版本", NULL),
            result.meta.get("图纸号", NULL), result.meta.get("日期", NULL))),
        ("", ""),
        ("已按规范自动处理的规则", ""),
        ("空值", "所有空单元格写 '-'（禁止空白/空格）"),
        ("压接点识别", "该端孔位 ∈ {R,L} → 标号即焊点代号；两端都 R/L = 过桥线，代号与方向用 & 连接"),
        ("合压端子", "连接器端同 (护套+孔位+端子) 多根：保留真实端子型号与 Jetty 码（不写 siehe），"
                    "合压单线同组共用看板2（本次识别 端子1侧 %d 处、端子2侧 %d 处）"
                    % (st.get("crimp", {}).get("端子1", 0), st.get("crimp", {}).get("端子2", 0))),
        ("下料长度", "绞合后 = 回路表净长度；普通非绞合线绞前填 '-'；双绞线（非总成不开线）与气囊总成绞前填「需要ME验证后填写」"),
        ("材料名称", "导出显示：单线/压接线/搭铁线统一写「电线」，双绞线直写编号（如 TW138），屏蔽/铝线/天线/气囊保留原名；EBOM 辅料独立成行（端子/收缩管/胶带）"),
        ("配置列", ("%d 个配置：%s" % (len(result.variants), "、".join(result.variants)))
                   if result.variants else "0 个配置（按单配置全量导出 43 列 MBOM）"),
        ("", ""),
        ("本次自动处理的实例数", ""),
        ("过桥线（两端都是压接点）", "%d 行：双绞过桥不拆端、不单独成组；屏蔽层过桥强制并入同 MC 屏蔽线组" % st.get("过桥行数", 0)),
        ("压接点行", "%d 行含焊点代号" % st.get("焊点行数", 0)),
        ("合压待确认组", "%d 组（同孔位、配置不同，需人工判断是否真合压）"
                    % len(st.get("suspects", []))),
        ("源数据缺项", "%d 处，见「源数据缺项」页" % len(st.get("source_gaps", []))),
        ("", ""),
        ("组拆分规则", "双绞压接线：先按「压接点（孔位 R/L 的标号）+ 绞合线（TW）」连通成大组；"
                  "大组内按 12 个配置列逐列筛出实际有 X 的回路号集合；"
                  "回路号集合完全相同的配置合并为一个组，集合不同才是不同组；"
                  "同一回路号可在多个配置组重复，每段只保留该组配置的 X；"
                  "物料汇总/下料按回路号去重。屏蔽线按 MC；天线按备注总成；气囊优先按绞合线 TW（无 TW 按客户号/备注）；铝线按客户号"),
        ("看板分级规则", "全导线给看板1（同回路共用）；纯单线仅看板1；合压单线/纯双绞线/搭铁单线与纯并头搭铁/"
                   "单焊点压接线/单焊点压接搭铁线/屏蔽线/铝线/天线/气囊给看板2；过桥多焊点压接线、双绞压接线、多焊点/过桥压接搭铁线给看板3"
                   "（2焊点过桥取线多侧SP连同过桥线给看板2、少侧留 '-'；≥3焊点外端SP连各自过桥给看板2、中间枢纽SP留 '-'；TW按对给看板2，同组合跨配置复用，与线径无关）"),
        ("过桥线处理", "两端都是压接点的过桥线：不拆端、不单独成组，作为大组里的普通一行；"
                  "焊点代号/方向保留 A&B 写法，随大组配置集合一起复制"),
        ("备注焊点", "已停用：不从备注识别焊点/压接线（仅认孔位 R/L 与点位表）；铝线/天线/气囊/屏蔽线仍参考备注"),
        ("搭铁", "搭铁规则 = 只认上传的点位表；从搭铁点出发补齐相连压接点及其线，直到没有新的；"
                 "再按 搭铁点 × 配置组 拆分；不做 GB 前缀兜底"),
        ("组数统计", "压接线 %d 组、双绞压接线 %d 组、屏蔽线 %d 组、屏蔽层引线 %d 组、天线 %d 组、"
                 "气囊总成 %d 组、铝线 %d 组、搭铁 %d 组（共 %d 组）" % (
                     gs.get("压接线", 0), gs.get("双绞压接线", 0), gs.get("屏蔽线", 0),
                     gs.get("屏蔽层引线", 0), gs.get("天线", 0), gs.get("气囊总成", 0),
                     gs.get("铝线", 0), gs.get("搭铁", 0), st.get("总组数", 0))),
        ("看板号", ("1~3 列按首页初始看板递增（W1 起：%s；W2 起：%s；W3 起：%s）；看板号4 固定 '-'"
                   % (st["kanban_starts"].get("1", "-"), st["kanban_starts"].get("2", "-"),
                      st["kanban_starts"].get("3", "-")) if st.get("kanban_starts") else
                   "1~4 列：%s" % ("按地址系统数据填" if rules.get("kanban", {}).get("address_data_present")
                                   else "占位码（缺导线地址系统数据，不可直接投产）"))),
        ("Jetty 码", ("已用 EBOM 补导线客户号Jetty/连接器端子/雨塞 Jetty" if ebom else
                     "6 列均 '-'（缺物料主数据）")),
        ("焊点工艺", ("已用 EBOM 补处理方式/绝缘方式" if ebom else
                  "处理方式/绝缘方式 '-'（缺焊点工艺：中压端子型号、超声波焊接、胶带/热缩管）")),
        ("EBOM 补全", ("压接端端子 %d 处；连接器 Jetty %d；雨塞 Jetty %d；处理方式 %d；绝缘方式 %d"
                    % (ebom.get("压接端端子已填", 0), ebom.get("连接器端子Jetty已填", 0),
                       ebom.get("雨塞Jetty已填", 0), ebom.get("处理方式已填", 0),
                       ebom.get("绝缘方式已填", 0))) if ebom else "-"),
        ("压接类型 / 送料工序 / lose率", "'-'（缺工艺与工位信息）"),
        ("线束型号/线束型号Jetty码", "'-'（缺产品清单）"),
        ("", ""),
        ("需要确认的归类", ""),
        ("屏蔽层引线", "绞合线 MC231 的行暂归「屏蔽层引线」，如应为「屏蔽线MC231」改 material_rules 即可"),
        ("气囊总成 / 天线", "外购半总成：型号写在备注总成号里，教程要求「仅第一行写型号」，正式版按备注总成号分组处理"),
    ]
    for i, (k, v) in enumerate(lines):
        rr = 2 + i
        c1 = ws3.cell(row=rr, column=1, value=k)
        c2 = ws3.cell(row=rr, column=2, value=v)
        c1.font = _font(rules, size=10, bold=True)
        c2.font = _font(rules, size=10)
        c2.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws3.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=6)
    ws3.column_dimensions["A"].width = 24
    for col in "BCDEF":
        ws3.column_dimensions[col].width = 22

    # ---------------- 保存（被占用时自动换名）
    out_path = str(out_path)
    p = Path(out_path)
    p.parent.mkdir(parents=True, exist_ok=True)
    n = 0
    while True:
        try:
            wb.save(out_path)
            return out_path
        except PermissionError:
            n += 1
            out_path = str(p.with_name("%s_%d%s" % (p.stem, n, p.suffix)))
            if n > 20:
                raise
