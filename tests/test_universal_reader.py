# -*- coding: utf-8 -*-
"""通用模板自适应识别、多 Sheet 挑选与 0 变体处理测试。"""
from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook, load_workbook

from wire2mbom import cli
from wire2mbom.config import loader
from wire2mbom.core.pipeline import Pipeline
from wire2mbom.core.points import PointsTable
from wire2mbom.core.reader import WireListReader, list_sheet_names


def _make_multisheet_shifted_workbook(path: Path) -> None:
    wb = Workbook()

    # Sheet 0: 封面（干扰页）
    ws_cover = wb.active
    ws_cover.title = "封面"
    ws_cover.append(["某车型线束图纸封面"])
    ws_cover.append(["编制", "张三"])

    # Sheet 1: 差异记录（带 变更前/变更后 干扰页）
    ws_diff = wb.create_sheet("差异回路")
    ws_diff.append(["序号", "回路号", "左标号", "右标号", "变更前", "变更后", "差异备注"])
    ws_diff.append([1, "W001", "A1", "B1", "旧线径0.5", "新线径0.75", "改线径"])

    # Sheet 2: 真正的主回路表，表头下移至第 12 行，含双语/括号/别名列，4 个变体（用 √ 标记）
    ws = wb.create_sheet("主回路表")
    ws.cell(2, 1, "车型：")
    ws.cell(2, 3, "T99-SUV")  # 模拟合并单元格向右隔一列取值
    ws.cell(2, 5, "版本：C\n日期：2026-05-01")
    ws.cell(3, 1, "日期：")
    ws.cell(3, 2, "2026-05-01")

    header = [
        "图纸号",
        "Circuit/回路号",
        "多芯线",
        "线径(mm²)",
        "颜色",
        "线材",
        "供应商零件号",
        "净长度(mm)",
        "选装",
        "左功能号",
        "左孔位",
        "左端子",
        "左防水",
        "右功能号",
        "右孔位",
        "右端子",
        "右防水",
        "备注",
        "V_BASE",
        "V_PLUS",
        "V_LUX",
        "V_EMPTY",
    ]
    for c_idx, title in enumerate(header, start=1):
        ws.cell(12, c_idx, title)

    rows = [
        ["9900123X", "1001", "", "0.5", "R", "FLRY-B", "", 1200, "ALL",
         "C01", "1", "T01", "S01", "C02", "2", "T02", "", "-", "√", "√", "", ""],
        # 分页重复表头（应自动跳过）
        list(header),
        ["9900123X", "1002", "TW01", "0.35", "B", "TW", "", 850, "LUX",
         "SP01", "R", "", "", "C03", "4", "T03", "", "-", "", "√", "√", ""],
        ["9900123X", "1003", "TW01", "0.35", "W", "TW", "", 850, "LUX",
         "SP01", "R", "", "", "C03", "5", "T03", "", "-", "", "√", "√", ""],
        # 合计行（应自动跳过）
        ["", "合计", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", ""],
    ]
    for r_off, row in enumerate(rows, start=13):
        for c_off, val in enumerate(row, start=1):
            ws.cell(r_off, c_off, val)

    wb.save(path)


def test_auto_sheet_header_aliases_and_variants(tmp_path: Path):
    src = tmp_path / "shifted_multisheet.xlsx"
    _make_multisheet_shifted_workbook(src)

    assert list_sheet_names(src) == ["封面", "差异回路", "主回路表"]

    rules = loader.load_rules()
    tpl = loader.load_template("auto_wirelist")
    reader = WireListReader(tpl, rules)
    meta, variants, records = reader.read(src)

    assert meta["_sheet_name"] == "主回路表"
    assert meta["_header_row"] == "12"
    assert meta.get("车型") == "T99-SUV"
    assert variants == ["V_BASE", "V_PLUS", "V_LUX", "V_EMPTY"]
    assert len(records) == 3  # 自动跳过重复表头与合计行
    assert records[0].pattern == "1100"
    assert records[1].fields["线径"] == "0.35"
    assert records[1].fields["绞合线"] == "TW01"
    assert records[1].fields["左标号"] == "SP01"
    assert records[0].fields["左防水栓"] == "S01"

    # Pipeline 端到端通过且可指定 sheet
    out = tmp_path / "out.xlsx"
    res = Pipeline(rules=rules, template=tpl).run(src, out, sheet="主回路表")
    assert res.ok
    assert res.output_path == str(out)
    assert len(res.rows) == 3
    wb_out = load_workbook(out, read_only=True)
    ws_out = wb_out.active
    hdr = [c.value for c in next(ws_out.iter_rows(min_row=1, max_row=1))]
    wb_out.close()
    assert len(hdr) == 43 + 4
    assert hdr[-4:] == ["V_BASE", "V_PLUS", "V_LUX", "V_EMPTY"]


def test_zero_variant_preserves_weld_twin_and_ground(tmp_path: Path):
    src = tmp_path / "zero_variant.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "线表"
    header = [
        "图纸号", "回路号", "绞合线", "线径", "颜色", "线种",
        "供应商零件号", "净长度", "配置",
        "左标号", "左孔位", "左端子", "左防水栓",
        "右标号", "右孔位", "右端子", "右防水栓", "备注",
    ]
    ws.append(header)
    data = [
        # 单线
        ["DZ01", "W1", "", "0.5", "R", "FLRY-B", "", 500, "ALL",
         "C1", "1", "T1", "", "C2", "1", "T2", "", "-"],
        # 双绞压接线 + 压接点 SP_TW
        ["DZ01", "W2", "TW1", "0.35", "L", "TW", "", 600, "ALL",
         "SP_TW", "R", "", "", "C3", "2", "T3", "", "-"],
        ["DZ01", "W3", "TW1", "0.35", "W", "TW", "", 600, "ALL",
         "SP_TW", "R", "", "", "C3", "3", "T3", "", "-"],
        # 搭铁线连压接点再连搭铁点 G1
        ["DZ01", "W4", "", "1.5", "B", "FLRY-B", "", 700, "ALL",
         "SP_GND", "R", "", "", "G1", "1", "T_RING", "", "-"],
        ["DZ01", "W5", "", "0.75", "B", "FLRY-B", "", 400, "ALL",
         "SP_GND", "R", "", "", "C4", "5", "T4", "", "-"],
    ]
    for row in data:
        ws.append(row)
    wb.save(src)

    points = PointsTable(weld={"SP_TW": {}, "SP_GND": {}}, ground={"G1": {}})
    rules = loader.load_rules()
    tpl = loader.load_template("auto_wirelist")
    out = tmp_path / "zero_out.xlsx"
    res = Pipeline(rules=rules, template=tpl, points=points).run(src, out)

    assert res.ok
    assert res.variants == []
    # 不得因 0 变体丢掉任何一根线
    assert len(res.rows) == 5
    wb_out = load_workbook(out, read_only=True)
    ws_out = wb_out.active
    hdr = [c.value for c in next(ws_out.iter_rows(min_row=1, max_row=1))]
    wb_out.close()
    assert len(hdr) == 43  # 固定 43 列，无尾部变体列


def test_manual_overrides_and_cli_sheet(tmp_path: Path):
    src = tmp_path / "alien_headers.xlsx"
    wb = Workbook()
    ws0 = wb.active
    ws0.title = "Intro"
    ws0.append(["Empty intro"])

    ws1 = wb.create_sheet("CustomWire")
    for _ in range(4):
        ws1.append([])
    ws1.append(["COL_CIRC", "COL_L", "COL_R", "COL_SIZE", "VAR_A"])
    ws1.append(["C100", "P1", "P2", "0.5", "1"])
    wb.save(src)

    rules = loader.load_rules()
    tpl = loader.load_template("auto_wirelist")
    overrides = {
        "sheet": "CustomWire",
        "header_row": 5,
        "col_map": {"回路号": 0, "左标号": 1, "右标号": 2, "线径": 3},
    }
    res = Pipeline(rules=rules, template=tpl).run(src, overrides=overrides)
    assert res.ok
    assert res.meta["_sheet_name"] == "CustomWire"
    assert res.variants == ["VAR_A"]
    assert len(res.rows) == 1

    # 测试 CLI --sheet 传参
    rc = cli.main([
        "convert",
        "--src", str(src),
        "--template", "f57a_wirelist",
        "--sheet", "0",
        "--no-export",
    ])
    # sheet 0 是 Intro 空表，应返回非 0 退出码而不是崩
    assert rc == 2
