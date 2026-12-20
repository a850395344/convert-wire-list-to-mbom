# -*- coding: utf-8 -*-
"""回归：普通压接线过桥线并入共享压接点大组；EBOM 非 BDS 压接点（SP/SC/SPAU）处理方式。"""
from __future__ import annotations

import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from wire2mbom.config import loader
from wire2mbom.core.aggregate import aggregate
from wire2mbom.core.coding import KanbanCoder
from wire2mbom.core.ebom import EbomMaps, enrich_rows
from wire2mbom.core.models import WireRecord
from wire2mbom.core.transform import build_rows, group_key


def _press_wire(no: str, left: str, left_cav: str, right: str, right_cav: str,
                pattern: str, cfg: str = "ALL") -> WireRecord:
    """一侧/两侧为压接点的合成回路：为压接线分类与焊点方向提供最小字段。"""
    f = {
        "回路号": no, "左标号": left, "左孔位": left_cav, "左端子": "端子源值A",
        "左防水栓": "", "右标号": right, "右孔位": right_cav, "右端子": "端子源值B",
        "右防水栓": "", "供应商零件号": "P-" + no, "线径": "0.35", "颜色": "R",
        "净长度": "100", "备注": "", "配置": cfg, "线种": "FLRY-A", "绞合线": "",
    }
    return WireRecord(fields=f, src_row=0, variants=["V1", "V2", "V3"], pattern=pattern,
                      left_weld=left_cav.strip().upper() in ("R", "L"),
                      right_weld=right_cav.strip().upper() in ("R", "L"))


def test_ordinary_press_bridge_joins_shared_point_groups():
    rules = loader.load_rules()
    records = [
        _press_wire("C1", "CONN_A", "1", "SPX100", "L", "111"),          # SPX100 单焊点
        _press_wire("C2", "SPX100", "R", "SPX200", "L", "110"),          # SPX100&SPX200 过桥
        _press_wire("C3", "CONN_C", "1", "SPX200", "L", "101"),          # SPX200 单焊点
        _press_wire("C4", "SPX300", "R", "CONN_D", "2", "111"),          # 独立焊点 SPX300
        _press_wire("C5", "SPX100", "R", "CONN_E", "3", "011"),          # SPX100 另一单焊点
    ]
    for i, rec in enumerate(records, start=1):
        rec.src_row = 10 + i
    meta = {"车型": "T", "版本": "V", "图纸号": "P", "日期": "2026-01-01"}
    rows, stats = build_rows(meta, ["V1", "V2", "V3"], records, rules)
    # 大组 SPX100/SPX200 共 4 根线分别复制到自己的配置集合：3+2+2+2=9 行；独立 SPX300 1 行。
    assert len(rows) == 10
    # 一条物理过桥 C2 被复制到 V1/V2 两个配置组，输出中的过桥行数随复制件为 2；不存在单独的过桥组。
    assert stats["过桥行数"] == 2

    ordinary = [r for r in rows if r.get("_grp_key")]
    assert len(ordinary) == 10
    assert all(r["_grp_key"][0] == "压接线" for r in ordinary)
    # SPX100 与 SPX200 被过桥线 C2 连通成同一大组 cid；SPX300 是另一个普通大组。
    comp_cid = ordinary[0]["_grp_key"][1]
    assert {r["图纸号"] for r in ordinary if r["_grp_key"][1] == comp_cid} == {"C1", "C2", "C3", "C5"}
    assert {r["图纸号"] for r in ordinary if r["_grp_key"][1] != comp_cid} == {"C4"}
    assert all(r["_grp_key"][1] != comp_cid or isinstance(r["_grp_key"][2], tuple) for r in ordinary)

    bridges = [r for r in rows if r["焊点代号"] == "SPX100&SPX200"]
    assert len(bridges) == 2  # C2 pattern=110：进入 V1、V2 两个配置组，各一份；不进 V3
    assert not any(r.get("_bridge") for r in bridges)  # 不再被标成孤立过桥行
    bridge_keys = {group_key(r, rules) for r in bridges}
    assert bridge_keys == {("压接线", comp_cid, (0,)), ("压接线", comp_cid, (1,))}
    assert all(r["焊点方向"] == "R&L" and r["材料名称"] == "压接线" for r in bridges)
    assert all(r["_grp_tw"] == "" for r in bridges)
    # 每个配置组里过桥线都与同大组普通压接线在一起，绝不是只有过桥线的独立组。
    expected_members = {
        ("压接线", comp_cid, (0,)): {"C1", "C2", "C3"},
        ("压接线", comp_cid, (1,)): {"C1", "C2", "C5"},
        ("压接线", comp_cid, (2,)): {"C1", "C3", "C5"},
    }
    for key, expected in expected_members.items():
        members = [r for r in rows if group_key(r, rules) == key]
        assert len(members) == len(expected)
        assert {r["图纸号"] for r in members} == expected
        assert len(members) > 1  # 没有任何只有过桥线的孤立组
        assert {tuple(r["_variants"]) for r in members} == {tuple("X" if i == key[2][0] else "-" for i in range(3))}
    # 过桥 C2 在配置组复制时只有首份计入物料汇总；聚合总量 = 5 根物理线。
    by_no = {r["图纸号"] for r in rows}
    assert by_no == {"C1", "C2", "C3", "C4", "C5"}
    c2_copies = [r for r in bridges]
    assert sorted(bool(r.get("_dup")) for r in c2_copies) == [False, True]
    assert sum(b["数量"] for b in aggregate(rows, rules)) == 5
    # 看板号2/3：多焊点过桥大组各配置组共用 W3；2 焊点过桥将过桥线并入线多/靠前的 SP（SPX100）共用 W2，
    # 另一侧（V1 中的 SPX200/C3）W2="-"；V1 与 V2 成员不同各有独立 W2，独立单焊点 C4 仅 W2。
    coder = KanbanCoder(rules, meta)
    coder.assign(rows)
    import re
    pat = re.compile(r"^W[1-3][0-9A-Za-z]{5}[0-9][0-9]{5}$")
    for row in rows:
        if row["看板号2"] != "-":
            assert str(row["看板号2"]).startswith("W2") and pat.match(str(row["看板号2"]))
        if row["图纸号"] in ("C1", "C2", "C3", "C5"):
            assert str(row["看板号3"]).startswith("W3") and pat.match(str(row["看板号3"]))
    for key in expected_members:
        w3s = {r["看板号3"] for r in rows if group_key(r, rules) == key}
        assert len(w3s) == 1 and next(iter(w3s)).startswith("W3")
    assert len({r["看板号3"] for r in bridges}) == 2
    g0 = {r["图纸号"]: r for r in rows if group_key(r, rules) == ("压接线", comp_cid, (0,))}
    assert g0["C1"]["看板号2"] == g0["C2"]["看板号2"] and g0["C1"]["看板号2"].startswith("W2")
    assert g0["C3"]["看板号2"] == "-"
    g1 = {r["图纸号"]: r for r in rows if group_key(r, rules) == ("压接线", comp_cid, (1,))}
    assert g1["C1"]["看板号2"] == g1["C2"]["看板号2"] == g1["C5"]["看板号2"]
    assert g0["C2"]["看板号2"] != g1["C2"]["看板号2"]
    c4_row = [r for r in rows if r["图纸号"] == "C4"][0]
    assert str(c4_row["看板号2"]).startswith("W2") and c4_row["看板号3"] == "-"


def _ebom_row(i: int, no: str, w1: str, c1: str, t1: str, w2: str, c2: str, t2: str,
              weld: str | None = None, direction: str | None = None) -> dict:
    return {
        "图纸号": no, "_src": i, "焊点代号": weld if weld is not None else f"{w1}&{w2}",
        "焊点方向": direction if direction is not None else f"{c1}&{c2}", "护套1": w1, "孔位1": c1, "端子1": t1,
        "端子1Jetty码": "-", "护套2": w2, "孔位2": c2, "端子2": t2, "端子2Jetty码": "-",
        "雨塞1": "-", "雨塞1Jetty码": "-", "雨塞2": "-", "雨塞2Jetty码": "-",
        "处理方式": "-", "处理方式Jetty码": "-", "绝缘方式": "-", "绝缘方式Jetty码": "-",
    }


def test_ebom_non_bds_press_points_fill_processing_modes():
    """取消 BDS 前缀限制：SP/SC/SPAU 压接点只要有 EBOM 端子记录就填处理方式，GB 搭铁排除。"""
    maps = EbomMaps()
    maps.terminal_by_point = {
        "SPX100": {"spn": "TM-SAME", "jetty": "1TM-SAME"},
        "SPX101": {"spn": "TM-SAME", "jetty": "1TM-SAME"},       # 同值必须写两遍
        "SPX200": {"spn": "TM-DIFF", "jetty": "1TM-DIFF"},
        "SPX050": {"spn": "TM-SYN-050", "jetty": "1TM-SYN-050"},
        "SCX100": {"spn": "TV-SCX100", "jetty": "1TM-SCX100"},
        "SCX200": {"spn": "TV-SCX200", "jetty": "1TM-SCX200"},
        "GBX01": {"spn": "NEVER-GROUND", "jetty": "NEVER-GROUND"},  # 即使误配也不能作为处理方式
    }
    rows = [
        _ebom_row(1, "T1", "SPX100", "R", "超声波焊接", "SPX101", "L", "超声波焊接"),
        _ebom_row(2, "T2", "SPX100", "R", "超声波焊接", "SPX200", "L", "超声波焊接"),
        _ebom_row(3, "T3", "SPX900", "L", "超声波焊接", "SPX050", "L", "超声波焊接"),
        _ebom_row(4, "T4", "SCX100", "R", "源值SCX100", "SCX200", "L", "源值SCX200"),
        _ebom_row(5, "T5", "SPX901", "L", "超声波焊接", "SPX902", "R", "超声波焊接"),
        _ebom_row(6, "T6", "CONN_X", "1", "连接器端子", "SPX050", "L", "源值SPX050", weld="SPX050", direction="L"),
        _ebom_row(7, "T7", "SCX100", "R", "源值SCX100", "CONN_Y", "2", "连接器端子", weld="SCX100", direction="R"),
        _ebom_row(8, "T8", "GBX01", "1", "-", "CONN_Z", "3", "-", weld="GBX01", direction="1"),
    ]
    stats = enrich_rows(rows, loader.load_rules(), maps)
    same, diff, partial, sc, missing, single_sp, single_sc, ground = rows
    assert same["处理方式"] == "TM-SAME&TM-SAME"
    assert same["处理方式Jetty码"] == "1TM-SAME&1TM-SAME"
    assert diff["处理方式"] == "TM-SAME&TM-DIFF"
    assert diff["处理方式Jetty码"] == "1TM-SAME&1TM-DIFF"
    assert partial["处理方式"] == "-&TM-SYN-050"
    assert partial["处理方式Jetty码"] == "-&1TM-SYN-050"
    assert partial["端子1"] == "超声波焊接"  # 无 EBOM 端子记录保留源值；处理方式缺失侧占位 '-'
    assert partial["端子2"] == "TM-SYN-050" and partial["端子2Jetty码"] == "1TM-SYN-050"
    assert sc["处理方式"] == "TV-SCX100&TV-SCX200"
    assert sc["处理方式Jetty码"] == "1TM-SCX100&1TM-SCX200"
    assert missing["处理方式"] == "-" and missing["处理方式Jetty码"] == "-"
    assert single_sp["处理方式"] == "TM-SYN-050" and single_sp["处理方式Jetty码"] == "1TM-SYN-050"
    assert single_sp["端子2"] == "TM-SYN-050"
    assert single_sc["处理方式"] == "TV-SCX100" and single_sc["处理方式Jetty码"] == "1TM-SCX100"
    assert ground["处理方式"] == "-" and ground["处理方式Jetty码"] == "-"  # GB 搭铁点不填
    assert stats["处理方式已填"] == 6  # T1,T2,T3,T4,T6,T7
    assert stats["处理方式缺失"] == 1  # T5 两端均无 EBOM 端子记录；GBX01 合成搭铁点不计缺失
