# -*- coding: utf-8 -*-
"""核心流程测试：python -m pytest tests -q

需要：pip install xlrd pytest openpyxl
"""
import os
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from wire2mbom.config import loader  # noqa: E402
from wire2mbom.core.aggregate import aggregate  # noqa: E402
from wire2mbom.core.coding import KanbanCoder  # noqa: E402
from wire2mbom.core.export import export_mbom  # noqa: E402
from wire2mbom.core.pipeline import Pipeline  # noqa: E402
from wire2mbom.core.reader import WireListReader  # noqa: E402
from wire2mbom.core.transform import build_rows, group_key  # noqa: E402

SAMPLE_NAME = "8320205FJ1_地板线束总成_回路表.xls"


def _resolve_sample() -> Path:
    """样例线表搜索顺序：环境变量 → 旧开发机路径 → 仓库旁的 MBOM生成器/示例 → 仓库 tests/。

    旧文件把路径写死成某台开发机的用户目录，换机器后全部用例会被静默跳过；
    这里保留原路径作为兼容，同时支持换机器与 CI。
    """
    env = os.environ.get("WIRE2MBOM_SAMPLE")
    if env and Path(env).exists():
        return Path(env)
    candidates = [
        Path(r"C:\Users\85039\Music") / SAMPLE_NAME,
        ROOT.parent / "MBOM生成器" / "示例" / SAMPLE_NAME,
        ROOT / "tests" / SAMPLE_NAME,
    ]
    for c in candidates:
        if c.exists():
            return c
    return candidates[0]


SRC = _resolve_sample()
pytestmark = pytest.mark.skipif(not SRC.exists(), reason="缺少样例线表：%s" % SRC)


@pytest.fixture(scope="session")
def rules():
    return loader.load_rules()


@pytest.fixture(scope="session")
def template():
    return loader.load_template()


@pytest.fixture(scope="session")
def parsed(template, rules):
    reader = WireListReader(template, rules)
    meta, variants, records = reader.read(SRC)
    rows, stats = build_rows(meta, variants, records, rules)
    return meta, variants, records, rows, stats


@pytest.fixture(scope="session")
def result(tmp_path_factory):
    out = tmp_path_factory.mktemp("mbom") / "out.xlsx"
    pipeline = Pipeline()
    return pipeline.run(SRC, out)


# ---------------- 读取
def test_read_source(parsed):
    meta, variants, records, _rows, _stats = parsed
    assert len(records) == 816
    assert len(variants) == 12
    assert meta["图纸号"] == "8320205FJ1"
    assert meta["车型"] == "F57a"
    assert records[0].pattern and len(records[0].pattern) == 12


# ---------------- 转换/分组
def test_counts(parsed):
    _meta, _variants, _records, rows, stats = parsed
    assert len(rows) == 862          # 大组 × 不同配置集合，按配置组复制
    assert stats["焊点行数"] == 393
    assert stats["过桥行数"] == 13
    assert stats["组数"]["压接线"] == 68
    assert stats["组数"]["双绞压接线"] == 17
    assert stats["总组数"] == 101


def test_weld_config_groups(parsed):
    rows = parsed[3]
    r = loader.load_rules()
    # 取组键
    def segs_of(weld):
        out = {}
        for row in rows:
            if row["焊点代号"] == weld:
                g = group_key(row, r)
                out.setdefault(g, []).append(row)
        return out

    b18 = segs_of("BDS018")
    assert len(b18) == 2
    assert sum(len(v) for v in b18.values()) == 7
    # 每组都同时含 L 和 R（通用线复制）
    for members in b18.values():
        dirs = {m["焊点方向"] for m in members}
        assert {"R", "L"} <= dirs

    b137 = segs_of("BDS137")
    assert len(b137) == 2 and sum(len(v) for v in b137.values()) == 8

    b265 = segs_of("BDS265")
    assert len(b265) == 2 and sum(len(v) for v in b265.values()) == 15

    b207 = segs_of("BDS207")
    assert len(b207) == 1 and sum(len(v) for v in b207.values()) == 4


def test_config_group_rule(parsed):
    """大组 + 配置集合规则：CAI1 大组按配置集合拆成 2 个组，不允许只有过桥线的组。"""
    rows = parsed[3]
    rules_ = loader.load_rules()
    cai = [r for r in rows if r["图纸号"] == "CAI1"]
    assert len(cai) >= 2
    groups = {group_key(r, rules_) for r in cai}
    assert len(groups) == 2
    assert all(g[0] == "双绞压接线" for g in groups)
    cfg_sets = {tuple(sorted(r.get("_configs") or ())) for r in cai}
    assert (0, 7) in cfg_sets
    assert (3, 6) in cfg_sets
    # 任何一个配置组里都不能全是过桥线
    by_group = {}
    for r in rows:
        if group_key(r, rules_) is not None:
            by_group.setdefault(group_key(r, rules_), []).append(r)
    twin_groups = [grp for g, grp in by_group.items() if g[0] == "双绞压接线"]
    assert all(any(not x.get("_bridge") for x in grp) for grp in twin_groups)


def test_bridge_groups(parsed):
    rules_ = loader.load_rules()
    rows = parsed[3]
    bridges = [r for r in rows if "&" in str(r.get("焊点代号") or "")]
    assert len(bridges) == 13
    assert all(group_key(r, rules_) is not None for r in bridges)



def test_note_weld(parsed):
    rows = parsed[3]
    for code, weld in (("PFR05-1", "BDS101"), ("RD209-1", "BDS813")):
        hit = [r for r in rows if r["图纸号"] == code]
        assert hit and hit[0]["焊点代号"] == weld
        assert hit[0]["材料名称"] == "压接线"


# ---------------- 看板号
def test_kanban_placeholder(parsed):
    meta, _variants, _records, rows, _stats = parsed
    rules_ = loader.load_rules()
    coder = KanbanCoder(rules_, meta)
    issues = coder.assign(rows)
    assert any(i.code == "KANBAN_PLACEHOLDER" for i in issues)
    assert coder.placeholder_used
    import re
    pat = re.compile(r"^W[1-4][0-9A-Za-z]{5}[0-9][0-9]{5}$")
    for r in rows[:50]:
        assert pat.match(str(r["看板号1"])), r["看板号1"]
    # 单线只有看板1
    single = [r for r in rows if r["材料名称"].startswith("单线")]
    if single:
        assert single[0]["看板号2"] == "-" and single[0]["看板号4"] == "-"


# ---------------- 聚合
def test_aggregation(parsed):
    rows = parsed[3]
    rules_ = loader.load_rules()
    agg = aggregate(rows, rules_)
    # 普通压接线现在与双绞压接线使用同一套大组复制规则：同一根线复制到多个配置组时
    # 只有首次出现计入聚合，避免物理线被重复统计（27 根普通压接线各复制一次）。
    # 源表 816 行中，GB08JC 的配置模式为全 0，按现有规则不生成 MBOM 行；
    # 有效物理线数 = 815。sum(_dup == False) 必须严格等于有效物理线数，不能重复算下料根数。
    assert sum(b["数量"] for b in agg) == 815
    assert any(b["数量"] > 1 for b in agg)
    ordinary_copies = [r for r in rows if r.get("_grp_key") and r["_grp_key"][0] == "压接线"]
    assert ordinary_copies and all("_dup" in r for r in ordinary_copies)
    assert sum(1 for r in ordinary_copies if r["_dup"]) == 27


# ---------------- 校验
def test_validation(result):
    assert result.ok, [i.message for i in result.errors]
    codes = {i.code for i in result.issues}
    assert "KANBAN_PLACEHOLDER" in codes
    # 搭铁端/源表空项可能被正常跳过；这里只要求看板占位告警存在
    assert len(result.warnings) >= 1


# ---------------- 导出
def test_export(result, tmp_path):
    path = tmp_path / "out.xlsx"
    saved = export_mbom(result, path, loader.load_rules())
    from openpyxl import load_workbook
    wb = load_workbook(saved)
    assert wb.sheetnames == ["MBOM", "缺项清单", "合压待确认", "源数据缺项",
                             "物料汇总", "来源追溯", "生成说明"]
    ws = wb["MBOM"]
    assert ws.max_column == 55
    # 表头
    from wire2mbom.config import loader as L
    cols = L.load_rules()["mbom_output"]["columns"]
    assert [ws.cell(1, i + 1).value for i in range(43)] == cols
    # 数据行 + 分隔行
    n_data = 0
    n_sep = 0
    for r in range(2, ws.max_row + 1):
        vals = [ws.cell(r, c).value for c in range(1, 44)]
        if str(vals[3]) not in (None, "-", "") and all(str(v) == "-" for i, v in enumerate(vals) if i != 3):
            n_sep += 1
        else:
            n_data += 1
    assert n_data == 862
    assert n_sep == 102
    assert ws.freeze_panes == "A2"
    assert ws.page_setup.scale == 65

def test_points_template_and_override(tmp_path):
    """点位表：模板可生成、能解析，且看板级别覆盖自动判据。"""
    from wire2mbom.core.points import load_points, write_template
    from wire2mbom.core.pipeline import Pipeline

    tpl = tmp_path / "点位表.xlsx"
    write_template(tpl)
    pts = load_points(tpl)
    assert "BDS018" in pts.weld and "GB10" in pts.ground
    # 模板只保留 点位编号 + 备注
    assert pts.weld["BDS018"]["level"] == "" and pts.weld["BDS018"]["dir"] == ""
    # 旧模板里的“方向/看板级别”列仍兼容：手动构造覆盖用例
    from wire2mbom.core.points import PointsTable
    pts_override = PointsTable(
        weld={"BDS018": {"dir": "R&L", "level": "3"}, "BDS137": {"level": "2"}},
        ground={"GB10": {}})
    src = str(loader.load_rules() and
              __import__("pathlib").Path(
                  r"C:\Users\85039\Music\8320205FJ1_地板线束总成_回路表.xls"))
    if not __import__("pathlib").Path(src).exists():
        return
    r = Pipeline(template=loader.load_template(), points=pts_override).run(src)
    l3_b18 = {row["看板号3"] for row in r.rows if row["焊点代号"] == "BDS018"}
    l3_b137 = {row["看板号3"] for row in r.rows if row["焊点代号"] == "BDS137"}
    assert all(x not in ("-", "", None) for x in l3_b18)   # 点位表指定 3
    assert l3_b137 == {"-"}                                # 点位表指定 2 → 不生成 3

def test_source_gaps_aligned(tmp_path):
    """点位表给了搭铁编号时，搭铁端空端子不计缺项；口径必须与校验一致。"""
    from wire2mbom.core.points import PointsTable
    ground = ["GB01-1", "GB01-2", "GB03", "GB04", "GB05", "GB061", "GB062",
              "GB07", "GB08", "GB08-A", "GB09", "GB10", "GB11_A", "GB11_B",
              "GB12", "GB131", "GB132", "GB14"]
    result = Pipeline(points=PointsTable(ground={x: {} for x in ground})).run(SRC)
    gaps = result.stats.get("source_gaps") or []
    assert len(gaps) == 1, gaps
    assert gaps[0]["缺失字段"] == "客户号"
    assert all(g["缺失字段"] not in ("端子1", "端子2", "规格", "颜色") for g in gaps)


def test_ground_grouping_with_points():
    """搭铁：只认点位表；从搭铁点补齐压接点，再按配置拆分。"""
    from wire2mbom.core.points import PointsTable
    rules_ = loader.load_rules()
    template_ = loader.load_template()
    meta, variants, records = WireListReader(template_, rules_).read(SRC)
    ground = ["GB01-1", "GB01-2", "GB03", "GB04", "GB05", "GB061", "GB062",
              "GB07", "GB08", "GB08-A", "GB09", "GB10", "GB11_A", "GB11_B",
              "GB12", "GB131", "GB132", "GB14"]
    rows, stats = build_rows(meta, variants, records, rules_,
                             PointsTable(ground={x: {} for x in ground}))
    assert len(rows) == 863
    assert stats["总组数"] == 107
    ground_rows = [r for r in rows if r.get("_ground_group")]
    assert ground_rows
    # 焊点代号只写本行自己的压接点，不能把搭铁编号写进去
    assert all(not str(r["焊点代号"]).startswith("GB") for r in ground_rows)
    assert any(str(r["焊点代号"]).startswith("BDS") for r in ground_rows)
    assert any(r["焊点代号"] == "-" for r in ground_rows)

    # GB01-1 与 GB01-2 精确分开：搭铁点保留在备注里
    notes = " ".join(str(r.get("备注") or "") for r in ground_rows)
    assert "GB01-1" in notes and "GB01-2" in notes
    # GB08 / GB08-A 通过共同压接点进入同一大组
    g08 = [r for r in ground_rows if "GB08" in str(r.get("备注") or "")
           and "GB08-A" in str(r.get("备注") or "")]
    assert g08 and {r["_ground_group"] for r in g08}
    # GB10 大组补进了 BDS240 名下的线
    g10 = [r for r in ground_rows if "GB10" in str(r.get("备注") or "")]
    assert len(g10) >= 6
    assert any("BDS240" in str(r.get("焊点代号") or "") for r in g10)
    # 不同编号不按字母后缀归并：GB11_A / GB11_B 分开
    assert "GB11_A" in notes and "GB11_B" in notes
    # 数字后缀也不能合并
    assert "GB01-1" in notes and "GB01-2" in notes
    # 全 0 配置行不参与
    assert 287 not in {r.get("_src") for r in rows}


def test_no_prefix_fallback():
    """没上传点位表时，不靠 GB 前缀识别搭铁。"""
    rules_ = loader.load_rules()
    template_ = loader.load_template()
    meta, variants, records = WireListReader(template_, rules_).read(SRC)
    rows, _stats = build_rows(meta, variants, records, rules_, None)
    assert not any(r.get("_ground_group") for r in rows)


def test_group_kanban_consistency(parsed):
    """同一分组键的看板2/3必须一致。"""
    from wire2mbom.core.transform import group_key
    rules_ = loader.load_rules()
    rows = parsed[3]
    g2, g3 = {}, {}
    for row in rows:
        k = group_key(row, rules_)
        if k is None:
            continue
        g2.setdefault(k, set()).add(row["看板号2"])
        g3.setdefault(k, set()).add(row["看板号3"])
    assert all(len(v) == 1 for v in g2.values())
    assert all(len(v) == 1 for v in g3.values())


def test_deep_fill_defaults():
    from wire2mbom.config.loader import _deep_fill
    default = {"a": 1, "b": {"c": 2, "d": 3}, "lst": [1, 2]}
    user = {"a": 9, "b": {"c": 8}}
    merged = _deep_fill(default, user)
    assert merged == {"a": 9, "b": {"c": 8, "d": 3}, "lst": [1, 2]}

def test_shield_press_merge(parsed):
    """屏蔽层引线的压接点 BDS010/BDS012 上的压接线要并回屏蔽组。"""
    rows = parsed[3]
    rules_ = loader.load_rules()
    shield = [r for r in rows if r.get("_tw") == "MC231"]
    assert shield
    shield_keys = {group_key(r, rules_) for r in shield}
    assert shield_keys == {("屏蔽层引线", "MC231")}
    for code in ("TB01DA", "TB01DB"):
        hit = [r for r in rows if r["图纸号"] == code]
        assert hit
        assert group_key(hit[0], rules_) in shield_keys

def test_twin_press_merge(parsed):
    """单线/压接线可以和双绞线在同一个压接点合并：BDS904/905。"""
    rows = parsed[3]
    rules_ = loader.load_rules()
    hit = [r for r in rows if r["图纸号"] in
           ("LD109", "LD110", "LD111", "LD112", "LD120", "LD121", "LD122",
            "LD123", "LD109A", "LD120A")]
    assert len(hit) == 10
    keys = {group_key(r, rules_) for r in hit}
    assert len(keys) == 1
    key = next(iter(keys))
    assert key[0] == "双绞压接线"
    # 双绞线不能被单独甩到最后
    assert any(r["材料名称"].startswith("双绞压接线") for r in hit)
    assert any(r["材料名称"] == "压接线" for r in hit)

def test_twin_sort_by_tw(parsed):
    """双绞组按绞合线自然排序，不按源表位置号；同 TW 连续。"""
    rows = parsed[3]
    rules_ = loader.load_rules()
    twin = [r for r in rows if group_key(r, rules_) and group_key(r, rules_)[0] == "双绞压接线"]
    assert twin
    # 组顺序按每组最小绞合线自然排序
    seen = []
    for r in twin:
        g = group_key(r, rules_)
        gt = r.get("_grp_tw")
        if not seen or seen[-1][0] != g:
            seen.append((g, gt))
    nums = [int("".join(ch for ch in str(tw) if ch.isdigit()) or 0) for _g, tw in seen]
    assert nums == sorted(nums), seen
    # 组内同 TW 连续，且 TW 递增
    for _g, _tw in seen:
        members = [r for r in twin if group_key(r, rules_) == _g]
        tws = [str(r.get("_tw") or "") for r in members]
        # 去掉空 TW（双绞点上的普通压接线）后检查相邻
        nonempty = [x for x in tws if x]
        nums = [int("".join(c for c in x if c.isdigit()) or 0) for x in nonempty]
        assert nums == sorted(nums), nonempty

def test_twin_cross_group_dedup():
    """双绞压接线跨配置组复制后，同一物理线只首次计入物料汇总（数量=1）。"""
    from collections import defaultdict
    from wire2mbom.core.models import WireRecord

    rules_ = loader.load_rules()

    def twin(no: str, pat: str, src_row: int) -> WireRecord:
        return WireRecord(
            fields={
                "回路号": no, "左标号": "SCX100", "左孔位": "R",
                "右标号": "SCX100", "右孔位": "L",
                "左端子": "T-A", "右端子": "T-B",
                "绞合线": "TWX1", "线径": "0.5", "颜色": "红",
                "净长度": "100", "备注": "", "供应商零件号": "P-" + no,
            },
            src_row=src_row, variants=["V1", "V2", "V3", "V4"], pattern=pat,
            left_weld=True, right_weld=True,
        )

    meta = {"车型": "T", "版本": "V", "图纸号": "P", "日期": "2026-01-01"}
    # 同一压接点/同绞合线：C1 只在配置列0，C2 只在1..3，C3 全配置（跨两组被复制）。
    records = [twin("C1", "1000", 1), twin("C2", "0111", 2), twin("C3", "1111", 3)]
    rows, _stats = build_rows(meta, ["V1", "V2", "V3", "V4"], records, rules_)

    by_src = defaultdict(list)
    for r in rows:
        by_src[r["_src"]].append(r)
    assert len(by_src) == 3
    for src_row, rs in by_src.items():
        assert sum(1 for x in rs if not x.get("_dup")) == 1, (src_row, [x.get("_dup") for x in rs])
    not_dup = sum(1 for r in rows if not r.get("_dup"))
    assert not_dup == len(records) == 3
    # 物料汇总数量合计严格等于有效物理线数，不重复计算
    agg = aggregate(rows, rules_)
    assert sum(b["数量"] for b in agg) == 3
    # C3 确实被复制到两个配置组（每行各一份，一份计一次）
    c3 = by_src[3]
    assert len(c3) == 2
    assert sorted(bool(x.get("_dup")) for x in c3) == [False, True]


def test_ebom_ignores_columns_after_w(tmp_path):
    """EBOM 只读 A..W，W 后面的配置列/假数据不能进来。"""
    from openpyxl import Workbook
    from wire2mbom.core.ebom import load_ebom

    wb = Workbook(); ws = wb.active; ws.title = "EBOM"
    ws.append(["E-BOM"]); ws.append([])
    ws.append(["材料名称/Part Name", "图纸号/Drawing ID", "捷翼号/Jetty No.(生产)",
               "厂家号/SPN(生产）", "厂家/Supplier(生产）"])
    ws.append(["端子", "BDS001", "1TM-00001", "TM-0001", "某厂"])
    # X 列（24）之后的假端子，不应被读到
    ws.cell(4, 24, "假端子")
    ws.cell(4, 25, "BDS999")
    ws.cell(4, 26, "1TM-99999")
    ws.cell(4, 27, "FAKE")
    path = tmp_path / "ebom.xlsx"; wb.save(path)

    maps = load_ebom(path)
    assert "BDS001" in maps.terminal_by_point
    assert "BDS999" not in maps.terminal_by_point
    assert maps.rows == 1


def test_ebom_enrich_press_ground():
    """处理方式只给 BDS 压接钉；搭铁不填处理方式；绝缘方式走胶带/收缩管 SPN。"""
    from wire2mbom.core.ebom import EbomMaps, enrich_rows

    maps = EbomMaps()
    maps.terminal_by_point = {
        "BDS1": {"spn": "TM-PRESS", "jetty": "1TM-PRESS"},
        "GB1": {"spn": "TM-GROUND", "jetty": "1TM-GROUND"},
    }
    maps.process_by_point = {
        "BDS1": {"part": "胶带", "kind": "tape", "spn": "TAPE-SPN", "jetty": "1TP-TAPE"},
        "GB1": {"part": "收缩管", "kind": "shrink", "spn": "SHINK-SPN", "jetty": "1ST-SHINK"},
    }
    rows = [
        {"图纸号": "P1", "护套1": "BDS1", "孔位1": "R", "端子1": "-", "端子1Jetty码": "-",
         "护套2": "BD9", "孔位2": "1", "端子2": "-", "端子2Jetty码": "-",
         "雨塞1": "-", "雨塞1Jetty码": "-", "雨塞2": "-", "雨塞2Jetty码": "-",
         "处理方式": "-", "处理方式Jetty码": "-", "_src": 1},
        {"图纸号": "G1", "护套1": "GB1", "孔位1": "1", "端子1": "-", "端子1Jetty码": "-",
         "护套2": "BD9", "孔位2": "1", "端子2": "-", "端子2Jetty码": "-",
         "雨塞1": "-", "雨塞1Jetty码": "-", "雨塞2": "-", "雨塞2Jetty码": "-",
         "处理方式": "-", "处理方式Jetty码": "-", "_src": 2},
    ]
    stats = enrich_rows(rows, loader.load_rules(), maps)
    press, ground = rows
    assert press["处理方式"] == "TM-PRESS"
    assert press["处理方式Jetty码"] == "1TM-PRESS"
    assert press["绝缘方式"] == "TAPE-SPN"
    assert press["绝缘方式Jetty码"] == "1TP-TAPE"
    assert ground["处理方式"] == "-"
    assert ground["处理方式Jetty码"] == "-"
    assert ground["端子1"] == "TM-GROUND"
    assert ground["绝缘方式"] == "SHINK-SPN"
    assert stats["处理方式已填"] == 1


def test_ebom_enrich_multi_weld_bridge():
    """多焊点过桥线（如 BDS010&BDS012）必须按焊点顺序用 & 同时写出全部焊点工艺。"""
    from wire2mbom.core.ebom import EbomMaps, enrich_rows

    maps = EbomMaps()
    maps.terminal_by_point = {
        "BDS010": {"spn": "TM-1011000", "jetty": "1TM-00502"},
        "BDS012": {"spn": "TM-1011000", "jetty": "1TM-00502"},
        "BDS228": {"spn": "TM-1011000", "jetty": "1TM-00502"},
        "BDS202": {"spn": "TM-1011003", "jetty": "1TM-00505"},
        "BDS110": {"spn": "TM-1011000", "jetty": "1TM-00502"},
    }
    maps.process_by_point = {
        "BDS010": {"part": "胶带", "kind": "tape", "spn": "YL1064", "jetty": "1TP-00392"},
        "BDS012": {"part": "胶带", "kind": "tape", "spn": "YL1064", "jetty": "1TP-00392"},
        "BDS228": {"part": "胶带", "kind": "tape", "spn": "YL1064", "jetty": "1TP-00392"},
        "BDS202": {"part": "收缩管", "kind": "shrink", "spn": "1GM 972 913", "jetty": "1ST-00008-50"},
        "BDS110": {"part": "胶带", "kind": "tape", "spn": "YL1064", "jetty": "1TP-00392"},
    }
    rows = [
        {"图纸号": "W1", "护套1": "BDS010", "孔位1": "R", "端子1": "-", "端子1Jetty码": "-",
         "护套2": "BDS012", "孔位2": "L", "端子2": "-", "端子2Jetty码": "-",
         "雨塞1": "-", "雨塞1Jetty码": "-", "雨塞2": "-", "雨塞2Jetty码": "-",
         "焊点代号": "BDS010&BDS012", "焊点方向": "R&L",
         "处理方式": "-", "处理方式Jetty码": "-", "绝缘方式": "-", "绝缘方式Jetty码": "-", "_src": 1},
        {"图纸号": "W2", "护套1": "BDS228", "孔位1": "R", "端子1": "-", "端子1Jetty码": "-",
         "护套2": "BDS202", "孔位2": "R", "端子2": "-", "端子2Jetty码": "-",
         "雨塞1": "-", "雨塞1Jetty码": "-", "雨塞2": "-", "雨塞2Jetty码": "-",
         "焊点代号": "BDS228&BDS202", "焊点方向": "R&R",
         "处理方式": "-", "处理方式Jetty码": "-", "绝缘方式": "-", "绝缘方式Jetty码": "-", "_src": 2},
        {"图纸号": "W3", "护套1": "BDS403", "孔位1": "R", "端子1": "-", "端子1Jetty码": "-",
         "护套2": "BDS110", "孔位2": "L", "端子2": "-", "端子2Jetty码": "-",
         "雨塞1": "-", "雨塞1Jetty码": "-", "雨塞2": "-", "雨塞2Jetty码": "-",
         "焊点代号": "BDS403&BDS110", "焊点方向": "R&L",
         "处理方式": "-", "处理方式Jetty码": "-", "绝缘方式": "-", "绝缘方式Jetty码": "-", "_src": 3},
        {"图纸号": "W4", "护套1": "BDS998", "孔位1": "R", "端子1": "-", "端子1Jetty码": "-",
         "护套2": "BDS999", "孔位2": "L", "端子2": "-", "端子2Jetty码": "-",
         "雨塞1": "-", "雨塞1Jetty码": "-", "雨塞2": "-", "雨塞2Jetty码": "-",
         "焊点代号": "BDS998&BDS999", "焊点方向": "R&L",
         "处理方式": "-", "处理方式Jetty码": "-", "绝缘方式": "-", "绝缘方式Jetty码": "-", "_src": 4},
        {"图纸号": "W5", "护套1": "BDS010", "孔位1": "R", "端子1": "-", "端子1Jetty码": "-",
         "护套2": "GB01", "孔位2": "1", "端子2": "-", "端子2Jetty码": "-",
         "雨塞1": "-", "雨塞1Jetty码": "-", "雨塞2": "-", "雨塞2Jetty码": "-",
         "焊点代号": "BDS010", "焊点方向": "R",
         "处理方式": "-", "处理方式Jetty码": "-", "绝缘方式": "-", "绝缘方式Jetty码": "-", "_src": 5},
    ]
    stats = enrich_rows(rows, loader.load_rules(), maps)
    same_both, diff_both, one_missing, both_missing, single_press_ground = rows

    assert same_both["处理方式"] == "TM-1011000&TM-1011000"
    assert same_both["处理方式Jetty码"] == "1TM-00502&1TM-00502"
    assert same_both["绝缘方式"] == "YL1064&YL1064"
    assert same_both["绝缘方式Jetty码"] == "1TP-00392&1TP-00392"

    assert diff_both["处理方式"] == "TM-1011000&TM-1011003"
    assert diff_both["处理方式Jetty码"] == "1TM-00502&1TM-00505"
    assert diff_both["绝缘方式"] == "YL1064&1GM 972 913"
    assert diff_both["绝缘方式Jetty码"] == "1TP-00392&1ST-00008-50"

    assert one_missing["处理方式"] == "-&TM-1011000"
    assert one_missing["处理方式Jetty码"] == "-&1TM-00502"
    assert one_missing["绝缘方式"] == "-&YL1064"
    assert one_missing["绝缘方式Jetty码"] == "-&1TP-00392"

    assert both_missing["处理方式"] == "-"
    assert both_missing["处理方式Jetty码"] == "-"
    assert both_missing["绝缘方式"] == "-"
    assert both_missing["绝缘方式Jetty码"] == "-"

    assert single_press_ground["处理方式"] == "TM-1011000"
    assert single_press_ground["处理方式Jetty码"] == "1TM-00502"
    assert stats["处理方式已填"] == 4
    assert stats["处理方式缺失"] == 1
    assert stats["绝缘方式已填"] == 4
    assert stats["绝缘方式缺失"] == 1

def test_twin_rows_sorted_by_tw_natural():
    """双绞线按 TW 名称自然排序，同 TW 连续。"""
    from wire2mbom.core.transform import sort_rows

    vals = ["TW214", "TW085", "TW128", "TW214", "TW207", "TW128"]
    rows = [{"_src": i, "_tw": tw, "_cfg": "", "_pat": "", "材料名称": "双绞线" + tw}
            for i, tw in enumerate(vals, start=1)]
    out = sort_rows(rows, loader.load_rules())
    assert [r["_tw"] for r in out] == ["TW085", "TW128", "TW128", "TW207", "TW214", "TW214"]

COMPLEX_NAME = "8320131FJ1_地板线束总成_回路表.xlsx"


def _resolve_complex() -> Path:
    """复杂压接样例：环境变量 → 工作区根目录 → 仓库 tests/。

    样例含客户图纸号与物料编码，默认不入库，放在工作区根目录即可。
    """
    env = os.environ.get("WIRE2MBOM_COMPLEX_SAMPLE")
    if env and Path(env).exists():
        return Path(env)
    for c in (ROOT.parent / COMPLEX_NAME, ROOT / "tests" / COMPLEX_NAME):
        if c.exists():
            return c
    return ROOT.parent / COMPLEX_NAME


COMPLEX_SRC = _resolve_complex()


@pytest.mark.skipif(not COMPLEX_SRC.exists(), reason="缺少复杂压接样例线表：%s" % COMPLEX_SRC)
def test_complex_press_bridge_merges_ground_side():
    """桥线两端都是压接点时，两侧必须并进同一个搭铁组（v1.6.1 修复点）。

    8320131FJ1 的真实场景：源行 277 `GB03AB` 左 BDS228 / 右 BDS202，
    只连到 G03 一侧时会出现“另一侧掉队”，修复后两端都在 G03。
    """
    from wire2mbom.core.points import PointsTable
    rules_ = loader.load_rules()
    template_ = loader.load_template()
    meta, variants, records = WireListReader(template_, rules_).read(COMPLEX_SRC)

    # 该图纸实际存在的 18 个搭铁点（注意是 GB081-A / GB082，不是 GB08 / GB08-A）
    ground = ["GB01-1", "GB01-2", "GB03", "GB04", "GB05", "GB061", "GB062", "GB07",
              "GB081-A", "GB082", "GB09", "GB10", "GB11_A", "GB11_B",
              "GB12", "GB131", "GB132", "GB14"]
    rows, stats = build_rows(meta, variants, records, rules_,
                             PointsTable(ground={x: {} for x in ground}))

    # 桥线自身所在行必须进 G03
    bridge = [r for r in rows
              if "BDS228" in str(r.get("焊点代号") or "")
              and "BDS202" in str(r.get("焊点代号") or "")]
    assert bridge, "没找到 BDS228/BDS202 桥线行"
    assert bridge[0]["_ground_group"] == "G03"

    # 桥线另一端（BDS228 侧）挂着的搭铁线不能掉队——这正是 v1.6.1 漏合并的地方。
    # 注意不要加 `if r.get("_ground_group")` 之类的过滤，否则掉队的行会被跳过，
    # 断言会自证成立（已用变异测试确认过）。
    bds228_rows = [r for r in rows if "BDS228" in str(r.get("焊点代号") or "")]
    assert bds228_rows, "没找到 BDS228 相关行"
    dropouts = [(r.get("_src"), r.get("_ground_group")) for r in bds228_rows
                if r.get("_ground_group") != "G03"]
    assert not dropouts, "BDS228 侧有行没并进 G03：%s" % dropouts
    assert {"GB03AC", "GB03AD"} <= {str(r.get("图纸号")) for r in bds228_rows}

    # 基线：改动分组逻辑时此四处需一并复核并有意更新
    assert len(records) == 854
    assert len(rows) == 986
    assert stats["总组数"] == 129
