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
    """样例线表搜索顺序：环境变量 → 工作区 测试样例 → 旧开发机路径 → 仓库旁旧目录 → 仓库 tests/。"""
    env = os.environ.get("WIRE2MBOM_SAMPLE")
    if env and Path(env).exists():
        return Path(env)
    candidates = [
        ROOT.parent / "测试样例" / SAMPLE_NAME,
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
    assert stats["焊点行数"] == 391
    assert stats["过桥行数"] == 13
    assert stats["组数"]["压接线"] == 66
    assert stats["组数"]["双绞压接线"] == 17
    assert stats["总组数"] == 99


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
    """已停用从备注识别焊点/压接线：无 R/L 孔位的备注含“焊点”仍保持单线。"""
    rows = parsed[3]
    for code in ("PFR05-1", "RD209-1"):
        hit = [r for r in rows if r["图纸号"] == code]
        assert hit and hit[0]["焊点代号"] == "-"
        assert hit[0]["材料名称"] == "单线"


def test_note_weld_ignored_keeps_single_wire_and_other_notes():
    """合成用例：备注含“一对一焊点改为直连回路”等不再误判为压接线，铝线/天线/气囊/屏蔽备注仍保留。"""
    from wire2mbom.core.models import WireRecord
    rules_ = loader.load_rules()
    meta = {"车型": "T", "版本": "A", "图纸号": "88001", "日期": "2026-12-21"}
    def mk(no, note, l_cav="1", r_cav="2", tw=""):
        f = {
            "回路号": no, "左标号": "C1", "左孔位": l_cav, "左端子": "T1", "左防水栓": "",
            "右标号": "C2", "右孔位": r_cav, "右端子": "T2", "右防水栓": "",
            "供应商零件号": "P-" + no, "线径": "0.5", "颜色": "R", "净长度": "500",
            "备注": note, "配置": "ALL", "线种": "FLRY-B", "绞合线": tw,
        }
        return WireRecord(fields=f, src_row=int(no[1:]), variants=["V1"], pattern="1",
                          left_weld=(l_cav in ("R", "L")), right_weld=(r_cav in ("R", "L")))
    recs = [
        mk("W101", "一对一焊点改为直连回路"),
        mk("W102", "1对1焊点改为直连回路"),
        mk("W103", "BDS101焊点"),
        mk("W104", "铝线"),
        mk("W105", "FAKRA天线"),
        mk("W106", "气囊线"),
        mk("W107", "屏蔽线", tw="MC10"),
        mk("W108", "普通压接", l_cav="R"),
    ]
    rows, _stats = build_rows(meta, ["V1"], recs, rules_)
    by_no = {r["图纸号"]: r for r in rows}
    coder = KanbanCoder(rules_, meta, kanban_starts={"1": "W1TEST0001", "2": "W2TEST0001", "3": "W3TEST0001"})
    coder.assign(rows)
    for no in ("W101", "W102", "W103"):
        assert by_no[no]["材料名称"] == "单线", (no, by_no[no]["材料名称"])
        assert by_no[no]["焊点代号"] == "-"
        assert by_no[no]["看板号2"] == "-" and by_no[no]["看板号3"] == "-"
        assert by_no[no]["备注"] != "-"
    assert by_no["W104"]["材料名称"] == "铝线"
    assert by_no["W105"]["材料名称"] == "天线"
    assert by_no["W106"]["材料名称"] == "气囊总成"
    assert by_no["W107"]["材料名称"].startswith("屏蔽线")
    assert by_no["W108"]["材料名称"] == "压接线"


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
    assert n_sep == 100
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
    assert stats["总组数"] == 105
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
    """同一分组键的看板3必须一致；无看板3的简单分组其看板2必须全组唯一且非空。"""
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
    assert all(len(v) == 1 for v in g3.values())
    for k, v3 in g3.items():
        if v3 == {"-"}:
            assert len(g2[k]) == 1 and next(iter(g2[k])) != "-", (k, g2[k])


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
    """复杂压接样例：环境变量 → 工作区 测试样例 / 根目录 → 仓库 tests/。

    样例含客户图纸号与物料编码，默认不入库，放在工作区 测试样例/ 即可。
    """
    env = os.environ.get("WIRE2MBOM_COMPLEX_SAMPLE")
    if env and Path(env).exists():
        return Path(env)
    for c in (ROOT.parent / "测试样例" / COMPLEX_NAME, ROOT.parent / COMPLEX_NAME, ROOT / "tests" / COMPLEX_NAME):
        if c.exists():
            return c
    return ROOT.parent / "测试样例" / COMPLEX_NAME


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

    # 基线：改动分组逻辑时此四处需一并复核并有意更新（TB01DA/TB01DB 压接并入 MC231 后由 129 -> 127）
    assert len(records) == 854
    assert len(rows) == 986
    assert stats["总组数"] == 127


def test_shield_mc_press_merge_and_config_split(tmp_path):
    """屏蔽线MC*** 与屏蔽层引线按压接点连通合并：保留各自原分类名、同组同看板，配置不同时按配置拆组。"""
    from openpyxl import Workbook
    from wire2mbom.core.coding import KanbanCoder
    from wire2mbom.core.pipeline import Pipeline

    src = tmp_path / "shield_mc_merge.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "回路表"
    ws.append([
        "图纸号", "基线号", "回路号", "绞合线", "线径", "颜色", "线种",
        "供应商零件号", "备注",
        "左标号", "左孔位", "左端子", "左防水栓",
        "右标号", "右孔位", "右端子", "右防水栓",
        "净长度", "配置", "C1", "C2",
    ])
    rows_in = [
        # 备注含“屏蔽”+ 绞合线=MC002 -> 屏蔽线MC002，与两根引线共组；C1/C2 均有
        ["D1", "AU103B", "AU103B", "MC002", "0.5", "B", "FLRY-A", "", "单芯屏蔽线，黑线为屏蔽网",
         "C1", "1", "T1", "", "C2", "1", "T2", "", "300", "ALL", "X", "X"],
        ["D1", "AU102A", "AU102A", "MC002", "0.5", "B", "FLRY-A", "", "单芯屏蔽线屏蔽网",
         "SPAU102B", "R", "", "", "SPAU102C", "L", "", "", "280", "ALL", "X", "X"],
        ["D1", "AU102B", "AU102B", "", "0.35", "B", "FLRY-A", "", "屏蔽层引线",
         "C1", "2", "T3", "", "SPAU102B", "L", "", "", "120", "ALL", "X", "X"],
        # 通过过桥压接线二跳连通到 SPAU102C -> SPAU999
        ["D1", "AU102BR", "AU102BR", "", "0.35", "B", "FLRY-A", "", "普通短线",
         "SPAU102C", "R", "", "", "SPAU999", "L", "", "", "90", "ALL", "X", "X"],
        # 仅 C2 选装的压接引线挂在 SPAU999
        ["D1", "AU102C", "AU102C", "", "0.35", "B", "FLRY-A", "", "屏蔽层引线",
         "SPAU999", "R", "", "", "C2", "2", "T4", "", "110", "C2", "", "X"],
    ]
    for r in rows_in:
        ws.append(r)
    wb.save(src)

    rules_ = loader.load_rules()
    tpl_ = loader.load_template("auto_wirelist")
    res = Pipeline(rules=rules_, template=tpl_).run(src)
    assert res.ok
    KanbanCoder(rules_, res.meta).assign(res.rows)

    # 1. 原分类名必须保留
    by_circ = {}
    for r in res.rows:
        by_circ.setdefault(r["图纸号"], []).append(r)
    assert by_circ["AU103B"][0]["材料名称"] == "屏蔽线MC002"
    assert by_circ["AU102A"][0]["材料名称"] == "屏蔽线MC002"
    assert by_circ["AU102B"][0]["材料名称"] == "屏蔽线"
    assert by_circ["AU102BR"][0]["材料名称"] == "压接线"
    assert by_circ["AU102C"][0]["材料名称"] == "屏蔽线"

    # 2. C1 与 C2 因 AU102C 存在配置差异而拆为 2 组（每组共享各自同组看板号2）
    c1_rows = [r for r in res.rows if r["_variants"][0] == "X"]
    c2_rows = [r for r in res.rows if r["_variants"][1] == "X"]
    assert {r["图纸号"] for r in c1_rows} == {"AU103B", "AU102A", "AU102B", "AU102BR"}
    assert {r["图纸号"] for r in c2_rows} == {"AU103B", "AU102A", "AU102B", "AU102BR", "AU102C"}
    assert len({r["看板号2"] for r in c1_rows}) == 1
    assert len({r["看板号2"] for r in c2_rows}) == 1
    assert c1_rows[0]["看板号2"] != c2_rows[0]["看板号2"]

    # 3. 物理线复制进 C2 时仅首次计入汇总（_dup=False 数量 == 5）
    assert sum(1 for r in res.rows if not r.get("_dup")) == 5

def test_kanban_rules_v107(tmp_path):
    """全面验证 v1.0.7 分级看板与合压规则：
    - 纯单线仅 W1；合压单线保留真实端子（不写 siehe）且共用 W2；
    - 纯双绞线 W1+W2；单焊点大线径(6.0)压接线仍仅 W1+W2（与线径无关）；
    - 过桥多焊点压接线：单焊点侧各自 W2、过桥线 W2="-"、整组 W3；
    - 双绞压接线：同 TW 组合跨配置组严格复用同一 W2 与 W1，各配置组各自 W3；
    - 搭铁单线 / 纯并头搭铁线 W1+W2；压接搭铁线（先压接后搭铁）单焊点侧 W2 + 整组 W3；
    - 铝线 / 屏蔽线 / 天线 W1+W2、W3="-"。
    """
    import openpyxl
    from wire2mbom.core.points import PointsTable

    src = tmp_path / "kanban_v107.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "回路表"
    ws.append(["项目", "TEST_KB", "版本", "V1", "日期", "2026.12.17"])
    ws.append([
        "回路号", "线径", "颜色", "线种", "绞合线", "备注",
        "左标号", "左孔位", "左端子", "左防水栓",
        "右标号", "右孔位", "右端子", "右防水栓",
        "净长度", "配置", "C1", "C2",
    ])
    rows_in = [
        # 1. 纯单线
        ["S01", "0.5", "R", "FLRY-A", "", "", "H01", "1", "T01", "", "H02", "1", "T02", "", "500", "ALL", "X", "X"],
        # 2. 同孔位合压单线（同护套 H03 + 孔位 2 + 端子 T03 + 同配置 ALL）
        ["CR01", "0.5", "B", "FLRY-A", "", "", "H03", "2", "T03", "", "H04", "1", "T04", "", "400", "ALL", "X", "X"],
        ["CR02", "0.5", "B", "FLRY-A", "", "", "H03", "2", "T03", "", "H05", "1", "T05", "", "420", "ALL", "X", "X"],
        # 3. 纯双绞线
        ["TP01", "0.35", "W", "FLRY-A", "TW010", "", "H10", "1", "T10", "", "H11", "1", "T11", "", "600", "ALL", "X", "X"],
        ["TP02", "0.35", "G", "FLRY-A", "TW010", "", "H10", "2", "T10", "", "H11", "2", "T11", "", "600", "ALL", "X", "X"],
        # 4. 单焊点大线径(6.0)普通压接线（与线径无关 -> 仍为 W1+W2，无 W3）
        ["PW01", "6.0", "R", "FLRY-B", "", "", "SP010", "L", "", "", "H20", "1", "T20", "", "300", "ALL", "X", "X"],
        ["PW02", "6.0", "R", "FLRY-B", "", "", "SP010", "R", "", "", "H21", "1", "T21", "", "350", "ALL", "X", "X"],
        # 5. 过桥多焊点压接线：SP020 侧 (BR_A1, BR_A2) + 过桥 BR_MID + SP021 侧 (BR_B1, BR_B2)
        ["BR_A1", "0.5", "Y", "FLRY-A", "", "", "SP020", "L", "", "", "H30", "1", "T30", "", "200", "ALL", "X", "X"],
        ["BR_A2", "0.5", "Y", "FLRY-A", "", "", "SP020", "R", "", "", "H31", "1", "T31", "", "210", "ALL", "X", "X"],
        ["BR_MID", "0.5", "Y", "FLRY-A", "", "", "SP020", "R", "", "", "SP021", "L", "", "", "150", "ALL", "X", "X"],
        ["BR_B1", "0.5", "Y", "FLRY-A", "", "", "SP021", "L", "", "", "H32", "1", "T32", "", "220", "ALL", "X", "X"],
        ["BR_B2", "0.5", "Y", "FLRY-A", "", "", "SP021", "R", "", "", "H33", "1", "T33", "", "230", "ALL", "X", "X"],
        # 6. 双绞压接线（跨 C1/C2 拆 2 个配置组，TW035 在两组均完整存在 -> 必须复用同一 W2！）
        ["TW_A1", "0.35", "W", "FLRY-A", "TW035", "", "SP030", "L", "", "", "H40", "1", "T40", "", "500", "ALL", "X", "X"],
        ["TW_A2", "0.35", "B", "FLRY-A", "TW035", "", "SP031", "L", "", "", "H40", "2", "T40", "", "500", "ALL", "X", "X"],
        ["TW_B1", "0.35", "W", "FLRY-A", "TW036", "", "SP030", "R", "", "", "H41", "1", "T41", "", "520", "ALL", "X", "X"],
        ["TW_B2", "0.35", "B", "FLRY-A", "TW036", "", "SP031", "R", "", "", "H41", "2", "T41", "", "520", "ALL", "X", "X"],
        ["TW_C1", "0.35", "W", "FLRY-A", "TW037", "", "SP030", "R", "", "", "H42", "1", "T42", "", "530", "C2", "", "X"],
        ["TW_C2", "0.35", "B", "FLRY-A", "TW037", "", "SP031", "R", "", "", "H42", "2", "T42", "", "530", "C2", "", "X"],
        # 7. 搭铁单线 (GB01)
        ["GD01", "1.0", "B", "FLRY-A", "", "", "GB01", "1", "", "", "H50", "1", "T50", "", "300", "ALL", "X", "X"],
        # 8. 纯并头搭铁线 (GB02，2 根无焊点)
        ["GM01", "1.0", "B", "FLRY-A", "", "", "GB02", "1", "", "", "H51", "1", "T51", "", "310", "ALL", "X", "X"],
        ["GM02", "1.0", "B", "FLRY-A", "", "", "GB02", "1", "", "", "H52", "1", "T52", "", "320", "ALL", "X", "X"],
        # 9. 压接搭铁线 (GB03 + SP040：先压接点 SP040，最后再搭铁 GB03)
        ["GW01", "1.0", "B", "FLRY-A", "", "", "GB03", "1", "", "", "SP040", "L", "", "", "250", "ALL", "X", "X"],
        ["GW02", "0.5", "B", "FLRY-A", "", "", "SP040", "R", "", "", "H53", "1", "T53", "", "260", "ALL", "X", "X"],
        ["GW03", "0.5", "B", "FLRY-A", "", "", "SP040", "R", "", "", "H54", "1", "T54", "", "270", "ALL", "X", "X"],
        # 10. 铝线 (10mm2) 与屏蔽线 (MC099)
        ["AL01", "10", "R", "FLALRY-B", "", "", "H60", "1", "T60", "", "H61", "1", "T61", "", "800", "ALL", "X", "X"],
        ["SH01", "0.35", "W", "FLRY-A", "MC099", "屏蔽线", "H62", "1", "T62", "", "H63", "1", "T63", "", "700", "ALL", "X", "X"],
        ["SH02", "0.35", "B", "FLRY-A", "MC099", "屏蔽线", "H62", "2", "T62", "", "H63", "2", "T63", "", "700", "ALL", "X", "X"],
    ]
    for r in rows_in:
        ws.append(r)
    wb.save(src)

    pts = PointsTable(ground={"GB01": {}, "GB02": {}, "GB03": {}})
    res = Pipeline(template=loader.load_template("auto_wirelist"), points=pts).run(src)
    assert res.ok
    by_c = {}
    for r in res.rows:
        by_c.setdefault(r["图纸号"], []).append(r)

    # 所有行 W4 == "-"，同回路号 W1 严格一致
    assert all(r["看板号4"] == "-" for r in res.rows)
    for c, rs in by_c.items():
        assert len({r["看板号1"] for r in rs}) == 1 and str(rs[0]["看板号1"]).startswith("W1")

    # 1. 纯单线仅 W1
    assert by_c["S01"][0]["看板号2"] == "-" and by_c["S01"][0]["看板号3"] == "-"

    # 2. 合压单线：不写 siehe，保留真实端子 T03，共用 W2，无 W3
    assert by_c["CR01"][0]["端子1"] == "T03" and by_c["CR02"][0]["端子1"] == "T03"
    assert not any("siehe" in str(r.get(k, "")).lower() for r in res.rows for k in ("端子1", "端子2", "端子1Jetty码", "端子2Jetty码"))
    assert str(by_c["CR01"][0]["看板号2"]).startswith("W2")
    assert by_c["CR01"][0]["看板号2"] == by_c["CR02"][0]["看板号2"]
    assert by_c["CR01"][0]["看板号3"] == "-" and by_c["CR02"][0]["看板号3"] == "-"

    # 3. 纯双绞线：共用 W2，无 W3
    assert str(by_c["TP01"][0]["看板号2"]).startswith("W2")
    assert by_c["TP01"][0]["看板号2"] == by_c["TP02"][0]["看板号2"]
    assert by_c["TP01"][0]["看板号3"] == "-"

    # 4. 单焊点 6.0mm2 压接线：与线径无关 -> W1+W2，无 W3
    assert str(by_c["PW01"][0]["看板号2"]).startswith("W2")
    assert by_c["PW01"][0]["看板号2"] == by_c["PW02"][0]["看板号2"]
    assert by_c["PW01"][0]["看板号3"] == "-" and by_c["PW02"][0]["看板号3"] == "-"

    # 5. 过桥多焊点压接线：2 焊点线数相同（2 对 2）时先出现的 SP020 + 过桥线共用 W2，SP021 为 "-"，整组共用 W3
    assert str(by_c["BR_A1"][0]["看板号2"]).startswith("W2")
    assert by_c["BR_A1"][0]["看板号2"] == by_c["BR_A2"][0]["看板号2"] == by_c["BR_MID"][0]["看板号2"]
    assert by_c["BR_B1"][0]["看板号2"] == "-" and by_c["BR_B2"][0]["看板号2"] == "-"
    br_w3 = {by_c[c][0]["看板号3"] for c in ("BR_A1", "BR_A2", "BR_MID", "BR_B1", "BR_B2")}
    assert len(br_w3) == 1 and next(iter(br_w3)).startswith("W3")

    # 6. 双绞压接线：跨 2 个配置组，TW035 严格复用同一 W2，两个配置组各自不同 W3
    assert len(by_c["TW_A1"]) == 2 and len(by_c["TW_A2"]) == 2
    tw35_w2 = {r["看板号2"] for r in by_c["TW_A1"] + by_c["TW_A2"]}
    assert len(tw35_w2) == 1 and next(iter(tw35_w2)).startswith("W2")
    tw36_w2 = {r["看板号2"] for r in by_c["TW_B1"] + by_c["TW_B2"]}
    assert len(tw36_w2) == 1 and next(iter(tw36_w2)).startswith("W2")
    assert tw35_w2 != tw36_w2
    tw35_w3 = {r["看板号3"] for r in by_c["TW_A1"]}
    assert len(tw35_w3) == 2 and all(x.startswith("W3") for x in tw35_w3)

    # 7 & 8. 搭铁单线 & 纯并头搭铁线：W1+W2，无 W3
    assert str(by_c["GD01"][0]["看板号2"]).startswith("W2") and by_c["GD01"][0]["看板号3"] == "-"
    assert str(by_c["GM01"][0]["看板号2"]).startswith("W2")
    assert by_c["GM01"][0]["看板号2"] == by_c["GM02"][0]["看板号2"]
    assert by_c["GM01"][0]["看板号3"] == "-" and by_c["GM02"][0]["看板号3"] == "-"

    # 9. 单焊点压接搭铁线 (GB03 + SP040)：搭铁端 W1 已压接，无需二次合压 → 整组共用 W2，W3="-"
    gw_w2 = {by_c[c][0]["看板号2"] for c in ("GW01", "GW02", "GW03")}
    gw_w3 = {by_c[c][0]["看板号3"] for c in ("GW01", "GW02", "GW03")}
    assert len(gw_w2) == 1 and next(iter(gw_w2)).startswith("W2")
    assert gw_w3 == {"-"}

    # 10. 铝线与屏蔽线：W1+W2，无 W3
    assert str(by_c["AL01"][0]["看板号2"]).startswith("W2") and by_c["AL01"][0]["看板号3"] == "-"
    assert str(by_c["SH01"][0]["看板号2"]).startswith("W2")
    assert by_c["SH01"][0]["看板号2"] == by_c["SH02"][0]["看板号2"]
    assert by_c["SH01"][0]["看板号3"] == "-" and by_c["SH02"][0]["看板号3"] == "-"

def test_kanban_custom_starts_v108(tmp_path):
    """验证首页员工手填完整 W1/W2/W3 初始看板递增、进位、超长数字不溢出与非法校验。"""
    import openpyxl
    from wire2mbom.core.coding import parse_kanban_start

    # 非法输入校验
    for lv, bad in [("1", ""), ("1", "W2T09Y1100001"), ("2", "W2ABC"), ("3", "12345")]:
        with pytest.raises(ValueError):
            parse_kanban_start(lv, bad)
    assert parse_kanban_start("1", "  w1t09y1100001 ") == ("W1T09Y", "1100001")
    assert parse_kanban_start("3", "W383250100001") == ("W3", "83250100001")

    src = tmp_path / "kanban_starts_v108.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "回路表"
    ws.append(["项目", "T09Y1", "版本", "V1", "日期", "2026.12.17"])
    ws.append(["回路号", "线径", "颜色", "线种", "绞合线", "备注",
               "左标号", "左孔位", "左端子", "左防水栓",
               "右标号", "右孔位", "右端子", "右防水栓",
               "净长度", "配置", "C1", "C2"])
    for r in [
        ["S1", "0.5", "R", "FLRY-A", "", "", "H1", "1", "T1", "", "H2", "1", "T2", "", "300", "ALL", "X", "X"],
        ["S2", "0.5", "B", "FLRY-A", "", "", "H3", "1", "T3", "", "H4", "1", "T4", "", "320", "ALL", "X", "X"],
        ["P1", "0.5", "G", "FLRY-A", "", "", "SP1", "L", "", "", "H5", "1", "T5", "", "200", "ALL", "X", "X"],
        ["P2", "0.5", "G", "FLRY-A", "", "", "SP1", "R", "", "", "H6", "1", "T6", "", "210", "ALL", "X", "X"],
        ["P3", "0.5", "Y", "FLRY-A", "", "", "SP2", "L", "", "", "H7", "1", "T7", "", "220", "ALL", "X", "X"],
        ["P4", "0.5", "Y", "FLRY-A", "", "", "SP2", "R", "", "", "H8", "1", "T8", "", "230", "ALL", "X", "X"],
        ["TW1", "0.35", "W", "FLRY-A", "TW10", "", "SP3", "L", "", "", "H9", "1", "T9", "", "400", "ALL", "X", "X"],
        ["TW2", "0.35", "B", "FLRY-A", "TW10", "", "SP4", "L", "", "", "H9", "2", "T9", "", "400", "ALL", "X", "X"],
        ["TW3", "0.35", "W", "FLRY-A", "TW11", "", "SP3", "R", "", "", "H10", "1", "T10", "", "410", "C2", "", "X"],
        ["TW4", "0.35", "B", "FLRY-A", "TW11", "", "SP4", "R", "", "", "H10", "2", "T10", "", "410", "C2", "", "X"],
    ]:
        ws.append(r)
    wb.save(src)

    starts = {"1": "W1T09Y1100001", "2": "W2T09Y1100099", "3": "W383250100001"}
    res = Pipeline(template=loader.load_template("auto_wirelist"), kanban_starts=starts).run(src)
    assert res.ok
    assert not any(i.code == "KANBAN_PLACEHOLDER" for i in res.issues)
    w1_seq = list(dict.fromkeys(r["看板号1"] for r in res.rows))
    w2_seq = list(dict.fromkeys(r["看板号2"] for r in res.rows if r["看板号2"] != "-"))
    w3_seq = list(dict.fromkeys(r["看板号3"] for r in res.rows if r["看板号3"] != "-"))
    assert w1_seq[0] == "W1T09Y1100001" and w1_seq[1] == "W1T09Y1100002"
    assert w2_seq[0] == "W2T09Y1100099" and w2_seq[1] == "W2T09Y1100100"
    assert w3_seq == ["W383250100001", "W383250100002"]

def test_kanban_bridge_topologies_v109(tmp_path):
    """验证 v1.0.9 过桥拓扑 W2 分配规则：
    1) 2 焊点过桥线数不等（2 vs 4）：线多侧 SP + 过桥线共用 W2，线少侧 SP 为 "-"，整组 W3；
    2) 3+ 焊点星形过桥（如 LP071 含枢纽 SP108 与外端 SP109/SP110）：中间枢纽 SP108 为 "-"，
       外端叶 SP109/SP110 连同各自过桥线分别给 W2，整组 W3；
    3) 含 2 焊点过桥的压接搭铁线同按线多侧 SP + 过桥给 W2、少侧 "-", 整组给 W3。
    """
    import openpyxl
    from wire2mbom.core.points import PointsTable

    src = tmp_path / "bridge_topos_v109.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "回路表"
    ws.append(["项目", "T09Y1", "版本", "V1", "日期", "2026.12.20"])
    ws.append(["回路号", "线径", "颜色", "线种", "绞合线", "备注",
               "左标号", "左孔位", "左端子", "左防水栓",
               "右标号", "右孔位", "右端子", "右防水栓",
               "净长度", "配置", "C1", "C2"])
    rows_in = [
        # 1. 2-SP 不等线数过桥：SP200 (2 根) 排前、SP201 (4 根) 排后 -> 线多侧 SP201 + B_BR 给 W2，SP200 给 "-"
        ["A1", "0.5", "R", "FLRY-A", "", "", "SP200", "L", "", "", "H01", "1", "T01", "", "200", "ALL", "X", "X"],
        ["A2", "0.5", "R", "FLRY-A", "", "", "SP200", "R", "", "", "H02", "1", "T02", "", "210", "ALL", "X", "X"],
        ["B_BR", "0.5", "R", "FLRY-A", "", "", "SP200", "R", "", "", "SP201", "L", "", "", "180", "ALL", "X", "X"],
        ["B1", "0.5", "R", "FLRY-A", "", "", "SP201", "L", "", "", "H03", "1", "T03", "", "220", "ALL", "X", "X"],
        ["B2", "0.5", "R", "FLRY-A", "", "", "SP201", "R", "", "", "H04", "1", "T04", "", "230", "ALL", "X", "X"],
        ["B3", "0.5", "R", "FLRY-A", "", "", "SP201", "R", "", "", "H05", "1", "T05", "", "240", "ALL", "X", "X"],
        ["B4", "0.5", "R", "FLRY-A", "", "", "SP201", "L", "", "", "H06", "1", "T06", "", "250", "ALL", "X", "X"],
        # 2. 3-SP 星形过桥：SP108 (5 根，度=2 为中间枢纽) 连 SP109 (4 根，度=1) 与 SP110 (2 根，度=1)
        ["L108A", "0.35", "G", "FLRY-A", "", "", "SP108", "L", "", "", "H10", "1", "T10", "", "300", "ALL", "X", "X"],
        ["L108B", "0.35", "G", "FLRY-A", "", "", "SP108", "L", "", "", "H11", "1", "T11", "", "310", "ALL", "X", "X"],
        ["L108C", "0.35", "G", "FLRY-A", "", "", "SP108", "R", "", "", "H12", "1", "T12", "", "320", "ALL", "X", "X"],
        ["L108D", "0.35", "G", "FLRY-A", "", "", "SP108", "R", "", "", "H13", "1", "T13", "", "330", "ALL", "X", "X"],
        ["L108E", "0.35", "G", "FLRY-A", "", "", "SP108", "L", "", "", "H14", "1", "T14", "", "340", "ALL", "X", "X"],
        ["L_N", "0.35", "G", "FLRY-A", "", "", "SP108", "R", "", "", "SP109", "L", "", "", "150", "ALL", "X", "X"],
        ["L_K", "0.35", "G", "FLRY-A", "", "", "SP110", "L", "", "", "SP108", "R", "", "", "160", "ALL", "X", "X"],
        ["L109A", "0.35", "G", "FLRY-A", "", "", "SP109", "R", "", "", "H15", "1", "T15", "", "350", "ALL", "X", "X"],
        ["L109B", "0.35", "G", "FLRY-A", "", "", "SP109", "R", "", "", "H16", "1", "T16", "", "360", "ALL", "X", "X"],
        ["L109C", "0.35", "G", "FLRY-A", "", "", "SP109", "R", "", "", "H17", "1", "T17", "", "370", "ALL", "X", "X"],
        ["L109D", "0.35", "G", "FLRY-A", "", "", "SP109", "L", "", "", "H18", "1", "T18", "", "380", "ALL", "X", "X"],
        ["L110A", "0.35", "G", "FLRY-A", "", "", "SP110", "L", "", "", "H19", "1", "T19", "", "390", "ALL", "X", "X"],
        ["L110B", "0.35", "G", "FLRY-A", "", "", "SP110", "R", "", "", "H20", "1", "T20", "", "400", "ALL", "X", "X"],
        # 3. 含 2 焊点过桥的压接搭铁：GB01 在 SP301 (1 根单焊点) + 过桥 G_BR + SP302 (3 根单焊点)
        ["G1", "1.0", "B", "FLRY-A", "", "", "GB01", "1", "", "", "SP301", "L", "", "", "200", "ALL", "X", "X"],
        ["G_BR", "1.0", "B", "FLRY-A", "", "", "SP301", "R", "", "", "SP302", "L", "", "", "180", "ALL", "X", "X"],
        ["G2", "0.5", "B", "FLRY-A", "", "", "SP302", "R", "", "", "H21", "1", "T21", "", "210", "ALL", "X", "X"],
        ["G3", "0.5", "B", "FLRY-A", "", "", "SP302", "R", "", "", "H22", "1", "T22", "", "220", "ALL", "X", "X"],
        ["G4", "0.5", "B", "FLRY-A", "", "", "SP302", "L", "", "", "H23", "1", "T23", "", "230", "ALL", "X", "X"],
    ]
    for r in rows_in:
        ws.append(r)
    wb.save(src)

    pts = PointsTable(ground={"GB01": {}})
    starts = {"1": "W1T09Y100001", "2": "W2T09Y100001", "3": "W3T09Y100001"}
    res = Pipeline(template=loader.load_template("auto_wirelist"), points=pts, kanban_starts=starts).run(src)
    assert res.ok
    by_c = {r["图纸号"]: r for r in res.rows}

    # 1. 2-SP 不等线数过桥：SP200 (A1,A2) 给 "-", SP201 (B1..B4) + B_BR 共用 W2，整组共用 W3
    assert by_c["A1"]["看板号2"] == "-" and by_c["A2"]["看板号2"] == "-"
    b_w2 = {by_c[c]["看板号2"] for c in ("B1", "B2", "B3", "B4", "B_BR")}
    assert len(b_w2) == 1 and next(iter(b_w2)).startswith("W2")
    assert len({by_c[c]["看板号3"] for c in ("A1", "A2", "B_BR", "B1", "B2", "B3", "B4")}) == 1

    # 2. 3-SP 星形过桥：枢纽 SP108 给 "-"，外端 SP109 (+L_N) 与 SP110 (+L_K) 各自一个 W2，整组共用 W3
    for c in ("L108A", "L108B", "L108C", "L108D", "L108E"):
        assert by_c[c]["看板号2"] == "-"
    w2_109 = {by_c[c]["看板号2"] for c in ("L109A", "L109B", "L109C", "L109D", "L_N")}
    w2_110 = {by_c[c]["看板号2"] for c in ("L110A", "L110B", "L_K")}
    assert len(w2_109) == 1 and next(iter(w2_109)).startswith("W2")
    assert len(w2_110) == 1 and next(iter(w2_110)).startswith("W2")
    assert w2_109 != w2_110
    lp_all = ("L108A", "L108B", "L108C", "L108D", "L108E", "L_N", "L_K", "L109A", "L109B", "L109C", "L109D", "L110A", "L110B")
    assert len({by_c[c]["看板号3"] for c in lp_all}) == 1

    # 3. 含过桥的压接搭铁：SP301 (G1 少) 给 "-"，SP302 (G2..G4) + G_BR 给 W2，整组给 W3
    assert by_c["G1"]["看板号2"] == "-"
    g_w2 = {by_c[c]["看板号2"] for c in ("G2", "G3", "G4", "G_BR")}
    assert len(g_w2) == 1 and next(iter(g_w2)).startswith("W2")
    assert len({by_c[c]["看板号3"] for c in ("G1", "G_BR", "G2", "G3", "G4")}) == 1


def test_v1011_sheet1_rules_and_ebom_aux_rows(tmp_path):
    """验证 v1.0.11 全部新规则：
    1) 单焊点压接搭铁（G204+SP099）仅 W2（W3='-'）；多焊点过桥搭铁仍保留 W3；
    2) 导出「材料名称」：单线/压接/搭铁统一为「电线」，双绞直写 TWxxx，屏蔽/铝线/天线/气囊保留原名；
    3) 「下料长度_绞合前」：非 TW 普通线及 TW 总成不开线填 '-'，TW 与气囊总成填「需要ME验证后填写」；
    4) 「备注」：气囊总成、天线、原备注含「总成」或「不开线」的行追加「总成，不开线」；
    5) EBOM 辅料独立成行：端子/收缩管/胶带按点位真实用料生成（收缩管不生胶带，胶带不生收缩管），
       多压接线/过桥组每个压接点各自成行，且辅料行仅挂父看板（最高级看板：W3 组只给 W3，W2 组只给 W2，W1 组只给 W1）。
    """
    import openpyxl
    from wire2mbom.core.ebom import EbomMaps
    from wire2mbom.core.points import PointsTable

    src = tmp_path / "v1011.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "回路表"
    ws.append(["项目", "T09Y1", "版本", "V1", "日期", "2026.12.28"])
    ws.append(["回路号", "线径", "颜色", "线种", "绞合线", "备注",
               "左标号", "左孔位", "左端子", "左防水栓",
               "右标号", "右孔位", "右端子", "右防水栓",
               "净长度", "配置", "C1", "C2"])
    for r in [
        # 普通单线（H01 假定在 EBOM 有收缩管，不应多插分隔行）
        ["S01", "0.5", "R", "FLRY-A", "", "", "H01", "1", "T01", "", "H02", "1", "T02", "", "500", "ALL", "X", "X"],
        # 单焊点压接搭铁（G204 + SP099）：超声波+收缩管（无端子、无胶带），W2 only (W3='-')
        ["G204A", "1.0", "B", "FLRY-A", "", "", "G204", "1", "", "", "SP099", "L", "", "", "200", "ALL", "X", "X"],
        ["G204B", "0.5", "B", "FLRY-A", "", "", "SP099", "R", "", "", "H03", "1", "T03", "", "210", "ALL", "X", "X"],
        # 2 焊点过桥压接线：SP10（3 线）+ 过桥 + SP20（1 线）；SP10 中压+收缩管，SP20 超声波+胶带
        ["BR1", "0.5", "Y", "FLRY-A", "", "", "SP10", "L", "", "", "H10", "1", "T10", "", "300", "ALL", "X", "X"],
        ["BR2", "0.5", "Y", "FLRY-A", "", "", "SP10", "L", "", "", "H11", "1", "T11", "", "310", "ALL", "X", "X"],
        ["BR3", "0.5", "Y", "FLRY-A", "", "", "SP10", "R", "", "", "H12", "1", "T12", "", "320", "ALL", "X", "X"],
        ["BR_M", "0.5", "Y", "FLRY-A", "", "", "SP10", "R", "", "", "SP20", "L", "", "", "180", "ALL", "X", "X"],
        ["BR4", "0.5", "Y", "FLRY-A", "", "", "SP20", "R", "", "", "H13", "1", "T13", "", "330", "ALL", "X", "X"],
        # 纯双绞线 TW002（正常绞合 -> 绞前「需要ME验证后填写」）
        ["TP1", "0.35", "W", "FLRY-A", "TW002", "绞距25±5", "H20", "1", "T20", "", "H21", "1", "T21", "", "600", "ALL", "X", "X"],
        ["TP2", "0.35", "G", "FLRY-A", "TW002", "绞距25±5", "H20", "2", "T20", "", "H21", "2", "T21", "", "600", "ALL", "X", "X"],
        # 总成双绞线 TW140（总成不开线 -> 绞前 '-'，备注保留并追加「总成，不开线」）
        ["TA1", "0.5", "W", "FLRY-A", "TW140", "总成", "H22", "1", "", "", "H23", "1", "", "", "400", "ALL", "X", "X"],
        ["TA2", "0.5", "B", "FLRY-A", "TW140", "总成", "H22", "2", "", "", "H23", "2", "", "", "400", "ALL", "X", "X"],
        # 气囊总成（绞前「需要ME验证后填写」+ 备注追加「总成，不开线」）
        ["AB1", "0.5", "Y", "FLRY-A", "", "气囊线", "H30", "1", "T30", "", "H31", "1", "T31", "", "700", "ALL", "X", "X"],
        # 天线（备注追加「总成，不开线」，绞前 '-'）
        ["AN1", "0.5", "B", "COCB", "", "FAKRA天线", "H40", "1", "T40", "", "H41", "1", "T41", "", "800", "ALL", "X", "X"],
        # 屏蔽线 MC099（保留原名，绞前 '-'）
        ["SH1", "0.35", "W", "FLRY-A", "MC099", "屏蔽线", "H50", "1", "T50", "", "H51", "1", "T51", "", "650", "ALL", "X", "X"],
        # 铝线（保留原名，绞前 '-'）
        ["AL1", "10", "R", "FLALRY-B", "", "", "H60", "1", "T60", "", "H61", "1", "T61", "", "900", "ALL", "X", "X"],
    ]:
        ws.append(r)
    wb.save(src)

    ebom = EbomMaps()
    ebom.terminal_by_point = {
        "SP10": {"draw": "SP10", "part": "端子", "spn": "TM-1011000", "jetty": "1TM-00502", "supplier": ""},
        "G204": {"draw": "G204", "part": "端子", "spn": "RING-G204", "jetty": "1TM-99999", "supplier": ""},
    }
    ebom.process_by_point = {
        "H01": {"part": "收缩管", "kind": "shrink", "spn": "A1-L14-45B", "jetty": "1ST-00379-45"},
        "G204": {"part": "收缩管", "kind": "shrink", "spn": "A1-L5.75-30B", "jetty": "1ST-00376-30"},
        "SP099": {"part": "收缩管", "kind": "shrink", "spn": "A1-L11-50B", "jetty": "1ST-00439-50"},
        "SP10": {"part": "收缩管", "kind": "shrink", "spn": "A1-L7.5-50B", "jetty": "1ST-00438-50"},
        "SP20": {"part": "胶带", "kind": "tape", "spn": "CH268-38*50m-R", "jetty": "1TP-00352"},
    }
    pts = PointsTable(ground={"G204": {}})
    starts = {"1": "W1T09Y100001", "2": "W2T09Y100001", "3": "W3T09Y100001"}
    out = tmp_path / "v1011_out.xlsx"
    res = Pipeline(template=loader.load_template("auto_wirelist"), points=pts, ebom=ebom, kanban_starts=starts).run(src, out)
    assert res.ok, res.errors

    # 检查导出 MBOM 表格内容
    ewb = openpyxl.load_workbook(out)
    ews = ewb["MBOM"]
    exported = []
    for rr in range(2, ews.max_row + 1):
        vals = [ews.cell(rr, cc).value for cc in range(1, 44)]
        if str(vals[3]) not in ("-", "", None) and all(str(v) == "-" for ii, v in enumerate(vals) if ii != 3):
            continue
        exported.append(dict(zip([ews.cell(1, cc).value for cc in range(1, 44)], vals)))
    by_d = {}
    for er in exported:
        by_d.setdefault((er["材料名称"], er["图纸号"]), []).append(er)

    # 1) 单焊点压接搭铁：只有 W2，没有 W3
    assert by_d[("电线", "G204A")][0]["看板号3"] == "-"
    g204_w2 = by_d[("电线", "G204A")][0]["看板号2"]
    assert g204_w2.startswith("W2") and g204_w2 == by_d[("电线", "G204B")][0]["看板号2"]

    # 2) 材料名称
    assert ("电线", "S01") in by_d and ("电线", "BR1") in by_d and ("电线", "G204A") in by_d
    assert ("TW002", "TP1") in by_d and ("TW140", "TA1") in by_d
    assert ("气囊总成", "AB1") in by_d and ("天线", "AN1") in by_d
    assert ("屏蔽线MC099", "SH1") in by_d and ("铝线", "AL1") in by_d

    # 3) 下料长度_绞合前
    assert by_d[("电线", "S01")][0]["下料长度_绞合前"] == "-"
    assert by_d[("TW002", "TP1")][0]["下料长度_绞合前"] == "需要ME验证后填写"
    assert by_d[("TW140", "TA1")][0]["下料长度_绞合前"] == "-"
    assert by_d[("气囊总成", "AB1")][0]["下料长度_绞合前"] == "需要ME验证后填写"
    assert by_d[("天线", "AN1")][0]["下料长度_绞合前"] == "-"
    assert by_d[("屏蔽线MC099", "SH1")][0]["下料长度_绞合前"] == "-"
    assert by_d[("铝线", "AL1")][0]["下料长度_绞合前"] == "-"

    # 4) 备注追加「总成，不开线」
    assert by_d[("气囊总成", "AB1")][0]["备注"] == "气囊线；总成，不开线"
    assert by_d[("天线", "AN1")][0]["备注"] == "FAKRA天线；总成，不开线"
    assert by_d[("TW140", "TA1")][0]["备注"] == "总成；总成，不开线"
    assert by_d[("TW002", "TP1")][0]["备注"] == "绞距25±5"

    # 5) 辅料独立成行（多压接线均写上，且收缩管/胶带互斥不出现未用物料，无重复 G204 端子行）
    assert ("端子", "G204") not in by_d
    assert ("端子", "SP099") not in by_d
    assert ("胶带", "SP099") not in by_d
    assert by_d[("收缩管", "H01")][0]["看板号1"] == by_d[("电线", "S01")][0]["看板号1"]
    assert by_d[("收缩管", "SP099")][0]["看板号2"] == g204_w2 and by_d[("收缩管", "SP099")][0]["看板号3"] == "-"
    assert by_d[("收缩管", "G204")][0]["看板号2"] == g204_w2 and by_d[("收缩管", "G204")][0]["看板号3"] == "-"
    sp10_w3 = by_d[("电线", "BR1")][0]["看板号3"]
    assert by_d[("电线", "BR1")][0]["看板号2"].startswith("W2")
    assert by_d[("端子", "SP10")][0]["看板号3"] == sp10_w3 and by_d[("端子", "SP10")][0]["看板号2"] == "-" and by_d[("端子", "SP10")][0]["看板号1"] == "-"
    assert by_d[("收缩管", "SP10")][0]["看板号3"] == sp10_w3 and by_d[("收缩管", "SP10")][0]["看板号2"] == "-" and by_d[("收缩管", "SP10")][0]["看板号1"] == "-"
    assert ("胶带", "SP10") not in by_d
    assert ("端子", "SP20") not in by_d
    assert ("收缩管", "SP20") not in by_d
    assert by_d[("胶带", "SP20")][0]["看板号3"] == sp10_w3 and by_d[("胶带", "SP20")][0]["看板号2"] == "-" and by_d[("胶带", "SP20")][0]["看板号1"] == "-"
    assert by_d[("胶带", "SP20")][0]["用量"] == "1" and by_d[("胶带", "SP20")][0]["单位"] == "pcs"
    # 物料汇总不能把辅料算进导线根数（16 根物理线）
    assert sum(b["数量"] for b in res.aggregation) == 16
    # 单线 S01 后紧跟 收缩管 H01，不能插分隔行
    s01_idx = next(i for i, er in enumerate(exported) if er["图纸号"] == "S01")
    assert exported[s01_idx + 1]["材料名称"] == "收缩管" and exported[s01_idx + 1]["图纸号"] == "H01"


def test_config_marks_X_x_1_and_version_rollover(tmp_path):
    """验证配置标记同时识别大写 X / 小写 x / 文本 "1" / 数字 1，以及版本号逢 10 进 1。"""
    import openpyxl
    from wire2mbom.core.ebom import _signal_value
    from wire2mbom.version import bump_version_decimal

    assert bump_version_decimal("1.0.9") == "1.1.0"
    assert bump_version_decimal("1.0.10") == "1.1.0"
    assert bump_version_decimal("1.1.8") == "1.1.9"
    assert bump_version_decimal("1.1.9") == "1.2.0"
    assert bump_version_decimal("1.9.9") == "2.0.0"

    assert _signal_value("X") and _signal_value("x") and _signal_value("1") and _signal_value(1)
    assert not _signal_value("0") and not _signal_value(0) and not _signal_value("-") and not _signal_value("")

    src = tmp_path / "cfg_marks.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "回路表"
    ws.append(["项目", "CFG1", "版本", "V1", "日期", "2026.12.28"])
    ws.append(["回路号", "线径", "颜色", "线种", "备注",
               "左标号", "左孔位", "左端子", "右标号", "右孔位", "右端子",
               "净长度", "配置", "C1", "C2", "C3", "C4"])
    ws.append(["W1", "0.5", "R", "FLRY-A", "", "H1", "1", "T1", "H2", "1", "T2", "500", "", "X", "x", "1", 1])
    ws.append(["W2", "0.5", "B", "FLRY-A", "", "H3", "1", "T3", "H4", "1", "T4", "400", "", "", "x", "-", 0])
    wb.save(src)

    tpl_auto = loader.load_template("auto_wirelist")
    meta, variants, records = WireListReader(tpl_auto, loader.load_rules()).read(src)
    assert variants == ["C1", "C2", "C3", "C4"]
    assert records[0].pattern == "1111"
    assert records[1].pattern == "0100"
    # f57a_wirelist 模板允许集合也应包含 X / x / 1
    tpl_f57 = loader.load_template("f57a_wirelist")
    allowed_f57 = {str(m).upper() for m in tpl_f57["variants"]["mark_values"]}
    assert {"X", "1"} <= allowed_f57 and "x" in tpl_f57["variants"]["mark_values"]


def test_latest_manifest_and_no_personal_site():
    """校验 macro/latest.json 与 version.py 同步、且下载源仅指向 Gitee / GitHub（不含个人站）。"""
    import json
    from wire2mbom.version import __macro_version__, __version__

    manifest = json.loads((ROOT / "macro" / "latest.json").read_text(encoding="utf-8"))
    assert manifest["macro_version"] == __macro_version__
    assert manifest["core_version"] == __version__
    for key in ("download_gitee", "download_github", "release_page_gitee", "release_page_github"):
        assert manifest[key].startswith("https://"), (key, manifest[key])
        assert "learnpro.com.cn" not in manifest[key]
    assert manifest["download_gitee"].startswith("https://gitee.com/")
    assert manifest["download_github"].startswith("https://github.com/")
    assert manifest["min_bytes"] >= 200000
    updater_src = (ROOT / "macro" / "src" / "mUpdater.bas").read_text(encoding="utf-8")
    assert "learnpro.com.cn" not in updater_src


def test_airbag_grouped_and_kanban_by_tw(tmp_path):
    """验证气囊总成即使无客户号，也与双绞线一致按绞合线 TW 列分别成组并各自发 W2（W3='-'）。"""
    import openpyxl
    from wire2mbom.core.transform import group_key

    src = tmp_path / "ab_tw.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "回路表"
    ws.append(["项目", "T09Y1", "版本", "V1", "日期", "2026.12.28"])
    ws.append(["回路号", "线径", "颜色", "线种", "绞合线", "备注",
               "左标号", "左孔位", "左端子", "右标号", "右孔位", "右端子",
               "净长度", "配置", "C1", "C2"])
    ws.append(["SR071A", "0.35", "W", "FLRY-B", "TW216", "气囊总成：2512096-3", "H1", "1", "T1", "H2", "1", "T2", "3085", "ALL", "X", "X"])
    ws.append(["SR072A", "0.35", "R", "FLRY-B", "TW216", "气囊总成：2512096-3", "H1", "2", "T1", "H2", "2", "T2", "3085", "ALL", "X", "X"])
    ws.append(["SR081A", "0.35", "Y", "FLRY-B", "TW217", "气囊总成：2512096-4", "H3", "1", "T3", "H4", "1", "T4", "3135", "ALL", "X", "X"])
    ws.append(["SR082A", "0.35", "G", "FLRY-B", "TW217", "气囊总成：2512096-4", "H3", "2", "T3", "H4", "2", "T4", "3135", "ALL", "X", "X"])
    wb.save(src)

    rules = loader.load_rules()
    starts = {"1": "W1T09Y100001", "2": "W2T09Y100001", "3": "W3T09Y100001"}
    res = Pipeline(template=loader.load_template("auto_wirelist"), rules=rules, kanban_starts=starts).run(src)
    assert res.ok, res.errors
    by_d = {r["图纸号"]: r for r in res.rows}
    assert group_key(by_d["SR071A"], rules) == ("气囊总成", "TW216")
    assert group_key(by_d["SR081A"], rules) == ("气囊总成", "TW217")
    assert by_d["SR071A"]["看板号2"] == by_d["SR072A"]["看板号2"]
    assert by_d["SR081A"]["看板号2"] == by_d["SR082A"]["看板号2"]
    assert by_d["SR071A"]["看板号2"] != by_d["SR081A"]["看板号2"]
    assert all(by_d[k]["看板号3"] == "-" for k in ("SR071A", "SR072A", "SR081A", "SR082A"))
    assert all(by_d[k]["下料长度_绞合前"] == "需要ME验证后填写" for k in ("SR071A", "SR081A"))
    assert "总成，不开线" in by_d["SR071A"]["备注"]
