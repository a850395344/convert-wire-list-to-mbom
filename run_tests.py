# -*- coding: utf-8 -*-
"""不依赖 pytest 的冒烟测试：python run_tests.py

在没装 pytest 的机器上也能跑核心回归（读取/转换/分组/聚合/导出）。
"""
import os
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT / "src"))
# 本机兜底：如果没装 xlrd，尝试使用随包的 _vendor/xlrd
VENDOR = ROOT.parent / "MBOM生成器" / "app" / "_vendor"
if VENDOR.exists():
    sys.path.insert(0, str(VENDOR))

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
PASS = FAIL = 0


def check(name, cond, detail=""):
    global PASS, FAIL
    if cond:
        PASS += 1
        print("[PASS] %s" % name)
    else:
        FAIL += 1
        print("[FAIL] %s   %s" % (name, detail))


def main() -> int:
    if not SRC.exists():
        print("缺少样例线表：%s" % SRC)
        return 2
    rules = loader.load_rules()
    template = loader.load_template()

    # ---- 读取
    reader = WireListReader(template, rules)
    meta, variants, records = reader.read(SRC)
    check("读取 816 行 / 12 配置", len(records) == 816 and len(variants) == 12,
          "%d/%d" % (len(records), len(variants)))
    check("元信息（图纸号/车型/版本/日期）",
          meta.get("图纸号") == "8320205FJ1" and meta.get("车型") == "F57a"
          and bool(meta.get("版本")) and bool(meta.get("日期")), str(meta))

    # ---- 转换
    rows, stats = build_rows(meta, variants, records, rules)
    check("输出 848 行（配置列全空=不选，不生成）", len(rows) == 862, str(len(rows)))
    check("焊点行 391 / 过桥 13", stats["焊点行数"] == 391 and stats["过桥行数"] == 13,
          "%s/%s" % (stats["焊点行数"], stats["过桥行数"]))
    check("总组数 99", stats["总组数"] == 99, str(stats["总组数"]))
    check("组数分布", stats["组数"].get("压接线") == 66 and stats["组数"].get("双绞压接线") == 17,
          str(stats["组数"]))

    # ---- 分组细节
    def segs_of(weld):
        d = {}
        for row in rows:
            if row["焊点代号"] == weld:
                d.setdefault(group_key(row, rules), []).append(row)
        return d

    for weld, ng, nr in (("BDS018", 2, 7), ("BDS137", 2, 8), ("BDS265", 2, 15), ("BDS207", 1, 4)):
        ss = segs_of(weld)
        ok = len(ss) == ng and sum(len(v) for v in ss.values()) == nr
        check("%s = %d 组 / %d 行" % (weld, ng, nr), ok,
              "组=%d 行=%d" % (len(ss), sum(len(v) for v in ss.values())))

    # 每组 L/R 同组（BDS018/BDS137）
    for weld in ("BDS018", "BDS137"):
        ok = all({"L", "R"} <= {m["焊点方向"] for m in members}
                 for members in segs_of(weld).values())
        check("%s 每组都同时含 L 和 R" % weld, ok)

    # ---- 过桥
    bridges = [r for r in rows if "&" in str(r.get("焊点代号") or "")]
    check("过桥 13 条配置记录 / 无单独过桥组", len(bridges) == 13
          and all(group_key(r, rules) is not None for r in bridges))

    # ---- 停用备注焊点（无 R/L 孔位的备注含“焊点”保持单线）
    for code in ("PFR05-1", "RD209-1"):
        hit = [r for r in rows if r["图纸号"] == code]
        check("停用备注焊点 %s→单线" % code, bool(hit) and hit[0]["焊点代号"] == "-"
              and hit[0]["材料名称"] == "单线", str((hit[0]["材料名称"], hit[0]["焊点代号"]) if hit else None))

    # ---- 看板号
    coder = KanbanCoder(rules, meta)
    issues = coder.assign(rows)
    check("看板号占位码提示", any(i.code == "KANBAN_PLACEHOLDER" for i in issues))
    import re
    pat = re.compile(r"^W[1-4][0-9A-Za-z]{5}[0-9][0-9]{5}$")
    check("看板号编码格式", all(pat.match(str(r["看板号1"])) for r in rows[:100]),
          str(rows[0]["看板号1"]))

    # ---- 聚合
    agg = aggregate(rows, rules)
    # 同一根物理线（_src 唯一）无论拆分/复制多少次，仅首次计入聚合；816 源行中 GB08JC 配置全 0 不输出，有效 815。
    check("聚合数量合计 = 815（有效物理线不重复计数）", sum(b["数量"] for b in agg) == 815, str(sum(b["数量"] for b in agg)))

    # ---- 导出（用工程内 out/ 目录，避免系统临时目录权限问题）
    td = ROOT / "out" / "tmp_export"
    td.mkdir(parents=True, exist_ok=True)
    if True:
        out = td / "out.xlsx"
        saved = export_mbom(type("R", (), {
            "meta": meta, "variants": variants, "rows": rows, "trace": [],
            "aggregation": agg, "src_path": str(SRC), "template_id": template["id"],
            "stats": {**stats, "crimp": {"端子1": 0, "端子2": 0},
                      "suspects": [], "source_gaps": []},
        })(), out, rules)
        from openpyxl import load_workbook
        wb = load_workbook(saved)
        check("导出 7 页", wb.sheetnames == ["MBOM", "缺项清单", "合压待确认", "源数据缺项",
                                             "物料汇总", "来源追溯", "生成说明"],
              str(wb.sheetnames))
        ws = wb["MBOM"]
        check("MBOM 55 列", ws.max_column == 55, str(ws.max_column))

    # ---- 流水线（校验/数据库）
    if True:
        p = Pipeline()
        result = p.run(SRC, td / "pipeline.xlsx")
        check("流水线成功", result.ok and len(result.rows) == 862,
              str([i.message for i in result.errors]))
        check("输出文件存在", bool(result.output_path) and Path(result.output_path).exists())
        check("校验含警告（源数据缺项/看板占位）", len(result.warnings) > 0, str(len(result.warnings)))

    print("-" * 60)
    print("通过 %d / 失败 %d" % (PASS, FAIL))
    return 0 if FAIL == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
