# -*- coding: utf-8 -*-
"""用 EBOM 补 MBOM 的端子 / Jetty / 雨塞 / 焊点工艺字段。

用法：
    python demo/ebom_fill_demo.py
    python demo/ebom_fill_demo.py --ebom <EBOM.xlsx> --src <回路表.xls> --out <输出.xlsx>

查找口径（生产列优先，不用图纸列）：
1. 压接/搭铁端（孔位=R/L）：
   - 用「护套1/2」= EBOM「图纸号/Drawing ID」找「端子」行；
   - 端子1/2 = 厂家号/SPN(生产)；端子1/2Jetty码 = 捷翼号/Jetty No.(生产)。
2. 连接器端已有端子型号：
   - 用（护套, 端子型号）匹配 EBOM「端子」行，只补 Jetty 码。
3. 雨塞：
   - 用（护套, 雨塞型号）匹配 EBOM「防水塞」行，补 Rain Jetty 码。
4. 焊点工艺（孔位=R/L）：
   - 用「护套」= EBOM「图纸号/Drawing ID」找「收缩管」或「胶带」行；
   - 处理方式 = 收缩管（防水）/ 胶带（防尘）；
   - 处理方式Jetty码 = Jetty No.(生产)；
   - 绝缘方式 = SPN(生产)；绝缘方式Jetty码 = Jetty No.(生产)。
5. 找不到的端子点只记录，不猜；同一行两个压接点工艺冲突时优先收缩管，并写入报告。
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from wire2mbom.config import loader  # noqa: E402
from wire2mbom.core.aggregate import aggregate  # noqa: E402
from wire2mbom.core.export import export_mbom  # noqa: E402
from wire2mbom.core.pipeline import Pipeline  # noqa: E402
from wire2mbom.core.rules import is_rl  # noqa: E402

DEFAULT_EBOM = Path(r"C:\Users\85039\Downloads\8320231FJ1_地板线束总成_EBOM-汇总.xlsx")
DEFAULT_SRC = Path(r"C:\Users\85039\Downloads\8320231FJ1_地板线束总成_回路表.xls")
DEFAULT_OUT = ROOT / "docs" / "demo" / "8320231FJ1_EBOM填充_MBOM模板_交付版.xlsx"
DEFAULT_REPORT = ROOT / "docs" / "demo" / "8320231FJ1_EBOM匹配报告_交付版.xlsx"


def _text(value) -> str:
    return str(value).strip() if value is not None else ""


def _norm(value) -> str:
    return _text(value).upper().replace(" ", "").replace("\u3000", "")


def _pick(row, *names):
    for name in names:
        if name in row and row[name] not in (None, ""):
            return row[name]
    return ""


def load_ebom(path: Path) -> dict:
    wb = openpyxl.load_workbook(str(path), data_only=True, read_only=True)
    ws = wb.worksheets[0]
    raw = list(ws.iter_rows(values_only=True))
    # 表头在第 3 行（1-based）
    header = [_text(x) for x in raw[2]]
    idx = {name: i for i, name in enumerate(header) if name}
    col = {
        "part": idx["材料名称/Part Name"],
        "draw": idx["图纸号/Drawing ID"],
        "jetty": idx["捷翼号/Jetty No.(生产)"],
        "spn": idx["厂家号/SPN(生产）"],
        "supplier": idx["厂家/Supplier(生产）"],
    }
    maps = {
        "terminal_by_point": {},      # point -> {spn, jetty}
        "terminal_by_pair": {},       # (point, spn/jetty) -> {...}
        "seal_by_pair": {},           # (point, spn/jetty) -> {...}
        "process_by_point": {},       # point -> {"kind","spn","jetty"}
    }
    rows = 0
    for row in raw[3:]:
        if not any(v is not None and _text(v) for v in row):
            continue
        rec = {"draw": _text(row[col["draw"]]), "part": _text(row[col["part"]]),
               "jetty": _text(row[col["jetty"]]), "spn": _text(row[col["spn"]]),
               "supplier": _text(row[col["supplier"]])}
        draw = _norm(rec["draw"])
        if not draw or draw == "-":
            continue
        rows += 1
        part = rec["part"]
        if part == "端子":
            maps["terminal_by_point"].setdefault(draw, rec)
            maps["terminal_by_pair"][(draw, _norm(rec["spn"]))] = rec
            maps["terminal_by_pair"][(draw, _norm(rec["jetty"]))] = rec
        elif part == "防水塞":
            maps["seal_by_pair"][(draw, _norm(rec["spn"]))] = rec
        elif part in ("收缩管", "胶带"):
            maps["process_by_point"].setdefault(
                draw, {"kind": "shrink" if part == "收缩管" else "tape",
                       "part": part, "spn": rec["spn"], "jetty": rec["jetty"]})
    wb.close()
    maps["_ebom_rows"] = rows
    return maps


def _unique_terminal(maps: dict, term: str):
    """连接器端子按 SPN 精确匹配；实在找不到且全局唯一才兜底。"""
    if not term:
        return None
    hits = [v for (_point, key), v in maps["terminal_by_pair"].items()
            if key == _norm(term)]
    uniq = {(_norm(h["spn"]), _norm(h["jetty"])) for h in hits}
    return hits[0] if len(uniq) == 1 else None


def enrich(result, maps: dict) -> dict:
    stats = {
        "压接端端子已填": 0,
        "压接端端子缺失": 0,
        "连接器端子Jetty已填": 0,
        "连接器端子Jetty缺失": 0,
        "雨塞Jetty已填": 0,
        "雨塞Jetty缺失": 0,
        "处理方式(压接端子)已填": 0,
        "处理方式(压接端子)缺失": 0,
        "绝缘方式已填": 0,
        "绝缘方式缺失": 0,
        "工艺冲突": [],
        "缺失端子点": {},
        "缺失连接器端子": [],
        "缺失雨塞": [],
    }
    rules = loader.load_rules()

    def is_point_end(row, side):
        """压接端/搭铁端：孔位 R/L，或护套是 GB/BDS 点且源端子为空。"""
        if is_rl(row.get("孔位" + side), rules):
            return True
        point = _norm(row.get("护套" + side))
        return bool(point) and point.startswith(("GB", "BDS"))

    def is_press_point(row, side):
        """压接钉端：BDS 压接点；GB 搭铁端不写处理方式。"""
        point = _norm(row.get("护套" + side))
        return point.startswith("BDS")

    for row in result.rows:
        # 1) 端子：压接/搭铁端从 EBOM 点行补；连接器端只补 Jetty
        for side in ("1", "2"):
            hole = row.get("孔位" + side)
            point = _norm(row.get("护套" + side))
            term = _text(row.get("端子" + side))
            jetty = _text(row.get("端子" + side + "Jetty码"))
            if is_point_end(row, side):
                t = maps["terminal_by_point"].get(point)
                if t:
                    row["端子" + side] = t["spn"] or "-"
                    row["端子" + side + "Jetty码"] = t["jetty"] or "-"
                    stats["压接端端子已填"] += 1
                else:
                    stats["压接端端子缺失"] += 1
                    key = _text(row.get("护套" + side))
                    stats["缺失端子点"].setdefault(key, set()).add(row.get("_src"))
            elif term and term != "-":
                t = maps["terminal_by_pair"].get((point, _norm(term))) or _unique_terminal(maps, term)
                if t and jetty in ("", "-"):
                    row["端子" + side + "Jetty码"] = t["jetty"] or "-"
                    stats["连接器端子Jetty已填"] += 1
                elif not t:
                    stats["连接器端子Jetty缺失"] += 1
                    stats["缺失连接器端子"].append({
                        "回路号": row.get("图纸号"), "源表行": row.get("_src"),
                        "护套": row.get("护套" + side), "端子": term,
                    })
            # 2) 雨塞
            seal = _text(row.get("雨塞" + side))
            seal_jetty = _text(row.get("雨塞" + side + "Jetty码"))
            if seal and seal != "-" and seal_jetty in ("", "-"):
                s = maps["seal_by_pair"].get((point, _norm(seal)))
                if s:
                    row["雨塞" + side + "Jetty码"] = s["jetty"] or "-"
                    stats["雨塞Jetty已填"] += 1
                else:
                    stats["雨塞Jetty缺失"] += 1
                    stats["缺失雨塞"].append({
                        "回路号": row.get("图纸号"), "源表行": row.get("_src"),
                        "护套": row.get("护套" + side), "雨塞": seal,
                    })

        # 3) 压接点处理方式 = 该压接点的 EBOM 端子；绝缘方式 = EBOM 收缩管/胶带
        point_terms = []
        point_procs = []
        for side in ("1", "2"):
            if not is_point_end(row, side):
                continue
            point = _norm(row.get("护套" + side))
            t = maps["terminal_by_point"].get(point)
            if t:
                point_terms.append((side, point, t))
            p = maps["process_by_point"].get(point)
            if p:
                point_procs.append((side, point, p))

        # 处理方式只给压接钉（BDS）端子，搭铁端不填
        press_terms = [x for x in point_terms if is_press_point(row, x[0])]
        if press_terms:
            _side, _point, t = press_terms[0]
            row["处理方式"] = t["spn"] or "-"
            row["处理方式Jetty码"] = t["jetty"] or "-"
            stats["处理方式(压接端子)已填"] += 1
        elif any(is_press_point(row, s) for s in ("1", "2")):
            stats["处理方式(压接端子)缺失"] += 1

        # 绝缘方式：胶带/收缩管行的 SPN(生产) 和 Jetty No.(生产)
        if point_procs:
            shrink = [p for p in point_procs if p[2]["kind"] == "shrink"]
            _side, _point, p = shrink[0] if shrink else point_procs[0]
            row["绝缘方式"] = p["spn"] or "-"
            row["绝缘方式Jetty码"] = p["jetty"] or "-"
            stats["绝缘方式已填"] += 1
            kinds = sorted({x[2]["kind"] for x in point_procs})
            if len(kinds) > 1:
                stats["工艺冲突"].append({
                    "回路号": row.get("图纸号"),
                    "源表行": row.get("_src"),
                    "压接点": "、".join(x[1] for x in point_procs),
                    "工艺": "、".join(kinds),
                    "采用": p["kind"],
                })
        else:
            if any(is_point_end(row, s) for s in ("1", "2")):
                stats["绝缘方式缺失"] += 1
    return stats


def write_report(path: Path, result, stats: dict, maps: dict):
    wb = Workbook()
    ws = wb.active
    ws.title = "匹配统计"
    head_fill = PatternFill("solid", fgColor="DBEAFE")
    head_font = Font(bold=True)
    ws.append(["项目", "数量/说明"])
    for c in ws[1]:
        c.fill = head_fill
        c.font = head_font
    rows = [
        ("EBOM 数据行", maps.get("_ebom_rows", 0)),
        ("压接端端子已填", stats["压接端端子已填"]),
        ("压接端端子缺失", stats["压接端端子缺失"]),
        ("连接器端子Jetty已填", stats["连接器端子Jetty已填"]),
        ("连接器端子Jetty缺失", stats["连接器端子Jetty缺失"]),
        ("雨塞Jetty已填", stats["雨塞Jetty已填"]),
        ("雨塞Jetty缺失", stats["雨塞Jetty缺失"]),
        ("处理方式(压接钉端子)已填", stats["处理方式(压接端子)已填"]),
        ("处理方式(压接钉端子)缺失", stats["处理方式(压接端子)缺失"]),
        ("绝缘方式(胶带/收缩管 SPN)已填", stats["绝缘方式已填"]),
        ("绝缘方式(胶带/收缩管 SPN)缺失", stats["绝缘方式缺失"]),
        ("工艺冲突行", len(stats["工艺冲突"])),
    ]
    for row in rows:
        ws.append(list(row))
    ws.column_dimensions["A"].width = 26
    ws.column_dimensions["B"].width = 70

    ws2 = wb.create_sheet("缺失端子点")
    ws2.append(["压接点", "源表行", "说明"])
    for c in ws2[1]:
        c.fill = head_fill
        c.font = head_font
    for point, srcs in sorted(stats["缺失端子点"].items()):
        ws2.append([point, "、".join(str(x) for x in sorted(srcs)), "EBOM 无对应「端子」行"])
    ws2.column_dimensions["A"].width = 18
    ws2.column_dimensions["B"].width = 24
    ws2.column_dimensions["C"].width = 45

    ws2b = wb.create_sheet("缺失连接器Jetty")
    ws2b.append(["回路号", "源表行", "护套", "端子"])
    for c in ws2b[1]:
        c.fill = head_fill
        c.font = head_font
    for item in stats["缺失连接器端子"]:
        ws2b.append([item["回路号"], item["源表行"], item["护套"], item["端子"]])
    for col, width in (("A", 16), ("B", 10), ("C", 18), ("D", 22)):
        ws2b.column_dimensions[col].width = width

    ws3 = wb.create_sheet("工艺冲突")
    ws3.append(["回路号", "源表行", "压接点", "EBOM工艺", "采用"])
    for c in ws3[1]:
        c.fill = head_fill
        c.font = head_font
    for item in stats["工艺冲突"]:
        ws3.append([item["回路号"], item["源表行"], item["压接点"],
                    item["工艺"], item["采用"]])
    for col, width in (("A", 16), ("B", 10), ("C", 28), ("D", 24), ("E", 12)):
        ws3.column_dimensions[col].width = width

    ws4 = wb.create_sheet("口径说明")
    notes = [
        ("生产列", "Jetty No.(生产) / SPN(生产)，不使用图纸列"),
        ("压接/搭铁端子", "护套1/2 → EBOM 图纸号，取「端子」行；端子=SPN，Jetty码=Jetty No."),
        ("连接器端子", "已有端子型号 → (护套, 端子) 匹配 EBOM「端子」行，只补 Jetty"),
        ("雨塞", "已有雨塞型号 → (护套, 雨塞) 匹配 EBOM「防水塞」行，补 Jetty"),
        ("处理方式", "仅压接钉 BDS 端 → EBOM「端子」行：SPN(生产)；搭铁不填"),
        ("处理方式Jetty码", "仅压接钉 BDS 端 → EBOM「端子」行：Jetty No.(生产)"),
        ("绝缘方式", "孔位=R/L 或搭铁端 → 护套 → EBOM「收缩管」/「胶带」：SPN(生产)"),
        ("绝缘方式Jetty码", "同上行 Jetty No.(生产)"),
        ("冲突", "同一行两个压接点工艺不同，优先收缩管；详见「工艺冲突」"),
    ]
    ws4.append(["项目", "口径"])
    for c in ws4[1]:
        c.fill = head_fill
        c.font = head_font
    for row in notes:
        ws4.append(list(row))
        ws4.cell(ws4.max_row, 2).alignment = Alignment(wrap_text=True, vertical="top")
    ws4.column_dimensions["A"].width = 22
    ws4.column_dimensions["B"].width = 95
    for row in ws4.iter_rows(min_row=2):
        row[1].alignment = Alignment(wrap_text=True, vertical="top")
    wb.save(path)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--ebom", default=str(DEFAULT_EBOM))
    ap.add_argument("--src", default=str(DEFAULT_SRC))
    ap.add_argument("--out", default=str(DEFAULT_OUT))
    ap.add_argument("--report", default=str(DEFAULT_REPORT))
    args = ap.parse_args()
    maps = load_ebom(Path(args.ebom))
    result = Pipeline().run(Path(args.src))
    stats = enrich(result, maps)
    result.aggregation = aggregate(result.rows, loader.load_rules())
    export_mbom(result, Path(args.out), loader.load_rules())
    write_report(Path(args.report), result, stats, maps)
    print("saved MBOM:", args.out)
    print("saved report:", args.report)
    print("stats:", {k: v for k, v in stats.items() if k not in ("工艺冲突", "缺失端子点", "缺失连接器端子", "缺失雨塞")})
    print("missing points:", {k: sorted(v) for k, v in stats["缺失端子点"].items()})


if __name__ == "__main__":
    main()
