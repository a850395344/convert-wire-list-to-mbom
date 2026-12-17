# -*- coding: utf-8 -*-
"""EBOM 补全：从 EBOM 生产列补 MBOM 的端子、Jetty、雨塞、处理/绝缘工艺。

EBOM 模板约定：
- 只读取 A..W 列（列号 1..23），W 列之后（配置列等）全部忽略；
- 表头行自动在前 10 行内查找；
- 只使用「生产」列：Jetty No.(生产) / SPN(生产) / Supplier(生产)；
- 压接钉（BDS）端子 → 处理方式/处理方式Jetty码；
- 搭铁端不填处理方式；搭铁端子仍可补；
- 胶带/收缩管 → 绝缘方式/绝缘方式Jetty码；
- 找不到不猜，记录到 stats。
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from pathlib import Path

from openpyxl import load_workbook

from .rules import is_rl

NULL = "-"
MAX_COL = 23  # Excel W 列


class EbomError(Exception):
    """EBOM 读取/解析失败。"""


def _text(value) -> str:
    return str(value).strip() if value is not None else ""


def _norm(value) -> str:
    return _text(value).upper().replace(" ", "").replace("\u3000", "")


def _pick(row: dict, *names: str) -> str:
    for name in names:
        if name in row:
            return _text(row.get(name))
    return ""


@dataclass
class EbomMaps:
    path: str = ""
    rows: int = 0
    terminal_by_point: dict[str, dict] = field(default_factory=dict)
    terminal_by_pair: dict[tuple[str, str], dict] = field(default_factory=dict)
    seal_by_pair: dict[tuple[str, str], dict] = field(default_factory=dict)
    process_by_point: dict[str, dict] = field(default_factory=dict)

    def summary(self) -> str:
        return "EBOM %d 行 · 端子点 %d · 防水塞 %d · 工艺点 %d" % (
            self.rows, len(self.terminal_by_point), len(self.seal_by_pair),
            len(self.process_by_point))


def load_ebom(path: str | Path) -> EbomMaps:
    p = Path(path)
    if not p.exists():
        raise EbomError("EBOM 文件不存在：%s" % p)
    if p.suffix.lower() == ".xls":
        raise EbomError("EBOM 请另存为 .xlsx 后再上传。")
    try:
        wb = load_workbook(str(p), data_only=True, read_only=True)
    except Exception as e:
        raise EbomError("EBOM 打开失败：%s\n%s" % (p.name, e)) from e
    try:
        ws = wb.worksheets[0]
        # 只读 A..W；max_col 之后不进入内存映射
        head_rows = list(ws.iter_rows(min_row=1, max_row=10, max_col=MAX_COL,
                                      values_only=True))
        header = None
        for row in head_rows:
            vals = [_text(v) for v in row]
            if any("材料名称" in v and "Part Name" in v for v in vals) and \
               any("图纸号" in v and "Drawing ID" in v for v in vals):
                header = vals
                break
        if header is None:
            raise EbomError("EBOM 没找到表头：需要「材料名称/Part Name」「图纸号/Drawing ID」列，"
                            "且表头在前 10 行内。")

        def col(*needles: str) -> int:
            for i, name in enumerate(header):
                if all(n in name for n in needles):
                    return i
            return -1

        c_part = col("材料名称", "Part Name")
        c_draw = col("图纸号", "Drawing ID")
        c_jetty = col("捷翼号", "Jetty No.", "生产")
        c_spn = col("厂家号", "SPN", "生产")
        c_supplier = col("厂家", "Supplier", "生产")
        if min(c_part, c_draw, c_jetty, c_spn) < 0:
            raise EbomError("EBOM 缺少生产列：需要「捷翼号/Jetty No.(生产)」「厂家号/SPN(生产）」"
                            "和「材料名称/Part Name」「图纸号/Drawing ID」。")

        maps = EbomMaps(path=str(p))
        for row in ws.iter_rows(min_row=1, max_col=MAX_COL, values_only=True):
            if not any(v is not None and _text(v) for v in row):
                continue
            if _text(row[c_part]) == header[c_part] and _text(row[c_draw]) == header[c_draw]:
                continue
            draw = _norm(row[c_draw])
            if not draw or draw == "-":
                continue
            rec = {
                "draw": _text(row[c_draw]),
                "part": _text(row[c_part]),
                "jetty": _text(row[c_jetty]),
                "spn": _text(row[c_spn]),
                "supplier": _text(row[c_supplier]),
            }
            maps.rows += 1
            if rec["part"] == "端子":
                maps.terminal_by_point.setdefault(draw, rec)
                maps.terminal_by_pair[(draw, _norm(rec["spn"]))] = rec
                maps.terminal_by_pair[(draw, _norm(rec["jetty"]))] = rec
            elif rec["part"] == "防水塞":
                maps.seal_by_pair[(draw, _norm(rec["spn"]))] = rec
            elif rec["part"] in ("收缩管", "胶带"):
                maps.process_by_point.setdefault(draw, {
                    "part": rec["part"],
                    "kind": "shrink" if rec["part"] == "收缩管" else "tape",
                    "spn": rec["spn"],
                    "jetty": rec["jetty"],
                })
        return maps
    finally:
        wb.close()


def _is_point_end(row: dict, side: str, rules: dict) -> bool:
    """压接/搭铁端：孔位 R/L，或护套是 BDS/GB 点（需补端子）。"""
    if is_rl(row.get("孔位" + side), rules):
        return True
    point = _norm(row.get("护套" + side))
    return bool(point) and point.startswith(("GB", "BDS"))


def _is_press_point(row: dict, side: str, rules: dict | None = None) -> bool:
    """压接点端（EBOM 可补处理方式）：非搭铁的压接端，不再限定 BDS 前缀。

    压接点包括孔位 R/L 的端点以及 BDS 压接钉；SP/SC/SPAU 等非 BDS 点位同样适用。
    GB 开头的搭铁点不填处理方式。超声波焊接若 EBOM 无端子记录则自然保持 '-'。
    """
    point = _norm(row.get("护套" + side))
    if not point or point == "-" or point.startswith("GB"):
        return False
    return _is_point_end(row, side, rules or {})


def _is_press_point_code(point: str) -> bool:
    """焊点代号中的单个点位是否为可补处理方式的非搭铁压接点。"""
    pt = _norm(point)
    return bool(pt) and pt != "-" and not pt.startswith("GB")


def _bridge_weld_points(row: dict, sep: str) -> list[str]:
    """多焊点行返回按焊点代号顺序拆分的点位列表；单焊点/非过桥返回空。"""
    weld_raw = _text(row.get("焊点代号"))
    if weld_raw and weld_raw != NULL and sep in weld_raw:
        pts = [_norm(p) for p in weld_raw.split(sep) if _norm(p)]
        if len(pts) > 1:
            return pts
    if all(_is_press_point(row, s) for s in ("1", "2")):
        return [_norm(row.get("护套1")), _norm(row.get("护套2"))]
    return []


def _join_ebom_field(items: list[dict | None], key: str, sep: str) -> str:
    """按焊点顺序拼接多个 EBOM 字段值；缺失侧保留 '-' 占位。"""
    return sep.join((item[key] or NULL) if item else NULL for item in items)


def _unique_terminal(maps: EbomMaps, term: str):
    if not term:
        return None
    hits = [v for (_point, key), v in maps.terminal_by_pair.items()
            if key == _norm(term)]
    uniq = {(_norm(h["spn"]), _norm(h["jetty"])) for h in hits}
    return hits[0] if len(uniq) == 1 else None


def enrich_rows(rows: list[dict], rules: dict, maps: EbomMaps) -> dict:
    stats = {
        "压接端端子已填": 0,
        "压接端端子缺失": 0,
        "连接器端子Jetty已填": 0,
        "连接器端子Jetty缺失": 0,
        "雨塞Jetty已填": 0,
        "雨塞Jetty缺失": 0,
        "处理方式已填": 0,
        "处理方式缺失": 0,
        "绝缘方式已填": 0,
        "绝缘方式缺失": 0,
        "工艺冲突": [],
        "缺失端子点": {},
        "缺失连接器端子": [],
        "缺失雨塞": [],
    }
    for row in rows:
        # 端子 / 雨塞
        for side in ("1", "2"):
            point = _norm(row.get("护套" + side))
            term = _text(row.get("端子" + side))
            jetty = _text(row.get("端子" + side + "Jetty码"))
            if _is_point_end(row, side, rules):
                t = maps.terminal_by_point.get(point)
                if t:
                    row["端子" + side] = t["spn"] or NULL
                    row["端子" + side + "Jetty码"] = t["jetty"] or NULL
                    row["_ebom_terminal" + side] = True
                    stats["压接端端子已填"] += 1
                else:
                    stats["压接端端子缺失"] += 1
                    stats["缺失端子点"].setdefault(_text(row.get("护套" + side)),
                                                   set()).add(row.get("_src"))
            elif term and term != NULL:
                t = maps.terminal_by_pair.get((point, _norm(term))) or _unique_terminal(maps, term)
                if t and jetty in ("", NULL):
                    row["端子" + side + "Jetty码"] = t["jetty"] or NULL
                    row["_ebom_terminal_jetty" + side] = True
                    stats["连接器端子Jetty已填"] += 1
                elif not t:
                    stats["连接器端子Jetty缺失"] += 1
                    stats["缺失连接器端子"].append({
                        "回路号": row.get("图纸号"), "源表行": row.get("_src"),
                        "护套": row.get("护套" + side), "端子": term,
                    })
            seal = _text(row.get("雨塞" + side))
            seal_jetty = _text(row.get("雨塞" + side + "Jetty码"))
            if seal and seal != NULL and seal_jetty in ("", NULL):
                s = maps.seal_by_pair.get((point, _norm(seal)))
                if s:
                    row["雨塞" + side + "Jetty码"] = s["jetty"] or NULL
                    stats["雨塞Jetty已填"] += 1
                else:
                    stats["雨塞Jetty缺失"] += 1
                    stats["缺失雨塞"].append({
                        "回路号": row.get("图纸号"), "源表行": row.get("_src"),
                        "护套": row.get("护套" + side), "雨塞": seal,
                    })

        sep = str(rules.get("weld", {}).get("bridge_separator", "&"))
        bridge_points = _bridge_weld_points(row, sep)
        if bridge_points:
            # 多焊点过桥线（BDS/SP/SC/SPAU…均可）：按焊点顺序用 & 全量拼接，同值也不去重。
            # 任一点 EBOM 无端子记录（如超声波焊接）用 '-' 占位；GB 搭铁点不参与处理方式。
            press_items = [
                maps.terminal_by_point.get(pt) if _is_press_point_code(pt) else None
                for pt in bridge_points
            ]
            if any(press_items):
                row["处理方式"] = _join_ebom_field(press_items, "spn", sep)
                row["处理方式Jetty码"] = _join_ebom_field(press_items, "jetty", sep)
                stats["处理方式已填"] += 1
            elif any(_is_press_point_code(pt) for pt in bridge_points) or any(
                _is_press_point(row, s, rules) for s in ("1", "2")
            ):
                stats["处理方式缺失"] += 1

            proc_items = [maps.process_by_point.get(pt) for pt in bridge_points]
            if any(proc_items):
                row["绝缘方式"] = _join_ebom_field(proc_items, "spn", sep)
                row["绝缘方式Jetty码"] = _join_ebom_field(proc_items, "jetty", sep)
                stats["绝缘方式已填"] += 1
            elif any(_is_point_end(row, s, rules) for s in ("1", "2")):
                stats["绝缘方式缺失"] += 1
            continue

        # 处理方式：所有非搭铁压接点（孔位 R/L 或 BDS 等），只要 EBOM terminal_by_point 有记录
        point_terms = []
        point_procs = []
        for side in ("1", "2"):
            if not _is_point_end(row, side, rules):
                continue
            point = _norm(row.get("护套" + side))
            t = maps.terminal_by_point.get(point)
            if t:
                point_terms.append((side, point, t))
            p = maps.process_by_point.get(point)
            if p:
                point_procs.append((side, point, p))

        press_terms = [x for x in point_terms if _is_press_point(row, x[0], rules)]
        if press_terms:
            _side, _point, t = press_terms[0]
            row["处理方式"] = t["spn"] or NULL
            row["处理方式Jetty码"] = t["jetty"] or NULL
            stats["处理方式已填"] += 1
        elif any(_is_press_point(row, s, rules) for s in ("1", "2")):
            stats["处理方式缺失"] += 1

        # 绝缘方式：胶带/收缩管的 SPN(生产) 和 Jetty No.(生产)
        if point_procs:
            shrink = [p for p in point_procs if p[2]["kind"] == "shrink"]
            _side, _point, p = shrink[0] if shrink else point_procs[0]
            row["绝缘方式"] = p["spn"] or NULL
            row["绝缘方式Jetty码"] = p["jetty"] or NULL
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
        elif any(_is_point_end(row, s, rules) for s in ("1", "2")):
            stats["绝缘方式缺失"] += 1
    return stats
