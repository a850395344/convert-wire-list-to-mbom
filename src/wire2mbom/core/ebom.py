# -*- coding: utf-8 -*-
"""EBOM 补全：从 EBOM 生产列补 MBOM 的导线客户号/Jetty、端子、雨塞、处理/绝缘工艺。

EBOM 模板约定：
- 支持 A 型（横向配置矩阵，含「配置」及右侧配置列）与 B 型（纵向模块堆叠）两种格式；
- 表头行自动在前 15 行内查找（兼容中英文双语表头及纯中文表头）；
- 只使用「生产」列：Jetty No.(生产) / SPN(生产) / Supplier(生产)；
- 电线 / 屏蔽线 / 总成 → 补 客户号（若原空）与 客户号Jetty码；
- 压接钉 / 非搭铁压接点端子 → 处理方式 / 处理方式Jetty码；
- 搭铁端不填处理方式；搭铁端子仍可补；
- 胶带 / 收缩管 → 绝缘方式 / 绝缘方式Jetty码；
- 找不到不猜，记录到 stats。
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from pathlib import Path

from openpyxl import load_workbook

from .rules import is_rl

NULL = "-"
MAX_COL = 23  # 兼容旧约定：生产字段位于前 23 列内；A/B 型检测向右扫描全表头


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


def _split_circuits(raw: str) -> list[str]:
    parts = [p.strip() for p in re.split(r"[/,，、;；]+", _text(raw)) if p.strip()]
    return parts


@dataclass
class EbomMaps:
    path: str = ""
    sheet_name: str = ""
    format_type: str = "B"
    rows: int = 0
    terminal_by_point: dict[str, dict] = field(default_factory=dict)
    terminal_by_pair: dict[tuple[str, str], dict] = field(default_factory=dict)
    seal_by_pair: dict[tuple[str, str], dict] = field(default_factory=dict)
    process_by_point: dict[str, dict] = field(default_factory=dict)
    wire_by_circuit: dict[str, dict] = field(default_factory=dict)
    wire_by_spn: dict[str, dict] = field(default_factory=dict)
    wire_by_mc: dict[str, dict] = field(default_factory=dict)

    def summary(self) -> str:
        return "EBOM(%s型) %d 行 · 导线 %d · 端子点 %d · 防水塞 %d · 工艺点 %d" % (
            self.format_type, self.rows, len(self.wire_by_circuit),
            len(self.terminal_by_point), len(self.seal_by_pair),
            len(self.process_by_point))


def _signal_value(v) -> bool:
    if v is None or isinstance(v, bool):
        return False
    if isinstance(v, (int, float)):
        return float(v) > 0.0
    s = _text(v).upper()
    return s in ("X", "1", "√", "✓", "Y", "是", "●")


def _find_col(header: list[str], *needles: str, rightmost: bool = False) -> int:
    hit = -1
    for i, name in enumerate(header):
        if all(n in name for n in needles):
            hit = i
            if not rightmost:
                return hit
    return hit


def load_ebom(path: str | Path, sheet_name: str | None = None) -> EbomMaps:
    """读取 EBOM（自动识别 A/B 型生产列），返回导线、端子、雨塞与收缩管/胶带映射表。"""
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
        if sheet_name and sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
        else:
            ws = wb.worksheets[0]

        head_rows = list(ws.iter_rows(min_row=1, max_row=15, values_only=True))
        header = None
        hdr_row_idx = 0
        for idx, row in enumerate(head_rows, 1):
            vals = [_text(v) for v in row]
            has_part = any(("材料名称" in v or "Part Name" in v) for v in vals)
            has_draw = any(("图纸号" in v or "Drawing ID" in v) for v in vals)
            if has_part and has_draw:
                header = vals
                hdr_row_idx = idx
                break
        if header is None:
            raise EbomError("EBOM 没找到表头：需要「材料名称/Part Name」「图纸号/Drawing ID」列，"
                            "且表头在前 15 行内。")

        c_part = _find_col(header, "材料名称", "Part Name")
        if c_part < 0:
            c_part = _find_col(header, "材料名称")
        if c_part < 0:
            c_part = _find_col(header, "Part Name")

        c_draw = _find_col(header, "图纸号", "Drawing ID")
        if c_draw < 0:
            c_draw = _find_col(header, "图纸号")
        if c_draw < 0:
            c_draw = _find_col(header, "Drawing ID")

        c_jetty = _find_col(header, "捷翼号", "生产", rightmost=True)
        if c_jetty < 0:
            c_jetty = _find_col(header, "Jetty", "生产", rightmost=True)
        if c_jetty < 0:
            c_jetty = _find_col(header, "捷翼号", rightmost=True)

        c_spn = _find_col(header, "厂家号", "生产", rightmost=True)
        if c_spn < 0:
            c_spn = _find_col(header, "SPN", "生产", rightmost=True)
        if c_spn < 0:
            c_spn = _find_col(header, "厂家号", rightmost=True)

        c_supplier = _find_col(header, "厂家", "生产", rightmost=True)
        if c_supplier < 0:
            c_supplier = _find_col(header, "Supplier", "生产", rightmost=True)
        if c_supplier < 0:
            c_supplier = _find_col(header, "厂家", rightmost=True)

        c_cust = _find_col(header, "顾客号")
        if c_cust < 0:
            c_cust = _find_col(header, "Customer Part No")

        c_spec = _find_col(header, "规格")
        if c_spec < 0:
            c_spec = _find_col(header, "Spec")

        c_cfg = _find_col(header, "配置")

        if min(c_part, c_draw, c_jetty, c_spn) < 0:
            raise EbomError("EBOM 缺少生产列：需要「捷翼号/Jetty No.(生产)」「厂家号/SPN(生产）」"
                            "和「材料名称/Part Name」「图纸号/Drawing ID」。")

        maps = EbomMaps(path=str(p), sheet_name=ws.title)
        fmt_a = False
        wire_parts = {"电线", "导线", "WIRE", "屏蔽线", "SHIELD WIRE", "双绞线", "铝线", "总成", "ZC"}

        for row_idx, row in enumerate(ws.iter_rows(min_row=hdr_row_idx + 1, values_only=True), hdr_row_idx + 1):
            if not any(v is not None and _text(v) for v in row):
                continue

            # A 型格式检测：配置列右侧有非空配置表头且数据含 X/√/正数字
            if not fmt_a and c_cfg >= 0 and len(row) > c_cfg + 1:
                for ci in range(c_cfg + 1, min(len(header), len(row))):
                    if header[ci] and _signal_value(row[ci]):
                        fmt_a = True
                        break

            def cell(ci: int) -> str:
                return _text(row[ci]) if 0 <= ci < len(row) else ""

            part = cell(c_part)
            draw_raw = cell(c_draw)
            if part == header[c_part] and draw_raw == header[c_draw]:
                continue

            jetty = cell(c_jetty)
            spn = cell(c_spn)
            supplier = cell(c_supplier)
            cust = cell(c_cust)
            spec = cell(c_spec)
            draw = _norm(draw_raw)
            part_u = part.upper()

            if part_u in wire_parts and (jetty or spn or cust):
                maps.rows += 1
                cust_val = cust if cust and cust not in ("-", "/") else spn
                wrec = {
                    "part": part,
                    "draw": draw_raw,
                    "jetty": jetty,
                    "spn": spn,
                    "cust": cust_val or spn,
                    "spec": spec,
                }
                for tok in _split_circuits(draw_raw):
                    kn = _norm(tok)
                    if kn and kn != "-":
                        maps.wire_by_circuit.setdefault(kn, wrec)
                for code_val in (spn, cust):
                    sn = _norm(code_val)
                    if sn and sn not in ("-", "/"):
                        maps.wire_by_spn.setdefault(sn, wrec)
                if spec and ("屏蔽" in part or "SHIELD" in part_u):
                    mn = _norm(spec)
                    if mn and mn != "-":
                        maps.wire_by_mc.setdefault(mn, wrec)
                continue

            if not draw or draw == "-":
                continue
            rec = {
                "draw": draw_raw,
                "part": part,
                "jetty": jetty,
                "spn": spn,
                "supplier": supplier,
            }
            maps.rows += 1
            if part == "端子":
                maps.terminal_by_point.setdefault(draw, rec)
                maps.terminal_by_pair[(draw, _norm(spn))] = rec
                maps.terminal_by_pair[(draw, _norm(jetty))] = rec
            elif part == "防水塞":
                maps.seal_by_pair[(draw, _norm(spn))] = rec
            elif part in ("收缩管", "胶带"):
                maps.process_by_point.setdefault(draw, {
                    "part": part,
                    "kind": "shrink" if part == "收缩管" else "tape",
                    "spn": spn,
                    "jetty": jetty,
                })
        maps.format_type = "A" if fmt_a else "B"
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
    """压接点端（EBOM 可补处理方式）：非搭铁的压接端，不再限定 BDS 前缀。"""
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
    """按 EBOM 映射就地补全客户号/Jetty、端子/雨塞与处理/绝缘方式，返回统计字典。"""
    stats = {
        "客户号已填": 0,
        "客户号Jetty已填": 0,
        "客户号Jetty缺失": 0,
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
        # 导线客户号与客户号Jetty码（按 回路号 -> 客户号 -> 屏蔽MC 匹配 EBOM 电线/屏蔽线/总成）
        circ_key = _norm(row.get("图纸号"))
        cust_val = _text(row.get("客户号"))
        cust_key = _norm(cust_val)
        mc_key = _norm(row.get("_shield_mc"))
        w = (
            maps.wire_by_circuit.get(circ_key)
            or (maps.wire_by_spn.get(cust_key) if cust_key and cust_key != NULL else None)
            or (maps.wire_by_mc.get(mc_key) if mc_key and mc_key != NULL else None)
        )
        if w:
            if cust_val in ("", NULL):
                fill_cust = w.get("cust") or w.get("spn") or ""
                if fill_cust:
                    row["客户号"] = fill_cust
                    stats["客户号已填"] += 1
            if _text(row.get("客户号Jetty码")) in ("", NULL):
                if w.get("jetty"):
                    row["客户号Jetty码"] = w["jetty"]
                    stats["客户号Jetty已填"] += 1
                else:
                    stats["客户号Jetty缺失"] += 1
        elif maps.wire_by_circuit or maps.wire_by_spn:
            if _text(row.get("客户号Jetty码")) in ("", NULL):
                stats["客户号Jetty缺失"] += 1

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
            _side, _point, p = point_procs[0]
            row["绝缘方式"] = p["spn"] or NULL
            row["绝缘方式Jetty码"] = p["jetty"] or NULL
            stats["绝缘方式已填"] += 1
        elif any(_is_point_end(row, s, rules) for s in ("1", "2")):
            stats["绝缘方式缺失"] += 1
    return stats


def _make_aux_row(template_row: dict, mat_name: str, draw: str, spn: str, jetty: str,
                  w3: str, w2: str, w1: str, variants: list[str], grp_key) -> dict:
    return {
        "车型": template_row.get("车型", NULL) or NULL,
        "版本": template_row.get("版本", NULL) or NULL,
        "线束图纸号": template_row.get("线束图纸号", NULL) or NULL,
        "图纸日期": template_row.get("图纸日期", NULL) or NULL,
        "线束型号": template_row.get("线束型号", NULL) or NULL,
        "线束型号Jetty码": template_row.get("线束型号Jetty码", NULL) or NULL,
        "看板号4": NULL,
        "看板号3": w3 or NULL,
        "看板号2": w2 or NULL,
        "看板号1": w1 or NULL,
        "材料名称": mat_name,
        "图纸号": draw or NULL,
        "客户号": spn or NULL,
        "客户号Jetty码": jetty or NULL,
        "规格": NULL,
        "颜色": NULL,
        "下料长度_绞合前": NULL,
        "下料长度_绞合后": NULL,
        "用量": "1",
        "单位": "pcs",
        "端子1": NULL, "端子1Jetty码": NULL, "雨塞1": NULL, "雨塞1Jetty码": NULL, "压接类型1": NULL,
        "端子2": NULL, "端子2Jetty码": NULL, "雨塞2": NULL, "雨塞2Jetty码": NULL, "压接类型2": NULL,
        "焊点代号": NULL, "焊点方向": NULL,
        "处理方式": NULL, "处理方式Jetty码": NULL,
        "绝缘方式": NULL, "绝缘方式Jetty码": NULL,
        "护套1": NULL, "孔位1": NULL, "护套2": NULL, "孔位2": NULL,
        "送料工序": NULL, "lose率": NULL, "备注": NULL,
        "_is_aux": True,
        "_dup": True,
        "_src": "",
        "_grp_key": grp_key,
        "_variants": list(variants),
    }


def _union_variants(touch_rows: list[dict]) -> list[str]:
    n = max((len(r.get("_variants") or []) for r in touch_rows), default=0)
    if n <= 0:
        return []
    out = [NULL] * n
    for r in touch_rows:
        vs = r.get("_variants") or []
        for i in range(min(n, len(vs))):
            if str(vs[i]).strip().upper() == "X":
                out[i] = "X"
    return out


def _single_val_or_null(vals: list[str]) -> str:
    uniq = {v for v in vals if v and v != NULL}
    return next(iter(uniq)) if len(uniq) == 1 else NULL


def _weld_parts_row(row: dict, sep: str) -> list[str]:
    raw = _text(row.get("焊点代号"))
    if not raw or raw == NULL:
        return []
    out: list[str] = []
    for p in raw.split(sep):
        n = _norm(p)
        if n and n != NULL and n not in out:
            out.append(n)
    return out


def insert_aux_rows(rows: list[dict], rules: dict, maps: EbomMaps | None,
                    points=None) -> tuple[list[dict], int]:
    """按分组插入 EBOM 辅料独立行（端子 / 收缩管 / 胶带）。

    - 仅在 EBOM 实际存在对应记录时生成：压接点用收缩管就只出「收缩管」，用胶带就只出「胶带」，不出现未用物料；
    - 涉及多个压接点（过桥/多焊点组/双绞压接大组）时，组内每个压接点各自独立成行（按点位去重）；
    - 非焊点端点（如搭铁/大线径端）只按 EBOM process_by_point 补「收缩管」或「胶带」，不重复出「端子」。
    """
    if maps is None or not rows:
        return list(rows), 0
    if not maps.terminal_by_point and not maps.process_by_point:
        return list(rows), 0

    from .transform import group_key

    sep = str((rules.get("weld", {}) or {}).get("bridge_separator", "&"))
    ground_codes = {_norm(x) for x in (getattr(points, "ground_codes", ()) or ())}

    out: list[dict] = []
    aux_count = 0
    i = 0
    n = len(rows)

    while i < n:
        r0 = rows[i]
        g = group_key(r0, rules)
        if g is None:
            out.append(r0)
            # 无分组单线：若端点在 EBOM 有收缩管/胶带记录，紧跟其后输出
            seen_ep: set[str] = set()
            for side in ("1", "2"):
                if is_rl(r0.get("孔位" + side), rules):
                    continue
                lab = _norm(r0.get("护套" + side))
                if not lab or lab == NULL or lab in seen_ep:
                    continue
                seen_ep.add(lab)
                proc = maps.process_by_point.get(lab)
                if proc:
                    w2 = _text(r0.get("看板号2")) or NULL
                    w1 = NULL if w2 != NULL else (_text(r0.get("看板号1")) or NULL)
                    out.append(_make_aux_row(
                        r0, proc["part"], _text(r0.get("护套" + side)) or lab,
                        _text(proc.get("spn")), _text(proc.get("jetty")),
                        NULL, w2, w1, list(r0.get("_variants") or []), None
                    ))
                    aux_count += 1
            i += 1
            continue

        j = i + 1
        while j < n and group_key(rows[j], rules) == g:
            j += 1
        block = rows[i:j]
        out.extend(block)

        w3_block = _single_val_or_null([_text(r.get("看板号3")) for r in block])
        w2_block = _single_val_or_null([_text(r.get("看板号2")) for r in block])

        # 1) 收集组内所有非搭铁焊点（按首次出现顺序）
        weld_pts: list[str] = []
        weld_raw_label: dict[str, str] = {}
        weld_touch: dict[str, list[dict]] = {}
        for r in block:
            raw_w = _text(r.get("焊点代号"))
            if not raw_w or raw_w == NULL:
                continue
            for part_raw in raw_w.split(sep):
                pt = _norm(part_raw)
                if not pt or pt == NULL or pt.startswith("GB") or pt in ground_codes:
                    continue
                if pt not in weld_touch:
                    weld_pts.append(pt)
                    weld_raw_label[pt] = _text(part_raw) or pt
                    weld_touch[pt] = []
                weld_touch[pt].append(r)

        term_rows: list[dict] = []
        proc_rows: list[dict] = []

        for pt in weld_pts:
            t_rows = weld_touch[pt]
            if w3_block == NULL:
                w2_pt = w2_block
            else:
                single_non_tw = [
                    r for r in t_rows
                    if not _text(r.get("_tw")) and _weld_parts_row(r, sep) == [pt]
                ]
                if single_non_tw:
                    w2_vals = {_text(r.get("看板号2")) or NULL for r in single_non_tw}
                    w2_pt = next(iter(w2_vals)) if len(w2_vals) == 1 and next(iter(w2_vals)) != NULL else NULL
                else:
                    w2_pt = NULL
            vars_pt = _union_variants(t_rows)
            disp_pt = weld_raw_label[pt]
            term = maps.terminal_by_point.get(pt)
            if term:
                term_rows.append(_make_aux_row(
                    block[0], "端子", _text(term.get("draw")) or disp_pt,
                    _text(term.get("spn")), _text(term.get("jetty")),
                    w3_block, w2_pt, NULL, vars_pt, g
                ))
            proc = maps.process_by_point.get(pt)
            if proc:
                proc_rows.append(_make_aux_row(
                    block[0], proc["part"], disp_pt,
                    _text(proc.get("spn")), _text(proc.get("jetty")),
                    w3_block, w2_pt, NULL, vars_pt, g
                ))

        # 2) 收集组内非焊点端点（如搭铁点 G204 / 大线径端）：仅补收缩管或胶带
        weld_set = set(weld_pts)
        end_pts: list[str] = []
        end_raw_label: dict[str, str] = {}
        end_touch: dict[str, list[dict]] = {}
        for r in block:
            for side in ("1", "2"):
                if is_rl(r.get("孔位" + side), rules):
                    continue
                raw_lab = _text(r.get("护套" + side))
                lab = _norm(raw_lab)
                if not lab or lab == NULL or lab in weld_set:
                    continue
                if lab not in end_touch:
                    end_pts.append(lab)
                    end_raw_label[lab] = raw_lab
                    end_touch[lab] = []
                end_touch[lab].append(r)

        for lab in end_pts:
            proc = maps.process_by_point.get(lab)
            if not proc:
                continue
            t_rows = end_touch[lab]
            if w3_block == NULL:
                w2_ep = w2_block
            else:
                w2_vals = {_text(r.get("看板号2")) or NULL for r in t_rows}
                w2_ep = next(iter(w2_vals)) if len(w2_vals) == 1 and next(iter(w2_vals)) != NULL else NULL
            vars_ep = _union_variants(t_rows)
            proc_rows.append(_make_aux_row(
                block[0], proc["part"], end_raw_label[lab],
                _text(proc.get("spn")), _text(proc.get("jetty")),
                w3_block, w2_ep, NULL, vars_ep, g
            ))

        out.extend(term_rows)
        out.extend(proc_rows)
        aux_count += len(term_rows) + len(proc_rows)
        i = j

    return out, aux_count
