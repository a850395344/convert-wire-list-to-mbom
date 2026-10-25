# -*- coding: utf-8 -*-
"""核心转换：线表记录 → MBOM 行（分组、配置组展开、排序、合压）。

算法（与已人工确认的 V1.1 口径一致）：
  1. 材料名称按 business_rules.material_rules 归类；
  2. 焊点类（压接线/双绞压接线/屏蔽层引线）先按焊点成块，块内按「配置组 = 变体组合」拆开；
     通用线（全变体）复制到每个配置组；覆盖不到的变体立剩余变体组；
  3. 过桥线（焊点代号含 &）单独成组，排在首焊点各组之后；
  4. 双绞线/单线连续段；屏蔽线按 MC；天线按备注总成；气囊/铝线按客户号；
  5. 组内按「配置」列排序（ALL 优先、同配置相邻），组间空行由导出器处理。
"""
from __future__ import annotations

import collections

from .models import WireRecord
from .rules import (cfg_text, classify_material, color_cn, gauge_txt, is_rl,
                    category, cfg_weight, grouped_categories, pat_sub,
                    weld_categories, note_weld_code)

NULL = "-"


# ---------------------------------------------------------------- 焊点/过桥
def weld_of(rec: WireRecord, rules: dict, points=None) -> tuple[str, str]:
    """返回 (焊点代号, 焊点方向)。

    优先用源表孔位 R/L；备注焊点/点位表提供方向时用点位表；都没有则 '-'。
    """
    sep = str(rules.get("weld", {}).get("bridge_separator", "&"))
    codes, dirs = [], []
    if rec.left_weld:
        codes.append(rec.get("左标号") or NULL)
        dirs.append(str(rec.get("左孔位", "")).strip().upper())
    if rec.right_weld:
        codes.append(rec.get("右标号") or NULL)
        dirs.append(str(rec.get("右孔位", "")).strip().upper())
    if codes:
        return sep.join(codes), sep.join(dirs)
    code = rec.fields.get("_note_weld") or note_weld_code(rec.get("备注"), rules)
    if code:
        info = (points.weld.get(code.upper()) if points else None) or {}
        d = str(info.get("dir") or "").strip().upper()
        if d:
            return code, d
        # 孔位里若给了 R/L 就取；源表没给就保留 '-'，不臆造
        sides = [str(rec.fields.get(k, "") or "").strip().upper()
                 for k in ("左孔位", "右孔位")]
        dirs = [s for s in sides if s in ("R", "L")]
        return code, ("&".join(dirs) if dirs else NULL)
    # 点位表能识别压接点：左/右标号本身是压接点时，按压接处理
    if points is not None:
        for field_name in ("左标号", "右标号"):
            lab = str(rec.fields.get(field_name, "") or "").strip().upper()
            if lab and lab in points.weld:
                info = points.weld[lab]
                d = str(info.get("dir") or "").strip().upper()
                if not d:
                    d = "R" if field_name == "右标号" else "L"
                return lab, d
    return NULL, NULL


# ---------------------------------------------------------------- 配置组展开
def _expand_weld(rs: list[dict], rules: dict) -> list[dict]:
    """一个焊点：按配置组展开，通用线复制到每组，超集线立剩余变体组。"""
    n = len(rs[0]["_pat"])
    FULL, ZERO = "1" * n, "0" * n
    zero_rows = [r for r in rs if not r["_pat"] or r["_pat"] == ZERO]
    effective = {r["_pat"] for r in rs if r["_pat"] and r["_pat"] != ZERO}
    specific = {p for p in effective if p != FULL}
    minimal = {p for p in specific if not any(q != p and pat_sub(p, q) for q in specific)}

    if not minimal:  # 只有通用线/空标记线
        out = []
        for r in rs:
            nr = dict(r)
            nr["_grp_pat"] = r["_pat"] or FULL
            nr["_pat_zero"] = (not r["_pat"] or r["_pat"] == ZERO)
            out.append(nr)
        return out

    covered = ["0"] * n
    for gp in minimal:
        covered = ["1" if a == "1" or b == "1" else "0" for a, b in zip(covered, gp)]
    covered_s = "".join(covered)
    rem = None
    if covered_s != FULL:
        rem = "".join("0" if c == "1" else "1" for c in covered_s)

    def cover_union(wire_pat: str) -> str:
        cov = ["0"] * n
        for gp in minimal:
            if pat_sub(wire_pat, gp):
                cov = ["1" if a == "1" or b == "1" else "0" for a, b in zip(cov, gp)]
        return "".join(cov)

    groups: list[tuple[str, list[dict]]] = []
    full_rows = [r for r in rs if r["_pat"] == FULL]
    for gp in sorted(minimal):
        members = list(full_rows) + [r for r in rs
                                     if r["_pat"] and r["_pat"] not in (FULL,)
                                     and pat_sub(r["_pat"], gp)]
        if zero_rows:
            members = members + zero_rows
            zero_rows = []
        groups.append((gp, members))
    if rem and full_rows:
        groups.append((rem, list(full_rows)))
    leftover = collections.defaultdict(list)
    for r in rs:
        if not r["_pat"] or r["_pat"] in (ZERO, FULL):
            continue
        cu = cover_union(r["_pat"])
        if cu != r["_pat"]:
            rest = "".join("1" if a == "1" and b == "0" else "0" for a, b in zip(r["_pat"], cu))
            if rest.strip("0"):
                leftover[rest].append(r)
    for lp, lrs in sorted(leftover.items()):
        groups.append((lp, lrs))

    out = []
    seen = set()
    for gp, members in groups:
        for r in members:
            nr = dict(r)
            nr["_grp_pat"] = gp
            nr["_pat_zero"] = (not r["_pat"] or r["_pat"] == ZERO)
            nr["_pat"] = gp
            if not nr["_pat_zero"]:
                nr["_variants"] = ["X" if ch == "1" else NULL for ch in gp]
            out.append(nr)
            seen.add(id(r))
    for r in rs:  # 兜底：没进任何组的线单独成组
        if id(r) not in seen:
            nr = dict(r)
            nr["_grp_pat"] = r["_pat"] or FULL
            nr["_pat"] = nr["_grp_pat"]
            out.append(nr)
    return out


def expand_weld_rows(rows: list[dict], rules: dict) -> list[dict]:
    weld_cats = weld_categories(rules)
    others, weld_rows = [], []
    for r in rows:
        (weld_rows if category(r["材料名称"], rules) in weld_cats else others).append(r)
    by_weld = collections.defaultdict(list)
    bridge = []
    for r in weld_rows:
        w = str(r["焊点代号"])
        if w in ("", NULL):
            others.append(r)
        elif "&" in w:
            bridge.append(r)
        else:
            by_weld[w].append(r)
    expanded: list[dict] = []
    for _weld, rs in by_weld.items():
        expanded.extend(_expand_weld(rs, rules))
    for r in bridge:  # 过桥线：单独成组、不复制
        nr = dict(r)
        nr["_bridge"] = True
        expanded.append(nr)
    return others + expanded


# ---------------------------------------------------------------- 组键
def group_key(row: dict, rules: dict) -> tuple | None:
    """组键：焊点类=(类别,焊点,配置组)；过桥=(类别,'过桥：焊点',配置组)；其余按物料组。"""
    cat = category(row["材料名称"], rules)
    if cat not in grouped_categories(rules):
        return None
    w = str(row.get("焊点代号", "") or "")
    if cat in weld_categories(rules) and w not in ("", NULL):
        if cat == "双绞压接线":
            # 双绞压接线：材料名称区分哪两根线双绞；护套1/护套2 区分和谁压接；
            # 两者都相同后再按配置组拆开。
            return (cat, str(row.get("材料名称") or NULL),
                    str(row.get("护套1") or NULL), str(row.get("护套2") or NULL),
                    str(row.get("_grp_pat") or row["_pat"]))
        if row.get("_bridge"):
            return (cat, "过桥：" + w, str(row.get("_grp_pat") or row["_pat"]))
        return (cat, w, row.get("_grp_pat") or row["_pat"])
    if cat in ("屏蔽线", "屏蔽层引线"):
        return (cat, row.get("_tw") or row.get("备注") or NULL)
    if cat == "天线":
        return (cat, row.get("备注") or NULL)
    if cat == "双绞压接线":
        # 材料名称 × 护套1 × 护套2 → 再按配置组拆开
        return (cat, str(row.get("材料名称") or NULL),
                str(row.get("护套1") or NULL), str(row.get("护套2") or NULL),
                str(row.get("_grp_pat") or row["_pat"]))
    return (cat, row.get("客户号") or NULL)


def sort_rows(rows: list[dict], rules: dict) -> list[dict]:
    order = {m: i for i, m in enumerate(rules.get("material_order", []))}
    weld_cats = weld_categories(rules)

    def key(r):
        cat0 = category(r["材料名称"], rules)
        w = str(r.get("焊点代号", "") or "")
        if cat0 in weld_cats and w not in ("", NULL):
            gp = str(r.get("_grp_pat") or r["_pat"])
            if cat0 == "双绞压接线":
                # 与 group_key 保持一致：材料 → 护套1 → 护套2 → 配置组
                return (order.get(cat0, 99), str(r.get("材料名称") or NULL),
                        str(r.get("护套1") or NULL), str(r.get("护套2") or NULL),
                        gp, w, r["_src"])
            if r.get("_bridge"):
                return (order.get(cat0, 99), w.split("&")[0], 1, (-gp.count("1"), gp), r["_src"])
            return (order.get(cat0, 99), w, 0, (-gp.count("1"), gp), r["_src"])
        g = group_key(r, rules)
        if g is None:
            return (order.get(cat0, 99), "", 2, (0, ""), r["_src"])
        cfg = cfg_text(r)
        return (order.get(cat0, 99), g[1], 0, (cfg_weight(cfg), cfg), r["_src"])

    return sorted(rows, key=key)


# ---------------------------------------------------------------- 主转换
def build_rows(meta: dict, variants: list[str], records: list[WireRecord],
               rules: dict, points=None) -> tuple[list[dict], dict]:
    out: list[dict] = []
    for rec in records:
        f = rec.fields
        # 配置列 12 个都没有 X = 不选：不生成 MBOM 行（源表保持原样，不由工具补数据）
        if rec.pattern and set(rec.pattern) == {"0"}:
            continue
        has_weld = rec.left_weld or rec.right_weld
        mat = classify_material(f, rules, has_weld)
        tw = str(f.get("绞合线", "") or "")
        net = str(f.get("净长度", "") or "")
        try:
            net_num = float(net.replace(",", "")) if net else None
        except ValueError:
            net_num = None
        weld, wdir = weld_of(rec, rules, points)

        row = {
            "车型": meta.get("车型") or NULL,
            "版本": meta.get("版本") or NULL,
            "线束图纸号": meta.get("图纸号") or NULL,
            "图纸日期": meta.get("日期") or NULL,
            "线束型号": NULL,
            "线束型号Jetty码": NULL,
            "看板号4": NULL, "看板号3": NULL, "看板号2": NULL, "看板号1": NULL,
            "材料名称": mat,
            "图纸号": f.get("回路号") or NULL,
            "客户号": f.get("供应商零件号") or NULL,
            "客户号Jetty码": NULL,
            "规格": gauge_txt(f.get("线径"), rules),
            "颜色": color_cn(f.get("颜色"), rules),
            "下料长度_绞合前": NULL if tw else (net if net_num is not None else NULL),
            "下料长度_绞合后": net if net_num is not None else NULL,
            "用量": NULL,
            "单位": "mm",
            "端子1": f.get("左端子") or NULL,
            "端子1Jetty码": NULL,
            "雨塞1": f.get("左防水栓") or NULL,
            "雨塞1Jetty码": NULL,
            "压接类型1": NULL,
            "端子2": f.get("右端子") or NULL,
            "端子2Jetty码": NULL,
            "雨塞2": f.get("右防水栓") or NULL,
            "雨塞2Jetty码": NULL,
            "压接类型2": NULL,
            "焊点代号": weld,
            "焊点方向": wdir,
            "处理方式": NULL, "处理方式Jetty码": NULL,
            "绝缘方式": NULL, "绝缘方式Jetty码": NULL,
            "护套1": f.get("左标号") or NULL,
            "孔位1": f.get("左孔位") or NULL,
            "护套2": f.get("右标号") or NULL,
            "孔位2": f.get("右孔位") or NULL,
            "送料工序": NULL,
            "lose率": NULL,
            "备注": f.get("备注") or NULL,
            "_tw": tw,
            "_src": rec.src_row,
            "_pat": rec.pattern,
            "_cfg": f.get("_cfg", ""),
            "_left": rec.left_weld,
            "_right": rec.right_weld,
            "_variants": ["X" if ch == "1" else NULL for ch in rec.pattern],
        }
        out.append(row)

    out = expand_weld_rows(out, rules)
    out = sort_rows(out, rules)
    stats = compute_stats(out, rules)
    return out, stats


# ---------------------------------------------------------------- 合压端子
def apply_crimp(rows: list[dict], rules: dict | None = None) -> tuple[dict, list[dict]]:
    """合压端子：连接器端同 (护套,孔位,端子) 且配置相同 → 第一根写型号，其余 siehe。

    配置不同 → 可能是配置互斥替代线，列入「合压待确认」，不自动改写。
    """
    rules = rules or {}
    stats = {"端子1": 0, "端子2": 0}
    suspects: list[dict] = []
    for side, lab, cav, term, jt in (("1", "护套1", "孔位1", "端子1", "端子1Jetty码"),
                                     ("2", "护套2", "孔位2", "端子2", "端子2Jetty码")):
        groups = collections.defaultdict(list)
        for r in rows:
            if is_rl(r[cav], rules):
                continue
            if r[lab] in (NULL, "") or r[cav] in (NULL, "") or r[term] in (NULL, ""):
                continue
            groups[(r[lab], r[cav], r[term])].append(r)
        for key, rs in groups.items():
            seen, uniq = set(), []
            for r in rs:
                if r["图纸号"] in seen:
                    continue
                seen.add(r["图纸号"])
                uniq.append(r)
            rs = uniq
            if len(rs) < 2:
                continue
            cfgs = {str(r.get("_cfg", "")).strip() for r in rs}
            if len(cfgs) == 1:
                first = rs[0]["图纸号"]
                for r in rs[1:]:
                    r[term] = "siehe %s" % first
                    r[jt] = "siehe %s" % first
                    stats["端子" + side] += 1
            else:
                suspects.append({
                    "侧": "端子" + side,
                    "护套": key[0], "孔位": key[1], "端子": key[2],
                    "回路": "、".join(r["图纸号"] for r in rs),
                    "配置": " | ".join(str(r.get("_cfg", "")) or "(空)" for r in rs),
                    "行号": "、".join(str(r["_src"]) for r in rs),
                })
    return stats, suspects


# ---------------------------------------------------------------- 统计
def compute_stats(rows: list[dict], rules: dict) -> dict:
    cats = collections.Counter(category(r["材料名称"], rules) for r in rows)
    weld_rows = [r for r in rows if str(r["焊点代号"]) not in ("", NULL)]
    bridge_rows = [r for r in rows if "&" in str(r["焊点代号"])]
    groups = collections.defaultdict(set)
    for r in rows:
        g = group_key(r, rules)
        if g is not None:
            groups[g[0]].add(g)
    total_len = 0.0
    for r in rows:
        v = str(r.get("下料长度_绞合后", NULL))
        try:
            total_len += float(v)
        except ValueError:
            pass
    return {
        "行数": len(rows),
        "类别行数": dict(cats),
        "焊点行数": len(weld_rows),
        "过桥行数": len(bridge_rows),
        "组数": {k: len(v) for k, v in groups.items()},
        "总组数": sum(len(v) for v in groups.values()),
        "绞后长度合计": round(total_len, 1),
    }
