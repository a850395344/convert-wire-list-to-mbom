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
import re

from .models import WireRecord
from .rules import (cfg_text, classify_material, color_cn, gauge_txt, is_rl,
                    category, cfg_weight, grouped_categories, pat_sub,
                    weld_categories, note_weld_code)
from .ground import apply_ground_grouping

NULL = "-"


def _tw_sort_key(tw) -> tuple:
    """绞合线自然排序：TW055 < TW102 < TW3504；没有绞合线的排后面。"""
    text = str(tw or "").strip().upper()
    if not text:
        return (1, "", 0, "")
    m = re.match(r"([A-Z]*)[-_ ]?(\d+)", text)
    if m:
        return (0, m.group(1), int(m.group(2)), text)
    return (0, text, 0, text)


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
def _shield_press_map(records, rules: dict, points=None) -> dict[str, str]:
    """屏蔽层引线连到的压接点 -> 屏蔽 MC。

    屏蔽层引线像一座桥：它自己的焊点 BDS010&BDS012 两端，
    对应的压接线也应并入同一个屏蔽组，而不是各按焊点单独成组。
    """
    out: dict[str, str] = {}
    for rec in records:
        f = rec.fields
        mat = classify_material(f, rules, rec.left_weld or rec.right_weld)
        if category(mat, rules) != "屏蔽层引线":
            continue
        mc = str(f.get("绞合线") or "").strip()
        if not mc:
            continue
        code, _d = weld_of(rec, rules, points)
        if code in ("", NULL):
            continue
        for part in str(code).split("&"):
            part = part.strip().upper()
            if part and part not in (NULL, ""):
                out.setdefault(part, mc)
    return out


def group_key(row: dict, rules: dict) -> tuple | None:
    """组键：优先用双绞/过桥预分组结果。"""
    override = row.get("_grp_key")
    if override is not None:
        return override
    cat = category(row["材料名称"], rules)
    if cat not in grouped_categories(rules):
        return None
    # 屏蔽层引线连到的压接点：连同该压接点上的压接线一起并入屏蔽组
    if cat not in ("屏蔽线", "屏蔽层引线") and row.get("_shield_mc"):
        return ("屏蔽层引线", str(row["_shield_mc"]))
    # 屏蔽线/屏蔽层引线先按 MC 强制归组：屏蔽层过桥线也必须和同 MC 的屏蔽线合并，
    # 不能因为焊点代号含 & 就单独成组。
    if cat in ("屏蔽线", "屏蔽层引线"):
        return (cat, row.get("_shield_mc") or row.get("_tw") or row.get("备注") or NULL)
    w = str(row.get("焊点代号", "") or "")
    if cat in weld_categories(rules) and w not in ("", NULL):
        if row.get("_bridge"):
            return (cat, "过桥：" + w, str(row.get("_grp_pat") or row["_pat"]))
        return (cat, w, row.get("_grp_pat") or row["_pat"])
    if cat == "天线":
        return (cat, row.get("备注") or NULL)
    if cat == "双绞压接线":
        # 没有焊点的双绞线（两端都是连接器）：按材料名称（同一对） × 配置组
        return (cat, str(row.get("材料名称") or NULL),
                str(row.get("_grp_pat") or row["_pat"]))
    return (cat, row.get("客户号") or NULL)


# ---------------------------------------------------------------- 双绞/过桥分组
def apply_config_grouping(rows: list[dict], records, variants, rules: dict) -> list[dict]:
    """按最终确认规则分组：

    1. 大组：双绞压接线按「同压接点（孔位 R/L 的标号）+ 同绞合线（TW）」连通；
    2. 大组内按 12 个配置列筛：每列取实际有 X 的回路号集合；
    3. 回路号集合完全相同的配置合并成一个组；
    4. 同一回路号可在多个组里重复；每段只保留该组配置的 X；
    5. 过桥线就是大组里的普通一行，不拆、不单独成组。
    """
    # 记录级：材料分类、大组连通
    info = []
    for rec in records:
        f = rec.fields
        mat = classify_material(f, rules, bool(f.get("左标号") or f.get("右标号")))
        info.append({
            "rec": rec,
            "mat": mat,
            "cat": category(mat, rules),
            "pat": str(rec.pattern or ""),
            "no": str(f.get("回路号") or ""),
        })
    twin_idx = [i for i, x in enumerate(info) if x["cat"] == "双绞压接线"]
    if not twin_idx:
        return rows
    parent = list(range(len(info)))

    def find(x):
        while parent[x] != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x

    def union(a, b):
        ra, rb = find(a), find(b)
        if ra != rb:
            parent[rb] = ra

    by_sp = collections.defaultdict(list)
    by_tw = collections.defaultdict(list)
    for i in twin_idx:
        f = info[i]["rec"].fields
        for side in ("左", "右"):
            if str(f.get(side + "孔位", "")).strip().upper() in ("R", "L"):
                sp = str(f.get(side + "标号", "") or "").strip()
                if sp and sp != "-":
                    by_sp[sp].append(i)
        tw = str(f.get("绞合线", "") or "").strip()
        if tw:
            by_tw[tw].append(i)
    for idxs in list(by_sp.values()) + list(by_tw.values()):
        for j in idxs[1:]:
            union(idxs[0], j)

    comps = collections.defaultdict(list)
    for i in twin_idx:
        comps[find(i)].append(i)
    comp_id = {root: k + 1 for k, root in enumerate(sorted(comps))}

    # 每个大组：配置列 -> 回路号集合
    comp_groups = {}
    src_comp = {}
    for root, idxs in comps.items():
        cid = comp_id[root]
        sets = {}
        for i in idxs:
            src_comp[info[i]["rec"].src_row] = cid
            pat = info[i]["pat"]
            for j, ch in enumerate(pat):
                if ch == "1":
                    sets.setdefault(j, set()).add(info[i]["no"])
        # 相同回路号集合的配置合并
        by_sig = collections.defaultdict(list)
        for j, s in sets.items():
            by_sig[frozenset(s)].append(j)
        groups = []
        for sig, js in by_sig.items():
            groups.append((tuple(sorted(js)), sig))
        groups.sort(key=lambda x: x[0])
        comp_groups[cid] = groups

    # 行级：按大组 × 配置集合输出（允许重复）
    non_twin = [r for r in rows if category(r["材料名称"], rules) != "双绞压接线"]
    twin_rows = [r for r in rows if category(r["材料名称"], rules) == "双绞压接线"]

    # 双绞压接点上的单线/压接线：和双绞线一起压接，补进同一个大组。
    # 例：BDS904 / BDS905 上的 LD109-112 / LD120-123，必须和 TW3504 同组。
    twin_press: dict[int, set[str]] = collections.defaultdict(set)
    for r in twin_rows:
        cid = src_comp.get(r.get("_src"))
        if cid is None:
            continue
        for part in str(r.get("焊点代号") or "").split("&"):
            part = part.strip().upper()
            if part and part != NULL:
                twin_press[cid].add(part)
    assigned: dict[int, list[dict]] = collections.defaultdict(list)
    keep_non_twin: list[dict] = []
    for r in non_twin:
        codes = {p.strip().upper() for p in str(r.get("焊点代号") or "").split("&")
                 if p.strip() and p.strip() != NULL}
        hit = None
        for cid, pset in twin_press.items():
            if codes & pset:
                hit = cid
                break
        if hit is None:
            keep_non_twin.append(r)
        else:
            assigned[hit].append(r)
    non_twin = keep_non_twin

    comp_tw: dict[int, str] = {}
    for r in twin_rows:
        cid = src_comp.get(r.get("_src"))
        tw = str(r.get("_tw") or "")
        if cid is None or not tw:
            continue
        old = comp_tw.get(cid)
        if old is None or _tw_sort_key(tw) < _tw_sort_key(old):
            comp_tw[cid] = tw

    all_group_rows = list(twin_rows)
    for rs in assigned.values():
        all_group_rows.extend(rs)
    for uid, r in enumerate(all_group_rows):
        r["_row_uid"] = uid
    new_rows = []
    seen_src = set()
    for cid, groups in comp_groups.items():
        crows = [r for r in twin_rows if src_comp.get(r.get("_src")) == cid]
        crows += assigned.get(cid, [])
        if not variants:
            for r in crows:
                nr = dict(r)
                nr["_grp_key"] = ("双绞压接线", cid, ())
                nr["_grp_tw"] = comp_tw.get(cid, "")
                nr["_configs"] = ()
                nr["_variants"] = []
                uid = nr.get("_row_uid")
                if uid in seen_src:
                    nr["_dup"] = True
                else:
                    seen_src.add(uid)
                    nr["_dup"] = False
                new_rows.append(nr)
            continue
        for gi, (cfg_idx, _sig) in enumerate(groups):
            for r in crows:
                pat = str(r.get("_pat") or "")
                active = [j for j in cfg_idx if j < len(pat) and pat[j] == "1"]
                if not active:
                    continue
                nr = dict(r)
                nr["_grp_key"] = ("双绞压接线", cid, cfg_idx)
                nr["_grp_tw"] = comp_tw.get(cid, "")
                nr["_configs"] = cfg_idx
                nr["_variants"] = ["X" if j in active else NULL for j in range(len(variants))]
                # 同一根线只在第一次出现时计入物料汇总
                uid = nr.get("_row_uid")
                if uid in seen_src:
                    nr["_dup"] = True
                else:
                    seen_src.add(uid)
                    nr["_dup"] = False
                new_rows.append(nr)
    return non_twin + new_rows


def sort_rows(rows: list[dict], rules: dict) -> list[dict]:
    order = {m: i for i, m in enumerate(rules.get("material_order", []))}
    weld_cats = weld_categories(rules)

    def key(r):
        cat0 = category(r["材料名称"], rules)
        if r.get("_grp_key"):
            g = r["_grp_key"]
            gcat = str(g[0])
            gtw = str(r.get("_grp_tw") or "")
            rtw = str(r.get("_tw") or "")
            return (order.get(gcat, order.get(cat0, 99)), 0, _tw_sort_key(gtw), g,
                    _tw_sort_key(rtw), str(r.get("材料名称") or ""),
                    str(r.get("焊点代号") or ""), r["_src"])
        # 屏蔽层引线 + 它延伸到的压接线：同一屏蔽组连续排列
        if r.get("_shield_mc") or cat0 == "屏蔽层引线":
            g = group_key(r, rules)
            return (order.get("屏蔽层引线", 99), 0, g, str(r.get("_src", "")))
        # 双绞线（没有焊点、两端连接器）：按绞合线名称自然排序，同 TW 连续
        if cat0 == "双绞线":
            tw = str(r.get("_tw") or r.get("备注") or "")
            cfg = cfg_text(r)
            return (order.get(cat0, 99), 0, _tw_sort_key(tw),
                    (cfg_weight(cfg), cfg), r["_src"])
        w = str(r.get("焊点代号", "") or "")
        if cat0 in weld_cats and w not in ("", NULL):
            gp = str(r.get("_grp_pat") or r["_pat"])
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
    shield_press = _shield_press_map(records, rules, points)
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
        shield_mc = ""
        for part in str(weld).split("&"):
            part = part.strip().upper()
            if part in shield_press:
                shield_mc = shield_press[part]
                break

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
            "_shield_mc": shield_mc,
            "_src": rec.src_row,
            "_pat": rec.pattern,
            "_cfg": f.get("_cfg", ""),
            "_left": rec.left_weld,
            "_right": rec.right_weld,
            "_variants": ["X" if ch == "1" else NULL for ch in rec.pattern],
        }
        if shield_mc and category(mat, rules) not in ("屏蔽线", "屏蔽层引线"):
            row["材料名称"] = "屏蔽层引线"
        out.append(row)

    out = expand_weld_rows(out, rules)
    out = apply_config_grouping(out, records, variants, rules)
    out = apply_ground_grouping(out, records, variants, rules, points)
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
