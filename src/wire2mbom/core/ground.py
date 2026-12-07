# -*- coding: utf-8 -*-
"""搭铁连通大组：把「搭铁点 — 压接点」连成一个大组，再按配置拆分。

规则（已按样例确认）：
- 搭铁点、压接点都是端点，线是连接端点的边；
- 从搭铁点出发，把所有挂在它上面的压接点补齐；新压接点再补它的线；
- 只沿「搭铁—压接」扩张，压接—压接过桥保持原规则；
- 搭铁编号精确匹配；只认用户上传的点位表，不做 GB 前缀兜底；
- 只有编号完全相同才共用同一搭铁节点；不同编号只能通过共同压接点连通；
- 大组形成后，按 12 个配置列的回路号集合拆分。
"""
from __future__ import annotations

import collections
import re

from .rules import category, classify_material, is_rl, note_weld_code

NULL = "-"


def _norm(value) -> str:
    return str(value or "").strip()


def is_ground_label(label, rules: dict, points=None) -> bool:
    """搭铁编号只能来自用户上传的点位表；不做 GB 前缀兜底。"""
    lab = _norm(label).upper()
    if not lab or points is None:
        return False
    return lab in {str(x).upper() for x in points.ground_codes}


def _press_codes(rec, rules: dict, points=None) -> set[str]:
    f = rec.fields
    out: set[str] = set()
    for side in ("左", "右"):
        lab = _norm(f.get(side + "标号"))
        if not lab or lab == NULL:
            continue
        if is_ground_label(lab, rules, points):
            continue
        if is_rl(f.get(side + "孔位"), rules):
            out.add(lab.upper())
        elif points is not None and lab.upper() in {str(x).upper() for x in points.weld_codes}:
            out.add(lab.upper())
    note = _norm(f.get("_note_weld")) or note_weld_code(f.get("备注"), rules)
    if note:
        out.add(note.upper())
    return out


def _endpoints(rec, rules: dict, points=None) -> tuple[list[str], list[str]]:
    f = rec.fields
    grounds, presses = [], []
    for side in ("左", "右"):
        lab = _norm(f.get(side + "标号"))
        if not lab or lab == NULL:
            continue
        if is_ground_label(lab, rules, points):
            grounds.append(lab.upper())
    presses = sorted(_press_codes(rec, rules, points))
    return sorted(set(grounds)), presses


def build_components(records, rules: dict, points=None) -> tuple[dict, list[dict]]:
    """返回 (src -> 端点信息, 搭铁相关连通分量)。"""
    scope = set((rules.get("ground_grouping") or {}).get(
        "scope_categories") or ["单线", "压接线"])
    wires: dict[int, dict] = {}
    by_node: dict[tuple, set[int]] = collections.defaultdict(set)
    edges: dict[tuple, set[tuple]] = collections.defaultdict(set)

    for rec in records:
        # 12 个配置全 0：未选中，不参与连通
        if rec.pattern and set(rec.pattern) == {"0"}:
            continue
        mat = classify_material(rec.fields, rules, rec.left_weld or rec.right_weld)
        if category(mat, rules) not in scope:
            continue
        grounds, presses = _endpoints(rec, rules, points)
        node_grounds = sorted(set(grounds))
        nodes = [("G", g) for g in node_grounds] + [("P", p) for p in presses]
        if not nodes:
            continue
        wires[rec.src_row] = {"rec": rec, "grounds": grounds, "presses": presses,
                              "nodes": nodes}
        for n in nodes:
            by_node[n].add(rec.src_row)
        # 搭铁—压接、搭铁—搭铁连通
        for g in node_grounds:
            for p in presses:
                edges[("G", g)].add(("P", p))
                edges[("P", p)].add(("G", g))
        for i in range(1, len(node_grounds)):
            edges[("G", node_grounds[0])].add(("G", node_grounds[i]))
            edges[("G", node_grounds[i])].add(("G", node_grounds[0]))
        # 同一根线两端都是压接点时，压接点之间也要连通。
        # 例：GB03AB 同时压 BDS228 / BDS202；桥线另一端 BDS228 上的线
        # 必须继续并进同一个搭铁组，否则复杂压接会漏合并。
        for i in range(1, len(presses)):
            edges[("P", presses[0])].add(("P", presses[i]))
            edges[("P", presses[i])].add(("P", presses[0]))

    seen: set[tuple] = set()
    components: list[dict] = []
    for start in sorted(n for n in by_node if n[0] == "G"):
        if start in seen:
            continue
        q = collections.deque([start])
        nodes: set[tuple] = set()
        while q:
            n = q.popleft()
            if n in nodes:
                continue
            nodes.add(n)
            for nxt in edges.get(n, ()):
                if nxt not in nodes:
                    q.append(nxt)
        seen.update(nodes)
        row_ids: set[int] = set()
        for n in nodes:
            row_ids.update(by_node.get(n, ()))
        if not row_ids:
            continue
        components.append({
            "nodes": sorted(nodes, key=lambda x: (x[0] != "G", x[1])),
            "rows": sorted(row_ids),
            # 显示仍保留用户表里的原始编号（GB08 / GB08-A / GB11_A / GB11_B）
            "grounds": sorted({g for s in row_ids for g in wires[s]["grounds"]}),
            "presses": sorted({n[1] for n in nodes if n[0] == "P"}),
        })
    return wires, components


def config_groups(component: dict, wires: dict, variants: list[str]):
    """按 12 个配置列的回路号集合拆分；集合相同合并。"""
    rows = [wires[s] for s in component["rows"]]
    if not variants:
        return [{"configs": (), "rows": [(w, (), ()) for w in rows]}] if rows else []
    sets: dict[int, frozenset] = {}
    for j in range(len(variants)):
        sig = frozenset(str(w["rec"].get("回路号") or "") for w in rows
                        if len(w["rec"].pattern) > j and w["rec"].pattern[j] == "1")
        if sig:
            sets[j] = sig
    by_sig: dict[frozenset, list[int]] = collections.defaultdict(list)
    for j, sig in sets.items():
        by_sig[sig].append(j)
    groups = []
    for sig, idxs in by_sig.items():
        idxs = tuple(sorted(idxs))
        out_rows = []
        for w in rows:
            pat = w["rec"].pattern
            active = [j for j in idxs if len(pat) > j and pat[j] == "1"]
            if active:
                out_rows.append((w, idxs, active))
        if out_rows:
            groups.append({"configs": idxs, "rows": out_rows})
    groups.sort(key=lambda g: g["configs"])
    return groups


def _ground_material(component: dict) -> str:
    if len(component["rows"]) > 1:
        return "并头搭铁线"
    if component["presses"]:
        return "压接搭铁线"
    return "搭铁单线"


def apply_ground_grouping(rows: list[dict], records, variants: list[str],
                          rules: dict, points=None) -> list[dict]:
    """把正式 MBOM 行里搭铁相关行替换为搭铁连通大组行。"""
    if not (rules.get("ground_grouping") or {}).get("enabled", True):
        return rows
    wires, components = build_components(records, rules, points)
    if not components:
        return rows

    by_src: dict[int, list[dict]] = collections.defaultdict(list)
    for row in rows:
        by_src[row.get("_src")].append(row)
    comp_src = {s for c in components for s in c["rows"]}
    out = [r for r in rows if r.get("_src") not in comp_src]

    for ci, comp in enumerate(components, 1):
        cid = "G%02d" % ci
        groups = config_groups(comp, wires, variants)
        if not groups:
            continue
        mat = _ground_material(comp)
        ground_label = " / ".join(comp["grounds"])
        seen: set[str] = set()
        for g in groups:
            cfg_pat = "".join("1" if j in g["configs"] else "0"
                              for j in range(len(variants)))
            for w, idxs, active in g["rows"]:
                rec = w["rec"]
                base = by_src.get(rec.src_row) or []
                if not base:
                    continue
                nr = dict(base[0])
                code = str(rec.get("回路号") or "")
                dup = code in seen
                if not dup:
                    seen.add(code)
                nr["材料名称"] = mat
                # 43 列没有独立搭铁列：焊点代号只写本行自己的压接点；
                # 搭铁点写备注，避免把整组搭铁编号复制到每根线上。
                row_presses = list(w.get("presses") or [])
                nr["焊点代号"] = "&".join(row_presses) if row_presses else NULL
                nr["焊点方向"] = base[0].get("焊点方向", NULL) if row_presses else NULL
                row_grounds = list(w.get("grounds") or comp.get("grounds") or [])
                if row_grounds:
                    old = str(nr.get("备注") or "").strip()
                    if old in ("", NULL):
                        old = ""
                    note = "搭铁点：" + "、".join(row_grounds)
                    nr["备注"] = (old + "；" + note) if old else note
                nr["_grp_key"] = ("搭铁", cid, idxs)
                nr["_grp_pat"] = cfg_pat
                nr["_configs"] = idxs
                nr["_variants"] = ["X" if j in active else NULL for j in range(len(variants))]
                nr["_dup"] = dup
                nr["_ground_group"] = cid
                out.append(nr)
    return out
