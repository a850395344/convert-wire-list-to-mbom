# -*- coding: utf-8 -*-
"""核心转换：线表记录 → MBOM 行（分组、配置组展开、排序、合压）。

算法（与已人工确认的 V1.1 口径一致）：
  1. 材料名称按 business_rules.material_rules 归类；
  2. 焊点类（压接线/双绞压接线/屏蔽层引线）先按焊点成块，块内按「配置组 = 配置组合」拆开；
     通用线（全配置）复制到每个配置组；覆盖不到的配置立剩余配置组；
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
ME_VERIFY_PRE_LEN = "需要ME验证后填写"
ASSEMBLY_NO_CUT_TAG = "总成，不开线"


def _format_assembly_note(note_raw: str, is_assembly: bool) -> str:
    s = str(note_raw or "").strip()
    if not is_assembly:
        return s or NULL
    if not s or s == NULL:
        return ASSEMBLY_NO_CUT_TAG
    if "不开线" in s:
        return s
    return s + "；" + ASSEMBLY_NO_CUT_TAG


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
    # 点位表能识别压接点：左/右标号本身是压接点时，按压接处理（不参考备注）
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
    """一个焊点：按配置组展开，通用线复制到每组，超集线立剩余配置组。"""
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
        cat = category(r["材料名称"], rules)
        # 普通压接线与带屏蔽 MC 的压接/引线组统一交给 apply_config_grouping 按压接点连通与配置拆组。
        if cat == "压接线" or r.get("_shield_mc"):
            others.append(r)
        else:
            (weld_rows if cat in weld_cats else others).append(r)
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
    for r in bridge:  # 屏蔽/双绞过桥线：后续由各自大组逻辑归并，不再有普通压接线进入此分支
        nr = dict(r)
        nr["_bridge"] = True
        expanded.append(nr)
    return others + expanded


def _row_press_codes(row: dict, null: str = NULL) -> set[str]:
    """一行输出所涉及的全部压接点（过桥 A&B 拆成两个点，大写、去空白）。"""
    return {
        part.strip().upper()
        for part in str(row.get("焊点代号") or "").split("&")
        if part.strip() and part.strip() != null
    }


def _dup_key(row: dict) -> tuple:
    """物料汇总去重键：同一根物理线只计一次。

    优先用物理源行号 ``_src``（reader 的一条记录 = 一根物理线）；
    ``_src`` 缺失/为空时回退到该行输出副本的 ``_row_uid``。
    双绞压接线经 ``_expand_weld`` 预拆分出的多个副本共享同一个 ``_src``，
    复制到多个配置组后只有首次出现 ``_dup=False``，其余副本 ``_dup=True``。
    """
    src = row.get("_src")
    if src is not None and str(src) not in ("", NULL):
        return ("S", src)
    return ("U", row.get("_row_uid"))


# ---------------------------------------------------------------- 组键
def _shield_press_map(records, rules: dict, points=None) -> dict[str, str]:
    """屏蔽线 / 屏蔽层引线连到的压接点 -> 屏蔽 MC（支持压接点连通传递）。"""
    skip_cats = {"双绞压接线", "天线", "气囊总成", "铝线"}
    ground_codes = {str(x).upper() for x in getattr(points, "ground_codes", ()) or ()}
    point_mc: dict[str, str] = {}
    adj: dict[str, set[str]] = collections.defaultdict(set)
    q: collections.deque[str] = collections.deque()
    for rec in records:
        if rec.pattern and set(rec.pattern) == {"0"}:
            continue
        f = rec.fields
        mat = classify_material(f, rules, rec.left_weld or rec.right_weld)
        cat = category(mat, rules)
        if cat in skip_cats:
            continue
        tw = str(f.get("绞合线") or "").strip()
        code, _d = weld_of(rec, rules, points)
        pts = [
            part.strip().upper()
            for part in str(code).split("&")
            if part.strip() and part.strip() not in (NULL, "")
            and part.strip().upper() not in ground_codes
        ]
        if not pts:
            continue
        if cat in ("屏蔽线", "屏蔽层引线") and tw:
            for p in pts:
                if p not in point_mc:
                    point_mc[p] = tw
                    q.append(p)
        elif len(pts) >= 2:
            for i, p in enumerate(pts):
                for j, p2 in enumerate(pts):
                    if i != j:
                        adj[p].add(p2)
    while q:
        p = q.popleft()
        mc = point_mc[p]
        for nxt in adj.get(p, ()):
            if nxt not in point_mc:
                point_mc[nxt] = mc
                q.append(nxt)
    return point_mc


def group_key(row: dict, rules: dict) -> tuple | None:
    """组键：优先用双绞/屏蔽/过桥预分组结果。"""
    override = row.get("_grp_key")
    if override is not None:
        return override
    cat = category(row["材料名称"], rules)
    # 屏蔽线/屏蔽层引线及通过压接点并入的压接线：统一按 MC 归组，同时保留各自原材料名称
    if row.get("_shield_mc"):
        return ("屏蔽层引线", str(row["_shield_mc"]))
    if cat not in grouped_categories(rules):
        return None
    if cat in ("屏蔽线", "屏蔽层引线"):
        return ("屏蔽层引线", row.get("_tw") or row.get("备注") or NULL)
    w = str(row.get("焊点代号", "") or "")
    if cat in weld_categories(rules) and w not in ("", NULL):
        if row.get("_bridge"):
            return (cat, "过桥：" + w, str(row.get("_grp_pat") or row["_pat"]))
        return (cat, w, row.get("_grp_pat") or row["_pat"])
    if cat == "天线":
        return (cat, row.get("备注") or NULL)
    if cat == "气囊总成":
        # 气囊总成虽为外购总成，但不能全并入一个看板；与双绞线一致优先按绞合线 TW 分组
        tw = str(row.get("_tw") or "").strip()
        if tw and tw != NULL:
            return (cat, tw)
        cust = str(row.get("客户号") or "").strip()
        if cust and cust != NULL:
            return (cat, cust)
        note = str(row.get("备注") or "").strip()
        return (cat, note or NULL)
    if cat == "双绞压接线":
        # 没有焊点的双绞线（两端都是连接器）：按材料名称（同一对） × 配置组
        return (cat, str(row.get("材料名称") or NULL),
                str(row.get("_grp_pat") or row["_pat"]))
    return (cat, row.get("客户号") or NULL)


# ---------------------------------------------------------------- 双绞/过桥分组
def apply_config_grouping(rows: list[dict], records, variants, rules: dict) -> list[dict]:
    """按最终确认规则分组（双绞压接线、普通压接线统一使用并查集大组）：

    1. 双绞压接线大组：同压接点 + 同绞合线（TW）连通；
    2. 普通压接线大组：按共享压接点（含过桥 A&B 的两端）连通的全部普通压接点与过桥线；
       普通压接线过桥线就是大组内的普通一行，不预先孤立、不单独成组；
    3. 大组内各变体列取实际有 X 的回路号集合，集合完全相同的配置合并为一组；
    4. 每一行只在大组配置集合中自己有 X 的组里输出（保留原件全部业务字段与 A&B 写法）；
    5. 同一原始线被复制到多个配置组时仅首次计入物料汇总（_dup）。
    与双绞压接点直接共享压接点的普通压接线仍归入对应双绞大组；普通过桥线把该连接传递到同组其他普通压接线。
    """
    # 记录级：分类（双绞原有口径）
    info = []
    for rec in records:
        f = rec.fields
        mat = classify_material(f, rules, bool(f.get("左标号") or f.get("右标号")))
        info.append({
            "rec": rec, "mat": mat, "cat": category(mat, rules),
            "pat": str(rec.pattern or ""), "no": str(f.get("回路号") or ""),
        })
    twin_idx = [i for i, x in enumerate(info) if x["cat"] == "双绞压接线"]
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

    # 每个双绞大组：配置列 -> 回路号集合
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
        by_sig = collections.defaultdict(list)
        for j, s in sets.items():
            by_sig[frozenset(s)].append(j)
        groups = [(tuple(sorted(js)), sig) for sig, js in by_sig.items()]
        groups.sort(key=lambda x: x[0])
        comp_groups[cid] = groups

    # 行级：双绞保持原展开/分组路径；普通压接线此时是未预先展开的原始输出行。
    non_twin = [r for r in rows if category(r["材料名称"], rules) != "双绞压接线"]
    twin_rows = [r for r in rows if category(r["材料名称"], rules) == "双绞压接线"]

    # 双绞压接点上的单线/压接线：和双绞线一起压接，补进同一个双绞大组。
    twin_press: dict[int, set[str]] = collections.defaultdict(set)
    for r in twin_rows:
        cid = src_comp.get(r.get("_src"))
        if cid is None:
            continue
        twin_press[cid].update(_row_press_codes(r))

    # 屏蔽按压接点合并与配置拆组：统一走配置集拆分（一般各配置全同为 1 组）
    shield_rows = [r for r in non_twin if r.get("_shield_mc")]
    shield_ids = {id(r) for r in shield_rows}

    # 普通压接线：按共享压接点（含 A&B 两端）并查集连通。每个元件保留原始出现顺序。
    ordinary_rows = [r for r in non_twin
                     if id(r) not in shield_ids
                     and category(r["材料名称"], rules) == "压接线"
                     and _row_press_codes(r)]
    ordinary_ids = {id(r) for r in ordinary_rows}
    ordinary_order = {id(r): i for i, r in enumerate(ordinary_rows)}
    oparent = list(range(len(ordinary_rows)))

    def ofind(x):
        while oparent[x] != x:
            oparent[x] = oparent[oparent[x]]
            x = oparent[x]
        return x

    def ounion(a, b):
        ra, rb = ofind(a), ofind(b)
        if ra != rb:
            oparent[rb] = ra

    by_point = collections.defaultdict(list)
    for oi, r in enumerate(ordinary_rows):
        for point in _row_press_codes(r):
            by_point[point].append(oi)
    for idxs in by_point.values():
        for j in idxs[1:]:
            ounion(idxs[0], j)
    ordinary_by_root = collections.defaultdict(list)
    for oi, r in enumerate(ordinary_rows):
        ordinary_by_root[ofind(oi)].append(r)
    ordinary_components = sorted(
        ordinary_by_root.values(), key=lambda rs: min(ordinary_order[id(r)] for r in rs)
    )

    assigned: dict[int, list[dict]] = collections.defaultdict(list)
    attached_ordinary: set[int] = set()
    for comp_rows in ordinary_components:
        comp_codes = set().union(*(_row_press_codes(r) for r in comp_rows))
        hit = None
        for cid, pset in twin_press.items():
            if comp_codes & pset:
                hit = cid
                break
        if hit is not None:
            # 整个普通大组随其任一成员共享双绞压接点而归入该双绞大组（过桥线的传递性）。
            assigned[hit].extend(comp_rows)
            attached_ordinary.update(id(r) for r in comp_rows)

    pure_ordinary = [comp_rows for comp_rows in ordinary_components
                     if id(comp_rows[0]) not in attached_ordinary]

    keep_non_twin: list[dict] = []
    for r in non_twin:
        if id(r) in ordinary_ids or id(r) in shield_ids:
            continue  # 已归入双绞/屏蔽/普通压接大组输出
        codes = _row_press_codes(r)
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
                key = _dup_key(nr)
                if key in seen_src:
                    nr["_dup"] = True
                else:
                    seen_src.add(key)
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
                key = _dup_key(nr)
                if key in seen_src:
                    nr["_dup"] = True
                else:
                    seen_src.add(key)
                    nr["_dup"] = False
                new_rows.append(nr)

    # ---------------- 屏蔽组 & 纯普通压接线大组：按「配置列回路号集合」拆组 ----------------
    shield_new: list[dict] = []
    seen_shield: set = set()
    for uid, r in enumerate(shield_rows):
        r["_row_uid"] = uid
    shield_by_mc: dict[str, list[dict]] = collections.defaultdict(list)
    for r in shield_rows:
        shield_by_mc[str(r["_shield_mc"])].append(r)
    for mc_id, comp_rows in shield_by_mc.items():
        shield_new.extend(_emit_component_by_configs(
            comp_rows, variants, "屏蔽层引线", mc_id, mc_id, seen_shield, single_two_tuple=True
        ))

    ordinary_new: list[dict] = []
    seen_ord: set = set()
    for uid, r in enumerate(r for comp_rows in pure_ordinary for r in comp_rows):
        r["_row_uid"] = uid
    for cid, comp_rows in enumerate(pure_ordinary, 1):
        ordinary_new.extend(_emit_component_by_configs(
            comp_rows, variants, "压接线", cid, "", seen_ord, single_two_tuple=False
        ))
    return non_twin + new_rows + shield_new + ordinary_new


def _emit_component_by_configs(
    comp_rows: list[dict],
    variants: list[str],
    grp_cat: str,
    grp_id,
    grp_tw: str,
    seen_keys: set,
    single_two_tuple: bool = False,
) -> list[dict]:
    out_rows: list[dict] = []
    if not variants:
        gkey = (grp_cat, grp_id) if single_two_tuple else (grp_cat, grp_id, ())
        for r in comp_rows:
            nr = dict(r)
            nr["_grp_key"] = gkey
            nr["_grp_tw"] = grp_tw
            nr["_configs"] = ()
            nr["_variants"] = []
            key = _dup_key(nr)
            nr["_dup"] = key in seen_keys
            seen_keys.add(key)
            out_rows.append(nr)
        return out_rows
    sets: dict[int, set[str]] = {}
    for r in comp_rows:
        pat = str(r.get("_pat") or "")
        no = str(r.get("图纸号") or "")
        for j, ch in enumerate(pat):
            if ch == "1":
                sets.setdefault(j, set()).add(no)
    by_sig = collections.defaultdict(list)
    for j, s in sets.items():
        by_sig[frozenset(s)].append(j)
    groups = [(tuple(sorted(js)), sig) for sig, js in by_sig.items()]
    groups.sort(key=lambda x: x[0])
    for cfg_idx, _sig in groups:
        gkey = (grp_cat, grp_id) if (single_two_tuple and len(groups) == 1) else (grp_cat, grp_id, cfg_idx)
        for r in comp_rows:
            pat = str(r.get("_pat") or "")
            active = [j for j in cfg_idx if j < len(pat) and pat[j] == "1"]
            if not active:
                continue
            nr = dict(r)
            nr["_grp_key"] = gkey
            nr["_grp_tw"] = grp_tw
            nr["_configs"] = cfg_idx
            nr["_variants"] = ["X" if j in active else NULL for j in range(len(variants))]
            key = _dup_key(nr)
            nr["_dup"] = key in seen_keys
            seen_keys.add(key)
            out_rows.append(nr)
    return out_rows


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
            # 第 2 位用统一字符串：同类的无焊点普通压接线走下方通用分支时此处是客户号字符串，
            # 避免 Python 3 对 int/str 比较报错；大组内仍按 tw/组键/原件顺序稳定排列。
            return (order.get(gcat, order.get(cat0, 99)), "", _tw_sort_key(gtw), g,
                    _tw_sort_key(rtw), str(r.get("材料名称") or ""),
                    str(r.get("焊点代号") or ""), r["_src"])
        # 屏蔽线 / 屏蔽层引线 + 它延伸到的压接线：同一屏蔽组连续排列
        if r.get("_shield_mc") or cat0 in ("屏蔽层引线", "屏蔽线"):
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
        cat_mat = category(mat, rules)
        shield_mc = ""
        if cat_mat in ("屏蔽线", "屏蔽层引线") and tw:
            shield_mc = tw
        elif cat_mat not in ("双绞压接线", "天线", "气囊总成", "铝线"):
            for part in str(weld).split("&"):
                part = part.strip().upper()
                if part in shield_press:
                    shield_mc = shield_press[part]
                    break

        note_raw = str(f.get("备注") or "")
        is_assembly_no_cut = (
            cat_mat in ("气囊总成", "天线")
            or ("总成" in note_raw)
            or ("不开线" in note_raw)
        )
        if cat_mat == "气囊总成" or (cat_mat in ("双绞线", "双绞压接线") and not is_assembly_no_cut):
            pre_len = ME_VERIFY_PRE_LEN
        else:
            pre_len = NULL
        row_note = _format_assembly_note(note_raw, is_assembly_no_cut)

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
            "下料长度_绞合前": pre_len,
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
            "备注": row_note,
            "_tw": tw,
            "_shield_mc": shield_mc,
            "_src": rec.src_row,
            "_pat": rec.pattern,
            "_cfg": f.get("_cfg", ""),
            "_left": rec.left_weld,
            "_right": rec.right_weld,
            "_variants": ["X" if ch == "1" else NULL for ch in rec.pattern],
        }
        out.append(row)

    out = expand_weld_rows(out, rules)
    out = apply_config_grouping(out, records, variants, rules)
    out = apply_ground_grouping(out, records, variants, rules, points)
    out = sort_rows(out, rules)
    stats = compute_stats(out, rules)
    return out, stats


# ---------------------------------------------------------------- 合压端子
def apply_crimp(rows: list[dict], rules: dict | None = None) -> tuple[dict, list[dict]]:
    """合压端子识别：连接器端同 (护套,孔位,端子) 且配置相同 → 保留原端子型号与 Jetty 码（不改写 siehe），
    并标记 _crimp_key 供单线合压共用看板号2。

    配置不同 → 可能是配置互斥替代线，列入「合压待确认」。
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
        for key, raw_rs in groups.items():
            seen, uniq = set(), []
            for r in raw_rs:
                if r["图纸号"] in seen:
                    continue
                seen.add(r["图纸号"])
                uniq.append(r)
            if len(uniq) < 2:
                continue
            cfgs = {str(r.get("_cfg", "")).strip() for r in uniq}
            if len(cfgs) == 1:
                members_sig = ",".join(sorted(str(r.get("图纸号", "")) for r in uniq))
                ckey = "CRIMP|%s|%s|%s|%s" % (key[0], key[1], key[2], members_sig)
                for r in raw_rs:
                    if not r.get("_crimp_key"):
                        r["_crimp_key"] = ckey
                stats["端子" + side] += len(uniq) - 1
            else:
                suspects.append({
                    "侧": "端子" + side,
                    "护套": key[0], "孔位": key[1], "端子": key[2],
                    "回路": "、".join(r["图纸号"] for r in uniq),
                    "配置": " | ".join(str(r.get("_cfg", "")) or "(空)" for r in uniq),
                    "行号": "、".join(str(r["_src"]) for r in uniq),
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
