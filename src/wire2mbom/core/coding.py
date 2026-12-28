# -*- coding: utf-8 -*-
"""看板号编码：支持员工指定 W1/W2/W3 完整初始看板递增，或按规则生成占位码。

规则摘要（与 VBA macro/src/mCoding.bas 保持 100% 一致）：
- 若调用方/首页提供了 W1/W2/W3 完整初始看板（kanban_starts={"1": ..., "2": ..., "3": ...}），
  则按所填编号为起点逐个顺延递增（支持任意长度数字流水，保前导零且不溢出）。
- 看板号 4：配置级总成看板，导线 MBOM 固定留 '-'。
- 看板号 1：所有导线按回路号（图纸号）分配，同一回路号跨配置组严格共用同一 W1。
- 看板号 2 / 看板号 3：
  1) 普通单线（无焊点/无搭铁/无合压）：仅 W1（W2/W3='-'）。
  2) 同孔位合压单线（apply_crimp 标记 _crimp_key）：保留真实端子，同合压组共用一个 W2。
  3) 纯双绞线（无焊点）：按 TW 组各给一个 W2（W3='-'）。
  4) 搭铁单线 / 纯并头搭铁线（无压接点）：整组共用一个 W2（W3='-'）。
  5) 压接搭铁线（含压接点 + 搭铁点）：
     · 仅 1 个压接点且无过桥（如 G204+SP099）：搭铁端开线 W1 已压接，无需二次合压，整组给 W2（W3='-'）；
     · ≥2 个压接点或含过桥线：各单焊点侧按 WELD|焊点|成员 分配 W2（过桥/纯搭铁分支 W2='-'），整组共用一个 W3。
  6) 简单单焊点压接线（仅 1 个压接点且无过桥，与线径无关）：整组共用一个 W2（W3='-'）。
  7) 多焊点/含过桥压接大组：整组共用一个 W3，W2 按过桥拓扑仅给可先预压的一侧——
     · 2 焊点相桥：线多的一侧 SP + 过桥线给同一个 W2（先把这端压成带过桥尾巴的半成品），线少一侧给 '-'；
     · ≥3 焊点相连：同时连接多个其他焊点的中间枢纽 SP 不给 W2（'-'），各外端叶 SP（度=1）连同各自过桥线各给 W2；
     （若闭环无叶焊点，按互不邻接独立集择线多侧给 W2；相同成员组合跨配置严格复用同一 W2）
  8) 双绞压接线大组：各 TW 双绞线按 TW|组号|成员 分配 W2（相同组合跨配置严格复用同一 W2），
     非 TW 且不在 TW 焊点上的单焊点分支按 WELD 分配 W2，过桥/直接并入 TW 焊点的分支 W2='-'，
     整组共用一个 W3。
  9) 屏蔽线 / 屏蔽层引线 / 铝线 / 天线 / 气囊总成：整组共用一个 W2（W3='-'）。
  10) 点位表显式指定焊点 level="2"/"3" 时优先覆盖自动分级。
"""
from __future__ import annotations

import collections

from .models import Issue
from .rules import category
from .transform import group_key

NULL = "-"


def parse_kanban_start(level: str, raw: str) -> tuple[str, str]:
    """解析完整初始看板号，返回 (前缀, 尾部数字流水串)；不合法则抛 ValueError。"""
    lv = str(level).strip()
    s = str(raw or "").strip().upper()
    if not s:
        raise ValueError("请填写 W%s 完整初始看板号（如 W%sT09Y1100001）" % (lv, lv))
    expected = "W" + lv
    if not s.startswith(expected):
        raise ValueError("W%s 初始看板必须以 %s 开头（如 %sT09Y1100001），当前为：%s"
                         % (lv, expected, expected, s))
    pos = len(s)
    while pos > 2 and "0" <= s[pos - 1] <= "9":
        pos -= 1
    digits = s[pos:]
    if not digits:
        raise ValueError("W%s 初始看板必须以数字流水号结尾（如 %sT09Y1100001），当前为：%s"
                         % (lv, expected, s))
    return s[:pos], digits


def _inc_digits(digits: str) -> str:
    """十进制字符串加 1，保持前导零宽度，支持任意位数不溢出。"""
    chars = list(digits)
    carry = 1
    for i in range(len(chars) - 1, -1, -1):
        d = (ord(chars[i]) - 48) + carry
        if d >= 10:
            chars[i] = "0"
            carry = 1
        else:
            chars[i] = chr(48 + d)
            carry = 0
            break
    if carry:
        chars.insert(0, "1")
    return "".join(chars)


def _project_code(meta: dict, kanban: dict) -> str:
    rule = kanban.get("project_from", {}) or {}
    field = rule.get("field", "图纸号")
    raw = str(meta.get(field, "") or "")
    sl = rule.get("slice")
    if raw and sl and len(sl) == 2:
        try:
            code = raw[sl[0]:sl[1]]
        except Exception:
            code = ""
        if code:
            return code
    return str(rule.get("fallback", "00000"))


def _weld_parts(r: dict) -> list[str]:
    raw = str(r.get("焊点代号", "") or "")
    out: list[str] = []
    for p in raw.split("&"):
        s = p.strip().upper()
        if s and s != NULL:
            out.append(s)
    return out


def _member_sig(rows: list[dict]) -> str:
    return ",".join(sorted({str(r.get("图纸号", "") or "") for r in rows}))


def _explicit_levels(rows: list[dict], points) -> set[str]:
    found: set[str] = set()
    if points is None or not getattr(points, "weld", None):
        return found
    for r in rows:
        for c in _weld_parts(r):
            info = points.weld.get(c)
            if info:
                lv = str(info.get("level") or "").strip()
                if lv in ("2", "3"):
                    found.add(lv)
    return found


class KanbanCoder:
    """给输出行填看板号 1~3（看板4 是配置级，不做）。"""

    def __init__(self, rules: dict, meta: dict, lookup=None, points=None,
                 kanban_starts: dict[str, str] | None = None):
        self.rules = rules
        self.meta = meta
        self.kanban = rules.get("kanban", {})
        self.lookup = lookup
        self.points = points
        self.project = _project_code(meta, self.kanban)
        self.area = str(self.kanban.get("area_default", "1"))
        self.start = int(self.kanban.get("seq_start", 1))
        self.pattern = str(self.kanban.get("code_pattern", "W{level}{project}{area}{seq:05d}"))
        self.complex_rule = rules.get("complex_weld", {}) or {}
        self.levels: dict[str, dict[str, str]] = {k: {} for k in ("1", "2", "3")}
        self._seq = {k: self.start for k in ("1", "2", "3")}
        self._start_prefix: dict[str, str] = {}
        self._start_cur: dict[str, str] = {}
        if kanban_starts:
            for lv in ("1", "2", "3"):
                raw = kanban_starts.get(lv) or kanban_starts.get("W" + lv)
                if raw is not None and str(raw).strip():
                    pfx, digs = parse_kanban_start(lv, str(raw))
                    self._start_prefix[lv] = pfx
                    self._start_cur[lv] = digs
        self.placeholder_used = False

    # ---- 编码
    def _code(self, level: str, key: str) -> str:
        cache = self.levels[level]
        if key in cache:
            return cache[key]
        code = None
        if self.lookup is not None:
            try:
                code = self.lookup(level, key)
            except Exception:
                code = None
        if not code:
            if level in self._start_cur:
                cur = self._start_cur[level]
                code = self._start_prefix[level] + cur
                self._start_cur[level] = _inc_digits(cur)
            elif self.kanban.get("address_data_present"):
                code = NULL  # 地址数据声明存在但没查到：留空，由校验提示
            else:
                self.placeholder_used = True
                seq = self._seq[level]
                self._seq[level] = seq + 1
                code = self.pattern.format(level=level, project=self.project,
                                           area=self.area, seq=seq)
        cache[key] = code
        return code

    # ---- 过桥/多焊点子组件 W2 分配（避免过桥两端都被预压导致 W3 无法再压接）
    def _assign_weld_sides_w2(self, rs: list[dict], exclude_welds: set[str] | None = None) -> None:
        excl = exclude_welds or set()
        by_single: dict[str, list[dict]] = collections.OrderedDict()
        first_pos: dict[str, int] = {}
        bridges: list[tuple[int, dict, list[str]]] = []
        bridge_adj: dict[str, set[str]] = collections.OrderedDict()
        all_nodes: list[str] = []

        def _touch(node: str, pos: int) -> None:
            if node not in first_pos:
                first_pos[node] = pos
                all_nodes.append(node)
            bridge_adj.setdefault(node, set())

        for idx, r in enumerate(rs):
            r["看板号2"] = NULL
            wp = _weld_parts(r)
            if len(wp) == 1:
                w = wp[0]
                if w not in excl:
                    _touch(w, idx)
                    by_single.setdefault(w, []).append(r)
            elif len(wp) >= 2:
                active_wp: list[str] = []
                for w in wp:
                    if w not in excl:
                        _touch(w, idx)
                        if w not in active_wp:
                            active_wp.append(w)
                for i in range(len(active_wp)):
                    for j in range(i + 1, len(active_wp)):
                        u, v = active_wp[i], active_wp[j]
                        bridge_adj[u].add(v)
                        bridge_adj[v].add(u)
                if active_wp:
                    bridges.append((idx, r, active_wp))

        visited: set[str] = set()
        selected_sps: set[str] = set()
        for start in all_nodes:
            if start in visited:
                continue
            comp: list[str] = []
            queue = collections.deque([start])
            visited.add(start)
            while queue:
                cur = queue.popleft()
                comp.append(cur)
                for nxt in bridge_adj[cur]:
                    if nxt not in visited:
                        visited.add(nxt)
                        queue.append(nxt)

            eligible = [w for w in comp if by_single.get(w)]
            if not eligible:
                continue
            if len(comp) == 1:
                selected_sps.add(comp[0])
            elif len(comp) == 2:
                winner = max(eligible, key=lambda w: (len(by_single[w]), -first_pos[w]))
                selected_sps.add(winner)
            else:
                # 3+ SP：中间同时连多个其他 SP 的枢纽（度>=2）留 '-' 到 W3 再压；各外端 SP（度==1）先给 W2
                leaves = [w for w in eligible if len(bridge_adj[w]) == 1]
                if leaves:
                    for w in leaves:
                        selected_sps.add(w)
                else:
                    ranked = sorted(eligible, key=lambda w: (-len(by_single[w]), first_pos[w]))
                    for w in ranked:
                        if not any(nb in selected_sps for nb in bridge_adj[w]):
                            selected_sps.add(w)

        buckets: dict[str, list[tuple[int, dict]]] = collections.OrderedDict((w, []) for w in selected_sps)
        for idx, r in enumerate(rs):
            wp = _weld_parts(r)
            if len(wp) == 1 and wp[0] in selected_sps:
                buckets[wp[0]].append((idx, r))
        for idx, r, active_wp in bridges:
            chosen = [w for w in active_wp if w in selected_sps]
            if chosen:
                buckets[chosen[0]].append((idx, r))

        ordered_sps = sorted(
            [w for w, items in buckets.items() if items],
            key=lambda w: min(pos for pos, _r in buckets[w]),
        )
        for w in ordered_sps:
            wrs = [r for _pos, r in buckets[w]]
            w2 = self._code("2", "WELD|%s|%s" % (w, _member_sig(wrs)))
            for r in wrs:
                r["看板号2"] = w2

    # ---- 主入口
    def assign(self, rows: list[dict]) -> list[Issue]:
        """原地为全部输出行分配看板号 1~3（看板号 4 固定 '-'），返回告警列表。"""
        by_group: dict[tuple, list[dict]] = collections.OrderedDict()
        pure_tw: dict[str, list[dict]] = collections.OrderedDict()
        crimp_singles: dict[str, list[dict]] = collections.OrderedDict()
        units: list[tuple[str, object]] = []
        by_code: dict[str, str] = {}

        # 第一遍：按输出行从上到下顺序分配 W1，并记录所有分组/双绞/合压单元的首次出现顺序
        for r in rows:
            code = str(r.get("图纸号", ""))
            if code not in by_code:
                by_code[code] = self._code("1", code)
            r["看板号1"] = by_code[code]
            r["看板号2"] = NULL
            r["看板号3"] = NULL
            r["看板号4"] = NULL
            g = group_key(r, self.rules)
            if g is not None:
                if g not in by_group:
                    by_group[g] = []
                    units.append(("G", g))
                by_group[g].append(r)
            else:
                cat = category(r.get("材料名称", ""), self.rules)
                if cat == "双绞线":
                    tw = str(r.get("_tw") or r.get("备注") or "").strip()
                    if tw and tw != NULL:
                        if tw not in pure_tw:
                            pure_tw[tw] = []
                            units.append(("TW", tw))
                        pure_tw[tw].append(r)
                else:
                    ck = str(r.get("_crimp_key") or "").strip()
                    if ck:
                        if ck not in crimp_singles:
                            crimp_singles[ck] = []
                            units.append(("CRIMP", ck))
                        crimp_singles[ck].append(r)

        # 第二遍：严格按 MBOM 从上到下首次出现顺序分配 W2 / W3（首条 W2/W3 即等于首页填写的初始看板）
        ground_cats = set(
            (self.rules.get("ground_grouping") or {}).get(
                "material_categories", ["搭铁单线", "压接搭铁线", "并头搭铁线"]
            )
        )
        bridge_is_complex = bool(self.complex_rule.get("bridge_is_complex", True))

        for kind, ukey in units:
            if kind == "TW":
                trs = pure_tw[ukey]
                w2 = self._code("2", "TW|%s|%s" % (ukey, _member_sig(trs)))
                for r in trs:
                    r["看板号2"] = w2
                continue
            if kind == "CRIMP":
                crs = crimp_singles[ukey]
                w2 = self._code("2", str(ukey))
                for r in crs:
                    r["看板号2"] = w2
                continue
            g = ukey
            rs = by_group[g]
            gcat = str(g[0])
            g_cache = "|".join(map(str, g))
            explicit = _explicit_levels(rs, self.points)
            welds: set[str] = set()
            has_bridge = False
            for r in rs:
                wp = _weld_parts(r)
                if len(wp) >= 2:
                    has_bridge = True
                for w in wp:
                    welds.add(w)

            if gcat == "双绞压接线":
                need_w3 = ("3" in explicit) if explicit else True
                tw_buckets: dict[str, list[dict]] = collections.OrderedDict()
                other: list[dict] = []
                for r in rs:
                    tw = str(r.get("_tw") or "").strip()
                    if tw and tw != NULL:
                        tw_buckets.setdefault(tw, []).append(r)
                    else:
                        other.append(r)
                tw_welds: set[str] = set()
                for tw, trs in tw_buckets.items():
                    w2 = self._code("2", "TW|%s|%s" % (tw, _member_sig(trs)))
                    for r in trs:
                        r["看板号2"] = w2
                        wp = _weld_parts(r)
                        if len(wp) == 1:
                            tw_welds.add(wp[0])
                if other:
                    self._assign_weld_sides_w2(other, exclude_welds=tw_welds)
                if need_w3:
                    w3 = self._code("3", g_cache)
                    for r in rs:
                        r["看板号3"] = w3
                else:
                    if any(r["看板号2"] == NULL for r in rs):
                        fb = self._code("2", g_cache)
                        for r in rs:
                            if r["看板号2"] == NULL:
                                r["看板号2"] = fb

            elif (gcat == "搭铁" or gcat in ground_cats) and welds:
                # 单焊点 + 搭铁（无过桥）：搭铁端在 W1 已压接，不涉及二次合压，仅给 W2（W3='-'）
                # 多焊点 / 含过桥 + 搭铁：压接点间仍需合压，按过桥拓扑分配 W2 并给整组 W3
                is_multi_weld = (len(welds) >= 2) or (bridge_is_complex and has_bridge)
                need_w3 = ("3" in explicit) if explicit else is_multi_weld
                if need_w3:
                    if is_multi_weld:
                        self._assign_weld_sides_w2(rs)
                    else:
                        w2 = self._code("2", g_cache)
                        for r in rs:
                            r["看板号2"] = w2
                    w3 = self._code("3", g_cache)
                    for r in rs:
                        r["看板号3"] = w3
                else:
                    w2 = self._code("2", g_cache)
                    for r in rs:
                        r["看板号2"] = w2

            elif gcat == "压接线":
                is_multi_weld = (len(welds) >= 2) or (bridge_is_complex and has_bridge)
                need_w3 = ("3" in explicit) if explicit else is_multi_weld
                if need_w3:
                    if is_multi_weld:
                        self._assign_weld_sides_w2(rs)
                    else:
                        w2 = self._code("2", g_cache)
                        for r in rs:
                            r["看板号2"] = w2
                    w3 = self._code("3", g_cache)
                    for r in rs:
                        r["看板号3"] = w3
                else:
                    w2 = self._code("2", g_cache)
                    for r in rs:
                        r["看板号2"] = w2

            elif gcat == "气囊总成":
                # 气囊总成与双绞线一致：按绞合线 TW 分别发 W2（W3='-'）；无 TW 时按当前组（客户号/备注）发 W2
                need_w3 = ("3" in explicit) if explicit else False
                tw_buckets: dict[str, list[dict]] = collections.OrderedDict()
                other_ab: list[dict] = []
                for r in rs:
                    tw = str(r.get("_tw") or "").strip()
                    if tw and tw != NULL:
                        tw_buckets.setdefault(tw, []).append(r)
                    else:
                        other_ab.append(r)
                w3 = self._code("3", g_cache) if need_w3 else NULL
                for tw, trs in tw_buckets.items():
                    w2 = self._code("2", "TW|%s|%s" % (tw, _member_sig(trs)))
                    for r in trs:
                        r["看板号2"] = w2
                        r["看板号3"] = w3
                if other_ab:
                    w2 = self._code("2", g_cache)
                    for r in other_ab:
                        r["看板号2"] = w2
                        r["看板号3"] = w3

            else:
                # 搭铁单线 / 纯并头搭铁线 / 屏蔽线 / 屏蔽层引线 / 铝线 / 天线：整组 W2
                need_w3 = ("3" in explicit) if explicit else False
                w2 = self._code("2", g_cache)
                w3 = self._code("3", g_cache) if need_w3 else NULL
                for r in rs:
                    r["看板号2"] = w2
                    r["看板号3"] = w3

        issues: list[Issue] = []
        if self.placeholder_used:
            issues.append(Issue(
                level="warn", code="KANBAN_PLACEHOLDER",
                message="看板号地址系统数据未提供：看板号 1~3 已生成占位码（%s），不可直接投产"
                        % self.pattern,
                field="看板号"))
        if self.kanban.get("address_data_present"):
            missing = [lv for lv in ("1", "2", "3")
                       if any(v == NULL for v in self.levels[lv].values())]
            if missing:
                issues.append(Issue(
                    level="warn", code="KANBAN_NOT_FOUND",
                    message="地址数据里缺少看板 %s 的编码" % "、".join(missing), field="看板号"))
        return issues
