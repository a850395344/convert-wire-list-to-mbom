# -*- coding: utf-8 -*-
"""看板号编码：Wn + 项目编号5位 + 部位1位 + 流水5位。

- 规则来自 business_rules.kanban（pattern / 项目号来源 / 部位 / 流水起始）
- 地址系统数据未提供时（address_data_present=false）生成占位码，并在校验里提示
- 地址数据到位后：把 (level, key) -> code 写入 SQLite 表 kanban_address，这里通过 lookup 回调查表
"""
from __future__ import annotations

import collections

from .models import Issue
from .rules import category, cfg_text, grouped_categories
from .transform import group_key

NULL = "-"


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


def _max_gauge(rows: list[dict]) -> float:
    best = 0.0
    for r in rows:
        try:
            best = max(best, float(str(r.get("规格", "0"))))
        except ValueError:
            continue
    return best


class KanbanCoder:
    """给输出行填看板号 1~3（看板4 是配置级，不做）。"""

    def __init__(self, rules: dict, meta: dict, lookup=None, points=None):
        self.rules = rules
        self.meta = meta
        self.kanban = rules.get("kanban", {})
        self.lookup = lookup
        self.points = points
        self.project = _project_code(meta, self.kanban)
        self.area = str(self.kanban.get("area_default", "1"))
        self.start = int(self.kanban.get("seq_start", 1))
        self.pattern = str(self.kanban.get("code_pattern", "W{level}{project}{area}{seq:05d}"))
        self.complex_rule = rules.get("complex_weld", {})
        self.levels: dict[str, dict[str, str]] = {k: {} for k in ("1", "2", "3")}
        self._seq = {k: self.start for k in ("1", "2", "3")}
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
            if self.kanban.get("address_data_present"):
                code = NULL  # 地址数据声明存在但没查到：留空，由校验提示
            else:
                self.placeholder_used = True
                seq = self._seq[level]
                self._seq[level] = seq + 1
                code = self.pattern.format(level=level, project=self.project,
                                           area=self.area, seq=seq)
        cache[key] = code
        return code

    # ---- 复杂度
    def _is_complex(self, rows: list[dict]) -> bool:
        cats = set(self.complex_rule.get("contains_categories", []))
        min_g = float(self.complex_rule.get("min_gauge", 2.5))
        if any(category(r.get("材料名称", ""), self.rules) in cats for r in rows):
            return True
        return _max_gauge(rows) >= min_g

    # ---- 主入口
    def assign(self, rows: list[dict]) -> list[Issue]:
        grouped = grouped_categories(self.rules)
        by_group: dict[tuple, list[dict]] = collections.defaultdict(list)
        # 看板 4：业务明确“不用考虑”，保留列位但不再生成

        by_code: dict[str, str] = {}
        for r in rows:
            g = group_key(r, self.rules)
            if g is not None:
                by_group[g].append(r)
            code = str(r.get("图纸号", ""))
            if code not in by_code:
                by_code[code] = self._code("1", code)
            r["看板号1"] = by_code[code]

        for g, rs in by_group.items():
            cat = category(rs[0].get("材料名称", ""), self.rules)
            level2 = self._code("2", "|".join(map(str, g)))
            # 点位表显式给了看板级别 → 优先；否则按复杂焊点规则自动判
            explicit = []
            if self.points is not None:
                for r in rs:
                    for c in str(r.get("焊点代号", "") or "").split("&"):
                        c = c.strip().upper()
                        info = self.points.weld.get(c) if c and c != NULL else None
                        if info and str(info.get("level") or "") in ("2", "3"):
                            explicit.append(str(info["level"]))
            if explicit:
                level3 = self._code("3", "|".join(map(str, g))) if "3" in explicit else NULL
            else:
                level3 = self._code("3", "|".join(map(str, g))) if self._is_complex(rs) else NULL
            for r in rs:
                r["看板号2"] = level2
                r["看板号3"] = level3
                r["看板号4"] = NULL

        # 单线/双绞线：只有看板1，其余留 '-'
        for r in rows:
            if category(r.get("材料名称", ""), self.rules) not in grouped:
                r["看板号2"] = NULL
                r["看板号3"] = NULL
                r["看板号4"] = NULL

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
