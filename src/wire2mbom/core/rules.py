# -*- coding: utf-8 -*-
"""规则引擎：把 business_rules.json 里的配置翻译成函数（材料分类、颜色、线径、焊点判断…）。"""
from __future__ import annotations

import re

NULL = "-"


def color_cn(code: str, rules: dict) -> str:
    """线色代码 → 中文（Gr→灰，B/W→黑/白）。未知颜色原样返回。"""
    s = (code or "").strip()
    if not s or s == NULL:
        return NULL
    codes = [(str(k), str(v)) for k, v in rules.get("color_codes", [])]
    parts = [p.strip() for p in s.replace("／", "/").split("/") if p.strip()]
    out = []
    for p in parts:
        hit = NULL
        for k, v in codes:
            if p == k:
                hit = v
                break
        out.append(hit if hit != NULL else p)
    return "/".join(out)


def gauge_txt(v, rules: dict) -> str:
    """线径：0.5/25→2.5/60→6.0 等规范化。"""
    s = str(v if v is not None else "").strip()
    if isinstance(v, float) and v.is_integer():
        s = str(int(v))
    fix = {str(k): str(val) for k, val in rules.get("gauge_fix", {}).items()}
    if s in fix:
        return fix[s]
    if s.isdigit() and len(s) == 1:
        return s + ".0"
    return s or NULL


def is_rl(value, rules: dict) -> bool:
    """孔位是否为压接点方向（R/L）。"""
    vals = [str(x).upper() for x in rules.get("weld", {}).get("direction_values", ["R", "L"])]
    return str(value or "").strip().upper() in vals


def _match_rule(rec: dict, rule: dict, has_weld: bool) -> bool:
    """单条材料分类规则的匹配判断。"""
    if "note_contains" in rule and str(rule["note_contains"]) not in rec.get("备注", ""):
        return False
    if "note_any" in rule and not any(str(x) in rec.get("备注", "") for x in rule["note_any"]):
        return False
    if "线种_equals" in rule and rec.get("线种", "") != rule["线种_equals"]:
        return False
    if "绞合线_prefix" in rule and not rec.get("绞合线", "").startswith(rule["绞合线_prefix"]):
        return False
    if "绞合线_nonempty" in rule and bool(rec.get("绞合线", "")) != bool(rule["绞合线_nonempty"]):
        return False
    if "has_weld" in rule and has_weld != bool(rule["has_weld"]):
        return False
    return True


def classify_material(rec: dict, rules: dict, has_weld: bool) -> str:
    """按 material_rules 顺序归类材料名称（用户自定义词表）。"""
    for rule in rules.get("material_rules", []):
        if not _match_rule(rec, rule, has_weld):
            continue
        cat = rule["category"]
        suffix_field = rule.get("suffix_field")
        if suffix_field:
            suffix = str(rec.get(suffix_field, "") or "")
            if suffix:
                return cat + suffix
        return cat
    return "单线"


def category(mat: str, rules: dict) -> str:
    """材料名称 → 类别（去掉 TW/MC 后缀）。"""
    for pre in rules.get("material_categories", []):
        if mat.startswith(pre):
            return pre
    # 兼容：配置里没给 material_categories 时按已知前缀
    for pre in ("双绞压接线", "双绞线", "屏蔽层引线", "屏蔽线", "气囊总成", "天线",
                "铝线", "搭铁单线", "压接搭铁线", "并头搭铁线", "单线", "压接线"):
        if mat.startswith(pre):
            return pre
    return mat


def display_material_name(mat: str, rules: dict) -> str:
    """MBOM 导出时的材料名称展示：单线/压接/搭铁统一为「电线」，双绞去掉前缀直写编号，其余保留原名。"""
    s = str(mat or "").strip()
    if not s or s == NULL:
        return NULL
    cat = category(s, rules)
    if cat in ("单线", "压接线", "搭铁单线", "压接搭铁线", "并头搭铁线"):
        return "电线"
    if cat in ("双绞线", "双绞压接线"):
        rest = s[len(cat):].strip()
        return rest if rest else "电线"
    return s


def weld_categories(rules: dict) -> set[str]:
    return set(rules.get("weld_categories", ["压接线", "双绞压接线", "屏蔽层引线"]))


def grouped_categories(rules: dict) -> set[str]:
    return set(rules.get("grouped_categories",
                         ["压接线", "双绞压接线", "屏蔽线", "屏蔽层引线", "天线", "气囊总成", "铝线"]))


def cfg_text(rec: dict) -> str:
    return " ".join(str(rec.get("_cfg", "")).split()) or "(空配置)"


def cfg_weight(cfg: str) -> int:
    if cfg == "ALL":
        return 0
    if cfg.startswith("(空"):
        return 1
    return 2


def note_weld_code(note: str, rules: dict) -> str | None:
    """已停用从备注识别焊点：仅当配置显式提供非空 weld.note_pattern 时才匹配。"""
    pattern = str((rules.get("weld", {}) or {}).get("note_pattern") or "").strip()
    if not pattern:
        return None
    m = re.search(pattern, note or "")
    return m.group(1) if m else None


def pat_sub(wire_pat: str, grp_pat: str) -> bool:
    """wire_pat 是否覆盖 grp_pat（线在该组每个变体都存在）。"""
    return all(a == "1" or b == "0" for a, b in zip(wire_pat, grp_pat))
