# -*- coding: utf-8 -*-
"""相同物料聚合：按配置的键合并，数量 = 根数，保留来源行号（可追溯）。

用于「物料汇总」页与界面汇总视图；不改动教程版 43 列 MBOM 主表（导线用量按教程留 '-'）。
"""
from __future__ import annotations

import collections

NULL = "-"


def aggregate(rows: list[dict], rules: dict) -> list[dict]:
    """按配置键聚合纯导线行（跳过 _dup 重复副本与辅料行），返回物料汇总列表。"""
    keys = list(rules.get("aggregation", {}).get("keys")
                or ["材料名称", "规格", "颜色", "下料长度_绞合后", "端子1", "端子2"])
    buckets: "collections.OrderedDict[tuple, dict]" = collections.OrderedDict()
    for r in rows:
        if r.get("_dup"):
            continue
        key = tuple(str(r.get(k, NULL)) for k in keys)
        b = buckets.get(key)
        if b is None:
            b = {k: str(r.get(k, NULL)) for k in keys}
            b["数量"] = 0
            b["单位"] = str(r.get("单位", "mm"))
            b["回路号"] = []
            b["源表行号"] = []
            b["看板号2"] = str(r.get("看板号2", NULL))
            b["看板号1"] = str(r.get("看板号1", NULL))
            buckets[key] = b
        b["数量"] += 1
        code = str(r.get("图纸号", NULL))
        if code not in b["回路号"]:
            b["回路号"].append(code)
        src = r.get("_src")
        if src not in b["源表行号"]:
            b["源表行号"].append(src)
    out = []
    for b in buckets.values():
        b["回路号"] = "、".join(b["回路号"])
        b["源表行号"] = "、".join(str(x) for x in b["源表行号"])
        out.append(b)
    # 排序：按材料名称出现顺序 + 规格
    order = {m: i for i, m in enumerate(rules.get("material_order", []))}
    out.sort(key=lambda b: (order.get(str(b.get("材料名称", "")), 99),
                            str(b.get("规格", "")), str(b.get("颜色", ""))))
    return out
