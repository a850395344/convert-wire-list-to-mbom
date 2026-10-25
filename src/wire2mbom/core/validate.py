# -*- coding: utf-8 -*-
"""转换前校验：问题定位到「源表行号 + 字段」，分 error（阻断）/ warn（可导出需复核）。"""
from __future__ import annotations

import collections

from .models import Issue, WireRecord
from .rules import category, classify_material, is_rl

NULL = "-"


def _issue(level: str, code: str, msg: str, src_row: int | None = None,
           field: str | None = None, sheet: str = "") -> Issue:
    return Issue(level=level, code=code, message=msg, src_row=src_row, field=field, sheet=sheet)


def validate(meta: dict, records: list[WireRecord], rows: list[dict],
             rules: dict, template: dict, points=None) -> list[Issue]:
    issues: list[Issue] = []
    vcfg = rules.get("validation", {})
    required = list(template.get("required_fields") or vcfg.get("required_fields") or ["回路号"])

    # ---- 模板/元信息级
    if not meta.get("图纸号"):
        issues.append(_issue("warn", "META_图纸号", "表头没找到线束图纸号，将用数据列兜底或留空"))
    if not meta.get("车型"):
        issues.append(_issue("warn", "META_车型", "表头没找到车型"))

    # ---- 逐行
    seen_codes: dict[str, list[int]] = collections.defaultdict(list)
    for rec in records:
        f = rec.fields
        for field in required:
            if not str(f.get(field, "") or "").strip() or str(f.get(field, "")) == NULL:
                issues.append(_issue("error", "REQ_%s" % field,
                                     "必填字段为空：%s" % field, rec.src_row, field))
        if vcfg.get("warn_empty_length", True) and str(f.get("净长度", "") or "").strip() in ("", NULL):
            issues.append(_issue("warn", "GAP_长度", "净长度为空（下料长度会留 '-'）", rec.src_row, "净长度"))
        has_weld = rec.left_weld or rec.right_weld
        mat = classify_material(f, rules, has_weld)
        is_bought = mat in ("天线", "气囊总成")
        ground_marks = [str(x).upper() for x in (vcfg.get("ground_marks") or ["GB"])]
        ground_codes = set(points.ground_codes) if points else set()
        weld_codes = set(points.weld_codes) if points else set()

        def _is_ground(label_field: str) -> bool:
            """搭铁点（点位表给的编号，或 GB 等前缀）：搭铁端不需要端子型号。"""
            lab = str(f.get(label_field, "") or "").strip().upper()
            if not lab:
                return False
            return lab in ground_codes or any(lab.startswith(m) for m in ground_marks)

        def _is_point_weld(label_field: str) -> bool:
            """点位表识别出的压接端：同样不需要端子型号。"""
            lab = str(f.get(label_field, "") or "").strip().upper()
            return bool(lab) and lab in weld_codes

        if vcfg.get("warn_connector_terminal_empty", True) and not is_bought:
            if (not rec.left_weld and str(f.get("左端子", "") or "").strip() in ("", NULL)
                    and not _is_ground("左标号") and not _is_point_weld("左标号")):
                issues.append(_issue("warn", "GAP_端子1", "连接器端缺端子型号（源表该格为空）",
                                     rec.src_row, "左端子"))
            if (not rec.right_weld and str(f.get("右端子", "") or "").strip() in ("", NULL)
                    and not _is_ground("右标号") and not _is_point_weld("右标号")):
                issues.append(_issue("warn", "GAP_端子2", "连接器端缺端子型号（源表该格为空）",
                                     rec.src_row, "右端子"))
        code = str(f.get("回路号", "") or "").strip()
        if code:
            seen_codes[code].append(rec.src_row)

    for code, rows_ in seen_codes.items():
        if len(rows_) > 1:
            issues.append(_issue("info", "DUP_回路号",
                                 "同一回路号出现 %d 次（源表重复行，请确认是否多根线）" % len(rows_),
                                 rows_[0], "回路号"))

    # ---- 输出行级
    for row in rows:
        # 备注写焊点的线：方向取不到时保留 '-'，不判定为问题（源表如此，工具不改源表）
        note_weld = "焊点" in str(row.get("备注", "") or "") and str(row.get("备注", "")) != NULL
        if (not note_weld and str(row.get("焊点方向", "")).strip() in ("", NULL)
                and str(row.get("焊点代号", "")) not in ("", NULL)):
            issues.append(_issue("warn", "OUT_焊点方向", "焊点方向为空", row.get("_src"), "焊点方向"))
        if str(row.get("焊点代号", "")).strip() in ("", NULL):
            continue
        # 压接点端不应有端子（孔位 R/L），有则提示
        for side, cav, term in (("1", "孔位1", "端子1"), ("2", "孔位2", "端子2")):
            if is_rl(row.get(cav), rules) and str(row.get(term, "")).strip() not in ("", NULL):
                issues.append(_issue("warn", "OUT_焊点端子",
                                     "压接点端（孔位 R/L）填了端子型号，请确认是否中压端子",
                                     row.get("_src"), term))

    # ---- 排序输出，便于界面按行号看
    issues.sort(key=lambda i: (0 if i.level == "error" else 1 if i.level == "warn" else 2,
                               i.src_row or 0, i.code))
    return issues
