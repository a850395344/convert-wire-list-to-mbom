# -*- coding: utf-8 -*-
"""转换流水线：读取 → 校验 → 转换分组 → 看板号 → 聚合 → 导出。

只依赖 core 内部与标准库，可在 CLI / pytest 中直接使用（不 import PySide6）。
"""
from __future__ import annotations

import logging
import time
from pathlib import Path

from ..config import loader
from .aggregate import aggregate
from .coding import KanbanCoder
from .ebom import enrich_rows, insert_aux_rows
from .export import export_mbom
from .models import ConvertResult, Issue
from .reader import ReaderError, WireListReader
from .rules import category, is_rl
from .transform import apply_crimp, build_rows
from .validate import validate

log = logging.getLogger(__name__)

NULL = "-"


class Pipeline:
    def __init__(self, rules: dict | None = None, template: dict | None = None,
                 kanban_lookup=None, points=None, ebom=None,
                 kanban_starts: dict[str, str] | None = None):
        self.rules = rules or loader.load_rules()
        self.template = template or loader.load_template()
        self.kanban_lookup = kanban_lookup
        self.points = points
        self.ebom = ebom
        self.kanban_starts = kanban_starts

    # ------------------------------------------------------------ 主入口
    def run(self, src_path: str | Path, out_path: str | Path | None = None,
            progress=None, sheet: int | str | None = None,
            overrides: dict | None = None) -> ConvertResult:
        """执行完整转换流水线（纯导线校验/汇总后按需插入 EBOM 辅料独立行并导出 Excel）。"""
        t0 = time.perf_counter()
        src_path = str(src_path)
        result = ConvertResult(src_path=src_path, template_id=self.template.get("id", ""))

        def step(pct: int, msg: str) -> None:
            log.info("[%d%%] %s", pct, msg)
            if progress:
                try:
                    progress(pct, msg)
                except Exception:
                    pass

        try:
            step(5, "读取线表：%s" % Path(src_path).name)
            reader = WireListReader(self.template, self.rules)
            meta, variants, records = reader.read(src_path, sheet=sheet, overrides=overrides)
            result.meta, result.variants = meta, variants
            log.info("读取完成（Sheet=%s，表头第%s行）：%d 行线，%d 个配置",
                     meta.get("_sheet_name", "-"), meta.get("_header_row", "-"),
                     len(records), len(variants))

            step(25, "转换与分组…")
            rows, stats = build_rows(meta, variants, records, self.rules, self.points)
            if self.ebom is not None:
                step(45, "EBOM 补端子 / 工艺…")
                stats["ebom"] = enrich_rows(rows, self.rules, self.ebom)
                log.info("EBOM 补全：%s", stats["ebom"].get("压接端端子已填", 0))
            log.info("转换完成：%d 输出行", len(rows))

            step(55, "合压端子处理…")
            crimp, suspects = apply_crimp(rows, self.rules)
            stats["crimp"] = crimp
            stats["suspects"] = suspects

            step(65, "生成看板号…")
            coder = KanbanCoder(self.rules, meta, lookup=self.kanban_lookup,
                                points=self.points, kanban_starts=self.kanban_starts)
            kanban_issues = coder.assign(rows)
            stats["kanban_placeholder"] = coder.placeholder_used
            if self.kanban_starts:
                stats["kanban_starts"] = dict(self.kanban_starts)

            step(75, "相同物料聚合…")
            result.aggregation = aggregate(rows, self.rules)

            step(80, "源数据缺项统计…")
            stats["source_gaps"] = _source_gaps(rows, self.rules, self.points)

            result.issues = list(kanban_issues)
            result.issues.extend(validate(meta, records, rows, self.rules, self.template, self.points))
            result.trace = _trace(rows)
            if self.ebom is not None:
                rows, aux_cnt = insert_aux_rows(rows, self.rules, self.ebom, self.points)
                stats["aux_rows"] = aux_cnt
            result.rows = rows
            result.stats = stats
            log.info("校验：错误 %d、警告 %d", len(result.errors), len(result.warnings))

            if out_path:
                step(90, "导出 Excel…")
                result.output_path = export_mbom(result, out_path, self.rules)
                log.info("已导出：%s", result.output_path)

            step(100, "完成")
        except ReaderError as e:
            log.error("读取失败：%s", e)
            result.issues.append(Issue(level="error", code="READ_FAIL", message=str(e)))
        except Exception as e:  # 兜底：不让界面崩
            log.exception("转换异常")
            result.issues.append(Issue(level="error", code="PIPELINE_FAIL",
                                       message="转换异常：%s" % e))
        result.elapsed_ms = int((time.perf_counter() - t0) * 1000)
        return result


# ---------------------------------------------------------------- 辅助
def _source_gaps(rows: list[dict], rules: dict, points=None) -> list[dict]:
    """源表缺项统计；口径与校验一致（搭铁端/压接端不算缺端子，线径/颜色空属正常）。"""
    gaps: list[dict] = []
    vcfg = rules.get("validation", {})
    ground_codes = {str(x).upper() for x in points.ground_codes} if points else set()
    weld_codes = {str(x).upper() for x in points.weld_codes} if points else set()

    def is_ground(label: str) -> bool:
        lab = str(label or "").strip().upper()
        return bool(lab) and lab in ground_codes

    def is_point_weld(label: str) -> bool:
        lab = str(label or "").strip().upper()
        return bool(lab) and lab in weld_codes

    for row in rows:
        code = row.get("图纸号", NULL)
        mat = category(row.get("材料名称", ""), rules)
        is_bought = mat in ("天线", "气囊总成")
        for cavk, termk, labk in (("孔位1", "端子1", "护套1"), ("孔位2", "端子2", "护套2")):
            if is_bought or is_rl(row.get(cavk), rules):
                continue
            if is_ground(row.get(labk)) or is_point_weld(row.get(labk)):
                continue
            if row.get(termk) == NULL:
                gaps.append({"回路号": code, "材料名称": row.get("材料名称"),
                             "缺失字段": termk, "说明": "连接器端缺端子型号（源表该格为空）",
                             "源表行号": row.get("_src")})
        # 线径/颜色为空：天线、屏蔽层引线等属正常，不再计入缺项
        if row.get("客户号") == NULL:
            gaps.append({"回路号": code, "材料名称": row.get("材料名称"), "缺失字段": "客户号",
                         "说明": "源表供应商零件号为空", "源表行号": row.get("_src")})
    return gaps


def _trace(rows: list[dict]) -> list[dict]:
    out = []
    for i, row in enumerate(rows, start=1):
        out.append({
            "输出行号": i,
            "源表行号": row.get("_src"),
            "回路号": row.get("图纸号"),
            "材料名称": row.get("材料名称"),
            "焊点代号": row.get("焊点代号"),
            "配置组": row.get("_grp_pat") or row.get("_pat"),
            "看板号2": row.get("看板号2"),
            "看板号1": row.get("看板号1"),
        })
    return out
