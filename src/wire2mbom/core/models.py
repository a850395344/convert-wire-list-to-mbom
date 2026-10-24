# -*- coding: utf-8 -*-
"""核心数据模型（不依赖 UI）。"""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any


@dataclass
class Issue:
    """校验/转换问题。level: error（阻断导出）/ warn（可导出需复核）/ info。"""

    level: str
    code: str
    message: str
    src_row: int | None = None
    field: str | None = None
    sheet: str = ""

    def to_dict(self) -> dict:
        return {"level": self.level, "code": self.code, "message": self.message,
                "src_row": self.src_row, "field": self.field, "sheet": self.sheet}


@dataclass
class WireRecord:
    """线表一行（标准化后的字段）。"""

    fields: dict[str, str]
    src_row: int
    variants: list[str] = field(default_factory=list)
    pattern: str = ""
    left_weld: bool = False
    right_weld: bool = False

    def get(self, key: str, default: str = "") -> str:
        return self.fields.get(key, default)


@dataclass
class ConvertResult:
    """一次转换的完整结果：界面预览、导出、入库都用它。"""

    src_path: str
    template_id: str
    meta: dict[str, str] = field(default_factory=dict)
    variants: list[str] = field(default_factory=list)
    rows: list[dict] = field(default_factory=list)          # MBOM 行（含 _ 开头的内部字段）
    issues: list[Issue] = field(default_factory=list)
    stats: dict[str, Any] = field(default_factory=dict)
    aggregation: list[dict] = field(default_factory=list)   # 相同物料聚合结果
    trace: list[dict] = field(default_factory=list)         # 输出行 -> 源表行追溯
    elapsed_ms: int = 0
    output_path: str | None = None

    @property
    def errors(self) -> list[Issue]:
        return [i for i in self.issues if i.level == "error"]

    @property
    def warnings(self) -> list[Issue]:
        return [i for i in self.issues if i.level == "warn"]

    @property
    def ok(self) -> bool:
        return not self.errors

    def summary(self) -> dict:
        return {
            "源文件": self.src_path,
            "模板": self.template_id,
            "输出行数": len(self.rows),
            "校验错误": len(self.errors),
            "校验警告": len(self.warnings),
            "聚合物料数": len(self.aggregation),
            "耗时(ms)": self.elapsed_ms,
            **{k: v for k, v in self.stats.items() if not isinstance(v, (list, dict))},
        }
