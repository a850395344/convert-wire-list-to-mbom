# -*- coding: utf-8 -*-
"""后台转换线程：转换/导出都不阻塞界面。"""
from __future__ import annotations

import logging

from PySide6.QtCore import QThread, Signal

from ..core.export import export_mbom
from ..core.pipeline import Pipeline

log = logging.getLogger(__name__)


class ConvertWorker(QThread):
    progress = Signal(int, str)      # 百分比, 文案
    finished_ok = Signal(object)     # ConvertResult
    failed = Signal(str)

    def __init__(self, pipeline: Pipeline, src: str, out: str | None = None,
                 parent=None, sheet=None, overrides: dict | None = None):
        super().__init__(parent)
        self.pipeline = pipeline
        self.src = src
        self.out = out
        self.sheet = sheet
        self.overrides = overrides

    def run(self) -> None:  # noqa: D401
        try:
            result = self.pipeline.run(
                self.src,
                self.out,
                progress=lambda p, m: self.progress.emit(p, m),
                sheet=self.sheet,
                overrides=self.overrides,
            )
            self.finished_ok.emit(result)
        except Exception as e:  # 兜底
            log.exception("转换线程异常")
            self.failed.emit(str(e))


class ExportWorker(QThread):
    finished_ok = Signal(str)
    failed = Signal(str)

    def __init__(self, result, rules: dict, out: str, parent=None):
        super().__init__(parent)
        self.result = result
        self.rules = rules
        self.out = out

    def run(self) -> None:
        try:
            path = export_mbom(self.result, self.out, self.rules)
            self.result.output_path = path
            self.finished_ok.emit(path)
        except Exception as e:
            log.exception("导出失败")
            self.failed.emit(str(e))
