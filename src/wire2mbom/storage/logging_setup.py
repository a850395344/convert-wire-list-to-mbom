# -*- coding: utf-8 -*-
"""日志：文件（轮转）+ 控制台 + SQLite（可选，界面里查历史）。"""
from __future__ import annotations

import logging
import logging.handlers
import sys

from ..config import loader


def setup_logging(level: int = logging.INFO, db=None) -> None:
    root = logging.getLogger()
    if root.handlers:
        root.setLevel(level)
        return
    root.setLevel(level)
    fmt = logging.Formatter("%(asctime)s [%(levelname)s] %(name)s: %(message)s")

    fh = logging.handlers.RotatingFileHandler(
        str(loader.logs_dir() / "app.log"), maxBytes=2 * 1024 * 1024, backupCount=5,
        encoding="utf-8")
    fh.setFormatter(fmt)
    root.addHandler(fh)

    if sys.stderr is not None:
        ch = logging.StreamHandler()
        ch.setFormatter(fmt)
        root.addHandler(ch)

    if db is not None:
        root.addHandler(_SqliteHandler(db))


class _SqliteHandler(logging.Handler):
    def __init__(self, db):
        super().__init__()
        self.db = db

    def emit(self, record: logging.LogRecord) -> None:
        try:
            self.db.add_log(record.levelname, record.name, record.getMessage())
        except Exception:
            pass


def get_logger(name: str = "wire2mbom") -> logging.Logger:
    return logging.getLogger(name)
