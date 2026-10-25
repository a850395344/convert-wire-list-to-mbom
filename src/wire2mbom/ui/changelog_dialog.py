# -*- coding: utf-8 -*-
"""版本日志：展示 CHANGELOG.md（Markdown），当前版本高亮，可顺手检查更新。"""
from __future__ import annotations

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (QDialog, QHBoxLayout, QLabel, QPushButton,
                               QTextBrowser, QVBoxLayout)

from ..config import loader
from ..version import APP_TITLE, __version__
from .theme import make_font
from .widgets import Toast


class ChangelogDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("版本日志")
        self.resize(820, 640)
        self._build()

    def _build(self) -> None:
        lay = QVBoxLayout(self)
        lay.setContentsMargins(20, 18, 20, 16)
        lay.setSpacing(10)

        head = QHBoxLayout()
        title = QLabel("版本日志", self)
        title.setObjectName("DialogTitle")
        head.addWidget(title)
        cur = QLabel("当前版本 v%s" % __version__, self)
        cur.setObjectName("VersionPill")
        head.addWidget(cur)
        head.addStretch(1)
        lay.addLayout(head)

        hint = QLabel("更新内容来自 CHANGELOG.md；在线升级会用 Gitee Release 的说明同步更新。", self)
        hint.setObjectName("DialogHint")
        lay.addWidget(hint)

        self.browser = QTextBrowser(self)
        self.browser.setOpenExternalLinks(True)
        text = loader.read_changelog_text()
        # 去掉与对话框标题重复的一级标题
        lines = text.splitlines()
        if lines and lines[0].lstrip().startswith("# "):
            lines = lines[1:]
        text = "\n".join(lines).lstrip()
        try:
            self.browser.setMarkdown(text)
        except Exception:
            self.browser.setPlainText(text)
        self.browser.setFont(make_font(13))
        lay.addWidget(self.browser, 1)

        row = QHBoxLayout()
        self.btn_update = QPushButton("检查更新", self)
        self.btn_update.setObjectName("Ghost")
        self.btn_update.clicked.connect(self._check_update)
        row.addWidget(self.btn_update)
        row.addStretch(1)
        btn_close = QPushButton("关闭", self)
        btn_close.setObjectName("Primary")
        btn_close.clicked.connect(self.accept)
        row.addWidget(btn_close)
        lay.addLayout(row)

    def _check_update(self) -> None:
        win = self.parent()
        while win is not None and not hasattr(win, "check_update"):
            win = win.parent()
        if win is not None:
            self.accept()
            win.check_update(manual=True)
            return
        Toast.show_toast(self, "请从主界面「检查更新」升级", "info")


def show_changelog(parent) -> None:
    dlg = ChangelogDialog(parent)
    dlg.exec()
