# -*- coding: utf-8 -*-
"""设置：软件更新 / 界面动效 / 数据目录（面向一线，不暴露开发配置）。"""
from __future__ import annotations

import os
import subprocess
import sys

from PySide6.QtWidgets import (QDialog, QDialogButtonBox, QFrame, QHBoxLayout,
                               QLabel, QPushButton, QVBoxLayout)

from ..config import loader
from ..storage.db import Database
from . import animations
from .widgets import ToggleSwitch


class SettingsDialog(QDialog):
    def __init__(self, db: Database, parent=None):
        super().__init__(parent)
        self.db = db
        self.setWindowTitle("设置")
        self.resize(660, 430)
        self._build()

    def _section(self, title: str) -> tuple[QFrame, QVBoxLayout]:
        card = QFrame(self)
        card.setObjectName("SettingsSection")
        lay = QVBoxLayout(card)
        lay.setContentsMargins(16, 14, 16, 14)
        lay.setSpacing(10)
        lbl = QLabel(title, card)
        lbl.setObjectName("SectionTitle")
        lay.addWidget(lbl)
        return card, lay

    def _build(self) -> None:
        cfg = loader.load_updater()
        lay = QVBoxLayout(self)
        lay.setContentsMargins(22, 20, 22, 18)
        lay.setSpacing(14)

        title = QLabel("设置", self)
        title.setObjectName("DialogTitle")
        lay.addWidget(title)
        hint = QLabel("软件更新、界面动效与数据目录。", self)
        hint.setObjectName("DialogHint")
        lay.addWidget(hint)

        card, box = self._section("软件更新")
        row0 = QHBoxLayout()
        lab0 = QLabel("启动时检查新版本", card)
        row0.addWidget(lab0)
        row0.addStretch(1)
        self.sw_start = ToggleSwitch(card, bool(cfg.get("check_on_start", True)))
        row0.addWidget(self.sw_start)
        box.addLayout(row0)
        note = QLabel("更新源由管理员维护；发现新版本会提示，不会自动覆盖。", card)
        note.setObjectName("CardHint")
        note.setWordWrap(True)
        box.addWidget(note)
        lay.addWidget(card)

        card2, box2 = self._section("界面")
        row1 = QHBoxLayout()
        lab1 = QLabel("界面动效", card2)
        row1.addWidget(lab1)
        hint1 = QLabel("关闭后直接到位，内容不变", card2)
        hint1.setObjectName("CardHint")
        row1.addWidget(hint1)
        row1.addStretch(1)
        self.sw_anim = ToggleSwitch(card2, bool(self.db.get_setting("ui.animations", True)))
        row1.addWidget(self.sw_anim)
        box2.addLayout(row1)
        lay.addWidget(card2)

        card3, box3 = self._section("数据目录")
        row = QHBoxLayout()
        btn_log = QPushButton("打开日志目录", card3)
        btn_log.setObjectName("Ghost")
        btn_log.clicked.connect(self._open_logs)
        btn_cfg = QPushButton("打开配置目录", card3)
        btn_cfg.setObjectName("Ghost")
        btn_cfg.clicked.connect(self._open_config)
        row.addWidget(btn_log)
        row.addWidget(btn_cfg)
        row.addStretch(1)
        box3.addLayout(row)
        lay.addWidget(card3)
        lay.addStretch(1)

        bb = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Save | QDialogButtonBox.StandardButton.Cancel, self)
        save = bb.button(QDialogButtonBox.StandardButton.Save)
        save.setText("保存")
        save.setStyleSheet(
            "QPushButton{background:#1F7E53;color:#FFFFFF;border:1px solid #1F7E53;"
            "border-radius:8px;padding:8px 18px;font-weight:600;}"
            "QPushButton:hover{background:#249160;border-color:#249160;}"
            "QPushButton:pressed{background:#155A3B;}")
        cancel = bb.button(QDialogButtonBox.StandardButton.Cancel)
        cancel.setText("取消")
        bb.accepted.connect(self._save)
        bb.rejected.connect(self.reject)
        lay.addWidget(bb)

    def _open_logs(self) -> None:
        _open_path(str(loader.logs_dir()))

    def _open_config(self) -> None:
        _open_path(str(loader.config_dir()))

    def _save(self) -> None:
        cfg = loader.load_updater()
        loader.save_updater_local({
            "owner": cfg.get("owner", ""),
            "repo": cfg.get("repo", ""),
            "asset_pattern": cfg.get("asset_pattern", "wire2mbom-{version}.zip"),
            "check_on_start": self.sw_start.isChecked(),
        })
        self.db.set_setting("ui.animations", self.sw_anim.isChecked())
        animations.set_animations_enabled(self.sw_anim.isChecked())
        self.accept()


def _open_path(path: str) -> None:
    try:
        if sys.platform.startswith("win"):
            os.startfile(path)  # noqa: S606
        else:
            subprocess.Popen(["xdg-open", path])
    except Exception:
        pass
