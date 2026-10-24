# -*- coding: utf-8 -*-
"""设置窗口：更新源 / 令牌 / 启动检查更新 / 数据目录。"""
from __future__ import annotations

import os
import subprocess
import sys

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (QCheckBox, QDialog, QDialogButtonBox, QFormLayout,
                               QHBoxLayout, QLabel, QLineEdit, QPushButton, QVBoxLayout)

from ..config import loader
from ..storage.db import Database


class SettingsDialog(QDialog):
    def __init__(self, db: Database, parent=None):
        super().__init__(parent)
        self.db = db
        self.setWindowTitle("设置")
        self.resize(620, 420)
        self._build()

    def _build(self) -> None:
        cfg = loader.load_updater()
        lay = QVBoxLayout(self)
        form = QFormLayout()

        self.ed_owner = QLineEdit(str(cfg.get("owner", "")))
        self.ed_repo = QLineEdit(str(cfg.get("repo", "")))
        self.ed_token = QLineEdit(str(cfg.get("token", "")))
        self.ed_token.setEchoMode(QLineEdit.EchoMode.Password)
        self.ed_token.setPlaceholderText("私有仓库才需要；公开仓库留空")
        self.ed_pattern = QLineEdit(str(cfg.get("asset_pattern", "wire2mbom-{version}.zip")))
        self.chk_start = QCheckBox("启动时检查更新")
        self.chk_start.setChecked(bool(cfg.get("check_on_start", True)))

        form.addRow("Gitee owner：", self.ed_owner)
        form.addRow("Gitee repo：", self.ed_repo)
        form.addRow("访问令牌：", self.ed_token)
        form.addRow("更新包命名：", self.ed_pattern)
        form.addRow("", self.chk_start)
        lay.addLayout(form)

        info = QLabel("配置目录：%s\n数据目录：%s\n看板地址数据：%d 条"
                      % (loader.config_dir(), loader.data_dir(), self.db.kanban_count()))
        info.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        info.setWordWrap(True)
        lay.addWidget(info)

        row = QHBoxLayout()
        btn_log = QPushButton("打开日志目录")
        btn_log.clicked.connect(self._open_logs)
        btn_cfg = QPushButton("打开配置目录")
        btn_cfg.clicked.connect(self._open_config)
        row.addWidget(btn_log)
        row.addWidget(btn_cfg)
        row.addStretch(1)
        lay.addLayout(row)

        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Save | QDialogButtonBox.StandardButton.Cancel)
        bb.accepted.connect(self._save)
        bb.rejected.connect(self.reject)
        lay.addWidget(bb)

    def _open_logs(self) -> None:
        _open_path(str(loader.logs_dir()))

    def _open_config(self) -> None:
        _open_path(str(loader.config_dir()))

    def _save(self) -> None:
        patch = {
            "owner": self.ed_owner.text().strip(),
            "repo": self.ed_repo.text().strip(),
            "asset_pattern": self.ed_pattern.text().strip() or "wire2mbom-{version}.zip",
            "check_on_start": self.chk_start.isChecked(),
        }
        token = self.ed_token.text().strip()
        if token:
            patch["token"] = token
        loader.save_updater_local(patch)
        # 同步 owner/repo 到主配置（非敏感项）
        try:
            import json
            p = loader.config_dir() / "updater.json"
            cfg = json.loads(p.read_text(encoding="utf-8")) if p.exists() else {}
            cfg["owner"] = patch["owner"] or cfg.get("owner", "")
            cfg["repo"] = patch["repo"] or cfg.get("repo", "")
            cfg["asset_pattern"] = patch["asset_pattern"]
            cfg["check_on_start"] = patch["check_on_start"]
            p.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")
        except Exception:
            pass
        self.accept()


def _open_path(path: str) -> None:
    try:
        if sys.platform.startswith("win"):
            os.startfile(path)  # noqa: S606
        elif sys.platform == "darwin":
            subprocess.Popen(["open", path])
        else:
            subprocess.Popen(["xdg-open", path])
    except Exception:
        pass
