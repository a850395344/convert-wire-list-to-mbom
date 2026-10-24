# -*- coding: utf-8 -*-
"""主窗口：导入线表 → 校验/转换 → 预览 → 导出（PySide6）。"""
from __future__ import annotations

import logging
import os
import subprocess
import sys
from pathlib import Path

from PySide6.QtCore import (QAbstractTableModel, QModelIndex, QObject, Qt,
                            QThread, Signal)
from PySide6.QtGui import QAction, QColor
from PySide6.QtWidgets import (QAbstractItemView, QApplication, QComboBox, QDialog,
                               QFileDialog, QHBoxLayout, QHeaderView, QLabel,
                               QMainWindow, QMessageBox, QPlainTextEdit, QProgressBar,
                               QPushButton, QSplitter, QTabWidget, QTableView, QTableWidget,
                               QTableWidgetItem, QToolBar, QVBoxLayout, QWidget)

from ..config import loader
from ..core.export import export_mbom
from ..core.pipeline import Pipeline
from ..storage.db import Database
from ..version import APP_TITLE, __version__
from .settings_dialog import SettingsDialog
from .worker import ConvertWorker, ExportWorker

log = logging.getLogger(__name__)


# ---------------------------------------------------------------- 日志进界面
class QtLogHandler(QObject, logging.Handler):
    sig = Signal(str)

    def __init__(self):
        QObject.__init__(self)
        logging.Handler.__init__(self)
        self.setFormatter(logging.Formatter("%(asctime)s [%(levelname)s] %(message)s"))

    def emit(self, record: logging.LogRecord) -> None:
        try:
            self.sig.emit(self.format(record))
        except Exception:
            pass


# ---------------------------------------------------------------- 表格模型
class DictTableModel(QAbstractTableModel):
    """通用 dict 列表模型（预览/校验/汇总共用）。"""

    def __init__(self, rows: list[dict] | None = None, columns: list[str] | None = None,
                 color_level: bool = False):
        super().__init__()
        self.rows = rows or []
        self.columns = columns or []
        self.color_level = color_level

    def set_data(self, rows: list[dict], columns: list[str]) -> None:
        self.beginResetModel()
        self.rows, self.columns = rows, columns
        self.endResetModel()

    def rowCount(self, parent=QModelIndex()) -> int:
        return 0 if parent.isValid() else len(self.rows)

    def columnCount(self, parent=QModelIndex()) -> int:
        return 0 if parent.isValid() else len(self.columns)

    def data(self, index, role=Qt.DisplayRole):
        if not index.isValid():
            return None
        row = self.rows[index.row()]
        col = self.columns[index.column()]
        if role == Qt.DisplayRole:
            v = row.get(col, "")
            return "" if v is None else str(v)
        if role == Qt.TextAlignmentRole:
            return int(Qt.AlignmentFlag.AlignCenter)
        if role == Qt.BackgroundRole and self.color_level:
            lv = str(row.get("级别", row.get("level", "")))
            if lv == "error":
                return QColor("#FDE2E2")
            if lv == "warn":
                return QColor("#FFF4D6")
        return None

    def headerData(self, section, orientation, role=Qt.DisplayRole):
        if role != Qt.DisplayRole:
            return None
        if orientation == Qt.Horizontal:
            return self.columns[section] if section < len(self.columns) else ""
        return str(section + 1)


# ---------------------------------------------------------------- 主窗口
class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("%s v%s" % (APP_TITLE, __version__))
        self.resize(1500, 900)
        self.db = Database()
        self.rules = loader.load_rules()
        self.template = loader.load_template()
        self.result = None
        self.src_path = ""
        self._worker = None
        self._export_worker = None
        self._build_ui()
        self._load_templates()
        self._install_log_handler()
        log.info("程序启动：%s v%s", APP_TITLE, __version__)
        log.info("配置文件：%s", loader.config_dir())
        log.info("数据目录：%s", loader.data_dir())
        self._maybe_check_update()

    # ---------------- UI
    def _build_ui(self) -> None:
        tb = QToolBar("主工具栏")
        tb.setMovable(False)
        self.addToolBar(tb)

        act_open = QAction("打开线表", self)
        act_open.triggered.connect(self.open_file)
        tb.addAction(act_open)

        tb.addWidget(QLabel(" 模板："))
        self.cmb_template = QComboBox()
        self.cmb_template.setMinimumWidth(240)
        tb.addWidget(self.cmb_template)

        act_convert = QAction("转换", self)
        act_convert.triggered.connect(self.do_convert)
        tb.addAction(act_convert)

        self.act_export = QAction("导出 MBOM", self)
        self.act_export.setEnabled(False)
        self.act_export.triggered.connect(self.do_export)
        tb.addAction(self.act_export)

        tb.addSeparator()
        act_settings = QAction("设置", self)
        act_settings.triggered.connect(self.open_settings)
        tb.addAction(act_settings)
        act_update = QAction("检查更新", self)
        act_update.triggered.connect(lambda: self.check_update(manual=True))
        tb.addAction(act_update)
        act_history = QAction("历史记录", self)
        act_history.triggered.connect(self.show_history)
        tb.addAction(act_history)
        act_about = QAction("关于", self)
        act_about.triggered.connect(self.show_about)
        tb.addAction(act_about)

        central = QWidget()
        root = QVBoxLayout(central)
        root.setContentsMargins(6, 6, 6, 6)

        top = QHBoxLayout()
        self.lbl_file = QLabel("尚未打开线表")
        self.lbl_file.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        top.addWidget(self.lbl_file, 1)
        self.lbl_stats = QLabel("")
        self.lbl_stats.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        top.addWidget(self.lbl_stats)
        root.addLayout(top)

        splitter = QSplitter(Qt.Horizontal)

        left = QWidget()
        lv = QVBoxLayout(left)
        lv.setContentsMargins(0, 0, 0, 0)
        lv.addWidget(QLabel("转换信息"))
        self.txt_info = QPlainTextEdit()
        self.txt_info.setReadOnly(True)
        lv.addWidget(self.txt_info, 1)
        splitter.addWidget(left)

        self.tabs = QTabWidget()
        self.tbl_preview = QTableView()
        self.tbl_issues = QTableView()
        self.tbl_summary = QTableView()
        self.tbl_trace = QTableView()
        for t in (self.tbl_preview, self.tbl_issues, self.tbl_summary, self.tbl_trace):
            t.setAlternatingRowColors(True)
            t.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
            t.verticalHeader().setDefaultSectionSize(22)
            t.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        self.tabs.addTab(self.tbl_preview, "MBOM 预览")
        self.tabs.addTab(self.tbl_issues, "校验问题")
        self.tabs.addTab(self.tbl_summary, "物料汇总")
        self.tabs.addTab(self.tbl_trace, "来源追溯")
        self.txt_log = QPlainTextEdit()
        self.txt_log.setReadOnly(True)
        self.txt_log.setMaximumBlockCount(5000)
        self.tabs.addTab(self.txt_log, "日志")
        splitter.addWidget(self.tabs)
        splitter.setSizes([320, 1180])
        root.addWidget(splitter, 1)

        bottom = QHBoxLayout()
        self.progress = QProgressBar()
        self.progress.setRange(0, 100)
        self.progress.setValue(0)
        self.progress.setMaximumWidth(360)
        bottom.addWidget(self.progress)
        self.lbl_status = QLabel("就绪")
        bottom.addWidget(self.lbl_status, 1)
        root.addLayout(bottom)
        self.setCentralWidget(central)
        self.statusBar().showMessage("就绪")

    def _load_templates(self) -> None:
        self.cmb_template.clear()
        for t in loader.list_templates():
            self.cmb_template.addItem(t["name"], t["id"])

    def _install_log_handler(self) -> None:
        self._log_handler = QtLogHandler()
        self._log_handler.sig.connect(self._append_log)
        logging.getLogger().addHandler(self._log_handler)

    def _append_log(self, text: str) -> None:
        self.txt_log.appendPlainText(text)

    # ---------------- 打开 / 转换
    def open_file(self) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self, "选择线表 Excel", str(Path.home()),
            "Excel 文件 (*.xls *.xlsx *.xlsm);;所有文件 (*.*)")
        if not path:
            return
        self.src_path = path
        self.lbl_file.setText("线表：%s" % path)
        self.lbl_status.setText("已选择线表，点击「转换」开始")
        log.info("选择线表：%s", path)

    def _current_template(self) -> dict:
        tid = self.cmb_template.currentData()
        return loader.load_template(tid) if tid else loader.load_template()

    def do_convert(self) -> None:
        if not self.src_path:
            QMessageBox.information(self, "提示", "请先打开线表 Excel")
            return
        if self._worker and self._worker.isRunning():
            QMessageBox.information(self, "提示", "正在转换，请稍候")
            return
        try:
            template = self._current_template()
            pipeline = Pipeline(template=template, kanban_lookup=self.db.kanban_lookup)
        except Exception as e:
            QMessageBox.critical(self, "配置错误", str(e))
            return
        self.progress.setValue(0)
        self.lbl_status.setText("转换中…")
        self.act_export.setEnabled(False)
        self._worker = ConvertWorker(pipeline, self.src_path, None, self)
        self._worker.progress.connect(self._on_progress)
        self._worker.finished_ok.connect(self._on_convert_done)
        self._worker.failed.connect(self._on_convert_failed)
        self._worker.start()

    def _on_progress(self, pct: int, msg: str) -> None:
        self.progress.setValue(pct)
        self.lbl_status.setText(msg)

    def _on_convert_failed(self, msg: str) -> None:
        self.lbl_status.setText("转换失败")
        QMessageBox.critical(self, "转换失败", msg)
        log.error("转换失败：%s", msg)

    def _on_convert_done(self, result) -> None:
        self.result = result
        self.progress.setValue(100)
        self.lbl_status.setText("转换完成：%d 行（错误 %d / 警告 %d）"
                                % (len(result.rows), len(result.errors), len(result.warnings)))
        self._fill_tables(result)
        try:
            run_id = self.db.save_run(result)
            log.info("已写入历史记录（run_id=%s）", run_id)
        except Exception:
            log.exception("写历史记录失败")
        self.act_export.setEnabled(bool(result.rows))
        if result.errors:
            QMessageBox.warning(self, "转换完成（有错误）",
                                "共 %d 个错误、%d 个警告，详见「校验问题」页。\n"
                                "错误存在时仍可导出草稿，但请先核对。" % (len(result.errors), len(result.warnings)))

    def _fill_tables(self, result) -> None:
        columns = list(self.rules["mbom_output"]["columns"]) + list(result.variants)
        self._preview_model = DictTableModel(result.rows, columns)
        self.tbl_preview.setModel(self._preview_model)
        for i in range(min(len(columns), 12)):
            self.tbl_preview.setColumnWidth(i, 110)

        issues = [i.to_dict() | {"级别": i.level} for i in result.issues]
        cols = ["级别", "源表行号", "字段", "说明", "代码"]
        rows = [{"级别": i["level"], "源表行号": i["src_row"], "字段": i["field"] or "",
                 "说明": i["message"], "代码": i["code"]} for i in issues]
        self._issues_model = DictTableModel(rows, cols, color_level=True)
        self.tbl_issues.setModel(self._issues_model)
        self.tbl_issues.setColumnWidth(0, 60)
        self.tbl_issues.setColumnWidth(1, 70)
        self.tbl_issues.setColumnWidth(2, 90)
        self.tbl_issues.setColumnWidth(3, 700)
        self.tbl_issues.setColumnWidth(4, 140)

        agg = result.aggregation
        agg_cols = list(self.rules["aggregation"]["keys"]) + ["数量", "单位", "回路号", "源表行号"]
        self._agg_model = DictTableModel(agg, agg_cols)
        self.tbl_summary.setModel(self._agg_model)

        self._trace_model = DictTableModel(result.trace,
                                           ["输出行号", "源表行号", "回路号", "材料名称",
                                            "焊点代号", "配置组", "看板号2", "看板号1"])
        self.tbl_trace.setModel(self._trace_model)

        info = result.summary()
        stats = result.stats
        lines = ["%s：%s" % (k, v) for k, v in info.items()]
        if stats.get("组数"):
            lines.append("组数：%s" % stats["组数"])
        if stats.get("总组数"):
            lines.append("总组数：%s" % stats["总组数"])
        lines.append("绞后长度合计：%s mm" % stats.get("绞后长度合计", "-"))
        lines.append("源数据缺项：%d 处" % len(stats.get("source_gaps", [])))
        lines.append("合压待确认：%d 组" % len(stats.get("suspects", [])))
        self.txt_info.setPlainText("\n".join(lines))
        self.lbl_stats.setText("行 %d ｜ 错误 %d ｜ 警告 %d ｜ 组 %s"
                               % (len(result.rows), len(result.errors), len(result.warnings),
                                  stats.get("总组数", "-")))

    # ---------------- 导出
    def do_export(self) -> None:
        if not self.result:
            QMessageBox.information(self, "提示", "请先转换")
            return
        default = str(Path(self.src_path).with_name(Path(self.src_path).stem + "_MBOM.xlsx"))
        path, _ = QFileDialog.getSaveFileName(self, "导出 MBOM", default, "Excel 文件 (*.xlsx)")
        if not path:
            return
        self.progress.setValue(0)
        self.lbl_status.setText("导出中…")
        self._export_worker = ExportWorker(self.result, self.rules, path, self)
        self._export_worker.finished_ok.connect(self._on_export_done)
        self._export_worker.failed.connect(self._on_export_failed)
        self._export_worker.start()

    def _on_export_done(self, path: str) -> None:
        self.progress.setValue(100)
        self.lbl_status.setText("已导出：%s" % path)
        log.info("导出完成：%s", path)
        QMessageBox.information(self, "导出完成", "已导出：\n%s" % path)

    def _on_export_failed(self, msg: str) -> None:
        self.lbl_status.setText("导出失败")
        QMessageBox.critical(self, "导出失败", msg)
        log.error("导出失败：%s", msg)

    # ---------------- 设置 / 更新 / 历史
    def open_settings(self) -> None:
        dlg = SettingsDialog(self.db, self)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            log.info("设置已保存")

    def check_update(self, manual: bool = False) -> None:
        from ..updater.gitee import check_latest
        cfg = loader.load_updater()
        info = check_latest(cfg)
        if not info:
            if manual:
                QMessageBox.warning(self, "检查更新", "检查失败（网络或仓库配置问题），详见日志")
            return
        if info.get("no_release"):
            if manual:
                QMessageBox.information(self, "检查更新", "仓库还没有发布 Release，当前已是最新版本")
            return
        from ..updater.gitee import is_newer
        cur = loader.current_version()
        if not is_newer(info["version"], cur):
            if manual:
                QMessageBox.information(self, "检查更新", "已是最新版本（v%s）" % cur)
            return
        text = "发现新版本 v%s（当前 v%s）\n\n%s\n\n是否立即更新？" % (
            info["version"], cur, (info.get("body") or "").strip()[:600])
        if QMessageBox.question(self, "发现新版本", text) != QMessageBox.StandardButton.Yes:
            return
        self._do_update(cfg, info)

    def _do_update(self, cfg: dict, info: dict) -> None:
        from ..updater.gitee import download
        try:
            zip_path = loader.data_dir() / "update" / (info.get("asset_name") or "update.zip")
            download(info["asset_url"], zip_path, cfg)
        except Exception as e:
            QMessageBox.critical(self, "更新失败", "下载更新包失败：%s" % e)
            return
        # 启动 Updater（打包后为 Updater.exe；源码运行则用 python -m）
        target = loader.app_dir()
        pid = os.getpid()
        if getattr(sys, "frozen", False):
            updater = Path(target) / "Updater.exe"
            cmd = [str(updater), "--target", str(target), "--pid", str(pid),
                   "--zip", str(zip_path), "--restart"]
        else:
            cmd = [sys.executable, "-m", "wire2mbom.updater", "--target", str(target),
                   "--pid", str(pid), "--zip", str(zip_path), "--restart"]
        try:
            subprocess.Popen(cmd, cwd=str(target))
        except Exception as e:
            QMessageBox.critical(self, "更新失败", "启动 Updater 失败：%s" % e)
            return
        log.info("已启动 Updater，主程序退出")
        QApplication.instance().quit()

    def _maybe_check_update(self) -> None:
        cfg = loader.load_updater()
        if not cfg.get("check_on_start", True):
            return

        class _CheckThread(QThread):
            done = Signal(object)

            def run(self):
                try:
                    from ..updater.gitee import check_latest
                    self.done.emit(check_latest(cfg))
                except Exception:
                    self.done.emit(None)

        self._check_thread = _CheckThread(self)

        def on_done(info):
            if not info:
                return
            from ..updater.gitee import is_newer
            if is_newer(info["version"], loader.current_version()):
                self.lbl_status.setText("发现新版本 v%s，可点「检查更新」升级" % info["version"])

        self._check_thread.done.connect(on_done)
        self._check_thread.start()

    def show_history(self) -> None:
        dlg = QDialog(self)
        dlg.setWindowTitle("历史记录")
        dlg.resize(900, 500)
        lay = QVBoxLayout(dlg)
        tbl = QTableWidget()
        runs = self.db.list_runs(200)
        cols = ["id", "created_at", "src_path", "rows", "errors", "warnings", "out_path"]
        tbl.setColumnCount(len(cols))
        tbl.setHorizontalHeaderLabels(["ID", "时间", "源文件", "行数", "错误", "警告", "输出"])
        tbl.setRowCount(len(runs))
        for i, r in enumerate(runs):
            for j, c in enumerate(cols):
                tbl.setItem(i, j, QTableWidgetItem(str(r.get(c, ""))))
        tbl.horizontalHeader().setStretchLastSection(True)
        lay.addWidget(tbl)
        dlg.exec()

    def show_about(self) -> None:
        QMessageBox.about(
            self, "关于",
            "%s v%s\n\n线表 → MBOM 转换工具（Windows 单机版）\n\n"
            "配置目录：%s\n数据目录：%s\n\n"
            "更新源：Gitee %s/%s" % (
                APP_TITLE, __version__, loader.config_dir(), loader.data_dir(),
                loader.load_updater().get("owner"), loader.load_updater().get("repo")))
