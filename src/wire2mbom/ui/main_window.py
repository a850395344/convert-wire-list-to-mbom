# -*- coding: utf-8 -*-
"""主窗口（升级档 UI）：深色任务控制台 + 浅色高密度工作台。

布局：
    顶栏：品牌 · 步骤指示器（导入→校验→预览→导出）· 版本日志/检查更新/设置
    左栏：打开线表 / 模板 / 转换 / 导出 / 本次结果指标（深色）
    工作区：预览 / 校验问题 / 物料汇总 / 来源追溯 / 日志（浅色）
    底栏：状态胶囊 · 平滑进度 · 耗时与行数
动效：主操作进度与数字滚动、标签页淡入、首次进入依次出场、Toast 结果提示。
"""
from __future__ import annotations

import logging
import os
import subprocess
import sys
from pathlib import Path

from PySide6.QtCore import QObject, QTimer, Qt, QThread, Signal
from PySide6.QtGui import QKeySequence, QShortcut
from PySide6.QtWidgets import (QAbstractItemView, QApplication, QComboBox, QDialog,
                               QFileDialog, QGridLayout, QHBoxLayout, QHeaderView,
                               QLabel, QMainWindow, QMessageBox, QPlainTextEdit,
                               QPushButton, QSizePolicy, QStackedWidget, QTabWidget,
                               QTableView, QTableWidget, QTableWidgetItem, QVBoxLayout,
                               QWidget)

from ..config import loader
from ..core.pipeline import Pipeline
from ..storage.db import Database
from ..version import APP_TITLE, __version__
from . import animations
from .changelog_dialog import show_changelog
from .models import DictTableModel
from .settings_dialog import SettingsDialog
from .theme import TOKENS, make_font
from .widgets import (AnimatedProgress, EmptyState, ElidedLabel, MetricTile, StepIndicator,
                      Toast, hline, section_label)
from .worker import ConvertWorker, ExportWorker

log = logging.getLogger(__name__)


# ---------------------------------------------------------------- 日志进界面
class QtLogHandler(QObject, logging.Handler):
    sig = Signal(str)

    def __init__(self):
        QObject.__init__(self)
        logging.Handler.__init__(self)
        self.setFormatter(logging.Formatter("%(asctime)s  %(levelname)-7s %(message)s"))

    def emit(self, record: logging.LogRecord) -> None:
        try:
            self.sig.emit(self.format(record))
        except Exception:
            pass


# ---------------------------------------------------------------- 主窗口
class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("%s v%s" % (APP_TITLE, __version__))
        self.resize(1500, 920)
        self.setMinimumSize(1180, 720)
        self.setAcceptDrops(True)

        self.db = Database()
        self.rules = loader.load_rules()
        self.template = loader.load_template()
        self.result = None
        self.src_path = ""
        self._worker = None
        self._export_worker = None
        self._anim_targets: list[QWidget] = []

        self._build_ui()
        self._load_templates()
        self._install_log_handler()
        self._restore_settings()
        self._update_actions()

        log.info("程序启动：%s v%s", APP_TITLE, __version__)
        log.info("配置文件：%s", loader.config_dir())
        log.info("数据目录：%s", loader.data_dir())
        QTimer.singleShot(80, self._first_show_animation)
        self._maybe_check_update()

    # ============================================================ 界面
    def _build_ui(self) -> None:
        central = QWidget(self)
        root = QVBoxLayout(central)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)

        root.addWidget(self._build_topbar())

        body = QWidget(central)
        body_lay = QHBoxLayout(body)
        body_lay.setContentsMargins(0, 0, 0, 0)
        body_lay.setSpacing(0)
        body_lay.addWidget(self._build_sidebar())
        body_lay.addWidget(self._build_workspace(), 1)
        root.addWidget(body, 1)
        self.setCentralWidget(central)

        self._build_statusbar()
        self._install_shortcuts()

    # ---------------- 顶栏
    def _build_topbar(self) -> QWidget:
        bar = QWidget(self)
        bar.setObjectName("TopBar")
        bar.setFixedHeight(60)
        lay = QHBoxLayout(bar)
        lay.setContentsMargins(16, 0, 16, 0)
        lay.setSpacing(10)

        mark = QLabel("W", bar)
        mark.setObjectName("BrandMark")
        mark.setFixedSize(32, 32)
        mark.setAlignment(Qt.AlignmentFlag.AlignCenter)
        lay.addWidget(mark)

        title = QLabel(APP_TITLE, bar)
        title.setObjectName("BrandTitle")
        lay.addWidget(title)

        pill = QLabel("v%s" % __version__, bar)
        pill.setObjectName("VersionPill")
        pill.setFixedHeight(20)
        pill.setAlignment(Qt.AlignmentFlag.AlignCenter)
        lay.addWidget(pill)

        lay.addSpacing(12)
        self.steps = StepIndicator(bar)
        lay.addWidget(self.steps, 1)

        self.btn_log = QPushButton("版本日志", bar)
        self.btn_log.setObjectName("TopAction")
        self.btn_log.setToolTip("Ctrl+L")
        self.btn_log.clicked.connect(lambda: show_changelog(self))
        lay.addWidget(self.btn_log)

        btn_update = QPushButton("检查更新", bar)
        btn_update.setObjectName("TopAction")
        btn_update.clicked.connect(lambda: self.check_update(manual=True))
        lay.addWidget(btn_update)

        btn_history = QPushButton("历史记录", bar)
        btn_history.setObjectName("TopAction")
        btn_history.clicked.connect(self.show_history)
        lay.addWidget(btn_history)

        btn_settings = QPushButton("设置", bar)
        btn_settings.setObjectName("TopAction")
        btn_settings.clicked.connect(self.open_settings)
        lay.addWidget(btn_settings)

        btn_about = QPushButton("关于", bar)
        btn_about.setObjectName("TopAction")
        btn_about.clicked.connect(self.show_about)
        lay.addWidget(btn_about)
        return bar

    # ---------------- 侧栏（深色控制台）
    def _build_sidebar(self) -> QWidget:
        side = QWidget(self)
        side.setObjectName("Sidebar")
        side.setFixedWidth(304)
        lay = QVBoxLayout(side)
        lay.setContentsMargins(16, 16, 16, 14)
        lay.setSpacing(10)
        self._anim_targets.append(side)

        lay.addWidget(section_label("任务", side))

        self.btn_open = QPushButton("打开线表…", side)
        self.btn_open.setObjectName("Primary")
        self.btn_open.setFixedHeight(40)
        self.btn_open.setToolTip("Ctrl+O")
        self.btn_open.clicked.connect(lambda: self.open_file())
        lay.addWidget(self.btn_open)
        self._anim_targets.append(self.btn_open)

        self.lbl_file = ElidedLabel("尚未选择线表文件", side)
        self.lbl_file.setObjectName("SideFile")
        self.lbl_file.setMinimumHeight(34)
        self.lbl_file.set_full_text("尚未选择线表文件")
        lay.addWidget(self.lbl_file)

        lay.addSpacing(4)
        lay.addWidget(section_label("模板", side))
        self.cmb_template = QComboBox(side)
        self.cmb_template.setMinimumHeight(32)
        lay.addWidget(self.cmb_template)

        lay.addSpacing(8)
        lay.addWidget(section_label("执行", side))
        self.btn_convert = QPushButton("开始转换", side)
        self.btn_convert.setObjectName("Primary")
        self.btn_convert.setFixedHeight(40)
        self.btn_convert.setToolTip("Ctrl+Enter")
        self.btn_convert.clicked.connect(self.do_convert)
        lay.addWidget(self.btn_convert)

        self.btn_export = QPushButton("导出 MBOM…", side)
        self.btn_export.setObjectName("NavGhost")
        self.btn_export.setFixedHeight(36)
        self.btn_export.setToolTip("Ctrl+E")
        self.btn_export.clicked.connect(self.do_export)
        lay.addWidget(self.btn_export)
        self._anim_targets += [self.cmb_template, self.btn_convert, self.btn_export]

        lay.addSpacing(10)
        lay.addWidget(section_label("本次结果", side))
        grid = QGridLayout()
        grid.setHorizontalSpacing(8)
        grid.setVerticalSpacing(8)
        self.tile_rows = MetricTile("输出行", "--", side)
        self.tile_errors = MetricTile("错误", "--", side)
        self.tile_warns = MetricTile("警告", "--", side)
        self.tile_groups = MetricTile("组数", "--", side)
        for i, tile in enumerate((self.tile_rows, self.tile_errors,
                                  self.tile_warns, self.tile_groups)):
            grid.addWidget(tile, i // 2, i % 2)
            self._anim_targets.append(tile)
        lay.addLayout(grid)

        lay.addStretch(1)
        lay.addWidget(hline(side))
        hint = ElidedLabel("数据目录：%s" % loader.data_dir(), side)
        hint.setObjectName("SideMuted")
        hint.set_full_text("数据目录：%s" % loader.data_dir())
        lay.addWidget(hint)
        tip = QLabel("拖拽线表文件到窗口也可以导入", side)
        tip.setObjectName("SideMuted")
        lay.addWidget(tip)
        return side

    # ---------------- 工作区
    def _build_workspace(self) -> QWidget:
        wrap = QWidget(self)
        lay = QVBoxLayout(wrap)
        lay.setContentsMargins(16, 12, 16, 10)
        lay.setSpacing(8)
        self._anim_targets.append(wrap)

        head = QHBoxLayout()
        self.lbl_workspace = QLabel("MBOM 预览", wrap)
        self.lbl_workspace.setStyleSheet("font-weight:600;font-size:14px;")
        head.addWidget(self.lbl_workspace)
        head.addStretch(1)
        self.lbl_state = QLabel("等待导入线表", wrap)
        self.lbl_state.setStyleSheet("color:%s;font-size:%dpx;"
                                     % (TOKENS.text_tertiary, TOKENS.fs_small))
        head.addWidget(self.lbl_state)
        lay.addLayout(head)

        self.tabs = QTabWidget(wrap)
        self.tabs.setDocumentMode(True)
        self.tabs.currentChanged.connect(self._on_tab_changed)

        self.preview_stack = QStackedWidget(wrap)
        self.preview_stack.addWidget(EmptyState(
            "还没有转换结果",
            "先在左侧选择线表文件，点「开始转换」，MBOM 行会出现在这里。", "○"))
        self.tbl_preview = self._make_table()
        self.preview_stack.addWidget(self.tbl_preview)
        self.tabs.addTab(self.preview_stack, "MBOM 预览")

        self.issues_stack = QStackedWidget(wrap)
        self.issues_stack.addWidget(EmptyState(
            "校验问题会列在这里",
            "转换后按「错误 / 警告」分级显示，每条都带源表行号和字段。", "!"))
        self.tbl_issues = self._make_table()
        self.issues_stack.addWidget(self.tbl_issues)
        self.tabs.addTab(self.issues_stack, "校验问题")

        self.summary_stack = QStackedWidget(wrap)
        self.summary_stack.addWidget(EmptyState(
            "物料汇总为空",
            "转换后按配置的聚合键合并相同物料，数量为根数，并保留来源行号。", "="))
        self.tbl_summary = self._make_table()
        self.summary_stack.addWidget(self.tbl_summary)
        self.tabs.addTab(self.summary_stack, "物料汇总")

        self.trace_stack = QStackedWidget(wrap)
        self.trace_stack.addWidget(EmptyState(
            "来源追溯为空",
            "转换后每个输出行都能对应回源表行号，便于核对复制行与分组。", "→"))
        self.tbl_trace = self._make_table()
        self.trace_stack.addWidget(self.tbl_trace)
        self.tabs.addTab(self.trace_stack, "来源追溯")

        self.txt_log = QPlainTextEdit(wrap)
        self.txt_log.setReadOnly(True)
        self.txt_log.setMaximumBlockCount(4000)
        self.txt_log.setFont(make_font(12, mono=True))
        self.txt_log.setStyleSheet("border:1px solid %s;border-radius:6px;" % TOKENS.border)
        self.tabs.addTab(self.txt_log, "日志")

        lay.addWidget(self.tabs, 1)
        return wrap

    def _autosize(self, table: QTableView, columns: list[str], rows: list[dict]) -> None:
        """按表头与内容自适应列宽（长文本截断交给单元格省略，不硬塞小字）。"""
        fm = table.fontMetrics()
        for i, col in enumerate(columns):
            head_w = fm.horizontalAdvance(str(col)) + 28
            max_txt = 0
            for r in rows[:300]:
                max_txt = max(max_txt, fm.horizontalAdvance(str(r.get(col, ""))))
            w = max(72, head_w, max_txt + 22)
            table.setColumnWidth(i, min(int(w), 260))

    def _make_table(self) -> QTableView:
        t = QTableView(self)
        t.setAlternatingRowColors(False)
        t.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        t.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        t.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        t.verticalHeader().setDefaultSectionSize(24)
        t.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        t.horizontalHeader().setHighlightSections(False)
        return t

    # ---------------- 状态栏
    def _build_statusbar(self) -> None:
        sb = self.statusBar()
        sb.setSizeGripEnabled(False)
        self.pill = QLabel("就绪", self)
        self.pill.setObjectName("StatusPill")
        self.pill.setProperty("kind", "")
        sb.addWidget(self.pill)

        self.progress = AnimatedProgress(self)
        self.progress.setFixedWidth(240)
        sb.addWidget(self.progress)

        self.lbl_elapsed = QLabel("", self)
        sb.addWidget(self.lbl_elapsed)

        spacer = QWidget(self)
        spacer.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Preferred)
        sb.addWidget(spacer, 1)

        counts_wrap = QWidget(self)
        counts_lay = QHBoxLayout(counts_wrap)
        counts_lay.setContentsMargins(0, 0, 8, 0)
        self.lbl_counts = QLabel("行 0 ｜ 错误 0 ｜ 警告 0", counts_wrap)
        self.lbl_counts.setObjectName("StatusCounts")
        counts_lay.addWidget(self.lbl_counts)
        sb.addPermanentWidget(counts_wrap)

    def _install_shortcuts(self) -> None:
        QShortcut(QKeySequence("Ctrl+O"), self, activated=lambda: self.open_file())
        QShortcut(QKeySequence("Ctrl+Enter"), self, activated=self.do_convert)
        QShortcut(QKeySequence("Ctrl+Return"), self, activated=self.do_convert)
        QShortcut(QKeySequence("Ctrl+E"), self, activated=self.do_export)
        QShortcut(QKeySequence("Ctrl+L"), self, activated=lambda: show_changelog(self))
        QShortcut(QKeySequence("F5"), self, activated=lambda: self.check_update(manual=True))

    # ============================================================ 初始化数据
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

    def _restore_settings(self) -> None:
        enabled = self.db.get_setting("ui.animations", True)
        animations.set_animations_enabled(bool(enabled))

    # ============================================================ 状态
    def _set_pill(self, kind: str, text: str) -> None:
        self.pill.setProperty("kind", kind)
        self.pill.setText(text)
        self.pill.style().unpolish(self.pill)
        self.pill.style().polish(self.pill)

    def _set_busy(self, busy: bool) -> None:
        for w in (self.btn_open, self.btn_convert, self.cmb_template):
            w.setEnabled(not busy)
        if not busy:
            self._update_actions()

    def _update_actions(self) -> None:
        self.btn_convert.setEnabled(bool(self.src_path))
        self.btn_export.setEnabled(bool(self.result and self.result.rows))

    def _first_show_animation(self) -> None:
        """首次进入：品牌 → 侧栏任务 → 执行 → 指标 → 工作区依次出场。"""
        if not animations.animations_enabled():
            return
        animations.stagger_fade(self._anim_targets[:], gap=45)

    def _on_tab_changed(self, index: int) -> None:
        w = self.tabs.widget(index)
        if w is not None:
            animations.tab_fade(w)
        self.lbl_workspace.setText(self.tabs.tabText(index))

    # ============================================================ 打开 / 转换 / 导出
    def open_file(self, path: str | None = None) -> None:
        if not path:
            path, _ = QFileDialog.getOpenFileName(
                self, "选择线表 Excel", str(Path.home()),
                "Excel 文件 (*.xls *.xlsx *.xlsm);;所有文件 (*.*)")
        if not path:
            return
        self.src_path = path
        self.lbl_file.set_full_text("线表：%s" % Path(path).name)
        self.lbl_file.setToolTip(path)
        self.lbl_state.setText("已选择线表 · 等待转换")
        self.steps.set_current(1)
        self._reset_result()
        self._update_actions()
        self._set_pill("", "就绪")
        self.lbl_counts.setText("行 0 ｜ 错误 0 ｜ 警告 0")
        Toast.show_toast(self, "已选择线表：%s" % Path(path).name, "info")
        log.info("选择线表：%s", path)

    def _reset_result(self) -> None:
        self.result = None
        self.preview_stack.setCurrentIndex(0)
        self.issues_stack.setCurrentIndex(0)
        self.summary_stack.setCurrentIndex(0)
        self.trace_stack.setCurrentIndex(0)
        for tile in (self.tile_rows, self.tile_errors, self.tile_warns, self.tile_groups):
            tile.set_value("--", animate=False)
        self.progress.set_target(0, 0)
        self.lbl_elapsed.setText("")

    def do_convert(self) -> None:
        if not self.src_path:
            Toast.show_toast(self, "请先打开线表文件", "warn")
            self.open_file()
            return
        if self._worker and self._worker.isRunning():
            return
        try:
            template = self._current_template()
            pipeline = Pipeline(template=template, kanban_lookup=self.db.kanban_lookup)
        except Exception as e:
            QMessageBox.critical(self, "配置错误", str(e))
            return
        self._set_busy(True)
        self.steps.set_current(1)
        self.lbl_state.setText("转换中…")
        self._set_pill("running", "转换中")
        self.progress.set_target(0, 0)
        self.lbl_elapsed.setText("")
        self._worker = ConvertWorker(pipeline, self.src_path, None, self)
        self._worker.progress.connect(self._on_progress)
        self._worker.finished_ok.connect(self._on_convert_done)
        self._worker.failed.connect(self._on_convert_failed)
        self._worker.start()

    def _on_progress(self, pct: int, msg: str) -> None:
        self.progress.set_target(pct)
        self.lbl_state.setText(msg)

    def _on_convert_failed(self, msg: str) -> None:
        self._set_busy(False)
        self._set_pill("error", "转换失败")
        self.lbl_state.setText("转换失败")
        Toast.show_toast(self, "转换失败：%s" % msg, "error")
        log.error("转换失败：%s", msg)

    def _on_convert_done(self, result) -> None:
        self.result = result
        self._set_busy(False)
        self.progress.set_target(100)
        self.lbl_elapsed.setText("耗时 %.2f s" % (result.elapsed_ms / 1000.0))
        self._fill_tables(result)
        try:
            self.db.save_run(result)
        except Exception:
            log.exception("写历史记录失败")
        self.steps.set_current(2)
        if result.errors:
            self._set_pill("error", "有错误")
            self.lbl_state.setText("转换完成 · 有 %d 个错误待处理" % len(result.errors))
            Toast.show_toast(self, "转换完成：%d 行，但有 %d 个错误，请先核对"
                             % (len(result.rows), len(result.errors)), "error")
        else:
            self._set_pill("ok", "转换完成")
            self.lbl_state.setText("转换完成 · 可预览/导出")
            Toast.show_toast(self, "转换完成：%d 行，%d 个警告"
                             % (len(result.rows), len(result.warnings)), "ok")
        self._update_actions()

    def do_export(self) -> None:
        if not self.result:
            Toast.show_toast(self, "请先转换", "warn")
            return
        stem = Path(self.src_path).stem if self.src_path else "MBOM"
        default = str(Path(self.src_path).with_name(stem + "_MBOM.xlsx")) if self.src_path \
            else str(loader.data_dir() / "MBOM.xlsx")
        path, _ = QFileDialog.getSaveFileName(self, "导出 MBOM", default, "Excel 文件 (*.xlsx)")
        if not path:
            return
        self._set_pill("running", "导出中")
        self.lbl_state.setText("导出中…")
        self.progress.set_target(0, 0)
        self._export_worker = ExportWorker(self.result, self.rules, path, self)
        self._export_worker.finished_ok.connect(self._on_export_done)
        self._export_worker.failed.connect(self._on_export_failed)
        self._export_worker.start()

    def _on_export_done(self, path: str) -> None:
        self.progress.set_target(100)
        self.steps.set_current(3)
        self._set_pill("ok", "已导出")
        self.lbl_state.setText("已导出：%s" % Path(path).name)
        Toast.show_toast(self, "已导出：%s" % Path(path).name, "ok")
        log.info("导出完成：%s", path)

    def _on_export_failed(self, msg: str) -> None:
        self._set_pill("error", "导出失败")
        self.lbl_state.setText("导出失败")
        Toast.show_toast(self, "导出失败：%s" % msg, "error")
        log.error("导出失败：%s", msg)

    # ============================================================ 表格填充
    PREVIEW_ORDER = ["材料名称", "图纸号", "规格", "颜色", "下料长度_绞合后",
                     "端子1", "端子2", "护套1", "孔位1", "护套2", "孔位2",
                     "焊点代号", "焊点方向", "看板号4", "看板号3", "看板号2", "看板号1",
                     "客户号", "备注"]

    def _fill_tables(self, result) -> None:
        all_cols = list(self.rules["mbom_output"]["columns"])
        preview_cols = [c for c in self.PREVIEW_ORDER if c in all_cols]
        preview_cols += [c for c in all_cols if c not in preview_cols]
        columns = preview_cols + list(result.variants)
        self._preview_model = DictTableModel(result.rows, columns)
        self.tbl_preview.setModel(self._preview_model)
        self._autosize(self.tbl_preview, columns, result.rows)
        self.preview_stack.setCurrentIndex(1)

        rows = [{"级别": i.level, "源表行号": i.src_row, "字段": i.field or "",
                 "说明": i.message, "代码": i.code} for i in result.issues]
        self._issues_model = DictTableModel(rows, ["级别", "源表行号", "字段", "说明", "代码"],
                                            color_level=True)
        self._issues_model.left_columns = {"说明"}
        self.tbl_issues.setModel(self._issues_model)
        self._autosize(self.tbl_issues, ["级别", "源表行号", "字段", "说明", "代码"], rows)
        self.tbl_issues.setColumnWidth(3, 720)
        self.issues_stack.setCurrentIndex(1)

        agg_cols = list(self.rules["aggregation"]["keys"]) + ["数量", "单位", "回路号", "源表行号"]
        self._agg_model = DictTableModel(result.aggregation, agg_cols)
        self.tbl_summary.setModel(self._agg_model)
        self._autosize(self.tbl_summary, agg_cols, result.aggregation)
        self.summary_stack.setCurrentIndex(1)

        self._trace_model = DictTableModel(
            result.trace, ["输出行号", "源表行号", "回路号", "材料名称", "焊点代号",
                           "配置组", "看板号2", "看板号1"])
        self.tbl_trace.setModel(self._trace_model)
        self._autosize(self.tbl_trace, ["输出行号", "源表行号", "回路号", "材料名称", "焊点代号",
                                        "配置组", "看板号2", "看板号1"], result.trace)
        self.trace_stack.setCurrentIndex(1)

        self.tile_rows.set_value(len(result.rows))
        self.tile_errors.set_value(len(result.errors))
        self.tile_warns.set_value(len(result.warnings))
        self.tile_groups.set_value(result.stats.get("总组数", 0))
        self.lbl_counts.setText("行 %d ｜ 错误 %d ｜ 警告 %d"
                                % (len(result.rows), len(result.errors), len(result.warnings)))

    # ============================================================ 设置 / 更新 / 历史
    def _current_template(self) -> dict:
        tid = self.cmb_template.currentData()
        return loader.load_template(tid) if tid else loader.load_template()

    def open_settings(self) -> None:
        dlg = SettingsDialog(self.db, self)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            self._restore_settings()
            log.info("设置已保存")

    def check_update(self, manual: bool = False) -> None:
        from ..updater.gitee import check_latest, is_newer
        cfg = loader.load_updater()
        info = check_latest(cfg)
        if not info:
            if manual:
                Toast.show_toast(self, "检查更新失败（网络或仓库配置问题），详见日志", "error")
            return
        if info.get("no_release"):
            if manual:
                Toast.show_toast(self, "仓库还没有发布 Release，当前已是最新版本", "info")
            return
        cur = loader.current_version()
        if not is_newer(info["version"], cur):
            if manual:
                Toast.show_toast(self, "已是最新版本 v%s" % cur, "info")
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
            Toast.show_toast(self, "下载更新包失败：%s" % e, "error")
            return
        target = loader.app_dir()
        pid = os.getpid()
        if getattr(sys, "frozen", False):
            cmd = [str(Path(target) / "Updater.exe"), "--target", str(target),
                   "--pid", str(pid), "--zip", str(zip_path), "--restart"]
        else:
            cmd = [sys.executable, "-m", "wire2mbom.updater", "--target", str(target),
                   "--pid", str(pid), "--zip", str(zip_path), "--restart"]
        try:
            subprocess.Popen(cmd, cwd=str(target))
        except Exception as e:
            Toast.show_toast(self, "启动 Updater 失败：%s" % e, "error")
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
            if not info or info.get("no_release"):
                return
            from ..updater.gitee import is_newer
            if is_newer(info["version"], loader.current_version()):
                Toast.show_toast(self, "发现新版本 v%s，可点顶栏「检查更新」升级"
                                 % info["version"], "info", 4200)

        self._check_thread.done.connect(on_done)
        self._check_thread.start()

    def show_history(self) -> None:
        dlg = QDialog(self)
        dlg.setWindowTitle("历史记录")
        dlg.resize(960, 520)
        lay = QVBoxLayout(dlg)
        tbl = QTableWidget(dlg)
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
            "配置目录：%s\n数据目录：%s\n\n版本日志：Ctrl+L\n更新源：Gitee %s/%s" % (
                APP_TITLE, __version__, loader.config_dir(), loader.data_dir(),
                loader.load_updater().get("owner"), loader.load_updater().get("repo")))

    # ============================================================ 拖拽导入
    def dragEnterEvent(self, event) -> None:
        if event.mimeData().hasUrls():
            for url in event.mimeData().urls():
                if url.toLocalFile().lower().endswith((".xls", ".xlsx", ".xlsm")):
                    event.acceptProposedAction()
                    self.lbl_state.setText("松开即可导入线表")
                    return
        event.ignore()

    def dragLeaveEvent(self, event) -> None:
        self.lbl_state.setText("等待导入线表" if not self.src_path else "已选择线表 · 等待转换")
        super().dragLeaveEvent(event)

    def dropEvent(self, event) -> None:
        for url in event.mimeData().urls():
            path = url.toLocalFile()
            if path.lower().endswith((".xls", ".xlsx", ".xlsm")):
                self.open_file(path)
                event.acceptProposedAction()
                return
        event.ignore()
