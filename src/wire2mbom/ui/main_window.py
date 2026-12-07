# -*- coding: utf-8 -*-
"""主窗口：白色协作工作台（参考“浮岛工作室”式三栏版式）。

布局：
    图标栏（栏目）：工作台 / 文件 / 历史 / 日志 / 设置 / 帮助 / 更新
    任务栏（上下文）：当前线表 · 模板 · 最近转换 · 快捷入口 · 版本
    工作区（内容）：
        页头：标题 + 状态胶囊 + 历史/设置 + 导出 / 开始转换
        导入卡片：拖拽区 / 文件信息 + 步骤条 + 进度
        结果卡片：MBOM 预览 / 校验问题 / 物料汇总 / 来源追溯 / 日志
    右栏（本次结果）：指标 · 看板分组 · 校验提醒 · 导出
动效：整窗单次淡入；Tab 指示条滑动；转换进度/百分比递增/骨架屏；状态淡入；Toast 结果提示。
"""
from __future__ import annotations

import logging
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from PySide6.QtCore import (QEasingCurve, QObject, QPropertyAnimation, QTimer, Qt,
                            QThread, QUrl, QVariantAnimation, Signal)
from PySide6.QtGui import (QColor, QDesktopServices, QIcon, QKeySequence, QPalette,
                           QShortcut)
from PySide6.QtWidgets import (QAbstractItemView, QApplication, QComboBox, QDialog,
                               QFileDialog, QFrame, QGridLayout, QHBoxLayout, QHeaderView,
                               QLabel, QMainWindow, QMessageBox, QPlainTextEdit,
                               QPushButton, QSizePolicy, QStackedWidget, QStyleFactory,
                               QTabWidget, QTableView, QTableWidget, QTableWidgetItem,
                               QVBoxLayout, QWidget)

from ..config import loader
from ..core.pipeline import Pipeline
from ..core.reader import list_sheet_names
from ..core.ebom import EbomError, load_ebom
from ..core.points import PointsError, load_points, write_template
from ..storage.db import Database
from ..version import APP_TITLE, __version__
from . import animations
from .changelog_dialog import show_changelog
from .column_mapper import ColumnMapperDialog
from .models import DictTableModel
from .settings_dialog import SettingsDialog
from .theme import TOKENS, make_font
from .widgets import (AnimatedProgress, Avatar, Card, CardTitle, DropZone, ElidedLabel,
                      EmptyState, ListRow, LoadingState, RailButton, SlidingTabBar,
                      SoftButton, StatTile, StepTrail, TemplatePicker, Toast, icon_label,
                      section_label, svg_icon)
from .worker import ConvertWorker, ExportWorker

log = logging.getLogger(__name__)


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


def _short_name(path: str) -> str:
    stem = Path(path).stem
    parts = [p for p in stem.split("_") if p]
    if len(parts) >= 3:
        return parts[-2]
    return stem


def _clear_layout(layout) -> None:
    while layout.count():
        item = layout.takeAt(0)
        w = item.widget()
        if w is not None:
            w.deleteLater()


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("%s v%s" % (APP_TITLE, __version__))
        self.resize(1500, 920)
        self.setMinimumSize(1240, 760)
        self.setAcceptDrops(True)

        self.db = Database()
        self.rules = loader.load_rules()
        self.template = loader.load_template()
        self.result = None
        self.src_path = ""
        self.points_path = ""
        self.ebom_path = ""
        self.ebom_maps = None
        self._worker = None
        self._export_worker = None
        self._check_thread = None
        self._latest_info = None
        self._latest_checking = False
        self._anim_targets: list[QWidget] = []
        self._last_export = ""

        self._build_ui()
        self._load_templates()
        self._install_log_handler()
        self._restore_settings()
        self._reset_result()
        self._update_actions()
        self._refresh_recent()
        self.toast_right_offset = TOKENS.right_w + TOKENS.s5

        log.info("程序启动：%s v%s", APP_TITLE, __version__)
        log.info("配置文件：%s", loader.config_dir())
        log.info("数据目录：%s", loader.data_dir())
        QTimer.singleShot(60, self._first_show_animation)
        self._maybe_check_update()

    # ============================================================ 整体
    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        # 窄窗口优先收起右侧结果栏，避免主区被挤成双滚动条
        if hasattr(self, "right_panel"):
            self.right_panel.setVisible(self.width() >= 1320)

    def _build_ui(self) -> None:
        central = QWidget(self)
        central.setObjectName("Root")
        outer = QVBoxLayout(central)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setSpacing(0)

        content = QWidget(central)
        root = QHBoxLayout(content)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)
        root.addWidget(self._build_rail())
        self.sidebar = self._build_sidebar()
        root.addWidget(self.sidebar)
        root.addWidget(self._build_main(), 1)
        self.right_panel = self._build_right_panel()
        root.addWidget(self.right_panel)
        outer.addWidget(content, 1)
        outer.addWidget(self._build_footer(central))
        self.setCentralWidget(central)
        self._install_shortcuts()

    # ---------------- 图标栏
    def _build_rail(self) -> QWidget:
        rail = QWidget(self)
        rail.setObjectName("Rail")
        rail.setFixedWidth(TOKENS.rail_w)
        lay = QVBoxLayout(rail)
        lay.setContentsMargins(10, 16, 10, 12)
        lay.setSpacing(6)

        logo = Avatar("W", rail, 34)
        logo.setStyleSheet("background:%s;color:#FFFFFF;border-radius:10px;font-weight:700;"
                           % TOKENS.primary)
        logo_row = QHBoxLayout()
        logo_row.addStretch(1)
        logo_row.addWidget(logo)
        logo_row.addStretch(1)
        lay.addLayout(logo_row)
        lay.addSpacing(14)

        self.btn_rail_home = RailButton("home", "工作台", rail, checkable=True)
        self.btn_rail_home.setChecked(True)
        self.btn_rail_home.clicked.connect(lambda: self.btn_rail_home.setChecked(True))
        lay.addWidget(self.btn_rail_home)

        btn_file = RailButton("folder", "打开线表（Ctrl+O）", rail)
        btn_file.clicked.connect(lambda: self.open_file())
        lay.addWidget(btn_file)

        btn_history = RailButton("clock", "历史记录", rail)
        btn_history.clicked.connect(self.show_history)
        lay.addWidget(btn_history)

        btn_logs = RailButton("list", "转换日志", rail)
        btn_logs.clicked.connect(lambda: self.tabs.setCurrentIndex(4))
        lay.addWidget(btn_logs)

        btn_settings = RailButton("settings", "设置", rail)
        btn_settings.clicked.connect(self.open_settings)
        lay.addWidget(btn_settings)

        lay.addStretch(1)

        btn_help = RailButton("help", "关于", rail)
        btn_help.clicked.connect(self.show_about)
        lay.addWidget(btn_help)

        btn_update = RailButton("download", "检查更新（F5）", rail)
        btn_update.clicked.connect(lambda: self.check_update(manual=True))
        lay.addWidget(btn_update)

        lay.addSpacing(6)
        avatar = Avatar("工", rail, 32)
        avatar.setStyleSheet("background:%s;color:%s;border-radius:16px;font-weight:700;"
                             % (TOKENS.surface_sunken, TOKENS.text_secondary))
        avatar.setToolTip("当前用户：工艺工程师")
        row = QHBoxLayout()
        row.addStretch(1)
        row.addWidget(avatar)
        row.addStretch(1)
        lay.addLayout(row)

        self._anim_targets.append(rail)
        return rail

    # ---------------- 任务栏
    def _build_sidebar(self) -> QWidget:
        side = QWidget(self)
        side.setObjectName("Sidebar")
        side.setFixedWidth(TOKENS.sidebar_w)
        lay = QVBoxLayout(side)
        lay.setContentsMargins(12, 14, 12, 12)
        lay.setSpacing(8)

        head = QHBoxLayout()
        title = QLabel("任务", side)
        title.setObjectName("SideTitle")
        head.addWidget(title)
        head.addStretch(1)
        btn_add = QPushButton(side)
        btn_add.setObjectName("IconOnly")
        btn_add.setIcon(svg_icon("upload", TOKENS.text_secondary, 17))
        btn_add.setFixedSize(28, 28)
        btn_add.setToolTip("打开线表（Ctrl+O）")
        btn_add.clicked.connect(lambda: self.open_file())
        head.addWidget(btn_add)
        lay.addLayout(head)

        # 当前线表
        self.file_row = ListRow("sheet", "尚未选择线表", trailing="", parent=side,
                                color=TOKENS.primary)
        self.file_row.clicked.connect(lambda: self.open_file())
        self.file_row.lbl_title.setStyleSheet("font-size:13px;font-weight:600;")
        lay.addWidget(self.file_row)
        self.lbl_file_meta = QLabel("支持 .xls / .xlsx / .xlsm", side)
        self.lbl_file_meta.setObjectName("SideMuted")
        self.lbl_file_meta.setContentsMargins(10, 0, 8, 2)
        lay.addWidget(self.lbl_file_meta)

        lay.addSpacing(6)
        lay.addWidget(section_label("模板", side))
        self.cmb_template = TemplatePicker(side)
        lay.addWidget(self.cmb_template)

        lay.addSpacing(4)
        lay.addWidget(section_label("工作表（Sheet）", side))
        self.cmb_sheet = QComboBox(side)
        self.cmb_sheet.addItem("自动识别最佳 Sheet", None)
        self.cmb_sheet.setToolTip("默认自动识别最佳 Sheet，也可手动挑选工作簿里的任意工作表")
        self.cmb_sheet.currentIndexChanged.connect(self._on_sheet_changed)
        lay.addWidget(self.cmb_sheet)
        self._manual_overrides: dict | None = None

        lay.addSpacing(6)
        lay.addWidget(section_label("最近转换", side))
        self.recent_box = QWidget(side)
        self.recent_lay = QVBoxLayout(self.recent_box)
        self.recent_lay.setContentsMargins(0, 0, 0, 0)
        self.recent_lay.setSpacing(2)
        lay.addWidget(self.recent_box)

        lay.addSpacing(6)
        lay.addWidget(section_label("快捷入口", side))
        for icon, text, slot in (
            ("clock", "版本日志", lambda: show_changelog(self)),
            ("download", "检查更新", lambda: self.check_update(manual=True)),
            ("settings", "设置", self.open_settings),
            ("info", "关于", self.show_about),
        ):
            row = ListRow(icon, text, parent=side)
            row.clicked.connect(slot)
            lay.addWidget(row)

        lay.addStretch(1)
        foot = QWidget(side)
        foot_lay = QHBoxLayout(foot)
        foot_lay.setContentsMargins(8, 0, 8, 0)
        foot_lay.setSpacing(8)
        dot = QWidget(foot)
        dot.setFixedSize(7, 7)
        dot.setStyleSheet("background:%s;border-radius:3px;" % TOKENS.primary)
        foot_lay.addWidget(dot)
        ver = QLabel("v%s · 本地数据" % __version__, foot)
        ver.setObjectName("SideMuted")
        ver.setToolTip("数据目录：%s" % loader.data_dir())
        foot_lay.addWidget(ver)
        foot_lay.addStretch(1)
        lay.addWidget(foot)

        self._anim_targets.append(side)
        return side

    # ---------------- 工作区
    def _build_main(self) -> QWidget:
        wrap = QWidget(self)
        lay = QVBoxLayout(wrap)
        lay.setContentsMargins(30, 26, 30, 18)
        lay.setSpacing(20)
        self._anim_targets.append(wrap)

        # 页头
        head = QHBoxLayout()
        head.setSpacing(10)
        titles = QVBoxLayout()
        titles.setSpacing(4)
        eyebrow = QLabel("WIRE HARNESS  /  MBOM WORKBENCH", wrap)
        eyebrow.setObjectName("Eyebrow")
        titles.addWidget(eyebrow)
        t = QLabel("线表转 MBOM", wrap)
        t.setObjectName("PageTitle")
        titles.addWidget(t)
        sub = QLabel("把回路表变成可下料、可压接的 43 列 MBOM", wrap)
        sub.setObjectName("PageSub")
        titles.addWidget(sub)
        head.addLayout(titles)
        head.addStretch(1)

        self.pill = QLabel("就绪", wrap)
        self.pill.setObjectName("StatusPill")
        self.pill.setProperty("kind", "")
        self.pill.setFixedHeight(28)
        self.pill.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.pill.setSizePolicy(QSizePolicy.Policy.Fixed, QSizePolicy.Policy.Fixed)
        head.addWidget(self.pill, 0, Qt.AlignmentFlag.AlignVCenter)

        btn_history = QPushButton(wrap)
        btn_history.setObjectName("IconOnly")
        btn_history.setIcon(svg_icon("clock", TOKENS.text_secondary, 18))
        btn_history.setFixedSize(34, 34)
        btn_history.setToolTip("历史记录")
        btn_history.clicked.connect(self.show_history)
        head.addWidget(btn_history)

        btn_settings = QPushButton(wrap)
        btn_settings.setObjectName("IconOnly")
        btn_settings.setIcon(svg_icon("settings", TOKENS.text_secondary, 18))
        btn_settings.setFixedSize(34, 34)
        btn_settings.setToolTip("设置")
        btn_settings.clicked.connect(self.open_settings)
        head.addWidget(btn_settings)

        self.btn_export = QPushButton("导出 MBOM", wrap)
        self.btn_export.setObjectName("Secondary")
        self.btn_export.setMinimumHeight(34)
        self.btn_export.setToolTip("Ctrl+E")
        self.btn_export.clicked.connect(self.do_export)
        head.addWidget(self.btn_export)

        self.btn_convert = SoftButton("开始转换", wrap)
        self.btn_convert.setObjectName("Primary")
        self.btn_convert.setMinimumHeight(34)
        self.btn_convert.setToolTip("Ctrl+Enter")
        self.btn_convert.clicked.connect(self.do_convert)
        head.addWidget(self.btn_convert)
        lay.addLayout(head)

        # 导入卡片
        self.import_card = Card(wrap, hoverable=False, margins=(0, 0, 0, 0), spacing=0)
        card_lay = self.import_card.vbox

        self.import_stack = QStackedWidget(self.import_card)
        self.drop_zone = DropZone(self.import_card)
        self.drop_zone.clicked.connect(lambda: self.open_file())
        self.drop_zone.fileDropped.connect(self._handle_dropped_file)
        # 「选择线表文件」按钮直连，避免父级 DropZone 的 mousePress 信号把点击吞掉/重复触发
        try:
            self.drop_zone.btn_pick.clicked.disconnect()
        except Exception:
            pass
        self.drop_zone.btn_pick.clicked.connect(lambda: self.open_file())
        self.import_stack.addWidget(self.drop_zone)

        file_wrap = QWidget(self.import_card)
        fw = QHBoxLayout(file_wrap)
        fw.setContentsMargins(2, 4, 2, 2)
        fw.setSpacing(10)
        info = QVBoxLayout()
        info.setSpacing(2)
        title_line = QHBoxLayout()
        title_line.setSpacing(8)
        self.lbl_file_format = QLabel("XLS", file_wrap)
        self.lbl_file_format.setObjectName("FileFormatBadge")
        self.lbl_file_format.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.lbl_file_format.setFixedSize(34, 22)
        title_line.addWidget(self.lbl_file_format)
        self.lbl_import_name = ElidedLabel("尚未选择线表文件", file_wrap)
        self.lbl_import_name.setStyleSheet("font-size:15px;font-weight:600;")
        title_line.addWidget(self.lbl_import_name, 1)
        info.addLayout(title_line)
        self.lbl_import_meta = QLabel("支持 .xls / .xlsx / .xlsm", file_wrap)
        self.lbl_import_meta.setObjectName("CardHint")
        info.addWidget(self.lbl_import_meta)
        fw.addLayout(info, 1)
        self.btn_change = QPushButton("更换", file_wrap)
        self.btn_change.setObjectName("Ghost")
        self.btn_change.clicked.connect(lambda: self.open_file())
        fw.addWidget(self.btn_change)
        self.btn_clear = QPushButton("清空", file_wrap)
        self.btn_clear.setObjectName("Ghost")
        self.btn_clear.clicked.connect(self.clear_file)
        fw.addWidget(self.btn_clear)
        self.import_stack.addWidget(file_wrap)
        self.import_stack.setFixedHeight(196)
        self._import_height_anim = None

        card_lay.addWidget(self.import_stack)

        # 数据源：点位表 / EBOM 合并成一条紧凑行
        source_row = QWidget(self.import_card)
        source_row.setObjectName("PointsRow")
        source_row.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        sr = QHBoxLayout(source_row)
        sr.setContentsMargins(22, 8, 22, 8)
        sr.setSpacing(10)

        # 点位表段
        sr.addWidget(icon_label("pin", TOKENS.primary, 16, source_row))
        pl = QLabel("点位表", source_row)
        pl.setStyleSheet("font-size:%dpx;font-weight:600;" % TOKENS.fs_small)
        sr.addWidget(pl)
        self.lbl_points = ElidedLabel("未上传 · 搭铁分组需要", source_row)
        self.lbl_points.setObjectName("CardHint")
        sr.addWidget(self.lbl_points, 1)
        self.btn_points_tpl = QPushButton("模板", source_row)
        self.btn_points_tpl.setObjectName("Ghost")
        self.btn_points_tpl.setToolTip("下载点位表模板")
        self.btn_points_tpl.clicked.connect(self.download_points_template)
        sr.addWidget(self.btn_points_tpl)
        self.btn_points_up = QPushButton("上传", source_row)
        self.btn_points_up.setObjectName("Secondary")
        self.btn_points_up.clicked.connect(self.upload_points)
        sr.addWidget(self.btn_points_up)
        self.btn_points_clear = QPushButton("清除", source_row)
        self.btn_points_clear.setObjectName("Ghost")
        self.btn_points_clear.clicked.connect(self.clear_points)
        self.btn_points_clear.hide()
        sr.addWidget(self.btn_points_clear)

        divider = QFrame(source_row)
        divider.setObjectName("DataDivider")
        divider.setFixedWidth(1)
        divider.setFixedHeight(22)
        sr.addWidget(divider)

        # EBOM 段
        sr.addWidget(icon_label("pin", TOKENS.success, 16, source_row))
        el = QLabel("EBOM", source_row)
        el.setStyleSheet("font-size:%dpx;font-weight:600;" % TOKENS.fs_small)
        sr.addWidget(el)
        self.lbl_ebom = ElidedLabel("未上传 · 补端子/工艺", source_row)
        self.lbl_ebom.setObjectName("CardHint")
        sr.addWidget(self.lbl_ebom, 1)
        self.btn_ebom_up = QPushButton("上传", source_row)
        self.btn_ebom_up.setObjectName("Secondary")
        self.btn_ebom_up.clicked.connect(self.upload_ebom)
        sr.addWidget(self.btn_ebom_up)
        self.btn_ebom_clear = QPushButton("清除", source_row)
        self.btn_ebom_clear.setObjectName("Ghost")
        self.btn_ebom_clear.clicked.connect(self.clear_ebom)
        self.btn_ebom_clear.hide()
        sr.addWidget(self.btn_ebom_clear)
        card_lay.addWidget(source_row)

        foot = QHBoxLayout()
        foot.setSpacing(12)
        self.steps = StepTrail(self.import_card)
        foot.addWidget(self.steps, 1)
        card_lay.addLayout(foot)
        status_row = QHBoxLayout()
        status_row.setSpacing(12)
        status_row.addStretch(1)
        self.lbl_state = ElidedLabel("等待导入线表", self.import_card)
        self.lbl_state.setObjectName("CardHint")
        self.lbl_state.setMaximumWidth(300)
        self.lbl_state.setMinimumWidth(80)
        self.lbl_state.setSizePolicy(QSizePolicy.Policy.Preferred, QSizePolicy.Policy.Preferred)
        status_row.addWidget(self.lbl_state, 0)
        self.lbl_elapsed = QLabel("", self.import_card)
        self.lbl_elapsed.setObjectName("CardHint")
        self.lbl_elapsed.hide()
        status_row.addWidget(self.lbl_elapsed, 0)
        card_lay.addLayout(status_row)
        self.progress = AnimatedProgress(self.import_card)
        self.progress.setFixedHeight(6)
        self.progress.hide()
        card_lay.addWidget(self.progress)
        lay.addWidget(self.import_card)
        self._anim_targets.append(self.import_card)

        # 结果卡片
        self.result_card = Card(wrap, hoverable=True, margins=(14, 6, 14, 10), spacing=4)
        self.tabs = QTabWidget(self.result_card)
        self.tabs.setObjectName("ResultTabs")
        self.tabs.setTabBar(SlidingTabBar(self.tabs))
        self.tabs.setDocumentMode(True)
        self.tabs.currentChanged.connect(self._on_tab_changed)

        self.preview_stack = QStackedWidget(wrap)
        self.preview_stack.addWidget(EmptyState(
            "还没有转换结果", "选择线表后点「开始转换」，MBOM 行会出现在这里。"))
        self.loading = LoadingState(wrap)
        self.preview_stack.addWidget(self.loading)
        self.tbl_preview = self._make_table()
        self.preview_stack.addWidget(self.tbl_preview)
        self.tabs.addTab(self.preview_stack, "MBOM 预览")

        self.issues_stack = QStackedWidget(wrap)
        self.issues_stack.addWidget(EmptyState(
            "校验问题会列在这里", "转换后按错误/警告分级显示，每条都带源表行号和字段。",
            icon="alert"))
        self.tbl_issues = self._make_table()
        self.issues_stack.addWidget(self.tbl_issues)
        self.tabs.addTab(self.issues_stack, "校验问题")

        self.summary_stack = QStackedWidget(wrap)
        self.summary_stack.addWidget(EmptyState(
            "物料汇总为空", "按聚合键合并相同物料，数量为根数，并保留来源行号。", icon="grid"))
        self.tbl_summary = self._make_table()
        self.summary_stack.addWidget(self.tbl_summary)
        self.tabs.addTab(self.summary_stack, "物料汇总")

        self.trace_stack = QStackedWidget(wrap)
        self.trace_stack.addWidget(EmptyState(
            "来源追溯为空", "每个输出行都能对应回源表行号，方便核对复制行与分组。", icon="list"))
        self.tbl_trace = self._make_table()
        self.trace_stack.addWidget(self.tbl_trace)
        self.tabs.addTab(self.trace_stack, "来源追溯")

        self.txt_log = QPlainTextEdit(wrap)
        self.txt_log.setReadOnly(True)
        self.txt_log.setMaximumBlockCount(4000)
        self.txt_log.setLineWrapMode(QPlainTextEdit.LineWrapMode.NoWrap)
        self.txt_log.setFont(make_font(12, mono=True))
        self.txt_log.setStyleSheet("border:none;background:%s;" % TOKENS.surface)
        self.tabs.addTab(self.txt_log, "日志")
        self.lbl_colrange = QLabel("", self.tabs)
        self.lbl_colrange.setObjectName("CardHint")
        self.tabs.setCornerWidget(self.lbl_colrange, Qt.Corner.TopRightCorner)
        self.tbl_preview.horizontalScrollBar().valueChanged.connect(self._update_colrange)
        self.tabs.currentChanged.connect(lambda _i: self._update_colrange())

        self.result_card.vbox.addWidget(self.tabs)
        lay.addWidget(self.result_card, 1)
        self._anim_targets.append(self.result_card)
        return wrap

    def _update_colrange(self) -> None:
        try:
            if self.result is None or self.tabs.currentIndex() != 0:
                self.lbl_colrange.hide()
                return
            total = self._preview_model.columnCount()
            variants = max(0, total - 43)
            self.lbl_colrange.show()
            vp_w = self.tbl_preview.viewport().width() or (self.tbl_preview.width() - 20)
            if vp_w <= 0:
                vp_w = 760
            x = 0
            last = 0
            for i in range(min(43, total)):
                w = self.tbl_preview.columnWidth(i)
                if x + w > vp_w:
                    break
                x += w
                last = i
            self.lbl_colrange.setText("43 列 MBOM + %d 变体 · 当前第 1–%d 列"
                                      % (variants, last + 1))
        except Exception:
            pass

    def _autosize(self, table: QTableView, columns: list[str], rows: list[dict]) -> None:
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
        t.setAlternatingRowColors(True)
        t.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        t.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        t.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        t.verticalHeader().setDefaultSectionSize(24)
        t.verticalHeader().setVisible(False)
        t.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        t.horizontalHeader().setHighlightSections(False)
        t.setStyleSheet(
            "QScrollBar:horizontal{height:10px;margin:2px;background:transparent;}"
            "QScrollBar::handle:horizontal{background:#C9CED6;border-radius:5px;min-width:28px;}"
            "QScrollBar:vertical{width:10px;margin:2px;background:transparent;}"
            "QScrollBar::handle:vertical{background:#C9CED6;border-radius:5px;min-height:28px;}"
            "QScrollBar::add-line,QScrollBar::sub-line{width:0;height:0;}")
        return t

    # ---------------- 右栏
    def _build_right_panel(self) -> QWidget:
        panel = QWidget(self)
        panel.setFixedWidth(TOKENS.right_w)
        lay = QVBoxLayout(panel)
        lay.setContentsMargins(0, 16, 20, 12)
        lay.setSpacing(12)

        # 本次结果
        stats_card = Card(panel, margins=(16, 14, 16, 12), spacing=8)
        stats_card.vbox.addWidget(CardTitle("本次结果", stats_card))
        grid = QGridLayout()
        grid.setHorizontalSpacing(10)
        grid.setVerticalSpacing(10)
        self.tile_rows = StatTile("输出行", "--", stats_card)
        self.tile_groups = StatTile("看板分组", "--", stats_card)
        self.tile_errors = StatTile("错误", "--", stats_card)
        self.tile_warns = StatTile("警告", "--", stats_card)
        grid.addWidget(self.tile_rows, 0, 0)
        grid.addWidget(self.tile_groups, 0, 1)
        grid.addWidget(self.tile_errors, 1, 0)
        grid.addWidget(self.tile_warns, 1, 1)
        stats_card.vbox.addLayout(grid)
        self.card_stats = stats_card
        lay.addWidget(stats_card)

        self.card_empty = Card(panel, margins=(16, 16, 16, 16), spacing=6)
        self.card_empty.vbox.addWidget(CardTitle("本次结果", self.card_empty))
        self.lbl_right_empty = QLabel("尚未转换\n导入线表后，这里会显示分组、校验提醒和导出入口。",
                                      self.card_empty)
        self.lbl_right_empty.setObjectName("CardHint")
        self.lbl_right_empty.setWordWrap(True)
        self.card_empty.vbox.addWidget(self.lbl_right_empty)
        lay.addWidget(self.card_empty)
        self._anim_targets.append(stats_card)

        # 看板分组
        groups_card = Card(panel, margins=(16, 12, 16, 12), spacing=8)
        head = QHBoxLayout()
        head.setSpacing(6)
        self.lbl_groups = QLabel("看板分组", groups_card)
        self.lbl_groups.setObjectName("CardTitle")
        head.addWidget(self.lbl_groups)
        head.addStretch(1)
        self.lbl_groups_total = QLabel("--", groups_card)
        self.lbl_groups_total.setObjectName("CardHint")
        head.addWidget(self.lbl_groups_total)
        groups_card.vbox.addLayout(head)
        self.groups_box = QWidget(groups_card)
        self.groups_lay = QVBoxLayout(self.groups_box)
        self.groups_lay.setContentsMargins(0, 0, 0, 0)
        self.groups_lay.setSpacing(7)
        groups_card.vbox.addWidget(self.groups_box)
        self.card_groups = groups_card
        lay.addWidget(groups_card)
        self._anim_targets.append(groups_card)

        # 校验提醒
        issues_card = Card(panel, margins=(16, 12, 16, 12), spacing=8)
        head2 = QHBoxLayout()
        head2.setSpacing(6)
        t2 = QLabel("校验提醒", issues_card)
        t2.setObjectName("CardTitle")
        head2.addWidget(t2)
        head2.addStretch(1)
        self.lbl_issue_count = QLabel("--", issues_card)
        self.lbl_issue_count.setObjectName("Badge")
        head2.addWidget(self.lbl_issue_count)
        issues_card.vbox.addLayout(head2)
        self.issues_box = QWidget(issues_card)
        self.issues_lay = QVBoxLayout(self.issues_box)
        self.issues_lay.setContentsMargins(0, 0, 0, 0)
        self.issues_lay.setSpacing(6)
        issues_card.vbox.addWidget(self.issues_box)
        self.btn_issue_all = QPushButton("查看全部", issues_card)
        self.btn_issue_all.setObjectName("Link")
        self.btn_issue_all.clicked.connect(lambda: self.tabs.setCurrentIndex(1))
        row_all = QHBoxLayout()
        row_all.addStretch(1)
        row_all.addWidget(self.btn_issue_all)
        issues_card.vbox.addLayout(row_all)
        self.card_issues = issues_card
        lay.addWidget(issues_card)
        self._anim_targets.append(issues_card)

        # 导出
        export_card = Card(panel, margins=(16, 12, 16, 14), spacing=8)
        export_card.vbox.addWidget(CardTitle("导出", export_card))
        hint = QLabel("7 个页签：MBOM / 缺项 / 合压 / 源数据 / 物料 / 追溯 / 说明", export_card)
        hint.setObjectName("CardHint")
        hint.setWordWrap(True)
        export_card.vbox.addWidget(hint)
        self.btn_export_big = QPushButton("导出 MBOM…", export_card)
        self.btn_export_big.setObjectName("Primary")
        self.btn_export_big.setMinimumHeight(36)
        self.btn_export_big.clicked.connect(self.do_export)
        export_card.vbox.addWidget(self.btn_export_big)
        self.lbl_export_path = ElidedLabel("", export_card)
        self.lbl_export_path.setObjectName("CardHint")
        export_card.vbox.addWidget(self.lbl_export_path)
        lay.addStretch(1)
        self.card_export = export_card
        export_card.hide()          # 顶栏已有唯一导出入口
        lay.addWidget(export_card)
        self._anim_targets.append(export_card)
        return panel

    # ---------------- 底部信息栏
    def _build_footer(self, parent) -> QWidget:
        cfg = loader.load_updater()
        self._repo_url = "https://gitee.com/%s/%s" % (
            cfg.get("owner") or "yangchenzhao1", cfg.get("repo") or "convert-wire-list-to-mbom")
        footer = QWidget(parent)
        footer.setObjectName("AppFooter")
        footer.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        footer.setFixedHeight(68)
        fl = QVBoxLayout(footer)
        fl.setContentsMargins(18, 5, 18, 4)
        fl.setSpacing(1)

        # 第一行：署名 + Gitee + 当前/最新版本 + 下载
        row1 = QHBoxLayout()
        row1.setSpacing(6)
        row1.addStretch(1)
        sign = QLabel("Dream", footer)
        sign.setObjectName("FooterSign")
        row1.addWidget(sign)
        row1.addWidget(QLabel("·", footer))
        tag = QLabel("线表转 MBOM", footer)
        tag.setObjectName("FooterMuted")
        row1.addWidget(tag)
        row1.addWidget(QLabel("|", footer))
        gitee = QPushButton("Gitee 开源", footer)
        gitee.setObjectName("FooterLink")
        gitee.setCursor(Qt.CursorShape.PointingHandCursor)
        gitee.setToolTip(self._repo_url)
        gitee.clicked.connect(lambda: self._open_url(self._repo_url))
        row1.addWidget(gitee)
        row1.addWidget(QLabel("|", footer))
        self.lbl_footer_current = QLabel("当前 v%s" % __version__, footer)
        self.lbl_footer_current.setObjectName("FooterMuted")
        row1.addWidget(self.lbl_footer_current)
        row1.addWidget(QLabel("|", footer))
        self.btn_footer_latest = QPushButton("最新 检测中…", footer)
        self.btn_footer_latest.setObjectName("FooterLink")
        self.btn_footer_latest.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_footer_latest.setToolTip("点击重新检测最新版本")
        self.btn_footer_latest.clicked.connect(lambda: self._start_footer_check())
        row1.addWidget(self.btn_footer_latest)
        row1.addWidget(QLabel("|", footer))
        self.btn_footer_download = QPushButton("下载最新版", footer)
        self.btn_footer_download.setObjectName("FooterLink")
        self.btn_footer_download.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_footer_download.setToolTip("下载最新 exe，并打开对应 Release")
        self.btn_footer_download.clicked.connect(self._footer_download)
        row1.addWidget(self.btn_footer_download)
        row1.addWidget(QLabel("|", footer))
        self.btn_footer_release = QPushButton("Release", footer)
        self.btn_footer_release.setObjectName("FooterLink")
        self.btn_footer_release.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_footer_release.setToolTip("打开最新 Release")
        self.btn_footer_release.clicked.connect(self._footer_open_release)
        row1.addWidget(self.btn_footer_release)
        row1.addStretch(1)
        fl.addLayout(row1)

        # 第二行：转换状态 + 行/错误/警告
        row2 = QHBoxLayout()
        row2.setSpacing(6)
        row2.addStretch(1)
        self.lbl_status_text = QLabel("就绪", footer)
        self.lbl_status_text.setObjectName("FooterMuted")
        row2.addWidget(self.lbl_status_text)
        row2.addWidget(QLabel("·", footer))
        self.lbl_counts = QLabel("行 0 ｜ 错误 0 ｜ 警告 0", footer)
        self.lbl_counts.setObjectName("FooterMuted")
        row2.addWidget(self.lbl_counts)
        row2.addStretch(1)
        fl.addLayout(row2)

        # 第三行：版权 + 完整开源地址
        row3 = QHBoxLayout()
        row3.setSpacing(6)
        row3.addStretch(1)
        copy = QLabel("Copyright © 2026 Dream · GPL-3.0-only · 本地处理，数据不上传", footer)
        copy.setObjectName("FooterMuted")
        row3.addWidget(copy)
        row3.addWidget(QLabel("·", footer))
        repo = QPushButton("gitee.com/yangchenzhao1/convert-wire-list-to-mbom", footer)
        repo.setObjectName("FooterLink")
        repo.setCursor(Qt.CursorShape.PointingHandCursor)
        repo.setToolTip(self._repo_url)
        repo.clicked.connect(lambda: self._open_url(self._repo_url))
        row3.addWidget(repo)
        row3.addStretch(1)
        fl.addLayout(row3)
        return footer

    @staticmethod
    def _open_url(url: str) -> None:
        if url:
            QDesktopServices.openUrl(QUrl(url))

    def _start_footer_check(self) -> None:
        cfg = loader.load_updater()
        if not cfg.get("check_on_start", True):
            self._latest_checking = True
            self._refresh_footer(checking=True)
        self._maybe_check_update(force=True)

    def _refresh_footer(self, info=None, checking: bool = False) -> None:
        if not hasattr(self, "lbl_footer_current"):
            return
        self.lbl_footer_current.setText("当前 v%s" % __version__)
        if checking or self._latest_checking:
            self.btn_footer_latest.setText("最新 检测中…")
            self.btn_footer_latest.setStyleSheet("")
            return
        info = info if info is not None else self._latest_info
        if not info:
            self.btn_footer_latest.setText("最新 未获取")
            self.btn_footer_download.setText("下载最新版")
            return
        if info.get("no_release"):
            self.btn_footer_latest.setText("最新 暂无 Release")
            self.btn_footer_download.setText("下载最新版")
            return
        latest = info.get("version") or "-"
        self.btn_footer_latest.setText("最新 v%s" % latest)
        from ..updater.gitee import is_newer
        newer = is_newer(latest, __version__)
        if newer:
            self.btn_footer_latest.setStyleSheet("color:%s;font-weight:600;" % TOKENS.primary)
            self.btn_footer_download.setText("下载最新版")
            self.btn_footer_download.setToolTip("下载 v%s exe，并打开 Release" % latest)
        else:
            self.btn_footer_latest.setStyleSheet("color:%s;" % TOKENS.success)
            self.btn_footer_download.setText("下载最新版")
            self.btn_footer_download.setToolTip("下载最新 exe，并打开对应 Release")

    def _footer_check_timeout(self) -> None:
        if self._latest_checking:
            self._latest_checking = False
            self.btn_footer_latest.setText("最新 检测失败，点击重试")
            self.btn_footer_latest.setStyleSheet("color:%s;" % TOKENS.text_tertiary)

    def _release_url(self, info=None) -> str:
        info = info if info is not None else self._latest_info
        if info and info.get("html_url"):
            return info["html_url"]
        if info and info.get("tag"):
            return self._repo_url + "/releases/tag/" + str(info["tag"])
        return self._repo_url + "/releases/latest"

    def _footer_open_release(self) -> None:
        self._open_url(self._release_url())

    def _footer_download(self) -> None:
        info = self._latest_info
        if not info:
            self._maybe_check_update(force=True)
            Toast.show_toast(self, "正在检测最新版本，请稍后再点一次", "info")
            return
        exe = info.get("exe_url") or ""
        release = self._release_url(info)
        if not exe:
            self._open_url(release)
            Toast.show_toast(self, "该版本没有 exe 资产，已打开 Release", "warn")
            return
        self._open_url(exe)
        if release:
            QTimer.singleShot(250, lambda: self._open_url(release))
        Toast.show_toast(self, "正在打开最新版下载与 Release", "ok")

    # ---------------- 状态栏
    def _build_statusbar(self) -> None:
        sb = self.statusBar()
        sb.setSizeGripEnabled(False)
        self.lbl_status_text = QLabel("就绪", self)
        self.lbl_status_text.setStyleSheet("color:%s;font-size:%dpx;"
                                           % (TOKENS.text_secondary, TOKENS.fs_small))
        sb.addWidget(self.lbl_status_text)
        spacer = QWidget(self)
        spacer.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Preferred)
        sb.addWidget(spacer, 1)
        self.lbl_counts = QLabel("行 0 ｜ 错误 0 ｜ 警告 0", self)
        self.lbl_counts.setObjectName("StatusCounts")
        sb.addPermanentWidget(self.lbl_counts)
        self.lbl_status_version = QLabel("v%s" % __version__, self)
        self.lbl_status_version.setObjectName("StatusCounts")
        self.lbl_status_version.hide()

    def _install_shortcuts(self) -> None:
        QShortcut(QKeySequence("Ctrl+O"), self, activated=lambda: self.open_file())
        QShortcut(QKeySequence("Ctrl+Enter"), self, activated=self.do_convert)
        QShortcut(QKeySequence("Ctrl+Return"), self, activated=self.do_convert)
        QShortcut(QKeySequence("Ctrl+E"), self, activated=self.do_export)
        QShortcut(QKeySequence("Ctrl+L"), self, activated=lambda: show_changelog(self))
        QShortcut(QKeySequence("F5"), self, activated=lambda: self.check_update(manual=True))

    # ============================================================ 数据初始化
    def _load_templates(self) -> None:
        self.cmb_template.clear()
        for t in loader.list_templates():
            short = t["name"].split("（")[0].split("(")[0]
            self.cmb_template.addItem(short, t["id"])
            self.cmb_template.setItemData(self.cmb_template.count() - 1, t["name"],
                                          Qt.ItemDataRole.ToolTipRole)
        try:
            self.cmb_template.changed.connect(self._on_template_changed)
        except Exception:
            pass
        self._sync_bento_template()

    def _sync_bento_template(self) -> None:
        if hasattr(self, "lbl_bento_template"):
            self.lbl_bento_template.setText(self.cmb_template.currentText() or "—")

    def _on_template_changed(self, _text: str) -> None:
        self._sync_bento_template()

    def _on_sheet_changed(self, _idx: int) -> None:
        self._manual_overrides = None

    def _populate_sheets(self, path: str | None) -> None:
        self.cmb_sheet.blockSignals(True)
        self.cmb_sheet.clear()
        self.cmb_sheet.addItem("自动识别最佳 Sheet", None)
        if path:
            try:
                for i, sname in enumerate(list_sheet_names(path)):
                    self.cmb_sheet.addItem("%d. %s" % (i + 1, sname), i)
            except Exception as e:
                log.warning("读取 Sheet 列表失败：%s", e)
        self.cmb_sheet.blockSignals(False)

    def _install_log_handler(self) -> None:
        self._log_handler = QtLogHandler()
        self._log_handler.sig.connect(self._append_log)
        logging.getLogger().addHandler(self._log_handler)

    def _append_log(self, text: str) -> None:
        self.txt_log.appendPlainText(text)

    def _restore_settings(self) -> None:
        try:
            saved = str(self.db.get_setting("points.path", "") or "")
            if saved and Path(saved).exists():
                table = load_points(saved)
                self.points_path = saved
                self.lbl_points.set_full_text("%s · %s" % (Path(saved).name, table.summary()))
                self.lbl_points.setToolTip(saved)
                self.btn_points_clear.show()
        except Exception:
            pass
        enabled = self.db.get_setting("ui.animations", True)
        animations.set_animations_enabled(bool(enabled))

    def _refresh_recent(self) -> None:
        _clear_layout(self.recent_lay)
        try:
            runs = self.db.list_runs(4)
        except Exception:
            runs = []
        if not runs:
            empty = QLabel("还没有转换记录", self.recent_box)
            empty.setObjectName("SideMuted")
            empty.setContentsMargins(10, 4, 8, 4)
            self.recent_lay.addWidget(empty)
            return
        for r in runs:
            stem = Path(str(r.get("src_path") or "未命名")).stem
            parts = [p for p in stem.split("_") if p]
            name = parts[-2] if len(parts) >= 3 else parts[-1]
            meta = "%s 行 · %s 警告" % (r.get("rows", 0), r.get("warnings", 0))
            row = ListRow("clock", name, subtitle=meta,
                          trailing=str(r.get("created_at", ""))[5:16], parent=self.recent_box)
            row.lbl_title.setStyleSheet("font-size:12px;")
            row.lbl_title.setToolTip(stem)
            self.recent_lay.addWidget(row)

    # ============================================================ 状态
    def _set_pill(self, kind: str, text: str) -> None:
        self.pill.setProperty("kind", kind)
        self.pill.setText(text)
        self.pill.style().unpolish(self.pill)
        self.pill.style().polish(self.pill)

    def _set_busy(self, busy: bool) -> None:
        for w in (self.btn_convert, self.btn_export, self.cmb_template, self.cmb_sheet,
                  self.btn_export_big, self.btn_change, self.btn_clear):
            w.setEnabled(not busy)
        if not busy:
            self._update_actions()

    def _update_actions(self) -> None:
        has_file = bool(self.src_path)
        has_result = bool(self.result and self.result.rows)
        self.btn_convert.setEnabled(has_file)
        self.btn_export.setEnabled(has_result)
        self.btn_export_big.setEnabled(has_result)
        self.btn_clear.setEnabled(has_file)
        self.btn_convert.setText("重新转换" if has_result else "开始转换")
        self.btn_convert.setObjectName("Secondary" if has_result else "Primary")
        self.btn_export.setObjectName("Primary" if has_result else "Secondary")
        for b in (self.btn_convert, self.btn_export):
            b.style().unpolish(b)
            b.style().polish(b)

    def _first_show_animation(self) -> None:
        # 只做一次整窗淡入：没有逐卡片/逐区块的二级、三级动画。
        if not animations.animations_enabled():
            self.setWindowOpacity(1.0)
            return
        self.setWindowOpacity(0.0)
        anim = QPropertyAnimation(self, b"windowOpacity", self)
        anim.setDuration(TOKENS.t_enter)
        anim.setStartValue(0.0)
        anim.setEndValue(1.0)
        anim.setEasingCurve(QEasingCurve.Type.OutCubic)
        self._enter_anim = anim
        anim.start()

    def _on_tab_changed(self, index: int) -> None:
        return

    def _set_import_height(self, target: int) -> None:
        """文件态收窄导入区；空态保留拖拽区，用高度过渡代替突然跳变。"""
        target = int(target)
        current = self.import_stack.height() or 196
        if current == target:
            self.import_stack.setFixedHeight(target)
            return
        if not animations.animations_enabled():
            self.import_stack.setFixedHeight(target)
            return
        if self._import_height_anim is not None:
            try:
                self._import_height_anim.stop()
            except Exception:
                pass
        anim = QVariantAnimation(self)
        anim.setDuration(TOKENS.t_normal + 20)
        anim.setStartValue(current)
        anim.setEndValue(target)
        anim.setEasingCurve(QEasingCurve.Type.OutCubic)
        anim.valueChanged.connect(lambda v: self.import_stack.setFixedHeight(int(v)))
        anim.finished.connect(lambda: self.import_stack.setFixedHeight(target))
        self._import_height_anim = anim
        anim.start()

    # ============================================================ 打开 / 转换 / 导出
    def _handle_dropped_file(self, path: str) -> None:
        """拖入文件：文件名含“点位”当点位表，否则当线表。"""
        if not path:
            return
        name = Path(path).stem
        if "EBOM" in name.upper():
            self._set_ebom(path)
        elif "点位" in name:
            self._set_points(path)
        else:
            self.open_file(path)

    def open_file(self, path: str | None = None) -> None:
        if not path:
            self.raise_()
            self.activateWindow()
            # 和「上传点位表」保持同一套原生文件选择窗口；
            # 非原生 QFileDialog 在 Windows 上又小又旧，已弃用。
            path, _ = QFileDialog.getOpenFileName(
                self, "选择线表文件", str(Path.home()),
                "Excel 文件 (*.xls *.xlsx *.xlsm);;所有文件 (*.*)")
        if not path:
            return
        self.src_path = path
        self._manual_overrides = None
        self._populate_sheets(path)
        name = Path(path).name
        short = _short_name(path)
        self.file_row.lbl_title.setText(short)
        self.file_row.setToolTip(path)
        self.file_row.lbl_title.setToolTip(path)
        self.lbl_file_meta.setText("已选择 · 等待转换")
        self.lbl_import_name.set_full_text(name)
        self.lbl_import_name.setToolTip(path)
        self.lbl_file_format.setText((Path(path).suffix.upper().lstrip(".") or "XLS")[:5])
        if hasattr(self, "lbl_bento_tag"):
            self.lbl_bento_tag.setText("XLS · 已导入")
            self.lbl_bento_tag.setProperty("kind", "ok")
            self.lbl_bento_tag.style().unpolish(self.lbl_bento_tag)
            self.lbl_bento_tag.style().polish(self.lbl_bento_tag)
        self._sync_bento_template()
        tname = self.cmb_template.itemData(self.cmb_template.currentIndex(),
                                           Qt.ItemDataRole.ToolTipRole) or \
            self.cmb_template.currentText()
        self.lbl_import_meta.setText("模板：%s" % tname)
        self.import_stack.setCurrentIndex(1)
        self._set_import_height(96)
        self.drop_zone.set_drag(False)
        self.steps.set_current(1)
        self._set_busy(False)      # 兜底：清掉可能残留的 busy 状态
        self._reset_result()
        self._update_actions()
        self._set_pill("", "就绪")
        self.lbl_status_text.setText("已选择线表，等待转换")
        self.lbl_counts.setText("行 0 ｜ 错误 0 ｜ 警告 0")
        Toast.show_toast(self, "已选择线表：%s" % name, "info")
        log.info("选择线表：%s", path)

    def download_points_template(self) -> None:
        """一键把模板存到桌面（找不到桌面则下载/主目录），不用保存对话框。"""
        from ..core.points import write_template as _write

        log.info("点击下载模板")
        base = None
        for cand in (Path.home() / "Desktop", Path.home() / "Downloads", Path.home()):
            if cand.exists():
                base = cand
                break
        if base is None:
            base = Path.home()
        target = base / "点位表模板.xlsx"
        n = 2
        while target.exists():
            target = base / ("点位表模板(%d).xlsx" % n)
            n += 1
        try:
            _write(str(target))
            if not target.exists() or target.stat().st_size == 0:
                raise RuntimeError("文件没有写入成功")
        except Exception as e:
            log.exception("模板生成失败")
            QMessageBox.warning(self, "模板生成失败",
                                "无法写入：%s\n\n错误：%s" % (target, e))
            return
        log.info("模板已保存：%s", target)
        Toast.show_toast(self, "模板已保存到：%s" % target, "ok")
        self.lbl_status_text.setText("点位表模板：%s" % target)
        # 打开资源管理器并选中文件，省得用户找
        try:
            import subprocess

            subprocess.Popen(["explorer", "/select,", str(target)])
        except Exception:
            pass

    def upload_points(self) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self, "选择点位表", str(Path.home()),
            "Excel 文件 (*.xlsx *.xlsm);;所有文件 (*.*)")
        if path:
            self._set_points(path)

    def _set_points(self, path: str) -> None:
        self.lbl_points.set_full_text("读取中…")
        self.lbl_status_text.setText("正在读取点位表：%s" % Path(path).name)
        try:
            table = load_points(path)
        except PointsError as e:
            self.lbl_points.set_full_text("未上传 · 上传后才能识别搭铁并参与分组")
            self.lbl_status_text.setText("点位表读取失败：%s" % str(e).splitlines()[0])
            log.warning("点位表读取失败：%s", e)
            box = QMessageBox(self)
            box.setIcon(QMessageBox.Icon.Warning)
            box.setWindowTitle("点位表读取失败")
            box.setText("这份点位表没能识别，请按下面说明处理：")
            box.setInformativeText(str(e))
            box.setDetailedText("文件：%s" % path)
            box.raise_()
            box.activateWindow()
            box.exec()
            return
        self.points_path = path
        self.lbl_points.set_full_text("%s · %s" % (Path(path).name, table.summary()))
        self.lbl_points.setToolTip(path)
        self.btn_points_clear.show()
        try:
            self.db.set_setting("points.path", path)
        except Exception:
            pass
        Toast.show_toast(self, "点位表已加载：%s" % table.summary(), "ok")
        log.info("点位表：%s（%s）", path, table.summary())

    def clear_points(self) -> None:
        self.points_path = ""
        self.ebom_path = ""
        self.ebom_maps = None
        self.lbl_points.set_full_text("未上传 · 上传后才能识别搭铁并参与分组")
        self.lbl_points.setToolTip("")
        self.btn_points_clear.hide()
        try:
            self.db.set_setting("points.path", "")
        except Exception:
            pass
        Toast.show_toast(self, "已清除点位表", "info")

    def upload_ebom(self) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self, "选择 EBOM", str(Path.home()),
            "Excel 文件 (*.xlsx *.xlsm);;所有文件 (*.*)")
        if path:
            self._set_ebom(path)

    def _set_ebom(self, path: str) -> None:
        self.lbl_ebom.set_full_text("读取中…")
        self.lbl_status_text.setText("正在读取 EBOM：%s" % Path(path).name)
        try:
            maps = load_ebom(path)
        except EbomError as e:
            self.lbl_ebom.set_full_text("未上传 · 上传后自动补端子和焊点工艺")
            self.lbl_status_text.setText("EBOM 读取失败：%s" % str(e).splitlines()[0])
            log.warning("EBOM 读取失败：%s", e)
            box = QMessageBox(self)
            box.setIcon(QMessageBox.Icon.Warning)
            box.setWindowTitle("EBOM 读取失败")
            box.setText("这份 EBOM 没能识别，请检查表头和列：")
            box.setInformativeText(str(e))
            box.setDetailedText("文件：%s" % path)
            box.raise_()
            box.activateWindow()
            box.exec()
            return
        self.ebom_path = path
        self.ebom_maps = maps
        self.lbl_ebom.set_full_text("%s · %s" % (Path(path).name, maps.summary()))
        self.lbl_ebom.setToolTip(path)
        self.btn_ebom_clear.show()
        try:
            self.db.set_setting("ebom.path", path)
        except Exception:
            pass
        Toast.show_toast(self, "EBOM 已加载：%s" % maps.summary(), "ok")
        log.info("EBOM：%s（%s）", path, maps.summary())

    def clear_ebom(self) -> None:
        self.ebom_path = ""
        self.ebom_maps = None
        self.lbl_ebom.set_full_text("未上传 · 上传后自动补端子和焊点工艺")
        self.lbl_ebom.setToolTip("")
        self.btn_ebom_clear.hide()
        try:
            self.db.set_setting("ebom.path", "")
        except Exception:
            pass
        Toast.show_toast(self, "已清除 EBOM", "info")

    def clear_file(self) -> None:
        self.src_path = ""
        self.file_row.lbl_title.setText("尚未选择线表")
        self.lbl_file_meta.setText("支持 .xls / .xlsx / .xlsm")
        self._manual_overrides = None
        self._populate_sheets(None)
        self.lbl_import_name.set_full_text("尚未选择线表文件")
        self.lbl_import_meta.setText("支持 .xls / .xlsx / .xlsm")
        if hasattr(self, "lbl_file_format"):
            self.lbl_file_format.setText("XLS")
        if hasattr(self, "lbl_bento_tag"):
            self.lbl_bento_tag.setText("等待导入")
            self.lbl_bento_tag.setProperty("kind", "")
            self.lbl_bento_tag.style().unpolish(self.lbl_bento_tag)
            self.lbl_bento_tag.style().polish(self.lbl_bento_tag)
        self.import_stack.setCurrentIndex(0)
        self._set_import_height(196)
        self._reset_result()
        self._update_actions()
        self._set_pill("", "就绪")
        self.lbl_status_text.setText("就绪")

    def _set_right_empty(self, empty: bool) -> None:
        for c in (getattr(self, "card_stats", None), getattr(self, "card_groups", None),
                  getattr(self, "card_issues", None)):
            if c is not None:
                c.setVisible(not empty)
        if getattr(self, "card_empty", None) is not None:
            self.card_empty.setVisible(empty)

    def _reset_result(self) -> None:
        self.result = None
        self._set_right_empty(True)
        self.preview_stack.setCurrentIndex(0)
        self.issues_stack.setCurrentIndex(0)
        self.summary_stack.setCurrentIndex(0)
        self.trace_stack.setCurrentIndex(0)
        for tile in (self.tile_rows, self.tile_groups, self.tile_errors, self.tile_warns):
            tile.set_value("--", animate=False)
        self.lbl_groups_total.setText("--")
        self.lbl_groups_total.hide()
        self.lbl_issue_count.setText("--")
        self.lbl_issue_count.hide()
        self.btn_issue_all.hide()
        _clear_layout(self.groups_lay)
        _clear_layout(self.issues_lay)
        hint = QLabel("转换后按焊点 / 配置组统计", self.groups_box)
        hint.setObjectName("CardHint")
        self.groups_lay.addWidget(hint)
        hint2 = QLabel("转换后显示缺项与告警摘要", self.issues_box)
        hint2.setObjectName("CardHint")
        self.issues_lay.addWidget(hint2)
        self.progress.set_target(0, 0)
        self.progress.hide()
        self.lbl_elapsed.setText("")
        self.lbl_elapsed.hide()
        self.steps.reset()
        for i, text in enumerate(("MBOM 预览", "校验问题", "物料汇总", "来源追溯", "日志")):
            self.tabs.setTabText(i, text)
        self.btn_convert.setText("开始转换")

    def do_convert(self) -> None:
        if not self.src_path:
            Toast.show_toast(self, "请先打开线表文件", "warn")
            self.open_file()
            return
        if self._worker and self._worker.isRunning():
            return
        try:
            template = self._current_template()
            points = None
            if self.points_path:
                try:
                    points = load_points(self.points_path)
                except PointsError as e:
                    QMessageBox.warning(self, "点位表读取失败", str(e))
                    return
            ebom = self.ebom_maps
            if self.ebom_path and ebom is None:
                try:
                    ebom = load_ebom(self.ebom_path)
                    self.ebom_maps = ebom
                except EbomError as e:
                    QMessageBox.warning(self, "EBOM 读取失败", str(e))
                    return
            kanban = self.db.kanban_map()
            pipeline = Pipeline(template=template,
                                kanban_lookup=lambda level, key: kanban.get(
                                    (str(level), str(key))),
                                points=points, ebom=ebom)
        except Exception as e:
            QMessageBox.critical(self, "配置错误", str(e))
            return
        Toast.dismiss()
        self._reset_result()
        self._set_busy(True)
        self.steps.set_current(1)
        self.lbl_state.setText("转换中…")
        self.lbl_status_text.setText("转换中…")
        self._set_pill("running", "转换中 0%")
        self.preview_stack.setCurrentIndex(1)
        self.lbl_right_empty.setText("正在转换…\n完成后这里会显示分组、校验提醒和导出入口。")
        self.lbl_file_meta.setText("转换中…")
        self.lbl_colrange.hide()
        self.progress.show()
        self.progress.set_target(0, 0)
        self.loading.set_progress(0)
        self.lbl_elapsed.setText("")
        self.lbl_elapsed.hide()
        self._worker = ConvertWorker(
            pipeline, self.src_path, None, self,
            sheet=self.cmb_sheet.currentData(),
            overrides=getattr(self, "_manual_overrides", None),
        )
        self._worker.progress.connect(self._on_progress)
        self._worker.finished_ok.connect(self._on_convert_done)
        self._worker.failed.connect(self._on_convert_failed)
        self._worker.start()

    def _on_progress(self, pct: int, msg: str) -> None:
        self.progress.set_target(pct)
        self.loading.set_progress(pct)
        self.lbl_state.setText(msg)
        self.lbl_status_text.setText(msg)
        self._set_pill("running", "转换中 %d%%" % max(0, min(100, int(pct))))

    def _on_convert_failed(self, msg: str) -> None:
        self.progress.hide()
        self.lbl_elapsed.hide()
        self._set_busy(False)
        self._set_pill("error", "转换失败")
        self.lbl_state.setText("转换失败")
        self.lbl_status_text.setText("转换失败")
        Toast.show_toast(self, "转换失败：%s" % msg, "error")
        log.error("转换失败：%s", msg)

    def _on_convert_done(self, result) -> None:
        # 读取/解析阶段失败：Pipeline 会把它记进 errors 而不是抛异常
        if not result.rows and result.errors:
            self._set_busy(False)
            msg = "\n\n".join(i.message for i in result.errors[:5])
            self._set_pill("error", "读取失败")
            self.lbl_state.setText("读取失败")
            self.lbl_status_text.setText("读取失败 · 详见日志")
            self.progress.set_target(0, 0)
            box = QMessageBox(self)
            box.setIcon(QMessageBox.Icon.Warning)
            box.setWindowTitle("线表读取失败")
            box.setText("这份线表没能解析出数据，请按提示处理：")
            box.setInformativeText(msg)
            box.setDetailedText("日志目录：%s" % (loader.data_dir() / "logs"))
            btn_map = box.addButton("手动选 Sheet / 列映射…", QMessageBox.ButtonRole.ActionRole)
            box.addButton(QMessageBox.StandardButton.Ok)
            box.exec()
            log.error("线表读取失败：%s", msg)
            if box.clickedButton() == btn_map and self.src_path:
                dlg = ColumnMapperDialog(
                    self.src_path, self._current_template(), self.rules,
                    current_sheet=self.cmb_sheet.currentData(), parent=self,
                )
                if dlg.exec() == QDialog.DialogCode.Accepted:
                    ov = dlg.get_overrides()
                    self._manual_overrides = ov
                    if ov.get("sheet") is not None:
                        idx = self.cmb_sheet.findData(ov["sheet"])
                        if idx >= 0:
                            self.cmb_sheet.setCurrentIndex(idx)
                    self.do_convert()
            return
        self.result = result
        sheet_used = (result.meta or {}).get("_sheet_name", "")
        if sheet_used and self.cmb_sheet.currentData() is None:
            self.cmb_sheet.blockSignals(True)
            self.cmb_sheet.setItemText(0, "自动识别（%s）" % sheet_used)
            self.cmb_sheet.blockSignals(False)
        self._set_busy(False)
        if getattr(self.progress, "_anim", None) is not None:
            try:
                self.progress._anim.stop()
            except Exception:
                pass
        self.progress.setValue(100)
        self.progress.repaint()
        elapsed = result.elapsed_ms / 1000.0
        self.lbl_elapsed.setText("%.1f s" % elapsed)
        self.lbl_elapsed.show()
        QTimer.singleShot(700, self.progress.hide)
        self._fill_tables(result)
        try:
            self.db.save_run(result)
        except Exception:
            log.exception("写历史记录失败")
        self._refresh_recent()
        self.steps.set_current(2)
        if result.errors:
            self._set_pill("error", "有错误")
            self.lbl_state.setText("完成 · 有错误")
            self.lbl_status_text.setText("转换完成 · 有 %d 个错误待处理" % len(result.errors))
            Toast.show_toast(self, "转换完成：%d 行，但有 %d 个错误，请先核对"
                             % (len(result.rows), len(result.errors)), "error")
        else:
            self._set_pill("ok", "转换完成")
            self.lbl_state.setText("完成")
            self.lbl_status_text.setText("可预览 / 导出")
            Toast.show_toast(self, "转换完成：%d 行，%d 个警告"
                             % (len(result.rows), len(result.warnings)), "ok")
        meta_txt = "已转换 · %d 行" % len(result.rows)
        if sheet_used:
            meta_txt += " · Sheet:%s" % sheet_used
        self.lbl_file_meta.setText(meta_txt)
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
        self.lbl_status_text.setText("导出中…")
        self.progress.set_target(0, 0)
        self._export_worker = ExportWorker(self.result, self.rules, path, self)
        self._export_worker.finished_ok.connect(self._on_export_done)
        self._export_worker.failed.connect(self._on_export_failed)
        self._export_worker.start()

    def _on_export_done(self, path: str) -> None:
        self._last_export = path
        self.progress.set_target(100)
        self.steps.set_current(3)
        self._set_pill("ok", "已导出")
        self.lbl_state.setText("已导出")
        self.lbl_status_text.setText("已导出：%s" % Path(path).name)
        self.lbl_export_path.set_full_text("已导出：%s" % Path(path).name)
        self.lbl_export_path.show()
        Toast.show_toast(self, "已导出：%s" % Path(path).name, "ok")
        log.info("导出完成：%s", path)

    def _on_export_failed(self, msg: str) -> None:
        self._set_pill("error", "导出失败")
        self.lbl_state.setText("导出失败")
        self.lbl_status_text.setText("导出失败")
        Toast.show_toast(self, "导出失败：%s" % msg, "error")
        log.error("导出失败：%s", msg)

    # ============================================================ 表格填充
    PREVIEW_ORDER = ["材料名称", "图纸号", "规格", "颜色", "下料长度_绞合后",
                     "端子1", "端子2", "护套1", "孔位1", "护套2", "孔位2",
                     "焊点代号", "焊点方向", "看板号4", "看板号3", "看板号2", "看板号1",
                     "客户号", "备注"]

    def _fill_tables(self, result) -> None:
        self._set_right_empty(False)
        self._group_filter = ""
        self._preview_all_rows = list(result.rows)
        all_cols = list(self.rules["mbom_output"]["columns"])
        preview_cols = [c for c in self.PREVIEW_ORDER if c in all_cols]
        preview_cols += [c for c in all_cols if c not in preview_cols]
        columns = preview_cols + list(result.variants)
        self._preview_model = DictTableModel(result.rows, columns)
        self.tbl_preview.setModel(self._preview_model)
        self._autosize(self.tbl_preview, columns, result.rows)
        self._update_colrange()
        QTimer.singleShot(250, self._update_colrange)
        self.preview_stack.setCurrentIndex(2)

        rows = [{"级别": i.level, "源表行号": i.src_row, "字段": i.field or "",
                 "说明": i.message, "代码": i.code} for i in result.issues]
        self._issues_model = DictTableModel(rows, ["级别", "源表行号", "字段", "说明", "代码"],
                                            color_level=True)
        self._issues_model.left_columns = {"说明"}
        self.tbl_issues.setModel(self._issues_model)
        self._autosize(self.tbl_issues, ["级别", "源表行号", "字段", "说明", "代码"], rows)
        self.tbl_issues.setColumnWidth(3, 720)
        self.tbl_issues.setWordWrap(True)
        self.tbl_issues.horizontalHeader().setSectionResizeMode(
            3, QHeaderView.ResizeMode.Stretch)
        self.tbl_issues.resizeRowsToContents()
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

        self.tile_rows.set_value(len(result.rows), animate=False)
        self.tile_groups.set_value(result.stats.get("总组数", 0), animate=False)
        self.tile_errors.set_value(len(result.errors), animate=False)
        self.tile_warns.set_value(len(result.warnings), animate=False)
        self.tile_errors.set_kind("bad" if result.errors else "")
        self.lbl_counts.setText("行 %d ｜ 错误 %d ｜ 警告 %d"
                                % (len(result.rows), len(result.errors), len(result.warnings)))
        self.tabs.setTabText(0, "MBOM 预览 · %d" % len(result.rows))
        self.tabs.setTabText(1, "校验问题 · %d" % len(result.issues))
        self._fill_group_rows(result)
        self._fill_issue_hints(result)

    def _fill_group_rows(self, result) -> None:
        _clear_layout(self.groups_lay)
        groups = dict(result.stats.get("组数") or {})
        total = result.stats.get("总组数", sum(groups.values()))
        self.lbl_groups_total.setText("%d 组 · %d 类" % (total, len(groups)))
        self.lbl_groups_total.show()
        if not groups:
            empty = QLabel("转换后按焊点/配置组统计", self.groups_box)
            empty.setObjectName("CardHint")
            self.groups_lay.addWidget(empty)
            return
        items = sorted(groups.items(), key=lambda kv: kv[1], reverse=True)
        max_count = max(v for _, v in items) or 1
        for name, count in items[:7]:
            row = QWidget(self.groups_box)
            v = QVBoxLayout(row)
            v.setContentsMargins(0, 0, 0, 0)
            v.setSpacing(3)
            line = QHBoxLayout()
            name_lab = QLabel(name, row)
            name_lab.setStyleSheet("font-size:%dpx;color:%s;" % (TOKENS.fs_small,
                                                                 TOKENS.text_secondary))
            cnt = QLabel(str(count), row)
            cnt.setStyleSheet("font-size:%dpx;color:%s;font-weight:600;"
                              % (TOKENS.fs_small, TOKENS.text))
            line.addWidget(name_lab)
            line.addStretch(1)
            line.addWidget(cnt)
            v.addLayout(line)
            bar = _MiniBar(row, min(100, int(count / max_count * 100)))
            v.addWidget(bar)
            row.setCursor(Qt.CursorShape.PointingHandCursor)
            row.setToolTip("点击只查看这一组的 MBOM 行")
            row.mousePressEvent = (lambda _e, n=name: self._filter_by_group(n))
            self.groups_lay.addWidget(row)

    def _filter_by_group(self, name: str) -> None:
        if not self.result or not getattr(self, "_preview_all_rows", None):
            return
        from ..core.transform import category
        if getattr(self, "_group_filter", "") == name:
            rows = list(self._preview_all_rows)
            self._group_filter = ""
        else:
            rows = [r for r in self._preview_all_rows
                    if category(str(r.get("材料名称", "")), self.rules) == name]
            if not rows:
                return
            self._group_filter = name
        cols = list(self._preview_model.columns)
        self._preview_model = DictTableModel(rows, cols)
        self.tbl_preview.setModel(self._preview_model)
        self._autosize(self.tbl_preview, cols, rows)
        self.preview_stack.setCurrentIndex(2)
        self._update_colrange()
        if self._group_filter:
            self.lbl_colrange.setText("筛选：%s · %d 行（再点该分组清除）"
                                      % (self._group_filter, len(rows)))
            self.lbl_colrange.show()

    def _fill_issue_hints(self, result) -> None:
        _clear_layout(self.issues_lay)
        self.lbl_issue_count.setText("0")
        self.lbl_issue_count.setProperty("kind", "ok")
        self.lbl_issue_count.style().unpolish(self.lbl_issue_count)
        self.lbl_issue_count.style().polish(self.lbl_issue_count)
        if not result.issues:
            row = QWidget(self.issues_box)
            h = QHBoxLayout(row)
            h.setContentsMargins(0, 2, 0, 2)
            h.setSpacing(8)
            h.addWidget(icon_label("check", TOKENS.success, 16, row))
            lab = QLabel("没有发现缺项或异常", row)
            lab.setStyleSheet("font-size:%dpx;color:%s;" % (TOKENS.fs_small, TOKENS.text_secondary))
            h.addWidget(lab, 1)
            self.issues_lay.addWidget(row)
            self.btn_issue_all.hide()
            return
        self.lbl_issue_count.setText(str(len(result.issues)))
        self.lbl_issue_count.setProperty("kind", "")
        self.lbl_issue_count.style().unpolish(self.lbl_issue_count)
        self.lbl_issue_count.style().polish(self.lbl_issue_count)
        self.btn_issue_all.show()
        for issue in result.issues[:3]:
            row = QWidget(self.issues_box)
            h = QHBoxLayout(row)
            h.setContentsMargins(0, 1, 0, 1)
            h.setSpacing(8)
            color = TOKENS.danger if issue.level == "error" else TOKENS.accent
            h.addWidget(icon_label("alert", color, 15, row))
            msg = issue.message
            short = msg.split("；")[0]
            if len(short) > 40:
                short = short[:40].rstrip("，、 （(")
                if short.count("（") > short.count("）"):
                    short = short[:short.rfind("（")].rstrip("，、 ")
                short += "…"
            lab = QLabel(short, row)
            lab.setToolTip(msg)
            lab.setWordWrap(True)
            lab.setStyleSheet("font-size:%dpx;color:%s;" % (TOKENS.fs_small, TOKENS.text_secondary))
            h.addWidget(lab, 1)
            self.issues_lay.addWidget(row)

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
        self._latest_checking = False
        self._latest_info = info
        self._refresh_footer(info)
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

    @staticmethod
    def _is_onefile() -> bool:
        """PyInstaller onefile：exe 同级没有 _internal 目录。"""
        if not getattr(sys, "frozen", False):
            return False
        return not (Path(sys.executable).parent / "_internal").is_dir()

    def _do_update(self, cfg: dict, info: dict) -> None:
        if self._is_onefile():
            self._do_update_onefile(cfg, info)
            return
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

    def _do_update_onefile(self, cfg: dict, info: dict) -> None:
        """单文件版：下载新 exe → 复制自身为临时更新器 → 退出 → 替换并重启。"""
        from ..updater.gitee import download

        url = info.get("exe_url") or ""
        version = info.get("version") or "new"
        if not url:
            Toast.show_toast(self, "这个版本没有单文件更新包，请到 Gitee 手动下载", "error")
            return
        name = info.get("exe_name") or ("wire2mbom-%s.exe" % version)
        path = loader.data_dir() / "update" / name
        self._set_pill("running", "下载更新")
        self.lbl_status_text.setText("正在下载 v%s…" % version)
        try:
            download(url, path, cfg)
        except Exception as e:
            Toast.show_toast(self, "下载更新包失败：%s" % e, "error")
            self._set_pill("error", "更新失败")
            return
        # 基本校验：PE 文件头 + 合理体积
        try:
            with open(path, "rb") as f:
                magic = f.read(2)
            size = path.stat().st_size
        except OSError as e:
            Toast.show_toast(self, "更新包校验失败：%s" % e, "error")
            return
        if magic != b"MZ" or size < 30 * 1024 * 1024:
            Toast.show_toast(self, "更新包不完整或格式不对，已取消更新", "error")
            return
        helper = Path(tempfile.gettempdir()) / "wire2mbom_update_helper.exe"
        try:
            shutil.copy2(sys.executable, helper)
            subprocess.Popen([str(helper), "--apply-update",
                              "--target", sys.executable, "--new", str(path),
                              "--pid", str(os.getpid())],
                             close_fds=True)
        except Exception as e:
            Toast.show_toast(self, "启动更新器失败：%s" % e, "error")
            return
        log.info("单文件版更新：已启动更新器，主程序退出")
        QApplication.instance().quit()

    def _maybe_check_update(self, force: bool = False) -> None:
        cfg = loader.load_updater()
        if not force and not cfg.get("check_on_start", True):
            self._refresh_footer()
            return

        class _CheckThread(QThread):
            done = Signal(object)

            def run(self):
                try:
                    from ..updater.gitee import check_latest
                    self.done.emit(check_latest(cfg))
                except Exception:
                    self.done.emit(None)

        if getattr(self, "_check_thread", None) is not None and self._check_thread.isRunning():
            return
        self._latest_checking = True
        self._refresh_footer(checking=True)
        self._check_thread = _CheckThread(self)

        def on_done(info):
            self._latest_checking = False
            self._latest_info = info
            self._refresh_footer(info)
            if not info or info.get("no_release"):
                return
            from ..updater.gitee import is_newer
            if is_newer(info["version"], loader.current_version()):
                Toast.show_toast(self, "发现新版本 v%s，可点底部「下载最新版」" % info["version"],
                                 "info", 4200)

        self._check_thread.done.connect(on_done)
        self._check_thread.start()
        QTimer.singleShot(12000, self._footer_check_timeout)

    def show_history(self) -> None:
        dlg = QDialog(self)
        dlg.setWindowTitle("历史记录")
        dlg.resize(980, 540)
        lay = QVBoxLayout(dlg)
        lay.setContentsMargins(18, 16, 18, 16)
        lay.setSpacing(10)
        title = QLabel("历史记录", dlg)
        title.setObjectName("DialogTitle")
        lay.addWidget(title)
        hint = QLabel("每次转换都会写入本地数据库，可回看行数与告警数量。", dlg)
        hint.setObjectName("DialogHint")
        lay.addWidget(hint)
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
        lay.addWidget(tbl, 1)
        dlg.exec()

    def closeEvent(self, event) -> None:  # noqa: N802 (Qt 命名)
        """退出前收尾后台线程，避免 QThread 被销毁时仍在运行导致崩溃。"""
        # 后台更新检查可能卡在网络请求上，不应弹窗阻塞退出，直接短等后终止。
        check = getattr(self, "_check_thread", None)
        if check is not None and check.isRunning():
            try:
                check.wait(400)
                if check.isRunning():
                    check.terminate()
                    check.wait(400)
            except Exception:
                pass

        threads = [t for t in (self._worker, self._export_worker)
                   if t is not None and t.isRunning()]
        if threads:
            ret = QMessageBox.question(
                self, "正在处理",
                "转换/导出/检查更新还没结束，现在就退出吗？",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.No)
            if ret != QMessageBox.StandardButton.Yes:
                event.ignore()
                return
            for t in threads:
                try:
                    t.wait(3000)
                except Exception:
                    pass
                if t.isRunning():
                    try:
                        t.terminate()
                        t.wait(1000)
                    except Exception:
                        pass
        super().closeEvent(event)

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
                    self.drop_zone.set_drag(True)
                    self.lbl_state.setText("松开即可导入线表")
                    return
        event.ignore()

    def dragLeaveEvent(self, event) -> None:
        self.drop_zone.set_drag(False)
        self.lbl_state.setText("等待导入线表" if not self.src_path else "完成 · 可导出")
        super().dragLeaveEvent(event)

    def dropEvent(self, event) -> None:
        self.drop_zone.set_drag(False)
        for url in event.mimeData().urls():
            path = url.toLocalFile()
            if path.lower().endswith((".xls", ".xlsx", ".xlsm")):
                self._handle_dropped_file(path)
                event.acceptProposedAction()
                return
        event.ignore()


class QFrameChip(QWidget):
    """文件类型圆角块（图标 + 浅绿底）。"""

    def __init__(self, parent=None, icon: str = "sheet"):
        super().__init__(parent)
        self.setFixedSize(36, 36)
        self.setStyleSheet("background:%s;border:1px solid %s;border-radius:10px;"
                           % (TOKENS.primary_soft, TOKENS.primary_soft_border))
        lay = QHBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.addStretch(1)
        lay.addWidget(icon_label(icon, TOKENS.primary, 18, self))
        lay.addStretch(1)


class _MiniBar(QWidget):
    """看板分组的小进度条。"""

    def __init__(self, parent=None, value: int = 0):
        super().__init__(parent)
        self._value = max(0, min(100, value))
        self.setFixedHeight(6)

    def paintEvent(self, _event) -> None:
        from PySide6.QtGui import QColor, QPainter
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        p.setPen(Qt.PenStyle.NoPen)
        p.setBrush(QColor(TOKENS.surface_sunken))
        p.drawRoundedRect(0, 0, self.width(), 6, 3, 3)
        w = int(self.width() * self._value / 100.0)
        p.setBrush(QColor("#9AA6B6"))
        p.drawRoundedRect(0, 0, max(4, w), 6, 3, 3)
        p.end()
