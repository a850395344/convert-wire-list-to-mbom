# -*- coding: utf-8 -*-
"""视觉设计系统：白色协作工作台风格（参考“浮岛工作室”的版式语言）。

三根支柱：
  1. **三栏工作区**：最左图标栏（栏目）、第二栏任务列表（上下文）、中间卡片工作区（内容）；
  2. **白纸 + 细线 + 软阴影**：大面积留白，卡片圆角 12，绿色只出现在主动作与“完成”；
  3. **克制的强调**：绿色主色（#2BA471）与浅绿底（#E8F6EF）只做选中/完成/主按钮。

改颜色/圆角/字号只改这里，页面里不写死取值。
"""
from __future__ import annotations

from dataclasses import dataclass

from PySide6.QtGui import QColor, QFont, QPalette
from PySide6.QtWidgets import QApplication


@dataclass(frozen=True)
class Tokens:
    # --- 画布 / 表面
    bg: str = "#F5F6F8"
    surface: str = "#FFFFFF"
    surface_alt: str = "#F7F8FA"
    surface_sunken: str = "#EFF1F4"
    # --- 文字
    text: str = "#1F2329"
    text_secondary: str = "#646A73"
    text_tertiary: str = "#6B7280"
    text_inverse: str = "#FFFFFF"
    # --- 动作 / 状态
    primary: str = "#2BA471"
    primary_hover: str = "#249160"
    primary_press: str = "#1F7E53"
    primary_soft: str = "#E8F6EF"
    primary_soft_border: str = "#C4E8D6"
    accent: str = "#D97706"
    accent_soft: str = "#FFF4E5"
    success: str = "#2BA471"
    success_soft: str = "#E8F6EF"
    danger: str = "#E5484D"
    danger_soft: str = "#FDECEC"
    info: str = "#3370FF"
    info_soft: str = "#EAF0FF"
    # --- 线
    border: str = "#E6E9EE"
    border_strong: str = "#D3D8E0"
    grid: str = "#EFF1F4"
    # --- 形状
    radius: int = 12          # 卡片
    radius_sm: int = 8        # 控件
    radius_pill: int = 999
    # --- 动效（ms）
    t_fast: int = 140
    t_normal: int = 200
    t_emphasis: int = 240
    t_enter: int = 280
    # --- 间距（4 的倍数）
    s1: int = 4
    s2: int = 8
    s3: int = 12
    s4: int = 16
    s5: int = 24
    s6: int = 32
    # --- 字号
    fs_big: int = 22
    fs_title: int = 18
    fs_subtitle: int = 14
    fs_body: int = 13
    fs_small: int = 12
    fs_micro: int = 11
    fs_num: int = 26
    # --- 布局
    rail_w: int = 60
    sidebar_w: int = 240
    right_w: int = 316


TOKENS = Tokens()
UI_FONT = "Microsoft YaHei UI"
MONO_FONT = "Cascadia Mono"


def make_font(size: int = TOKENS.fs_body, weight: int = QFont.Weight.Normal,
              mono: bool = False) -> QFont:
    f = QFont(MONO_FONT if mono else UI_FONT, size)
    f.setWeight(weight)
    if mono:
        f.setStyleHint(QFont.StyleHint.Monospace)
    return f


def qss(t: Tokens = TOKENS) -> str:
    return f"""
/* ---------- 基础 ---------- */
QWidget {{
    color: {t.text};
    background: transparent;
    font-family: "{UI_FONT}";
    font-size: {t.fs_body}px;
}}
QMainWindow, QDialog {{ background: {t.bg}; }}
QWidget#Root {{ background: {t.bg}; }}
QToolTip {{
    background: {t.text}; color: {t.text_inverse};
    border: none; padding: 6px 9px; border-radius: 6px;
    font-size: {t.fs_small}px;
}}

/* ---------- 图标栏 / 左侧栏 ---------- */
QWidget#Rail {{ background: {t.surface}; border-right: 1px solid {t.border}; }}
QToolButton#RailBtn {{
    background: transparent; border: none; border-radius: 10px; padding: 0;
    color: {t.text_secondary};
}}
QToolButton#RailBtn:hover {{ background: {t.surface_alt}; }}
QToolButton#RailBtn:checked {{ background: {t.primary_soft}; }}

QWidget#Sidebar {{ background: {t.surface}; border-right: 1px solid {t.border}; }}
QLabel#SideSection {{
    color: {t.text_tertiary}; font-size: {t.fs_micro}px; font-weight: 600;
    letter-spacing: 0.5px;
}}
QLabel#SideMuted {{ color: {t.text_tertiary}; font-size: {t.fs_micro}px; }}
QLabel#SideTitle {{ color: {t.text}; font-size: {t.fs_title}px; font-weight: 700; }}

QFrame#ListRow {{ background: transparent; border: none; border-radius: {t.radius_sm}px; }}
QFrame#ListRow:hover {{ background: {t.surface_alt}; }}
QFrame#ListRow[selected="true"] {{ background: {t.primary_soft}; }}
QFrame#ListRow QLabel {{ background: transparent; }}

/* ---------- 页面标题 ---------- */
QLabel#PageTitle {{ font-size: {t.fs_title}px; font-weight: 700; color: {t.text}; }}
QLabel#PageSub {{ font-size: {t.fs_small}px; color: {t.text_tertiary}; }}
QLabel#CardTitle {{ font-size: {t.fs_subtitle}px; font-weight: 600; color: {t.text}; }}
QLabel#CardHint {{ font-size: {t.fs_small}px; color: {t.text_tertiary}; }}

/* ---------- 按钮 ---------- */
QPushButton {{
    border-radius: {t.radius_sm}px; padding: 8px 16px;
    font-size: {t.fs_body}px; border: 1px solid {t.border};
    background: {t.surface}; color: {t.text};
}}
QPushButton:hover {{ background: {t.surface_alt}; border-color: {t.border_strong}; }}
QPushButton:pressed {{ background: {t.surface_sunken}; }}
QPushButton:disabled {{ color: {t.text_tertiary}; background: {t.surface_alt};
                        border-color: {t.border}; }}
QPushButton#Primary {{
    background: {t.primary_press}; color: {t.text_inverse}; border: 1px solid {t.primary_press};
    font-weight: 600; padding: 9px 18px;
}}
QPushButton#Primary:hover {{ background: {t.primary_hover}; border-color: {t.primary_hover}; }}
QPushButton#Primary:pressed {{ background: #155A3B; }}
QPushButton#Primary:disabled {{ background: #EAEDF1; border-color: #EAEDF1; color: #A9B0B9; }}
QPushButton#Secondary {{ background: {t.surface}; border-color: {t.border_strong}; }}
QPushButton#Secondary:disabled {{ color: #A9B0B9; background: {t.surface_alt}; border-color: {t.border}; }}
QPushButton#Secondary:hover {{ border-color: #B9C0CA; background: {t.surface_alt}; }}
QPushButton#Ghost {{ background: transparent; border-color: transparent; color: {t.text_secondary};
                     padding: 7px 12px; }}
QPushButton#Ghost:hover {{ background: {t.surface_alt}; color: {t.text}; }}
QPushButton#Link {{
    background: transparent; border: none; color: {t.primary_press};
    padding: 2px 4px; font-size: {t.fs_small}px;
}}
QPushButton#Link:hover {{ color: {t.primary_hover}; text-decoration: underline; }}
QPushButton#IconOnly {{
    background: transparent; border: none; border-radius: {t.radius_sm}px; padding: 6px;
}}
QPushButton#IconOnly:hover {{ background: {t.surface_alt}; }}
QPushButton#IconOnly:disabled {{ background: transparent; }}

/* ---------- 卡片 ---------- */
QFrame#Card {{
    background: {t.surface}; border: 1px solid {t.border};
    border-radius: {t.radius}px;
}}
QFrame#DropZone {{
    background: #FBFCFF; border: 1px dashed {t.border_strong};
    border-radius: {t.radius_sm}px;
}}
QFrame#DropZone[drag="true"] {{
    border: 1px dashed {t.primary}; background: {t.primary_soft};
}}
QFrame#StatTile {{ background: transparent; border: none; }}
QLabel#StatName {{ color: {t.text_tertiary}; font-size: {t.fs_micro}px; }}
QLabel#StatValue {{ color: {t.text}; font-size: {t.fs_num}px; font-weight: 700; }}
QLabel#StatValue[bad="true"] {{ color: {t.danger}; }}
QLabel#StatValue[kind="ok"] {{ color: {t.success}; }}

/* ---------- 标签页 ---------- */
QTabWidget::pane {{ border: none; background: transparent; top: 0px; }}
QWidget#EmptyState {{ background: transparent; }}
QTabBar::tab {{
    background: transparent; color: {t.text_secondary};
    padding: 9px 14px; margin-right: 4px; border: none;
    border-bottom: 2px solid transparent; font-size: {t.fs_body}px;
}}
QTabBar::tab:hover {{ color: {t.text}; }}
QTabBar::tab:selected {{ color: {t.primary}; border-bottom: 2px solid {t.primary}; font-weight: 600; }}
QTabWidget#ResultTabs QTabBar {{ background: transparent; }}

/* ---------- 表格 ---------- */
QTableView {{
    background: {t.surface}; alternate-background-color: #FBFCFD;
    gridline-color: {t.grid}; border: none;
    selection-background-color: {t.primary_soft}; selection-color: {t.text};
    font-size: {t.fs_small}px;
}}
QTableView::item {{ padding: 1px 6px; }}
QHeaderView::section {{ text-align: left;
    background: {t.surface_alt}; color: {t.text_secondary};
    border: none; border-bottom: 1px solid {t.border};
    border-right: 1px solid {t.grid};
    padding: 7px 8px; font-size: {t.fs_micro}px; font-weight: 600;
}}
QHeaderView::section:hover {{ background: {t.surface_sunken}; }}

/* ---------- 输入 ---------- */
QLineEdit, QPlainTextEdit, QTextBrowser {{
    background: {t.surface}; border: 1px solid {t.border};
    border-radius: {t.radius_sm}px; padding: 7px 10px;
    selection-background-color: {t.primary}; selection-color: {t.text_inverse};
}}
QLineEdit:focus, QPlainTextEdit:focus, QTextBrowser:focus {{ border-color: {t.primary}; }}
QComboBox {{
    background: {t.surface}; border: 1px solid {t.border};
    border-radius: {t.radius_sm}px; padding: 6px 10px; min-height: 18px;
}}
QComboBox:hover {{ border-color: {t.border_strong}; }}
QComboBox:disabled {{ background: #F7F8FA; color: {t.text_tertiary}; border-color: #EDEFF2; }}
QComboBox QAbstractItemView {{
    background: {t.surface}; color: {t.text};
    border: 1px solid {t.border}; outline: none;
    selection-background-color: {t.primary_soft}; selection-color: {t.text};
}}
QComboBox QAbstractItemView::item {{
    min-height: 28px; padding: 2px 10px; color: {t.text};
}}
QComboBox QAbstractItemView::item:selected {{
    background: {t.primary_soft}; color: {t.text};
}}
QAbstractItemView {{
    background: {t.surface}; color: {t.text};
    selection-background-color: {t.primary_soft}; selection-color: {t.text};
    outline: none;
}}
QCheckBox {{ spacing: 8px; }}
QCheckBox::indicator {{
    width: 15px; height: 15px; border-radius: 4px;
    border: 1px solid {t.border_strong}; background: {t.surface};
}}
QCheckBox::indicator:checked {{ background: {t.primary}; border-color: {t.primary}; }}

/* ---------- 进度 / 滚动条 ---------- */
QProgressBar {{
    background: {t.surface_sunken}; border: none;
    border-radius: 3px; height: 10px; text-align: center; color: transparent;
}}
QProgressBar::chunk {{ background: {t.primary}; border-radius: 3px; }}
QScrollBar:vertical {{ background: transparent; width: 10px; margin: 2px; }}
QScrollBar::handle:vertical {{ background: #D3D8E0; border-radius: 5px; min-height: 28px; }}
QScrollBar::handle:vertical:hover {{ background: #B9C0CA; }}
QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {{ height: 0; }}
QScrollBar:horizontal {{ background: transparent; height: 10px; margin: 2px; }}
QScrollBar::handle:horizontal {{ background: #D3D8E0; border-radius: 5px; min-width: 28px; }}
QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal {{ width: 0; }}
QScrollBar::add-page, QScrollBar::sub-page {{ background: transparent; }}

/* ---------- 状态栏 ---------- */
QStatusBar {{ background: {t.bg}; border-top: 1px solid {t.border};
              color: {t.text_secondary}; font-size: {t.fs_small}px; }}
QStatusBar::item {{ border: none; }}
QStatusBar QLabel#StatusCounts {{ padding-right: 14px; color: {t.text_tertiary}; }}

/* ---------- 对话框 ---------- */
QDialog {{ background: {t.surface}; }}
QDialog QLabel#DialogTitle {{ font-size: 18px; font-weight: 700; }}
QDialog QLabel#DialogHint {{ color: {t.text_tertiary}; font-size: {t.fs_small}px; }}
QDialogButtonBox QPushButton {{ min-width: 84px; }}
QDialogButtonBox QPushButton#Primary {{
    background: {t.primary_press}; color: {t.text_inverse};
    border: 1px solid {t.primary_press}; font-weight: 600;
}}
QDialogButtonBox QPushButton#Primary:hover {{ background: {t.primary_hover}; }}

QFrame#SettingsSection {{ background: {t.surface}; border: 1px solid {t.border};
                           border-radius: {t.radius}px; }}
QLabel#SectionTitle {{ font-size: {t.fs_body}px; font-weight: 600; color: {t.text}; }}
QToolButton#Disclosure {{ border: none; background: transparent; color: {t.text_secondary};
                          padding: 2px 4px; }}
QToolButton#Disclosure:hover {{ color: {t.text}; }}

/* ---------- 空状态 ---------- */
QLabel#EmptyTitle {{ color: {t.text}; font-size: {t.fs_subtitle}px; font-weight: 600; }}
QLabel#EmptyHint {{ color: {t.text_tertiary}; font-size: {t.fs_small}px; }}

/* ---------- 胶囊 ---------- */
QLabel#StatusPill {{
    border-radius: {t.radius_pill}px; padding: 4px 11px; font-size: {t.fs_small}px;
    background: {t.surface_alt}; color: {t.text_secondary}; border: 1px solid {t.border};
}}
QLabel#StatusPill[kind="running"] {{ color: {t.info}; background: {t.info_soft};
                                    border-color: #C9D8FF; }}
QLabel#StatusPill[kind="ok"] {{ color: {t.primary_press}; background: {t.primary_soft};
                                border-color: {t.primary_soft_border}; }}
QLabel#StatusPill[kind="error"] {{ color: {t.danger}; background: {t.danger_soft};
                                   border-color: #F8CDCE; }}
QLabel#StatusPill[kind="warn"] {{ color: {t.accent}; background: {t.accent_soft};
                                  border-color: #F6DEB8; }}
QLabel#Badge {{
    background: {t.accent_soft}; color: {t.accent}; border-radius: {t.radius_pill}px;
    padding: 1px 8px; font-size: {t.fs_micro}px; font-weight: 600;
}}
QLabel#Badge[kind="ok"] {{ background: {t.primary_soft}; color: {t.primary}; }}

/* ---------- 名字 + 头像 ---------- */
QLabel#Avatar {{
    background: {t.primary}; color: {t.text_inverse};
    border-radius: 14px; font-weight: 700;
}}
QFrame#FileChip {{
    background: {t.primary_soft}; border: 1px solid {t.primary_soft_border};
    border-radius: {t.radius_sm}px;
}}
QFrame#IconChip {{
    background: {t.surface_alt}; border: 1px solid {t.border};
    border-radius: {t.radius_sm}px;
}}
"""


def apply_theme(app: QApplication, t: Tokens = TOKENS) -> None:
    app.setFont(make_font(t.fs_body))
    pal = QPalette()
    roles = {
        QPalette.ColorRole.Window: t.bg,
        QPalette.ColorRole.WindowText: t.text,
        QPalette.ColorRole.Base: t.surface,
        QPalette.ColorRole.AlternateBase: "#F7F8FA",
        QPalette.ColorRole.ToolTipBase: t.surface,
        QPalette.ColorRole.ToolTipText: t.text,
        QPalette.ColorRole.Text: t.text,
        QPalette.ColorRole.Button: t.surface,
        QPalette.ColorRole.ButtonText: t.text,
        QPalette.ColorRole.BrightText: "#FFFFFF",
        QPalette.ColorRole.Highlight: t.primary,
        QPalette.ColorRole.HighlightedText: "#FFFFFF",
        QPalette.ColorRole.Link: t.primary,
        QPalette.ColorRole.PlaceholderText: t.text_tertiary,
        QPalette.ColorRole.Light: "#FFFFFF",
        QPalette.ColorRole.Midlight: "#F1F3F6",
        QPalette.ColorRole.Mid: t.border,
        QPalette.ColorRole.Dark: "#B7BEC8",
        QPalette.ColorRole.Shadow: "#000000",
    }
    for group in (QPalette.ColorGroup.Active, QPalette.ColorGroup.Inactive):
        for role, color in roles.items():
            pal.setColor(group, role, QColor(color))
    disabled = {
        QPalette.ColorRole.WindowText: "#9AA3AF",
        QPalette.ColorRole.Text: "#9AA3AF",
        QPalette.ColorRole.ButtonText: "#9AA3AF",
        QPalette.ColorRole.Base: "#F7F8FA",
        QPalette.ColorRole.Button: "#F7F8FA",
        QPalette.ColorRole.Highlight: "#DCEBE4",
        QPalette.ColorRole.HighlightedText: "#6B7A8C",
        QPalette.ColorRole.Light: "#F7F8FA",
        QPalette.ColorRole.Mid: "#EDEFF2",
    }
    for role, color in disabled.items():
        pal.setColor(QPalette.ColorGroup.Disabled, role, QColor(color))
    app.setPalette(pal)
    app.setStyleSheet(qss(t))
