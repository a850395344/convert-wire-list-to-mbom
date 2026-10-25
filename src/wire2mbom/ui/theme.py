# -*- coding: utf-8 -*-
"""视觉设计系统（升级档）：颜色 / 字体 / 间距 / 圆角 / 动效时长 + QSS。

北极星：**仪表台**——左侧一块深色控制台，右侧一张高密度工作台；
数字和状态一眼可读，装饰退到后面。工业工具不靠渐变和光效取胜。

改颜色/圆角/字号只改这里，不在页面里写死取值。
"""
from __future__ import annotations

from dataclasses import dataclass, field

from PySide6.QtGui import QColor, QFont, QPalette
from PySide6.QtWidgets import QApplication


@dataclass(frozen=True)
class Tokens:
    # --- 画布 / 表面
    bg: str = "#EEF1F5"            # 工作台底色（冷灰，衬白表）
    surface: str = "#FFFFFF"
    surface_alt: str = "#F7F9FB"
    surface_sunken: str = "#E7EBF0"
    # --- 深色控制台
    ink: str = "#0F1A26"
    ink_soft: str = "#182634"
    ink_text: str = "#D7E1EC"
    ink_text_dim: str = "#8FA2B6"
    ink_line: str = "#26374A"
    # --- 文字
    text: str = "#17212B"
    text_secondary: str = "#56677A"
    text_tertiary: str = "#8698AA"
    # --- 动作 / 状态
    primary: str = "#2563EB"
    primary_hover: str = "#1D4FD1"
    primary_press: str = "#1B45B8"
    accent: str = "#F59E0B"
    success: str = "#16A34A"
    danger: str = "#DC2626"
    info: str = "#0284C7"
    # --- 线
    border: str = "#D9E1EA"
    border_strong: str = "#BFCBDA"
    grid: str = "#E6ECF3"
    # --- 形状
    radius: int = 6
    radius_sm: int = 4
    # --- 动效（ms）
    t_fast: int = 120
    t_normal: int = 180
    t_emphasis: int = 240
    t_enter: int = 260
    # --- 间距（4 的倍数）
    s1: int = 4
    s2: int = 8
    s3: int = 12
    s4: int = 16
    s5: int = 24
    s6: int = 32
    # --- 字号
    fs_title: int = 15
    fs_body: int = 13
    fs_small: int = 12
    fs_micro: int = 11
    fs_num: int = 20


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
    """全局样式表。按语义角色给控件上样式，页面里不写死颜色。"""
    return f"""
/* ---------- 基础 ---------- */
QWidget {{
    color: {t.text};
    background: {t.bg};
    font-family: "{UI_FONT}";
    font-size: {t.fs_body}px;
}}
QMainWindow, QDialog {{ background: {t.bg}; }}
QToolTip {{
    background: {t.ink};
    color: {t.ink_text};
    border: 1px solid {t.ink_line};
    padding: 6px 8px;
    border-radius: {t.radius_sm}px;
    font-size: {t.fs_small}px;
}}

/* ---------- 顶栏 ---------- */
#TopBar {{ background: {t.surface}; border-bottom: 1px solid {t.border}; }}
#BrandTitle {{ font-size: {t.fs_title}px; font-weight: 700; color: {t.text}; }}
#BrandMark {{
    background: {t.ink}; color: {t.ink_text};
    border-radius: {t.radius}px; font-weight: 700; font-size: 15px;
}}
#VersionPill {{
    color: {t.primary}; background: rgba(37,99,235,0.08);
    border: 1px solid rgba(37,99,235,0.20);
    border-radius: 10px; padding: 1px 8px; font-size: {t.fs_micro}px;
}}
#TopHint {{ color: {t.text_tertiary}; font-size: {t.fs_small}px; }}

/* ---------- 深色控制台 ---------- */
#Sidebar {{ background: {t.ink}; }}
#Sidebar QLabel {{ background: transparent; color: {t.ink_text}; }}
#Sidebar QLabel#SideSection {{
    color: {t.ink_text_dim}; font-size: {t.fs_micro}px; font-weight: 600;
    letter-spacing: 1px;
}}
#Sidebar QLabel#SideMuted {{ color: {t.ink_text_dim}; font-size: {t.fs_micro}px; }}
#Sidebar QLabel#SideFile {{
    color: {t.ink_text}; font-size: {t.fs_small}px;
    background: {t.ink_soft}; border: 1px solid {t.ink_line};
    border-radius: {t.radius_sm}px; padding: 8px 10px;
}}
#Sidebar QComboBox {{
    background: {t.ink_soft}; color: {t.ink_text};
    border: 1px solid {t.ink_line}; border-radius: {t.radius_sm}px;
    padding: 6px 10px; min-height: 18px;
}}
#Sidebar QComboBox:hover {{ border-color: #3C5470; }}
#Sidebar QComboBox::drop-down {{ border: none; width: 22px; }}
#Sidebar QComboBox QAbstractItemView {{
    background: {t.ink_soft}; color: {t.ink_text};
    selection-background-color: {t.primary}; border: 1px solid {t.ink_line};
}}
#Sidebar QPushButton#NavGhost {{
    background: transparent; color: {t.ink_text};
    border: 1px solid {t.ink_line}; border-radius: {t.radius_sm}px;
    padding: 8px 12px; text-align: left; font-size: {t.fs_small}px;
}}
#Sidebar QPushButton#NavGhost:hover {{ border-color: #3C5470; background: {t.ink_soft}; }}
#Sidebar QPushButton#NavGhost:disabled {{ color: #52657A; border-color: {t.ink_line}; }}

/* ---------- 按钮语法 ---------- */
QPushButton {{
    border-radius: {t.radius_sm}px; padding: 8px 14px;
    font-size: {t.fs_body}px; border: 1px solid {t.border};
    background: {t.surface}; color: {t.text};
}}
QPushButton:hover {{ border-color: {t.border_strong}; background: {t.surface_alt}; }}
QPushButton:pressed {{ background: {t.surface_sunken}; }}
QPushButton:disabled {{ color: {t.text_tertiary}; background: {t.surface_alt};
                        border-color: {t.border}; }}
QPushButton#Primary {{
    background: {t.primary}; color: #FFFFFF; border: 1px solid {t.primary};
    font-weight: 600; padding: 10px 16px;
}}
QPushButton#Primary:hover {{ background: {t.primary_hover}; border-color: {t.primary_hover}; }}
QPushButton#Primary:pressed {{ background: {t.primary_press}; }}
QPushButton#Primary:disabled {{ background: {t.surface_sunken}; border-color: {t.border}; color: {t.text_tertiary}; }}
QPushButton#Ghost {{ background: transparent; border-color: transparent; color: {t.text_secondary}; }}
QPushButton#Ghost:hover {{ color: {t.text}; background: {t.surface_alt}; }}
QPushButton#TopAction {{
    background: transparent; border: none; color: {t.text_secondary};
    padding: 6px 10px; font-size: {t.fs_small}px;
}}
QPushButton#TopAction:hover {{ color: {t.text}; background: {t.surface_alt};
                               border-radius: {t.radius_sm}px; }}

/* ---------- 工作区 / 标签页 ---------- */
QTabWidget::pane {{
    border: 1px solid {t.border}; border-radius: {t.radius}px;
    background: {t.surface}; top: 0px;
}}
QWidget#EmptyState {{ background: transparent; }}
QTabBar::tab {{
    background: transparent; color: {t.text_secondary};
    padding: 8px 14px; margin-right: 2px;
    border: none; border-bottom: 2px solid transparent;
    font-size: {t.fs_body}px;
}}
QTabBar::tab:hover {{ color: {t.text}; }}
QTabBar::tab:selected {{ color: {t.primary}; border-bottom: 2px solid {t.primary};
                         font-weight: 600; }}

/* ---------- 表格（密集可读） ---------- */
QTableView {{
    background: {t.surface}; alternate-background-color: {t.surface_alt};
    gridline-color: {t.grid}; border: none;
    selection-background-color: #DCE8FF; selection-color: {t.text};
    font-size: {t.fs_small}px;
}}
QTableView::item {{ padding: 2px 6px; }}
QHeaderView::section {{
    background: {t.surface_alt}; color: {t.text_secondary};
    border: none; border-bottom: 1px solid {t.border};
    border-right: 1px solid {t.grid};
    padding: 6px 8px; font-size: {t.fs_micro}px; font-weight: 600;
}}
QHeaderView::section:hover {{ background: {t.surface_sunken}; }}

/* ---------- 输入 / 表单 ---------- */
QLineEdit, QPlainTextEdit, QTextBrowser {{
    background: {t.surface}; border: 1px solid {t.border};
    border-radius: {t.radius_sm}px; padding: 6px 8px;
    selection-background-color: {t.primary}; selection-color: #FFFFFF;
}}
QLineEdit:focus, QPlainTextEdit:focus, QTextBrowser:focus {{ border-color: {t.primary}; }}
QCheckBox {{ spacing: 8px; }}
QCheckBox::indicator {{
    width: 15px; height: 15px; border-radius: 3px;
    border: 1px solid {t.border_strong}; background: {t.surface};
}}
QCheckBox::indicator:checked {{ background: {t.primary}; border-color: {t.primary}; }}

/* ---------- 进度 / 滚动条 ---------- */
QProgressBar {{
    background: {t.surface_sunken}; border: none;
    border-radius: 3px; height: 6px; text-align: center;
    color: transparent;
}}
QProgressBar::chunk {{ background: {t.primary}; border-radius: 3px; }}
QScrollBar:vertical {{ background: transparent; width: 10px; margin: 0; }}
QScrollBar::handle:vertical {{ background: #C3CEDB; border-radius: 5px; min-height: 28px; }}
QScrollBar::handle:vertical:hover {{ background: #A9B9CA; }}
QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {{ height: 0; }}
QScrollBar:horizontal {{ background: transparent; height: 10px; margin: 0; }}
QScrollBar::handle:horizontal {{ background: #C3CEDB; border-radius: 5px; min-width: 28px; }}
QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal {{ width: 0; }}
QScrollBar::add-page, QScrollBar::sub-page {{ background: transparent; }}

/* ---------- 状态栏 ---------- */
QStatusBar {{ background: {t.surface}; border-top: 1px solid {t.border};
              color: {t.text_secondary}; font-size: {t.fs_small}px; }}
QStatusBar::item {{ border: none; }}
QStatusBar QLabel#StatusCounts {{ padding-right: 14px; }}

/* ---------- 对话框 ---------- */
QDialog QLabel#DialogTitle {{ font-size: 16px; font-weight: 700; }}
QDialog QLabel#DialogHint {{ color: {t.text_tertiary}; font-size: {t.fs_small}px; }}
QDialogButtonBox QPushButton {{ min-width: 84px; }}

/* ---------- 卡片 / 指标 ---------- */
QFrame#Card {{
    background: {t.surface}; border: 1px solid {t.border};
    border-radius: {t.radius}px;
}}
QFrame#MetricTile {{
    background: {t.ink_soft}; border: 1px solid {t.ink_line};
    border-radius: {t.radius_sm}px;
}}
QFrame#MetricTile QLabel {{ background: transparent; }}
QFrame#MetricTile QLabel#MetricValue {{
    color: #FFFFFF; font-size: 17px; font-weight: 700;
}}
QFrame#MetricTile QLabel#MetricName {{ color: {t.ink_text_dim}; font-size: {t.fs_micro}px; }}

/* ---------- 空状态 ---------- */
QLabel#EmptyTitle {{ color: {t.text_secondary}; font-size: 15px; font-weight: 600; }}
QLabel#EmptyHint {{ color: {t.text_tertiary}; font-size: {t.fs_small}px; }}

/* ---------- 状态胶囊 ---------- */
QLabel#StatusPill {{
    border-radius: 10px; padding: 2px 10px; font-size: {t.fs_small}px;
    background: {t.surface_alt}; color: {t.text_secondary};
    border: 1px solid {t.border};
}}
QLabel#StatusPill[kind="running"] {{ color: {t.info}; background: rgba(2,132,199,0.08);
                                    border-color: rgba(2,132,199,0.27); }}
QLabel#StatusPill[kind="ok"] {{ color: {t.success}; background: rgba(22,163,74,0.08);
                                border-color: rgba(22,163,74,0.27); }}
QLabel#StatusPill[kind="error"] {{ color: {t.danger}; background: rgba(220,38,38,0.08);
                                   border-color: rgba(220,38,38,0.27); }}
"""


def apply_theme(app: QApplication, t: Tokens = TOKENS) -> None:
    """应用全局字体 / 调色板 / 样式表。"""
    app.setFont(make_font(t.fs_body))
    pal = QPalette()
    pal.setColor(QPalette.ColorRole.Window, QColor(t.bg))
    pal.setColor(QPalette.ColorRole.Base, QColor(t.surface))
    pal.setColor(QPalette.ColorRole.Text, QColor(t.text))
    pal.setColor(QPalette.ColorRole.WindowText, QColor(t.text))
    pal.setColor(QPalette.ColorRole.Highlight, QColor(t.primary))
    pal.setColor(QPalette.ColorRole.HighlightedText, QColor("#FFFFFF"))
    app.setPalette(pal)
    app.setStyleSheet(qss(t))
