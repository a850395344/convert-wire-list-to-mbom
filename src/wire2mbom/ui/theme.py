# -*- coding: utf-8 -*-
"""视觉设计系统：冷静精密工作台（Calm Precision）。

方向来自这个产品本身：工艺工程师每天面对大量回路表，界面不能像玩具，
也不该像泛黄的后台。用冷灰纸面、白色卡片、深黛青单一强调色，让数据成为主角。

  - 冷灰底 + 白卡片 + 1px 浅描边 + 柔和环境阴影；
  - 深黛青只给主动作、完成态和当前进度；
  - 系统无衬线字体，字阶克制；数字等宽，便于扫读；
  - 动效只做一级：整窗淡入、Tab 指示条滑动、状态淡入；不做多层出场。
"""
from __future__ import annotations

from dataclasses import dataclass

from PySide6.QtGui import QColor, QFont, QPalette
from PySide6.QtWidgets import QApplication


@dataclass(frozen=True)
class Tokens:
    # --- 画布 / 表面
    bg: str = "#F4F6F9"
    surface: str = "#FFFFFF"
    surface_alt: str = "#F8FAFC"
    surface_sunken: str = "#EEF2F7"
    # --- 文字
    text: str = "#0B1220"
    text_secondary: str = "#5B6472"
    text_tertiary: str = "#94A3B8"
    text_inverse: str = "#FFFFFF"
    # --- 动作 / 状态
    primary: str = "#0B1220"
    primary_hover: str = "#1E293B"
    primary_press: str = "#020617"
    primary_soft: str = "#EEF2F7"
    primary_soft_border: str = "#D8E0EA"
    accent: str = "#2563EB"
    accent_soft: str = "#EAF1FF"
    success: str = "#0F9D76"
    success_soft: str = "#E8F7F1"
    danger: str = "#DC2626"
    danger_soft: str = "#FBEAEA"
    info: str = "#2563EB"
    info_soft: str = "#EAF2FF"
    # --- 线
    border: str = "#E5E9F0"
    border_strong: str = "#CBD5E1"
    grid: str = "#EDF2F7"
    # --- 形状
    radius: int = 16
    radius_sm: int = 8
    radius_pill: int = 999
    # --- 动效（ms）：只做一级
    t_fast: int = 120
    t_normal: int = 180
    t_emphasis: int = 220
    t_enter: int = 220
    # --- 间距
    s1: int = 4
    s2: int = 8
    s3: int = 12
    s4: int = 16
    s5: int = 24
    s6: int = 32
    # --- 字号
    fs_hero: int = 25
    fs_big: int = 22
    fs_title: int = 18
    fs_subtitle: int = 14
    fs_body: int = 13
    fs_small: int = 12
    fs_micro: int = 11
    fs_num: int = 26
    # --- 布局
    rail_w: int = 64
    sidebar_w: int = 252
    right_w: int = 300


TOKENS = Tokens()
UI_FONT = "Segoe UI Variable"
UI_FALLBACK = "Microsoft YaHei UI"
DISPLAY_FONT = UI_FONT
MONO_FONT = "Cascadia Mono"


def make_font(size: int = TOKENS.fs_body, weight: int = QFont.Weight.Normal,
              mono: bool = False, display: bool = False) -> QFont:
    family = MONO_FONT if mono else (DISPLAY_FONT if display else UI_FONT)
    f = QFont(family, size)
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
    font-family: "{UI_FONT}", "{UI_FALLBACK}", "Microsoft YaHei UI";
    font-size: {t.fs_body}px;
}}
QMainWindow, QDialog {{ background: {t.bg}; }}
QWidget#Root {{ background: {t.bg}; }}
QToolTip {{
    background: #0F172A; color: #FFFFFF;
    border: none; padding: 6px 9px; border-radius: 6px;
    font-size: {t.fs_small}px;
}}

/* ---------- 图标栏 / 左侧栏 ---------- */
QWidget#Rail {{ background: {t.surface}; border-right: 1px solid {t.border}; }}
QWidget#Sidebar {{ background: {t.surface}; border-right: 1px solid {t.border}; }}
QToolButton#RailBtn {{
    background: transparent; border: 1px solid transparent; border-radius: 11px; padding: 0;
    color: {t.text_secondary};
}}
QToolButton#RailBtn:hover {{ background: {t.surface_alt}; color: {t.text}; }}
QToolButton#RailBtn:checked {{
    background: {t.primary_soft}; color: {t.primary}; border-color: {t.primary_soft_border};
}}

QLabel#SideSection {{
    color: {t.text_tertiary}; font-size: {t.fs_micro}px; font-weight: 600;
}}
QLabel#SideMuted {{ color: {t.text_tertiary}; font-size: {t.fs_micro}px; }}
QLabel#SideTitle {{ color: {t.text}; font-size: {t.fs_title}px; font-weight: 600; }}
QLabel#Eyebrow {{
    color: {t.text_tertiary}; font-family: "{MONO_FONT}";
    font-size: {t.fs_micro}px; font-weight: 600;
}}

QFrame#ListRow {{ background: transparent; border: none; border-radius: {t.radius_sm}px; }}
QFrame#ListRow:hover {{ background: {t.surface_alt}; }}
QFrame#ListRow[selected="true"] {{ background: {t.primary_soft}; }}
QFrame#ListRow QLabel {{ background: transparent; }}

/* ---------- 页面标题 ---------- */
QLabel#PageTitle {{ font-size: {t.fs_hero}px; font-weight: 600; color: {t.text}; }}
QLabel#PageSub {{ font-size: {t.fs_small}px; color: {t.text_tertiary}; }}
QLabel#CardTitle {{ font-size: {t.fs_subtitle}px; font-weight: 600; color: {t.text}; }}
QLabel#CardHint {{ font-size: {t.fs_small}px; color: {t.text_tertiary}; }}

/* ---------- 按钮 ---------- */
QPushButton {{
    border-radius: {t.radius_sm}px; padding: 7px 14px;
    font-size: {t.fs_body}px; border: 1px solid {t.border};
    background: {t.surface}; color: {t.text};
}}
QPushButton:hover {{ background: {t.surface_alt}; border-color: {t.border_strong}; }}
QPushButton:pressed {{ background: {t.surface_sunken}; }}
QPushButton:disabled {{ color: {t.text_tertiary}; background: {t.surface_alt};
                        border-color: {t.border}; }}
QPushButton#Primary {{
    background: {t.primary}; color: #FFFFFF; border: 1px solid {t.primary};
    font-weight: 600; padding: 8px 18px;
}}
QPushButton#Primary:hover {{ background: {t.primary_hover}; border-color: {t.primary_hover}; }}
QPushButton#Primary:pressed {{ background: {t.primary_press}; }}
QPushButton#Primary:disabled {{ background: #E9EFF6; border-color: #E9EFF6; color: #A5B2C2; }}
QPushButton#Secondary {{ background: {t.surface}; border-color: {t.border}; }}
QPushButton#Secondary:hover {{ background: {t.surface_alt}; border-color: #A9B8CA; }}
QPushButton#Secondary:disabled {{ color: {t.text_tertiary}; background: {t.surface_alt}; border-color: {t.border}; }}
QPushButton#Ghost {{ background: transparent; border-color: transparent; color: {t.text_secondary};
                     padding: 7px 12px; }}
QPushButton#Ghost:hover {{ background: {t.surface_alt}; color: {t.text}; }}
QPushButton#Link {{
    background: transparent; border: none; color: {t.primary};
    padding: 2px 4px; font-size: {t.fs_small}px;
}}
QPushButton#Link:hover {{ color: {t.primary_hover}; text-decoration: underline; }}
QPushButton#IconOnly {{
    background: transparent; border: 1px solid transparent; border-radius: {t.radius_sm}px; padding: 6px;
}}
QPushButton#IconOnly:hover {{ background: {t.surface_alt}; border-color: {t.border}; }}
QPushButton#IconOnly:disabled {{ background: transparent; }}

/* ---------- 卡片 ---------- */
QFrame#Card {{
    background: {t.surface}; border: 1px solid {t.border};
    border-radius: {t.radius}px;
}}
QFrame#Card:hover {{ border-color: #D5DFEA; }}
QFrame#DropZone {{
    background: transparent; border: none;
    border-radius: {t.radius}px;
}}
QFrame#DropZone[drag="true"] {{
    background: {t.primary_soft};
}}
QFrame#BentoAside {{
    background: {t.surface_alt}; border-left: 1px solid {t.border};
}}
QLabel#FileFormatBadge {{
    background: {t.primary_soft}; color: {t.primary};
    border: 1px solid {t.primary_soft_border}; border-radius: 5px;
    font-family: "{MONO_FONT}"; font-size: {t.fs_micro}px; font-weight: 700;
}}
QLabel#LoadLog {{
    color: {t.text_tertiary}; font-family: "{MONO_FONT}";
    font-size: {t.fs_micro}px; padding-top: 2px;
}}
QWidget#PointsRow {{
    background: {t.surface_alt};
    border-top: 1px solid {t.border};
}}
QFrame#DataDivider {{
    background: {t.border};
    border: none;
}}
QFrame#StatTile {{ background: transparent; border: none; }}
QLabel#StatName {{ color: {t.text_tertiary}; font-size: {t.fs_micro}px; }}
QLabel#StatValue {{ color: {t.text}; font-size: {t.fs_num}px; font-weight: 600; }}
QLabel#StatValue[bad="true"] {{ color: {t.danger}; }}
QLabel#StatValue[kind="ok"] {{ color: {t.success}; }}

/* ---------- 标签页 ---------- */
QTabWidget::pane {{ border: none; background: transparent; top: 0px; }}
QWidget#EmptyState {{ background: transparent; }}
QTabBar {{ qproperty-drawBase: 0; }}
QTabBar::tab {{
    background: transparent; color: {t.text_secondary};
    padding: 9px 2px; margin-right: 22px; border: none;
    font-size: {t.fs_body}px;
}}
QTabBar::tab:hover {{ color: {t.text}; }}
QTabBar::tab:selected {{ color: {t.text}; font-weight: 600; }}
QTabWidget#ResultTabs QTabBar {{ background: transparent; }}

/* ---------- 表格 ---------- */
QTableView {{
    background: {t.surface}; alternate-background-color: #FAFCFE;
    gridline-color: {t.grid}; border: none;
    selection-background-color: {t.primary_soft}; selection-color: {t.text};
    font-size: {t.fs_small}px;
}}
QTableView::item {{ padding: 1px 6px; }}
QHeaderView::section {{ text-align: left;
    background: {t.surface_alt}; color: {t.text_secondary};
    border: none; border-bottom: 1px solid {t.border};
    border-right: 1px solid {t.grid};
    padding: 8px 8px; font-size: {t.fs_micro}px; font-weight: 600;
}}
QHeaderView::section:hover {{ background: {t.surface_sunken}; }}

/* ---------- 输入 ---------- */
QLineEdit, QPlainTextEdit, QTextBrowser {{
    background: {t.surface}; border: 1px solid {t.border};
    border-radius: {t.radius_sm}px; padding: 7px 10px;
    selection-background-color: {t.primary}; selection-color: #FFFFFF;
}}
QLineEdit:focus, QPlainTextEdit:focus, QTextBrowser:focus {{ border-color: {t.primary}; }}
QComboBox {{
    background: {t.surface}; border: 1px solid {t.border};
    border-radius: {t.radius_sm}px; padding: 6px 10px; min-height: 18px;
}}
QComboBox:hover {{ border-color: {t.border_strong}; }}
QComboBox:disabled {{ background: {t.surface_alt}; color: {t.text_tertiary}; border-color: {t.border}; }}
QPushButton#TemplateButton {{
    background: {t.surface}; color: {t.text};
    border: 1px solid {t.border}; border-radius: {t.radius_sm}px;
    padding: 8px 12px; text-align: left; font-size: {t.fs_body}px;
}}
QPushButton#TemplateButton:hover {{ border-color: {t.border_strong}; background: {t.surface_alt}; }}
QPushButton#TemplateButton:disabled {{ color: {t.text_tertiary}; background: {t.surface_alt}; }}
QMenu#TemplateMenu {{
    background: {t.surface}; border: 1px solid {t.border};
    border-radius: {t.radius_sm}px; padding: 6px;
}}
QMenu#TemplateMenu::item {{
    min-height: 30px; padding: 4px 12px; border-radius: 6px;
    color: {t.text}; background: transparent;
}}
QMenu#TemplateMenu::item:selected {{ background: {t.primary_soft}; color: {t.text}; }}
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
    border-radius: 3px; height: 5px; text-align: center; color: transparent;
}}
QProgressBar::chunk {{ background: {t.accent}; border-radius: 3px; }}
QScrollBar:vertical {{ background: transparent; width: 10px; margin: 2px; }}
QScrollBar::handle:vertical {{ background: #C7D2E0; border-radius: 5px; min-height: 28px; }}
QScrollBar::handle:vertical:hover {{ background: #AAB8C9; }}
QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {{ height: 0; }}
QScrollBar:horizontal {{ background: transparent; height: 10px; margin: 2px; }}
QScrollBar::handle:horizontal {{ background: #C7D2E0; border-radius: 5px; min-width: 28px; }}
QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal {{ width: 0; }}
QScrollBar::add-page, QScrollBar::sub-page {{ background: transparent; }}

/* ---------- 状态栏 ---------- */
QWidget#AppFooter {{
    background: {t.surface_alt};
    border-top: 1px solid {t.border};
}}
QWidget#AppFooter QLabel {{ color: {t.text_tertiary}; font-size: {t.fs_micro}px; }}
QLabel#FooterSign {{ color: {t.primary}; font-size: 12px; font-weight: 700; }}
QLabel#FooterMuted {{ color: {t.text_tertiary}; font-size: {t.fs_micro}px; }}
QPushButton#FooterLink {{
    background: transparent; border: none; color: {t.text_secondary};
    padding: 0 2px; font-size: {t.fs_micro}px;
}}
QPushButton#FooterLink:hover {{ color: {t.primary}; text-decoration: underline; }}
QStatusBar {{ background: {t.bg}; border-top: 1px solid {t.border};
              color: {t.text_secondary}; font-size: {t.fs_small}px; }}
QStatusBar::item {{ border: none; }}
QStatusBar QLabel#StatusCounts {{ padding-right: 14px; color: {t.text_tertiary}; }}

/* ---------- 对话框 ---------- */
QDialog {{ background: {t.surface}; }}
QDialog QLabel#DialogTitle {{ font-size: 21px; font-weight: 600; }}
QDialog QLabel#DialogHint {{ color: {t.text_tertiary}; font-size: {t.fs_small}px; }}
QDialogButtonBox QPushButton {{ min-width: 84px; }}
QDialogButtonBox QPushButton#Primary {{
    background: {t.primary}; color: #FFFFFF;
    border: 1px solid {t.primary}; font-weight: 600;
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
QLabel#StatusPill[kind="ok"] {{ color: {t.primary}; background: {t.primary_soft};
                                border-color: {t.primary_soft_border}; }}
QLabel#StatusPill[kind="error"] {{ color: {t.danger}; background: {t.danger_soft};
                                   border-color: #EDC6C6; }}
QLabel#StatusPill[kind="warn"] {{ color: #B45309; background: #FFF4E5;
                                  border-color: #F3D7AE; }}
QLabel#Badge {{
    background: {t.accent_soft}; color: {t.info}; border-radius: {t.radius_pill}px;
    padding: 1px 8px; font-size: {t.fs_micro}px; font-weight: 600;
}}
QLabel#Badge[kind="ok"] {{ background: {t.primary_soft}; color: {t.primary}; }}

/* ---------- 名字 + 头像 ---------- */
QLabel#Avatar {{
    background: {t.primary}; color: #FFFFFF;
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
        QPalette.ColorRole.AlternateBase: t.surface_alt,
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
        QPalette.ColorRole.Midlight: t.surface_alt,
        QPalette.ColorRole.Mid: t.border,
        QPalette.ColorRole.Dark: t.border_strong,
        QPalette.ColorRole.Shadow: "#000000",
    }
    for group in (QPalette.ColorGroup.Active, QPalette.ColorGroup.Inactive):
        for role, color in roles.items():
            pal.setColor(group, role, QColor(color))
    disabled = {
        QPalette.ColorRole.WindowText: t.text_tertiary,
        QPalette.ColorRole.Text: t.text_tertiary,
        QPalette.ColorRole.ButtonText: t.text_tertiary,
        QPalette.ColorRole.Base: t.surface_alt,
        QPalette.ColorRole.Button: t.surface_alt,
        QPalette.ColorRole.Highlight: t.primary_soft,
        QPalette.ColorRole.HighlightedText: t.text_secondary,
        QPalette.ColorRole.Light: t.surface_alt,
        QPalette.ColorRole.Mid: t.border,
    }
    for role, color in disabled.items():
        pal.setColor(QPalette.ColorGroup.Disabled, role, QColor(color))
    app.setPalette(pal)
    app.setStyleSheet(qss(t))
