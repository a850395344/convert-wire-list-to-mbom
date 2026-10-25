# -*- coding: utf-8 -*-
"""表格模型：预览 / 校验 / 汇总 / 追溯共用的 dict 列表模型。"""
from __future__ import annotations

from PySide6.QtCore import QAbstractTableModel, QModelIndex, Qt
from PySide6.QtGui import QColor

from .theme import TOKENS


HEADER_ALIASES = {
    "下料长度_绞合后": "下料长度（综合后）",
    "图纸号": "回路号",       # MBOM 的“图纸号”列 = 回路号；三处统一叫法
}


class DictTableModel(QAbstractTableModel):
    def __init__(self, rows: list[dict] | None = None, columns: list[str] | None = None,
                 color_level: bool = False):
        super().__init__()
        self.rows = rows or []
        self.columns = columns or []
        self.color_level = color_level
        self.left_columns: set[str] = set()

    def set_data(self, rows: list[dict], columns: list[str]) -> None:
        self.beginResetModel()
        self.rows, self.columns = rows, columns
        self.endResetModel()

    def rowCount(self, parent=QModelIndex()) -> int:
        return 0 if parent.isValid() else len(self.rows)

    def columnCount(self, parent=QModelIndex()) -> int:
        return 0 if parent.isValid() else len(self.columns)

    def data(self, index, role=Qt.ItemDataRole.DisplayRole):
        if not index.isValid():
            return None
        row = self.rows[index.row()]
        col = self.columns[index.column()]
        if role == Qt.ItemDataRole.DisplayRole:
            v = row.get(col, "")
            return "" if v is None else str(v)
        if role == Qt.ItemDataRole.TextAlignmentRole:
            if col in self.left_columns:
                return int(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
            return int(Qt.AlignmentFlag.AlignCenter)
        if role == Qt.ItemDataRole.BackgroundRole:
            if self.color_level:
                lv = str(row.get("级别", row.get("level", "")))
                if lv == "error":
                    return QColor("#FDECEC")
                if lv == "warn":
                    return QColor("#FFF7E6")
            if index.row() % 2 == 1:
                return QColor(TOKENS.surface_alt)
        if role == Qt.ItemDataRole.ForegroundRole:
            if self.color_level:
                lv = str(row.get("级别", row.get("level", "")))
                if lv == "error":
                    return QColor(TOKENS.danger)
                if lv == "warn":
                    return QColor("#8A5A00")
        return None

    def headerData(self, section, orientation, role=Qt.ItemDataRole.DisplayRole):
        if orientation == Qt.Orientation.Horizontal:
            if role == Qt.ItemDataRole.DisplayRole:
                name = self.columns[section] if section < len(self.columns) else ""
                return HEADER_ALIASES.get(name, name)
            if role == Qt.ItemDataRole.TextAlignmentRole:
                return int(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
            return None
        if role == Qt.ItemDataRole.DisplayRole:
            return str(section + 1)
        return None
