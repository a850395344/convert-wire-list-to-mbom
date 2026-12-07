# -*- coding: utf-8 -*-
"""手动 Sheet / 列映射兜底对话框：当自动识别无法定位必需字段时由用户指定。"""
from __future__ import annotations

from PySide6.QtWidgets import (
    QComboBox, QDialog, QDialogButtonBox, QFormLayout, QGridLayout,
    QHBoxLayout, QLabel, QPushButton, QScrollArea, QSpinBox, QVBoxLayout, QWidget,
)

from ..core.reader import WireListReader, _cell_text, list_sheet_names, read_grid

FIELDS = [
    ("回路号", True),
    ("左标号", True),
    ("右标号", True),
    ("图纸号", False),
    ("线径", False),
    ("颜色", False),
    ("线种", False),
    ("绞合线", False),
    ("供应商零件号", False),
    ("净长度", False),
    ("配置", False),
    ("备注", False),
    ("左孔位", False),
    ("左端子", False),
    ("左防水栓", False),
    ("右孔位", False),
    ("右端子", False),
    ("右防水栓", False),
]


class ColumnMapperDialog(QDialog):
    """允许用户指定工作表（Sheet）、表头行号及核心列映射。"""

    def __init__(self, src_path: str, template: dict, rules: dict,
                 current_sheet: int | str | None = None, parent=None):
        super().__init__(parent)
        self.src_path = src_path
        self.template = template
        self.rules = rules
        self.reader = WireListReader(template, rules)
        self._grid: list[list[str]] = []
        self._combos: dict[str, QComboBox] = {}
        self.setWindowTitle("手动指定 Sheet 与列映射")
        self.resize(640, 560)

        lay = QVBoxLayout(self)
        lay.setSpacing(10)

        hint = QLabel(
            "未能自动定位所有必需字段。请选择包含回路表的 Sheet 与表头行号，并核对字段对应列：",
            self,
        )
        hint.setWordWrap(True)
        lay.addWidget(hint)

        top = QFormLayout()
        self.cmb_sheet = QComboBox(self)
        try:
            names = list_sheet_names(src_path)
        except Exception:
            names = []
        for idx, name in enumerate(names):
            self.cmb_sheet.addItem("%d. %s" % (idx + 1, name), idx)
        if current_sheet is not None:
            for i in range(self.cmb_sheet.count()):
                if self.cmb_sheet.itemData(i) == current_sheet or names[i] == str(current_sheet):
                    self.cmb_sheet.setCurrentIndex(i)
                    break

        row_box = QHBoxLayout()
        self.spn_header = QSpinBox(self)
        self.spn_header.setRange(1, 200)
        self.spn_header.setValue(int(template.get("header_row", 4) or 4))
        btn_refresh = QPushButton("按此行号读取列名", self)
        btn_refresh.clicked.connect(self._reload_header_cols)
        row_box.addWidget(self.spn_header)
        row_box.addWidget(btn_refresh)
        row_box.addStretch(1)

        top.addRow("工作表（Sheet）：", self.cmb_sheet)
        top.addRow("表头所在行（从 1 开始）：", row_box)
        lay.addLayout(top)

        scroll = QScrollArea(self)
        scroll.setWidgetResizable(True)
        body = QWidget(scroll)
        grid = QGridLayout(body)
        grid.setSpacing(8)
        for row_idx, (field, required) in enumerate(FIELDS):
            label = "%s *" % field if required else field
            lbl = QLabel(label, body)
            cmb = QComboBox(body)
            self._combos[field] = cmb
            grid.addWidget(lbl, row_idx, 0)
            grid.addWidget(cmb, row_idx, 1)
        grid.setColumnStretch(1, 1)
        scroll.setWidget(body)
        lay.addWidget(scroll, 1)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel, self
        )
        buttons.button(QDialogButtonBox.StandardButton.Ok).setText("确定并重新转换")
        buttons.button(QDialogButtonBox.StandardButton.Cancel).setText("取消")
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        lay.addWidget(buttons)

        self.cmb_sheet.currentIndexChanged.connect(self._on_sheet_changed)
        self._on_sheet_changed()

    def _on_sheet_changed(self) -> None:
        idx = self.cmb_sheet.currentData()
        if idx is None:
            return
        try:
            engine = str(self.template.get("reader_engine", "openpyxl"))
            self._grid = read_grid(self.src_path, int(idx), engine)
        except Exception:
            self._grid = []
        if self._grid:
            req = self.template.get("required_fields") or ["回路号"]
            pref = max(0, int(self.template.get("header_row", 1)) - 1)
            found = self.reader._find_best_header(self._grid, req, pref, 60)
            if found is not None:
                self.spn_header.setValue(found[0] + 1)
        self._reload_header_cols()

    def _reload_header_cols(self) -> None:
        hr_idx = max(0, self.spn_header.value() - 1)
        header = self._grid[hr_idx] if hr_idx < len(self._grid) else []
        col_map, _ = self.reader._map_columns(header) if header else ({}, {})
        choices: list[tuple[str, int | None]] = [("（不映射）", None)]
        for ci, cell in enumerate(header):
            text = _cell_text(cell).replace("\n", " ").strip()
            tag = text if text else "(空列)"
            choices.append(("第 %d 列：%s" % (ci + 1, tag), ci))

        for field, cmb in self._combos.items():
            cmb.blockSignals(True)
            cmb.clear()
            for label, val in choices:
                cmb.addItem(label, val)
            matched = col_map.get(field)
            if matched is not None:
                for i in range(cmb.count()):
                    if cmb.itemData(i) == matched:
                        cmb.setCurrentIndex(i)
                        break
            cmb.blockSignals(False)

    def get_overrides(self) -> dict:
        col_map: dict[str, int] = {}
        for field, cmb in self._combos.items():
            val = cmb.currentData()
            if isinstance(val, int):
                col_map[field] = val
        return {
            "sheet": self.cmb_sheet.currentData(),
            "header_row": self.spn_header.value(),
            "col_map": col_map,
        }
