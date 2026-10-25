# -*- coding: utf-8 -*-
"""Excel 线表读取：合并单元格填充、表头定位、列名映射、变体列识别。

支持 .xlsx/.xlsm（openpyxl）与 .xls（xlrd，老版回路表）。
不依赖 Microsoft Office / COM。
"""
from __future__ import annotations

import datetime as _dt
import os
from pathlib import Path

from .models import WireRecord
from .rules import is_rl, note_weld_code

NULL = "-"

_OLE2_MAGIC = bytes.fromhex("d0cf11e0a1b11ae1")
_ZIP_MAGIC = b"PK\x03\x04"


def sniff_excel_format(path: str | os.PathLike) -> str:
    """按文件头判断真实格式：ole2(老 xls) / zip(新 xlsx) / html / xml / biff / unknown。"""
    try:
        with open(path, "rb") as f:
            head = f.read(1024)
    except OSError:
        return "unknown"
    if head.startswith(_OLE2_MAGIC):
        return "ole2"
    if head.startswith(_ZIP_MAGIC):
        return "zip"
    low = head.lower()
    if b"<html" in low or b"<table" in low or b"mime-version" in low:
        return "html"
    if b"<?xml" in low or b"<workbook" in low:
        return "xml"
    if head[:2] in (b"\x09\x08", b"\x09\x04", b"\x09\x02"):
        return "biff"
    return "unknown"


_MISNAMED_HINT = (
    "这个文件扩展名是 .xls，但实际内容不是 Excel 97-2003 工作簿，无法按 .xls 解析。\n"
    "常见原因：WPS/系统导出的是 HTML 或 XML 表格。\n"
    "处理办法：用 Excel 或 WPS 打开它，另存为「Excel 工作簿（*.xlsx）」后再导入。")


class ReaderError(Exception):
    """线表读取失败（文件打不开/模板不匹配等）。"""


# ---------------------------------------------------------------- 单元格工具
def _cell_text(v) -> str:
    if v is None:
        return ""
    if isinstance(v, bool):
        return "是" if v else "否"
    if isinstance(v, float):
        if v.is_integer():
            return str(int(v))
        return ("%.10f" % v).rstrip("0").rstrip(".")
    if isinstance(v, int):
        return str(v)
    if isinstance(v, (_dt.datetime, _dt.date)):
        if isinstance(v, _dt.datetime):
            return v.strftime("%Y-%m-%d")
        return v.strftime("%Y-%m-%d")
    return str(v).strip()


def _norm_header(s: str) -> str:
    """表头归一化：去空白/换行/全角空格，用于列名匹配。"""
    s = _cell_text(s)
    for ch in (" ", "\u3000", "\n", "\r", "\t"):
        s = s.replace(ch, "")
    return s


def _norm_alias(s: str) -> str:
    return _norm_header(s).lower()


# ---------------------------------------------------------------- 读网格
def read_grid(path: str | os.PathLike, sheet_index: int = 0,
              engine: str = "openpyxl") -> list[list[str]]:
    """把第一个工作表读成二维字符串网格，并填充合并单元格。

    engine: openpyxl（默认，保留合并单元格信息）| pandas（大文件快速读，合并单元格靠 openpyxl 补）
    """
    p = Path(path)
    if not p.exists():
        raise ReaderError("文件不存在：%s" % p)
    suffix = p.suffix.lower()
    fmt = sniff_excel_format(p)
    if suffix == ".xls":
        if fmt == "zip":  # 实际是新版 xlsx，只是被改了扩展名
            return _read_xlsx(p, sheet_index)
        if fmt in ("html", "xml"):
            raise ReaderError(_MISNAMED_HINT)
        return _read_xls(p, sheet_index)
    if suffix in (".xlsx", ".xlsm"):
        if fmt == "ole2":  # 实际是老版 xls
            return _read_xls(p, sheet_index)
        if engine == "pandas":
            return _read_xlsx_pandas(p, sheet_index)
        return _read_xlsx(p, sheet_index)
    raise ReaderError("不支持的文件类型：%s（只支持 .xls / .xlsx / .xlsm）" % suffix)


def _read_xlsx(p: Path, sheet_index: int) -> list[list[str]]:
    from openpyxl import load_workbook

    try:
        if p.suffix.lower() in (".xlsx", ".xlsm"):
            wb = load_workbook(str(p), data_only=True)
        else:
            # .xls 扩展名但实际是 zip/xlsx：openpyxl 会按扩展名拒绝，改用字节流
            import io

            wb = load_workbook(io.BytesIO(p.read_bytes()), data_only=True)
    except Exception as e:  # 文件被占用/损坏
        raise ReaderError("Excel 打开失败（可能被占用或损坏）：%s\n%s" % (p.name, e)) from e
    if not wb.worksheets:
        raise ReaderError("工作簿里没有工作表：%s" % p.name)
    ws = wb.worksheets[min(sheet_index, len(wb.worksheets) - 1)]
    rows = [[_cell_text(ws.cell(r, c).value) for c in range(1, ws.max_column + 1)]
            for r in range(1, ws.max_row + 1)]
    # 合并单元格：把左上角的值填到整个区域
    for rng in ws.merged_cells.ranges:
        top = _cell_text(ws.cell(rng.min_row, rng.min_col).value)
        for r in range(rng.min_row, rng.max_row + 1):
            for c in range(rng.min_col, rng.max_col + 1):
                if rows[r - 1][c - 1] == "":
                    rows[r - 1][c - 1] = top
    wb.close()
    return rows


def _read_xlsx_pandas(p: Path, sheet_index: int) -> list[list[str]]:
    """pandas 快速读取 .xlsx（合并单元格再用 openpyxl 补齐）。"""
    try:
        import importlib
        pd = importlib.import_module("pandas")  # 动态导入：不打包时 pandas 引擎不可用，但默认 openpyxl 引擎不受影响
    except ImportError as e:
        raise ReaderError("缺少 pandas（pandas 引擎需要）：pip install pandas") from e
    try:
        df = pd.read_excel(str(p), sheet_name=sheet_index, header=None, dtype=str)
    except Exception as e:
        raise ReaderError("pandas 读取失败：%s\n%s" % (p.name, e)) from e
    df = df.fillna("")
    rows = [[_cell_text(v) for v in row] for row in df.values.tolist()]
    try:
        from openpyxl import load_workbook
        wb = load_workbook(str(p), data_only=True)
        ws = wb.worksheets[min(sheet_index, len(wb.worksheets) - 1)]
        for rng in ws.merged_cells.ranges:
            top = _cell_text(ws.cell(rng.min_row, rng.min_col).value)
            for r in range(rng.min_row, min(rng.max_row, len(rows)) + 1):
                for c in range(rng.min_col, min(rng.max_col, len(rows[r - 1])) + 1):
                    if rows[r - 1][c - 1] == "":
                        rows[r - 1][c - 1] = top
        wb.close()
    except Exception:
        pass
    return rows


def _read_xls(p: Path, sheet_index: int) -> list[list[str]]:
    try:
        import xlrd
    except ImportError as e:
        raise ReaderError(
            "缺少 xlrd 库（读 .xls 需要）。请执行：pip install xlrd\n"
            "或把 .xls 另存为 .xlsx 后再导入。") from e
    try:
        book = xlrd.open_workbook(str(p))
    except Exception as e:
        raise ReaderError(
            "无法按 .xls 解析：%s\n%s\n"
            "如果是 WPS/系统导出的文件，请在 Excel/WPS 里另存为 .xlsx 后再导入；"
            "也可能文件被占用或已损坏。" % (p.name, e)) from e
    sh = book.sheet_by_index(min(sheet_index, book.nsheets - 1))
    rows = [[_cell_text(sh.cell_value(r, c)) for c in range(sh.ncols)] for r in range(sh.nrows)]
    for (rlo, rhi, clo, chi) in sh.merged_cells:
        top = _cell_text(sh.cell_value(rlo, clo))
        for r in range(rlo, rhi):
            for c in range(clo, chi):
                if rows[r][c] == "":
                    rows[r][c] = top
    return rows


# ---------------------------------------------------------------- 模板匹配
class WireListReader:
    """按模板解析线表。"""

    def __init__(self, template: dict, rules: dict):
        self.template = template
        self.rules = rules
        self.aliases = {k: [_norm_alias(a) for a in v]
                        for k, v in rules.get("field_aliases", {}).items()}

    # ---- 表头
    def _header_index(self, grid: list[list[str]]) -> int:
        hr = int(self.template.get("header_row", 1)) - 1
        if 0 <= hr < len(grid):
            return hr
        return 0

    def _map_columns(self, header: list[str]) -> tuple[dict[str, int], dict[str, str]]:
        """返回 (标准字段→列下标, 原始表头→列下标)。"""
        norm = [_norm_header(h) for h in header]
        raw = {_norm_header(h): i for i, h in enumerate(norm) if h}
        col: dict[str, int] = {}
        for field, aliases in self.aliases.items():
            for a in aliases:
                if a in raw:
                    col[field] = raw[a]
                    break
        return col, raw

    def _variant_cols(self, header: list[str]) -> tuple[list[str], list[int]]:
        v = self.template.get("variants") or {}
        start = int(v.get("start_col", 1)) - 1
        count = int(v.get("count", 0))
        names: list[str] = []
        idxs: list[int] = []
        for k in range(count):
            i = start + k
            if i >= len(header):
                break
            name = _norm_header(header[i]) or ("变体%d" % (k + 1))
            names.append(name)
            idxs.append(i)
        return names, idxs

    # ---- 元信息
    def _extract_meta(self, grid: list[list[str]], header_idx: int) -> dict[str, str]:
        meta: dict[str, str] = {}
        rules = self.template.get("meta_rules") or []
        for r in range(0, max(0, header_idx)):
            row = grid[r] if r < len(grid) else []
            for c, text in enumerate(row):
                t = _cell_text(text)
                if not t:
                    continue
                for rule in rules:
                    prefix = str(rule.get("label_prefix", ""))
                    if not prefix:
                        continue
                    field = rule.get("field", prefix)
                    mode = rule.get("value", "right")
                    if mode == "same_cell_after_colon":
                        # 单元格可能是多行文本，如 "编号：\n版本：H"
                        for line in str(t).replace("\r", "\n").split("\n"):
                            line = line.strip()
                            if not line.startswith(prefix):
                                continue
                            for sep in ("：", ":"):
                                if sep in line:
                                    meta[field] = line.split(sep)[-1].strip()
                                    break
                            break
                    elif t.startswith(prefix):
                        val = _cell_text(row[c + 1]) if c + 1 < len(row) else ""
                        if val:
                            meta[field] = val
        return meta

    # ---- 主入口
    def read(self, path: str | os.PathLike) -> tuple[dict[str, str], list[str], list[WireRecord]]:
        grid = read_grid(path, int(self.template.get("sheet_index", 0)),
                         str(self.template.get("reader_engine", "openpyxl")))
        if not grid:
            raise ReaderError("线表内容为空：%s" % path)
        header_idx = self._header_index(grid)
        header = grid[header_idx]
        col, _raw = self._map_columns(header)
        required = self.template.get("required_fields") or ["回路号"]
        missing = [f for f in required if f not in col]
        if missing:
            # 尝试在表头附近 5 行内自动找表头（表头行配置不准时）
            found = self._autodetect_header(grid, header_idx, missing)
            if found is None:
                raise ReaderError(
                    "模板与线表不匹配：找不到列 %s。\n"
                    "请检查模板 header_row（当前=%s）和列名映射。"
                    % ("、".join(missing), self.template.get("header_row")))
            header_idx, header, col, _raw = found
        variants, variant_idx = self._variant_cols(header)
        if not variants:
            raise ReaderError("模板没有配置变体列（variants.start_col/count）")

        meta = self._extract_meta(grid, header_idx)
        # 图纸号兜底：从数据列取
        if not meta.get("图纸号") and "图纸号" in col:
            for r in range(header_idx + 1, len(grid)):
                v = _cell_text(grid[r][col["图纸号"]]) if col["图纸号"] < len(grid[r]) else ""
                if v:
                    meta["图纸号"] = v
                    break

        data_start = int(self.template.get("data_start_row", 0)) - 1
        start = data_start if data_start > header_idx else header_idx + 1
        mark = str((self.template.get("variants") or {}).get("mark_value", "X")).upper()
        config_col = self._config_column(col, header)

        records: list[WireRecord] = []
        for r in range(start, len(grid)):
            row = grid[r]
            fields: dict[str, str] = {}
            for field, ci in col.items():
                fields[field] = _cell_text(row[ci]) if ci < len(row) else ""
            # 跳过空行 / 重复表头行
            if not any(v not in ("", NULL) for v in fields.values()):
                continue
            if fields.get("回路号") and _norm_header(fields.get("回路号", "")) in self.aliases.get("回路号", []):
                continue
            pattern = "".join("1" if (_cell_text(row[i]).upper() == mark if i < len(row) else False)
                              else "0" for i in variant_idx)
            has_left = is_rl(fields.get("左孔位"), self.rules)
            has_right = is_rl(fields.get("右孔位"), self.rules)
            rec = WireRecord(
                fields=fields,
                src_row=r + 1,
                variants=variants,
                pattern=pattern,
                left_weld=has_left,
                right_weld=has_right,
            )
            fields["_cfg"] = _cell_text(row[config_col]) if config_col is not None else ""
            # 焊点只写在备注里
            if not (has_left or has_right):
                code = note_weld_code(fields.get("备注", ""), self.rules)
                if code:
                    fields["_note_weld"] = code
            records.append(rec)
        if not records:
            raise ReaderError("线表里没有解析到任何数据行（检查 header_row / data_start_row）")
        return meta, variants, records

    def _config_column(self, col: dict[str, int], header: list[str]) -> int | None:
        name = self.template.get("config_column") or "配置"
        for field, aliases in self.aliases.items():
            if field == name:
                return col.get(field)
        norm = {_norm_header(h): i for i, h in enumerate(header)}
        for k in (name, "配置", "配置号"):
            if _norm_header(k) in norm:
                return norm[_norm_header(k)]
        return None

    def _autodetect_header(self, grid: list[list[str]], header_idx: int, missing: list[str]):
        """表头行配置不准时，在附近 10 行里找匹配度最高的一行。"""
        best = None
        for r in range(max(0, header_idx - 5), min(len(grid), header_idx + 10)):
            col, raw = self._map_columns(grid[r])
            score = sum(1 for f in missing if f in col)
            if score == len(missing):
                best = (r, grid[r], col, raw)
                break
        return best
