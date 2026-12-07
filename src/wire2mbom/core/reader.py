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


import re as _re


def _norm_header(s: str) -> str:
    """表头归一化：去空白/换行/全角空格，用于列名匹配。"""
    s = _cell_text(s)
    for ch in (" ", "\u3000", "\n", "\r", "\t"):
        s = s.replace(ch, "")
    return s


def _norm_alias(s: str) -> str:
    return _norm_header(s).lower()


_PARENS_RE = _re.compile(r"[(\（\[【][^)\）\]】]*[)\）\]】]")
_PUNCT_RE = _re.compile(r"[\s\-_.:：,，;；*#`'\"/\\]+")


def _norm_loose(s: str) -> str:
    """宽松归一化：去括号单位与常见标点，²->2，用于异构表头兜底匹配。"""
    t = _cell_text(s).replace("²", "2").replace("³", "3")
    t = _PARENS_RE.sub("", t)
    t = _PUNCT_RE.sub("", t)
    return t.lower()


def _header_segments(cell: str) -> list[str]:
    """拆分双语/换行复合表头，例如 'Circuit/回路号' 或 '线径(mm²)\\nGauge'。"""
    raw = _cell_text(cell).strip()
    if not raw:
        return []
    parts = [raw]
    for sep in ("/", "|", "\n", "\\"):
        if sep in raw:
            parts.extend(p.strip() for p in raw.split(sep) if p.strip())
    return list(dict.fromkeys(parts))


def _read_preview_grids(path: str | os.PathLike, max_rows: int = 260) -> list[tuple[str, list[list[str]]]]:
    """单次打开工作簿并仅预读每个 Sheet 前 max_rows 行，用于极速自动选表。"""
    p = Path(path)
    if not p.exists():
        raise ReaderError("文件不存在：%s" % p)
    suffix = p.suffix.lower()
    fmt = sniff_excel_format(p)
    if fmt in ("html", "xml") and suffix in (".xls", ".xlsx", ".xlsm"):
        raise ReaderError(_MISNAMED_HINT)
    use_xls = (fmt == "ole2") or (suffix == ".xls" and fmt != "zip")
    out: list[tuple[str, list[list[str]]]] = []
    if use_xls:
        import xlrd
        wb = xlrd.open_workbook(str(p), on_demand=True)
        try:
            for idx, name in enumerate(wb.sheet_names()):
                sh = wb.sheet_by_index(idx)
                rows: list[list[str]] = []
                for r in range(min(sh.nrows, max_rows)):
                    rows.append([_cell_text(sh.cell_value(r, c)) for c in range(sh.ncols)])
                out.append((name, rows))
                wb.unload_sheet(idx)
        finally:
            wb.release_resources()
        return out

    from openpyxl import load_workbook
    wb = load_workbook(p, read_only=True, data_only=True)
    try:
        for ws in wb.worksheets:
            rows = []
            for ri, row in enumerate(ws.iter_rows(values_only=True)):
                if ri >= max_rows:
                    break
                rows.append([_cell_text(v) for v in row])
            out.append((ws.title, rows))
        return out
    finally:
        wb.close()


def list_sheet_names(path: str | os.PathLike) -> list[str]:
    """快速读取 Excel 工作簿的所有 Sheet 名称，兼容真实格式嗅探。"""
    p = Path(path)
    if not p.exists():
        raise ReaderError("文件不存在：%s" % p)
    suffix = p.suffix.lower()
    fmt = sniff_excel_format(p)
    if fmt in ("html", "xml") and suffix in (".xls", ".xlsx", ".xlsm"):
        raise ReaderError(_MISNAMED_HINT)
    use_xls = (fmt == "ole2") or (suffix == ".xls" and fmt != "zip")
    if use_xls:
        import xlrd
        wb = xlrd.open_workbook(str(p), on_demand=True)
        try:
            return list(wb.sheet_names())
        finally:
            wb.release_resources()
    from openpyxl import load_workbook
    wb = load_workbook(p, read_only=True, data_only=True)
    try:
        return list(wb.sheetnames)
    finally:
        wb.close()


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
    """按模板解析线表；支持自适应多 Sheet 挑选、动态表头/变体列探测与列覆盖。"""

    def __init__(self, template: dict, rules: dict):
        self.template = template
        self.rules = rules
        self.aliases = {k: [_norm_alias(a) for a in v]
                        for k, v in rules.get("field_aliases", {}).items()}
        self.loose_aliases = {k: list(dict.fromkeys(_norm_loose(a) for a in v if _norm_loose(a)))
                              for k, v in rules.get("field_aliases", {}).items()}
        self.last_sheets: list[dict] = []
        self.last_header_row: int = 0
        self.last_col_map: dict[str, int] = {}
        self.last_variants: list[str] = []

    # ---- 表头
    def _header_index(self, grid: list[list[str]]) -> int:
        hr = int(self.template.get("header_row", 1)) - 1
        if 0 <= hr < len(grid):
            return hr
        return 0

    def _map_columns(self, header: list[str],
                     col_overrides: dict[str, int] | None = None) -> tuple[dict[str, int], dict[str, int]]:
        """返回 (标准字段→列下标, 归一化表头→列下标)。"""
        norm = [_norm_alias(h) for h in header]
        raw = {h: i for i, h in enumerate(norm) if h}
        col: dict[str, int] = {}
        used_idx: set[int] = set()

        # 0. 用户显式覆盖优先
        if col_overrides:
            for field, idx in col_overrides.items():
                if isinstance(idx, int) and 0 <= idx < len(header):
                    col[field] = idx
                    used_idx.add(idx)

        # 1. 精确别名匹配
        for field, aliases in self.aliases.items():
            if field in col:
                continue
            for a in aliases:
                idx = raw.get(a)
                if idx is not None and idx not in used_idx:
                    col[field] = idx
                    used_idx.add(idx)
                    break

        # 2. 宽松/去括号单位/双语斜杠拆分兜底匹配
        for field, l_aliases in self.loose_aliases.items():
            if field in col:
                continue
            exact_als = self.aliases.get(field, [])
            for idx, cell in enumerate(header):
                if idx in used_idx:
                    continue
                segs = _header_segments(cell)
                if not segs:
                    continue
                if any(_norm_alias(seg) in exact_als or _norm_loose(seg) in l_aliases for seg in segs):
                    col[field] = idx
                    used_idx.add(idx)
                    break

        return col, raw

    def _allowed_marks(self) -> set[str]:
        v = self.template.get("variants") or {}
        if v.get("mark_values"):
            return {str(m).strip().upper() for m in v["mark_values"] if str(m).strip()}
        mv = str(v.get("mark_value", "X")).strip().upper()
        return {mv} if mv else {"X"}

    def _looks_like_variant_col(self, col_idx: int, header_name: str,
                                grid: list[list[str]], data_start: int,
                                allowed_marks: set[str]) -> tuple[bool, bool]:
        """判断未映射列是否为变体装配列，返回 (是否候选变体, 是否出现正选标记)。"""
        hn = _norm_loose(header_name)
        if not hn:
            return False, False
        non_var = {"序号", "行号", "no", "index", "version", "版本", "版次",
                   "状态", "变更", "变更前", "变更后", "变更内容", "差异",
                   "差异备注", "数据来源", "颜色名", "颜色名称", "说明", "remark"}
        if hn in non_var or hn.startswith("变更") or hn.startswith("差异"):
            return False, False

        neutral = {"", "-", "0", "N", "NO", "否", "FALSE"}
        non_empty = 0
        pos_marks = 0
        valid_marks = 0
        sample_end = min(len(grid), data_start + 300)
        h_norm = _norm_header(header_name)
        for r in range(data_start, sample_end):
            row = grid[r]
            val = _cell_text(row[col_idx]) if col_idx < len(row) else ""
            if not val or val == NULL:
                continue
            up = val.upper()
            if up in allowed_marks:
                non_empty += 1
                pos_marks += 1
                valid_marks += 1
            elif _norm_header(val) == h_norm:
                # 跳过分页重复表头单元
                continue
            else:
                non_empty += 1
                if up in neutral:
                    valid_marks += 1

        if non_empty == 0:
            return True, False
        return (pos_marks > 0 and (valid_marks / non_empty) >= 0.8), (pos_marks > 0)

    def _variant_cols(self, header: list[str],
                      grid: list[list[str]] | None = None,
                      header_idx: int = 0,
                      col_map: dict[str, int] | None = None) -> tuple[list[str], list[int]]:
        v = self.template.get("variants") or {}
        mapped_idx = set((col_map or {}).values())
        auto = bool(v.get("auto_detect")) or "start_col" not in v or "count" not in v

        # 固定配置模式优先尝试（保持 F57A 等固定模板 100% 兼容）
        if not auto:
            start = int(v.get("start_col", 1)) - 1
            count = int(v.get("count", 0))
            cols = list(range(start, min(start + count, len(header))))
            if count > 0 and len(cols) > 0 and not any(i in mapped_idx for i in cols):
                names = [_norm_header(header[i]) or ("变体%d" % (k + 1)) for k, i in enumerate(cols)]
                return names, cols

        if grid is None:
            return [], []
        allowed = self._allowed_marks()
        data_start = header_idx + 1
        anchor = 0
        if col_map:
            anchor = (col_map["配置"] + 1) if "配置" in col_map else (max(col_map.values()) + 1)

        marked_cols: list[tuple[int, str]] = []
        blank_candidates: dict[int, str] = {}
        for idx in range(len(header)):
            if idx in mapped_idx:
                continue
            hname = _norm_header(header[idx])
            if not hname:
                continue
            is_var, has_mark = self._looks_like_variant_col(idx, hname, grid, data_start, allowed)
            if not is_var:
                continue
            if has_mark:
                marked_cols.append((idx, hname))
            elif idx >= anchor:
                blank_candidates[idx] = hname

        if not marked_cols:
            return [], []

        chosen_idx = {idx for idx, _ in marked_cols}
        min_m, max_m = min(chosen_idx), max(chosen_idx)
        for idx in sorted(blank_candidates):
            if min_m <= idx <= max_m:
                chosen_idx.add(idx)
        cur = max_m + 1
        while cur in blank_candidates:
            chosen_idx.add(cur)
            cur += 1

        final_cols = sorted(chosen_idx)
        return [_norm_header(header[i]) for i in final_cols], final_cols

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
                    if field in meta and meta[field]:
                        continue
                    mode = rule.get("value", "right")
                    if mode == "same_cell_after_colon":
                        # 单元格可能是多行文本，如 "编号：\n版本：H"
                        for line in str(t).replace("\r", "\n").split("\n"):
                            line = line.strip()
                            if not line.startswith(prefix):
                                continue
                            for sep in ("：", ":"):
                                if sep in line:
                                    val = line.split(sep)[-1].strip()
                                    if val:
                                        meta[field] = val
                                    break
                            break
                    elif t.startswith(prefix):
                        # 兼容同一格内 "车型：F57a" 或合并格右移取首个非空值
                        inline_val = ""
                        for sep in ("：", ":"):
                            if sep in t:
                                inline_val = t.split(sep, 1)[1].strip()
                                break
                        if inline_val:
                            meta[field] = inline_val
                            continue
                        for nc in range(c + 1, min(len(row), c + 6)):
                            val = _cell_text(row[nc])
                            if val:
                                if not (val.endswith("：") or val.endswith(":")):
                                    meta[field] = val
                                break
        return meta

    def _score_header_row(self, grid: list[list[str]], r: int,
                          required: list[str],
                          col_overrides: dict[str, int] | None = None):
        row = grid[r]
        if sum(1 for c in row if _cell_text(c)) < 2:
            return None
        col, raw = self._map_columns(row, col_overrides=col_overrides)
        if not col:
            return None
        req_hits = sum(1 for f in required if f in col)
        norm_cells = {_norm_loose(c) for c in row if _cell_text(c)}
        is_diff = bool(norm_cells & {"变更前", "变更后", "差异备注", "数据来源", "变更内容"})
        return req_hits, len(col), is_diff, col, raw

    def _count_data_rows(self, grid: list[list[str]], header_idx: int,
                         col_map: dict[str, int]) -> int:
        c_circ = col_map.get("回路号")
        count = 0
        for r in range(header_idx + 1, min(len(grid), header_idx + 200)):
            row = grid[r]
            if sum(1 for c in row if _cell_text(c) not in ("", NULL)) < 2:
                continue
            if c_circ is not None and c_circ < len(row):
                cv = _cell_text(row[c_circ])
                if not cv or cv == NULL:
                    continue
            count += 1
        return count

    def _find_best_header(self, grid: list[list[str]], required: list[str],
                          preferred_idx: int, max_scan: int,
                          col_overrides: dict[str, int] | None = None,
                          header_row_override: int | None = None):
        if header_row_override is not None and 0 <= header_row_override < len(grid):
            col, raw = self._map_columns(grid[header_row_override], col_overrides=col_overrides)
            return header_row_override, grid[header_row_override], col, raw

        if not self.template.get("auto_detect") and 0 <= preferred_idx < len(grid):
            col, raw = self._map_columns(grid[preferred_idx], col_overrides=col_overrides)
            if all(f in col for f in required):
                return preferred_idx, grid[preferred_idx], col, raw

        best = None
        best_key = (-1, -1, -1, -1, -999999)
        for r in range(min(len(grid), max_scan)):
            scored = self._score_header_row(grid, r, required, col_overrides=col_overrides)
            if scored is None:
                continue
            req_hits, total_hits, is_diff, col, raw = scored
            if total_hits < 2 and req_hits == 0:
                continue
            data_rows = self._count_data_rows(grid, r, col)
            key = (
                1 if req_hits == len(required) else 0,
                req_hits,
                total_hits,
                1 if data_rows > 0 else 0,
                -r,
            )
            if key > best_key:
                best_key = key
                best = (r, grid[r], col, raw)
        return best

    def inspect_sheets(self, path: str | os.PathLike,
                       col_overrides: dict[str, int] | None = None) -> list[dict]:
        """扫描工作簿所有 Sheet，返回各自表头识别与数据量评分，供自动选表与 UI 下拉展示。"""
        required = self.template.get("required_fields") or ["回路号"]
        preferred_idx = max(0, int(self.template.get("header_row", 1)) - 1)
        max_scan = int(self.template.get("max_header_scan", 60))
        previews = _read_preview_grids(path, max_rows=max_scan + 200)
        results: list[dict] = []
        aux_names = ("变更", "差异", "删除", "目录", "封面", "说明", "版本", "记录")

        for idx, (sname, grid) in enumerate(previews):
            if not grid:
                results.append({
                    "index": idx, "name": sname, "score": (0,),
                    "req_hits": 0, "req_total": len(required),
                    "total_hits": 0, "data_rows": 0, "header_row": None,
                })
                continue
            best = self._find_best_header(
                grid, required, preferred_idx, max_scan, col_overrides=col_overrides
            )
            if best is None:
                results.append({
                    "index": idx, "name": sname, "score": (0,),
                    "req_hits": 0, "req_total": len(required),
                    "total_hits": 0, "data_rows": 0, "header_row": None,
                })
                continue
            h_idx, h_row, col, raw = best
            req_hits = sum(1 for f in required if f in col)
            data_rows = self._count_data_rows(grid, h_idx, col)
            norm_cells = {_norm_loose(c) for c in h_row if _cell_text(c)}
            is_diff = bool(norm_cells & {"变更前", "变更后", "差异备注", "数据来源", "变更内容"})
            is_aux_name = any(w in sname for w in aux_names)
            score = (
                1 if (req_hits == len(required) and data_rows > 0 and not is_diff) else 0,
                0 if (is_diff or is_aux_name) else 1,
                req_hits,
                len(col),
                min(data_rows, 200),
                -idx,
            )
            results.append({
                "index": idx,
                "name": sname,
                "header_row": h_idx + 1,
                "req_hits": req_hits,
                "req_total": len(required),
                "total_hits": len(col),
                "data_rows": data_rows,
                "is_diff": is_diff,
                "col_map": col,
                "header_cells": [_cell_text(c) for c in h_row],
                "score": score,
            })
        return results

    def _resolve_sheet(self, path: str | os.PathLike, engine: str,
                       sheet: int | str | None,
                       col_overrides: dict[str, int] | None = None) -> tuple[int, str, list[list[str]]]:
        names = list_sheet_names(path)
        if not names:
            raise ReaderError("线表工作簿没有任何 Sheet：%s" % path)

        if sheet is None:
            tpl_sheet = self.template.get("sheet_index")
            if isinstance(tpl_sheet, int):
                sheet = tpl_sheet
            elif isinstance(tpl_sheet, str) and tpl_sheet.strip().lower() not in ("", "auto"):
                sheet = tpl_sheet
            elif len(names) == 1:
                sheet = 0

        if sheet is not None:
            if isinstance(sheet, int):
                if sheet < 0 or sheet >= len(names):
                    raise ReaderError("Sheet 索引超出范围：%s（共 %d 个）" % (sheet, len(names)))
                self.last_sheets = [{"index": i, "name": n} for i, n in enumerate(names)]
                return sheet, names[sheet], read_grid(path, sheet, engine)
            sname = str(sheet).strip()
            for i, n in enumerate(names):
                if n.strip() == sname or n == sname:
                    self.last_sheets = [{"index": k, "name": v} for k, v in enumerate(names)]
                    return i, n, read_grid(path, i, engine)
            if sname.isdigit():
                idx = int(sname)
                if 0 <= idx < len(names):
                    self.last_sheets = [{"index": k, "name": v} for k, v in enumerate(names)]
                    return idx, names[idx], read_grid(path, idx, engine)
            raise ReaderError("找不到指定的 Sheet：%s（可选：%s）" % (sheet, "、".join(names)))

        infos = self.inspect_sheets(path, col_overrides=col_overrides)
        self.last_sheets = infos
        best_info = max(infos, key=lambda x: x["score"])
        chosen = int(best_info["index"])
        return chosen, names[chosen], read_grid(path, chosen, engine)

    # ---- 主入口
    def read(self, path: str | os.PathLike,
             sheet: int | str | None = None,
             overrides: dict | None = None) -> tuple[dict[str, str], list[str], list[WireRecord]]:
        engine = str(self.template.get("reader_engine", "openpyxl"))
        ov = overrides or {}
        col_overrides = ov.get("col_map") or self.template.get("col_overrides")
        header_row_ov = ov.get("header_row")
        sheet_arg = sheet if sheet is not None else ov.get("sheet")

        sheet_idx, sheet_name, grid = self._resolve_sheet(
            path, engine, sheet_arg, col_overrides=col_overrides
        )
        if not grid:
            raise ReaderError("线表内容为空：%s（Sheet：%s）" % (path, sheet_name))

        header_idx = self._header_index(grid)
        required = self.template.get("required_fields") or ["回路号"]
        max_scan = int(self.template.get("max_header_scan", 60))
        found = self._find_best_header(
            grid, required, header_idx, max_scan,
            col_overrides=col_overrides,
            header_row_override=(int(header_row_ov) - 1 if header_row_ov else None),
        )
        if found is None:
            raise ReaderError(
                "模板与线表不匹配：Sheet「%s」前 %d 行找不到有效表头（文件：%s）"
                % (sheet_name, max_scan, path)
            )
        header_idx, header, col, _raw = found
        self.last_header_row = header_idx + 1
        self.last_col_map = dict(col)

        missing = [f for f in required if f not in col]
        if missing:
            raise ReaderError(
                "模板与线表不匹配：Sheet「%s」第 %d 行找不到列 %s。\n"
                "已识别列：%s"
                % (sheet_name, header_idx + 1, "、".join(missing),
                   "、".join(col.keys()) or "无")
            )

        if ov.get("variant_cols"):
            variant_idx = [int(i) for i in ov["variant_cols"] if 0 <= int(i) < len(header)]
            variants = [_norm_header(header[i]) or ("变体%d" % (k + 1)) for k, i in enumerate(variant_idx)]
        else:
            variants, variant_idx = self._variant_cols(header, grid, header_idx, col)
        self.last_variants = list(variants)

        v_cfg = self.template.get("variants") or {}
        if not variants and v_cfg.get("require_variants"):
            raise ReaderError("模板没有配置变体列（variants.start_col/count）")

        meta = self._extract_meta(grid, header_idx)
        meta["_sheet_index"] = str(sheet_idx)
        meta["_sheet_name"] = sheet_name
        meta["_header_row"] = str(header_idx + 1)
        # 图纸号兜底：从数据列取
        if not meta.get("图纸号") and "图纸号" in col:
            for r in range(header_idx + 1, len(grid)):
                v = _cell_text(grid[r][col["图纸号"]]) if col["图纸号"] < len(grid[r]) else ""
                if v:
                    meta["图纸号"] = v
                    break

        data_start = int(self.template.get("data_start_row", 0)) - 1
        if self.template.get("auto_detect") or header_row_ov or header_idx != self._header_index(grid):
            start = header_idx + 1
        else:
            start = data_start if data_start > header_idx else header_idx + 1
        allowed_marks = self._allowed_marks()
        config_col = self._config_column(col, header)

        records: list[WireRecord] = []
        hdr_circ_norm = _norm_alias(header[col["回路号"]]) if "回路号" in col else ""
        for r in range(start, len(grid)):
            row = grid[r]
            fields: dict[str, str] = {}
            for field, ci in col.items():
                fields[field] = _cell_text(row[ci]) if ci < len(row) else ""
            # 跳过空行 / 重复表头行 / 合计行
            if not any(v not in ("", NULL) for v in fields.values()):
                continue
            circ_norm = _norm_alias(fields.get("回路号", ""))
            if circ_norm and (circ_norm == hdr_circ_norm or circ_norm in self.aliases.get("回路号", [])):
                continue
            if fields.get("回路号") in ("合计", "总计") and not fields.get("左标号") and not fields.get("右标号"):
                continue
            pattern = "".join(
                "1" if (i < len(row) and _cell_text(row[i]).upper() in allowed_marks) else "0"
                for i in variant_idx
            )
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
            fields["_cfg"] = _cell_text(row[config_col]) if (config_col is not None and config_col < len(row)) else ""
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
        """表头行配置不准时，在工作表前部自动扫描匹配度最高的一行。"""
        max_scan = int(self.template.get("max_header_scan", 60))
        required = list(dict.fromkeys((self.template.get("required_fields") or ["回路号"]) + list(missing)))
        for r in range(min(len(grid), max(max_scan, header_idx + 10))):
            col, raw = self._map_columns(grid[r])
            if all(f in col for f in required):
                return r, grid[r], col, raw
        return None
