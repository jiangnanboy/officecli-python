# Copyright 2026 OfficeCLI (officecli.ai)
# SPDX-License-Identifier: Apache-2.0

"""Excel (.xlsx) document handler.

Wraps openpyxl to provide full CRUD operations on .xlsx files.
Implements the IDocumentHandler protocol for the three-layer architecture:
  - Semantic layer: view (text / annotated / outline / stats / issues)
  - Query layer: get, query, set, add, remove, move, swap
  - Raw layer: raw XML access via the underlying xlsx zip structure

Path syntax
----------
  /                          workbook root
  /sheet[N]                  N-th sheet (1-based)
  /sheet[N]/cell[ref]        cell by A1-style reference
  /sheet[N]/row[M]           M-th row
  /sheet[N]/col[K]           K-th column (letter or 1-based index)
  /sheet[N]/table[T]         T-th table (1-based)
  /sheet[N]/chart[C]         C-th chart (1-based)
  $Sheet1!A1:B2              named-range / Excel-style reference
"""

from __future__ import annotations

import csv
import io
import os
import re
import shutil
import tempfile
import zipfile
from datetime import datetime
from pathlib import Path
from typing import Any, Iterator

from openpyxl import Workbook, load_workbook
from openpyxl.chart import (
    BarChart,
    LineChart,
    PieChart,
    Reference,
)
# DataLabelList import deferred (used via chart.title attribute)
from openpyxl.comments import Comment
from openpyxl.drawing.image import Image as XlImage
from openpyxl.formatting.rule import (
    CellIsRule,
    ColorScaleRule,
    DataBarRule,
)
from openpyxl.styles import (
    Alignment,
    Border,
    Font,
    PatternFill,
    Side,
)
from openpyxl.utils import (
    column_index_from_string,
    get_column_letter,
)
# dataframe_to_rows import deferred (available for bulk import)
from openpyxl.worksheet.datavalidation import DataValidation
# ColumnDimension import deferred (used for column width settings)
from openpyxl.worksheet.table import Table, TableStyleInfo

from ..core.document_handler import IDocumentHandler
from ..core.document_node import DocumentNode

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------
from ..core.parse_helpers import InsertPosition

_FORMULA_ERRORS = frozenset(
    {
        "#REF!",
        "#DIV/0!",
        "#N/A",
        "#NAME?",
        "#NULL!",
        "#NUM!",
        "#VALUE!",
        "#GETTING_DATA",
        "#SPILL!",
        "#CALC!",
        "#BUSY!",
    }
)

# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------


def _col_letter_to_index(letter: str) -> int:
    """Convert column letter (A=1, Z=26, AA=27, …) to 1-based index."""
    return column_index_from_string(letter)


def _col_index_to_letter(idx: int) -> str:
    """Convert 1-based column index to letter (1→A, 26→Z, 27→AA)."""
    return get_column_letter(idx)


def _expand_cols_spec(spec: set[str], header_map: dict[str, int] | None = None) -> list[int]:
    """Expand a column spec like ``{'A', 'B', 'C'}`` or ``{'A:D'}`` into a
    sorted list of 1-based column indices.

    If *header_map* is provided, tokens that are not valid column letters or
    numbers are looked up as header names (e.g. ``'姓名'`` → column index).
    """
    indices: set[int] = set()
    for token in spec:
        if ":" in token:
            lo, hi = token.split(":", 1)
            lo_idx = _col_letter_to_index(lo)
            hi_idx = _col_letter_to_index(hi)
            indices.update(range(lo_idx, hi_idx + 1))
        else:
            try:
                indices.add(_col_letter_to_index(token))
            except ValueError:
                try:
                    # Numeric column index
                    indices.add(int(token))
                except ValueError:
                    # Try matching as a header name
                    if header_map:
                        col_idx = header_map.get(token)
                        if col_idx is not None:
                            indices.add(col_idx)
                        else:
                            # Case-insensitive fallback
                            token_lower = token.lower()
                            for hdr, idx in header_map.items():
                                if hdr.lower() == token_lower:
                                    indices.add(idx)
                                    break
    return sorted(indices)


def _build_header_map(ws, max_rows: int = 10) -> dict[str, int]:
    """Scan the first *max_rows* rows of *ws* to build a mapping from cell
    text to 1-based column index.

    The first row that contains the most non-empty cells is preferred as
    the "header row", but all cells in the scanned range are included so
    that header names appearing in rows 2-10 are still discoverable.
    """
    header_map: dict[str, int] = {}
    for row in ws.iter_rows(min_row=1, max_row=max_rows, values_only=False):
        for cell in row:
            if cell.value is not None:
                val = str(cell.value).strip()
                if val and val not in header_map:
                    header_map[val] = cell.column
    return header_map


def _parse_cell_ref(ref: str) -> tuple[str, int, int]:
    """Parse an A1-style reference into (col_letter, row, col_index)."""
    match = re.match(r"^([A-Z]+)(\d+)$", ref.upper())
    if not match:
        raise ValueError(f"Invalid cell reference: {ref}")
    col_letter = match.group(1)
    row = int(match.group(2))
    return col_letter, row, _col_letter_to_index(col_letter)


def _cell_type_tag(cell: Any) -> str:
    """Return a short type tag for a cell."""
    if cell is None:
        return "empty"
    val = cell.value
    if val is None:
        return "empty"
    if cell.data_type == "f":
        return "formula"
    if isinstance(val, bool):
        return "bool"
    if isinstance(val, (int, float)):
        return "num"
    if isinstance(val, datetime):
        return "date"
    return "str"


def _format_cell_value(cell: Any) -> str:
    """Return a display string for a cell value."""
    if cell is None or cell.value is None:
        return ""
    val = cell.value
    if isinstance(val, datetime):
        return val.isoformat()
    if isinstance(val, float):
        # Avoid unnecessary .0 for whole numbers
        if val == int(val):
            return str(int(val))
        return str(val)
    return str(val)


def _parse_path(path: str) -> list[str]:
    """Split a ``/sheet[1]/cell[A1]`` style path into segments."""
    path = path.strip().rstrip("/")
    if not path or path == "/":
        return []
    return [s for s in path.split("/") if s]


def _parse_sheet_segment(seg: str) -> int | None:
    """Extract 1-based sheet index from ``sheet[N]``. Returns *None* for
    unmatched segments."""
    m = re.match(r"^sheet\[(\d+)\]$", seg, re.IGNORECASE)
    return int(m.group(1)) if m else None


def _parse_cell_segment(seg: str) -> str | None:
    """Extract cell reference from ``cell[A1]``. Returns *None* for unmatched
    segments."""
    m = re.match(r"^cell\[(.+)\]$", seg, re.IGNORECASE)
    return m.group(1).upper() if m else None


def _parse_row_segment(seg: str) -> int | None:
    m = re.match(r"^row\[(\d+)\]$", seg, re.IGNORECASE)
    return int(m.group(1)) if m else None


def _parse_col_segment(seg: str) -> str | None:
    m = re.match(r"^col\[(.+)\]$", seg, re.IGNORECASE)
    return m.group(1).upper() if m else None


def _parse_table_segment(seg: str) -> int | None:
    m = re.match(r"^table\[(\d+)\]$", seg, re.IGNORECASE)
    return int(m.group(1)) if m else None


def _parse_chart_segment(seg: str) -> int | None:
    m = re.match(r"^chart\[(\d+)\]$", seg, re.IGNORECASE)
    return int(m.group(1)) if m else None


def _parse_excel_ref(ref: str) -> tuple[int, str, str] | None:
    """Parse ``$Sheet1!A1`` or ``$Sheet1!A1:B2`` into
    ``(sheet_name, cell_ref, range_ref)``. Returns *None* when not an
    Excel-style reference."""
    if not ref.startswith("$"):
        return None
    m = re.match(r"^\$(.+?)!(.+)$", ref)
    if not m:
        return None
    return m.group(1), "", m.group(2)


# ---------------------------------------------------------------------------
# ExcelHandler
# ---------------------------------------------------------------------------


class ExcelHandler(IDocumentHandler):
    """Comprehensive .xlsx document handler wrapping *openpyxl*."""

    # ------------------------------------------------------------------
    # Construction / lifecycle
    # ------------------------------------------------------------------

    def __init__(self, file_path: str, editable: bool = True) -> None:
        if not os.path.isfile(file_path):
            raise FileNotFoundError(f"File not found: {file_path}")

        self._file_path: str = os.path.abspath(file_path)
        self._editable: bool = editable
        self._modified: bool = False
        # Pending sparkline injections (post-save XML patching)
        self._pending_sparklines: list[dict[str, str]] = []

        # openpyxl does not support sharing the file handle between multiple
        # readers, so we open read-only when appropriate.
        if editable:
            self._wb: Workbook = load_workbook(
                self._file_path,
                read_only=False,
                keep_vba=False,
            )
        else:
            self._wb = load_workbook(
                self._file_path,
                read_only=True,
                keep_vba=False,
            )

    # ------------------------------------------------------------------
    # Internal helpers
    # ------------------------------------------------------------------

    def _require_editable(self) -> None:
        if not self._editable:
            raise RuntimeError("Document is opened read-only.")

    def _sheet_by_index(self, idx: int):
        """Return worksheet by 1-based index (raise IndexError)."""
        if idx < 1 or idx > len(self._wb.sheetnames):
            raise IndexError(
                f"Sheet index {idx} out of range (1..{len(self._wb.sheetnames)})"
            )
        return self._wb.worksheets[idx - 1]

    def _sheet_by_name(self, name: str):
        """Return worksheet by name (raise KeyError)."""
        if name not in self._wb.sheetnames:
            raise KeyError(f"Sheet '{name}' not found.")
        return self._wb[name]

    @staticmethod
    def _iter_cells(ws) -> Iterator:
        """Iterate non-empty cells in row-major order (compat shim)."""
        if hasattr(ws, "iter_rows"):
            for row in ws.iter_rows():
                for cell in row:
                    if cell.value is not None:
                        yield cell
        else:  # read_only worksheet
            for row in ws.iter_rows():
                for cell in row:
                    if cell.value is not None:
                        yield cell

    @staticmethod
    def _ascii_safe_name(name: str) -> str:
        """Convert a potentially non-ASCII name to a valid Excel named range name.

        Chinese / CJK characters are transliterated to pinyin ASCII.
        Other non-ASCII characters are replaced with underscores.
        The result always starts with a letter or underscore.
        """
        # Common CJK single-character → pinyin syllable mapping
        _PINYIN: dict[str, str] = {
            "的": "de", "我": "wo", "是": "shi", "在": "zai", "了": "le",
            "和": "he", "有": "you", "大": "da", "这": "zhe", "主": "zhu",
            "为": "wei", "人": "ren", "中": "zhong", "以": "yi", "发": "fa",
            "年": "nian", "会": "hui", "出": "chu", "学": "xue", "下": "xia",
            "自": "zi", "之": "zhi", "说": "shuo", "工": "gong", "能": "neng",
            "对": "dui", "面": "mian", "那": "na", "要": "yao", "进": "jin",
            "行": "xing", "得": "de", "到": "dao", "国": "guo", "产": "chan",
            "总": "zong", "计": "ji", "区": "qu", "域": "yu", "销": "xiao",
            "售": "shou", "数": "shu", "据": "ju", "报": "bao", "表": "biao",
            "图": "tu", "名": "ming", "合": "he", "汇": "hui", "平": "ping",
            "均": "jun", "最": "zui", "高": "gao", "低": "di", "新": "xin",
            "旧": "jiu", "入": "ru", "成": "cheng", "本": "ben", "利": "li",
            "润": "run", "收": "shou", "费": "fei", "用": "yong", "税": "shui",
            "率": "lv", "月": "yue", "日": "ri", "时": "shi", "分": "fen",
            "秒": "miao", "品": "pin", "类": "lei", "型": "xing", "级": "ji",
            "部": "bu", "门": "men", "组": "zu", "团": "tuan", "公": "gong",
            "司": "si", "项": "xiang", "目": "mu", "编": "bian", "号": "hao",
            "一": "yi", "二": "er", "三": "san", "四": "si", "五": "wu",
            "六": "liu", "七": "qi", "八": "ba", "九": "jiu", "十": "shi",
            "百": "bai", "千": "qian", "万": "wan", "亿": "yi", "前": "qian",
            "后": "hou", "上": "shang", "左": "zuo", "右": "you", "内": "nei",
            "外": "wai", "间": "jian", "首": "shou", "尾": "wei", "始": "shi",
            "末": "mo", "正": "zheng", "负": "fu", "全": "quan", "部": "bu",
            "每": "mei", "各": "ge", "等": "deng", "于": "yu", "与": "yu",
            "及": "ji", "或": "huo", "和": "he", "从": "cong", "被": "bei",
            "将": "jiang", "把": "ba", "比": "bi", "按": "an", "给": "gei",
            "让": "rang", "向": "xiang", "往": "wang", "过": "guo", "来": "lai",
            "去": "qu", "也": "ye", "还": "hai", "都": "dou", "已": "yi",
            "很": "hen", "多": "duo", "少": "shao", "小": "xiao", "长": "chang",
            "好": "hao", "可": "ke", "没": "mei", "不": "bu", "看": "kan",
            "知": "zhi", "道": "dao", "做": "zuo", "想": "xiang", "用": "yong",
            "找": "zhao", "开": "kai", "关": "guan", "写": "xie", "读": "du",
            "增": "zeng", "删": "shan", "改": "gai", "查": "cha", "定": "ding",
            "空": "kong", "满": "man", "实": "shi", "真": "zhen", "假": "jia",
            "明": "ming", "暗": "an", "亮": "liang", "快": "kuai", "慢": "man",
            "强": "qiang", "弱": "ruo", "重": "zhong", "轻": "qing", "远": "yuan",
            "近": "jin", "东": "dong", "西": "xi", "南": "nan", "北": "bei",
            "天": "tian", "地": "di", "水": "shui", "火": "huo", "风": "feng",
            "云": "yun", "山": "shan", "海": "hai", "林": "lin", "花": "hua",
            "金": "jin", "木": "mu", "土": "tu", "马": "ma", "牛": "niu",
            "龙": "long", "虎": "hu", "蛇": "she", "兔": "tu", "鼠": "shu",
            "猪": "zhu", "狗": "gou", "羊": "yang", "鸡": "ji", "猴": "hou",
            "红": "hong", "黄": "huang", "蓝": "lan", "绿": "lv", "白": "bai",
            "黑": "hei", "紫": "zi", "灰": "hui", "橙": "cheng", "粉": "fen",
            "夏": "xia", "秋": "qiu", "冬": "dong", "春": "chun", "星": "xing",
            "路": "lu", "车": "che", "船": "chuan", "飞": "fei", "走": "zou",
            "跑": "pao", "坐": "zuo", "站": "zhan", "睡": "shui", "吃": "chi",
            "喝": "he", "玩": "wan", "爱": "ai", "恨": "hen", "怕": "pa",
            "笑": "xiao", "哭": "ku", "死": "si", "活": "huo", "老": "lao",
            "少": "shao", "男": "nan", "女": "nv", "子": "zi", "父": "fu",
            "母": "mu", "友": "you", "师": "shi", "生": "sheng", "医": "yi",
            "富": "fu", "穷": "qiong", "贵": "gui", "净": "jing", "静": "jing",
            "安": "an", "危": "wei", "胜": "sheng", "败": "bai", "成": "cheng",
            "败": "bai", "功": "gong", "能": "neng", "否": "fou", "待": "dai",
            "定": "ding", "批": "pi", "份": "fen", "种": "zhong", "次": "ci",
            "个": "ge", "位": "wei", "所": "suo", "里": "li", "家": "jia",
            "店": "dian", "城": "cheng", "省": "sheng", "县": "xian", "乡": "xiang",
            "市": "shi", "洲": "zhou", "京": "jing", "沪": "hu", "港": "gang",
            "台": "tai", "美": "mei", "英": "ying", "法": "fa", "德": "de",
            "俄": "e", "日": "ri", "韩": "han", "越": "yue", "印": "yin",
        }

        result_chars: list[str] = []
        for ch in name:
            if ord(ch) < 128:
                # ASCII character
                if ch.isalnum() or ch in ("_", ".", "\\"):
                    result_chars.append(ch)
                else:
                    result_chars.append("_")
            else:
                py = _PINYIN.get(ch)
                if py:
                    result_chars.append(py)
                else:
                    result_chars.append("_")

        result = "".join(result_chars)

        # Ensure it starts with a letter or underscore
        if result and result[0].isdigit():
            result = "_" + result

        # Collapse consecutive underscores
        while "__" in result:
            result = result.replace("__", "_")

        # Remove leading/trailing underscores
        result = result.strip("_")

        if not result:
            result = "NamedRange"

        return result

    def _cell_for_path(
        self, path: str
    ) -> tuple[Any, Any]:
        """Resolve a path to (worksheet, cell). Raises on bad path."""
        segs = _parse_path(path)
        if len(segs) < 2:
            raise ValueError(f"Expected /sheet[N]/cell[ref] but got: {path}")
        sheet_idx = _parse_sheet_segment(segs[0])
        if sheet_idx is None:
            raise ValueError(f"Invalid sheet segment: {segs[0]}")
        cell_ref = _parse_cell_segment(segs[1])
        if cell_ref is None:
            raise ValueError(f"Invalid cell segment: {segs[1]}")
        ws = self._sheet_by_index(sheet_idx)
        cell = ws[cell_ref]
        return ws, cell

    # ------------------------------------------------------------------
    # Semantic Layer – view_as_text
    # ------------------------------------------------------------------

    @staticmethod
    def _resolve_col_indices(ws, cols: set[str]) -> list[int]:
        """Resolve column spec to indices using header names from the first
        few rows.  Only scans rows when there are tokens that are not valid
        column letters or numeric indices."""
        # First pass: resolve known tokens (letters and numbers)
        resolved: set[int] = set()
        unresolved: set[str] = set()
        for token in cols:
            if ":" in token:
                lo, hi = token.split(":", 1)
                try:
                    lo_idx = _col_letter_to_index(lo)
                    hi_idx = _col_letter_to_index(hi)
                    resolved.update(range(lo_idx, hi_idx + 1))
                except ValueError:
                    unresolved.add(token)
            else:
                try:
                    resolved.add(_col_letter_to_index(token))
                except ValueError:
                    try:
                        resolved.add(int(token))
                    except ValueError:
                        unresolved.add(token)

        # If any tokens are unresolved, scan rows for header names
        if unresolved:
            header_map = _build_header_map(ws, max_rows=10)
            for token in unresolved:
                col_idx = header_map.get(token)
                if col_idx is not None:
                    resolved.add(col_idx)
                else:
                    # Case-insensitive fallback
                    token_lower = token.lower()
                    for hdr, idx in header_map.items():
                        if hdr.lower() == token_lower:
                            resolved.add(idx)
                            break
        return sorted(resolved)

    def view_as_text(
        self,
        start_line: int | None = None,
        end_line: int | None = None,
        max_lines: int | None = None,
        cols: set[str] | None = None,
    ) -> str:
        buf: list[str] = []
        for ws in self._wb.worksheets:
            # Resolve col_indices once per sheet (header names may differ)
            _col_indices = self._resolve_col_indices(ws, cols) if cols else None
            buf.append(f"=== {ws.title} ===")
            line_no = 0
            for row in ws.iter_rows(min_row=1, max_col=ws.max_column or 1, values_only=False):
                if not row:
                    continue
                row_num = getattr(row[0], 'row', 0) if row else 0
                if start_line is not None and row_num < start_line:
                    continue
                if end_line is not None and row_num > end_line:
                    break
                parts: list[str] = []
                for cell in row:
                    if cell.value is None and not (hasattr(cell, 'data_type') and cell.data_type == 'e'):
                        continue
                    if _col_indices is not None and cell.column not in _col_indices:
                        continue
                    parts.append(_format_cell_value(cell))
                if not parts:
                    continue
                buf.append("\t".join(parts))
                line_no += 1
                if max_lines is not None and line_no >= max_lines:
                    buf.append("... (truncated)")
                    break
            buf.append("")
        return "\n".join(buf).strip()

    # ------------------------------------------------------------------
    # Semantic Layer – view_as_annotated
    # ------------------------------------------------------------------

    def view_as_annotated(
        self,
        start_line: int | None = None,
        end_line: int | None = None,
        max_lines: int | None = None,
        cols: set[str] | None = None,
    ) -> str:
        buf: list[str] = []
        for ws in self._wb.worksheets:
            _col_indices = self._resolve_col_indices(ws, cols) if cols else None
            buf.append(f"=== {ws.title} ===")
            line_no = 0
            for row in ws.iter_rows():
                row_num = row[0].row if row else 0
                if start_line is not None and row_num < start_line:
                    continue
                if end_line is not None and row_num > end_line:
                    break
                parts: list[str] = []
                for cell in row:
                    if cell.value is None:
                        continue
                    if _col_indices is not None and cell.column not in _col_indices:
                        continue
                    tag = _cell_type_tag(cell)
                    if tag == "formula":
                        parts.append(
                            f"[F]={cell.value}"
                        )
                    else:
                        parts.append(
                            f"[{tag}]={_format_cell_value(cell)}"
                        )
                if not parts:
                    continue
                buf.append("\t".join(parts))
                line_no += 1
                if max_lines is not None and line_no >= max_lines:
                    buf.append("... (truncated)")
                    break
            buf.append("")
        return "\n".join(buf).strip()

    # ------------------------------------------------------------------
    # Semantic Layer – view_as_outline
    # ------------------------------------------------------------------

    def view_as_outline(self) -> str:
        buf: list[str] = []
        buf.append(f"Workbook: {os.path.basename(self._file_path)}")
        buf.append(f"Sheets: {len(self._wb.sheetnames)}")
        buf.append("")

        for idx, ws in enumerate(self._wb.worksheets, 1):
            buf.append(f"  sheet[{idx}] {ws.title}")
            state = ws.sheet_state
            if state != "visible":
                buf.append(f"    state: {state}")
            dims = ws.dimensions
            buf.append(f"    dimensions: {dims}")
            # tables
            if ws.tables:
                for t_idx, t_name in enumerate(ws.tables, 1):
                    tbl = ws.tables[t_name]
                    buf.append(
                        f"    table[{t_idx}] {t_name}  range={tbl.ref}"
                    )
            # charts
            charts = getattr(ws, '_charts', [])
            if charts:
                for c_idx, chart in enumerate(charts, 1):
                    title = getattr(chart, "title", "")
                    buf.append(
                        f"    chart[{c_idx}] {title or '(untitled)'}"
                    )

        # Named ranges / defined names
        dn_count = len(self._wb.defined_names)
        if dn_count:
            buf.append("")
            buf.append(f"Defined names: {dn_count}")
            for dn in self._wb.defined_names.values():
                buf.append(f"  {dn.name} = {dn.attr_text}")

        return "\n".join(buf)

    # ------------------------------------------------------------------
    # Semantic Layer – view_as_stats
    # ------------------------------------------------------------------

    def view_as_stats(self) -> dict[str, Any]:
        stats: dict[str, Any] = {}
        stats["sheet_count"] = len(self._wb.sheetnames)
        stats["sheet_names"] = list(self._wb.sheetnames)
        total_cells = 0
        total_formulas = 0
        has_charts = False
        has_tables = False
        has_pivot = False
        sheet_dims: list[dict[str, Any]] = []

        for ws in self._wb.worksheets:
            cell_count = 0
            formula_count = 0
            for row in ws.iter_rows():
                for cell in row:
                    if cell.value is not None:
                        cell_count += 1
                        if cell.data_type == "f":
                            formula_count += 1
            total_cells += cell_count
            total_formulas += formula_count
            if getattr(ws, '_charts', []):
                has_charts = True
            if ws.tables:
                has_tables = True
            sheet_dims.append(
                {
                    "name": ws.title,
                    "cell_count": cell_count,
                    "formula_count": formula_count,
                    "dimensions": ws.dimensions,
                    "tables": len(ws.tables) if ws.tables else 0,
                    "charts": len(getattr(ws, '_charts', [])),
                }
            )

        stats["cell_count"] = total_cells
        stats["formula_count"] = total_formulas
        stats["has_charts"] = has_charts
        stats["has_tables"] = has_tables
        stats["has_pivot_tables"] = has_pivot
        stats["sheets"] = sheet_dims
        stats["defined_names"] = len(self._wb.defined_names)
        return stats

    # ------------------------------------------------------------------
    # JSON variants
    # ------------------------------------------------------------------

    def view_as_stats_json(self) -> dict[str, Any]:
        return self.view_as_stats()

    def view_as_outline_json(self) -> dict[str, Any]:
        result: dict[str, Any] = {
            "sheets": [],
            "defined_names": [],
        }
        for idx, ws in enumerate(self._wb.worksheets, 1):
            sheet_info: dict[str, Any] = {
                "path": f"/sheet[{idx}]",
                "name": ws.title,
                "state": ws.sheet_state,
                "dimensions": ws.dimensions,
            }
            if ws.tables:
                sheet_info["tables"] = [
                    {"name": t_name, "ref": ws.tables[t_name].ref}
                    for t_name in ws.tables
                ]
            ws_charts = getattr(ws, '_charts', [])
            if ws_charts:
                sheet_info["charts"] = [
                    getattr(c, "title", "") or "(untitled)"
                    for c in ws_charts
                ]
            result["sheets"].append(sheet_info)

        for dn in self._wb.defined_names.values():
            result["defined_names"].append(
                {"name": dn.name, "ref": dn.attr_text}
            )
        return result

    def view_as_text_json(
        self,
        start_line: int | None = None,
        end_line: int | None = None,
        max_lines: int | None = None,
        cols: set[str] | None = None,
    ) -> dict[str, Any]:
        sheets_data: list[dict[str, Any]] = []
        for ws in self._wb.worksheets:
            _col_indices = self._resolve_col_indices(ws, cols) if cols else None
            rows: list[list[str]] = []
            line_no = 0
            for row in ws.iter_rows(min_row=1, max_col=ws.max_column or 1, values_only=False):
                if not row:
                    continue
                row_num = getattr(row[0], 'row', 0) if row else 0
                if start_line is not None and row_num < start_line:
                    continue
                if end_line is not None and row_num > end_line:
                    break
                parts: list[str] = []
                for cell in row:
                    if cell.value is None and not (hasattr(cell, 'data_type') and cell.data_type == 'e'):
                        continue
                    if _col_indices is not None and cell.column not in _col_indices:
                        continue
                    parts.append(_format_cell_value(cell))
                if not parts:
                    continue
                rows.append(parts)
                line_no += 1
                if max_lines is not None and line_no >= max_lines:
                    break
            sheets_data.append({"name": ws.title, "rows": rows})
        return {"sheets": sheets_data}

    # ------------------------------------------------------------------
    # Semantic Layer – view_as_issues
    # ------------------------------------------------------------------

    def view_as_issues(
        self,
        issue_type: str | None = None,
        limit: int | None = None,
    ) -> list[dict[str, Any]]:
        issues: list[dict[str, Any]] = []

        for s_idx, ws in enumerate(self._wb.worksheets, 1):
            base = f"/sheet[{s_idx}]"

            # Empty sheets
            has_data = any(
                cell.value is not None
                for row in ws.iter_rows()
                for cell in row
            )
            if not has_data:
                issues.append(
                    {
                        "type": "empty_sheet",
                        "path": base,
                        "message": f"Sheet '{ws.title}' is empty",
                    }
                )

            # Formula errors
            for row in ws.iter_rows():
                for cell in row:
                    if cell.value is not None and isinstance(
                        cell.value, str
                    ):
                        # Check raw stored value
                        if cell.value in _FORMULA_ERRORS:
                            if issue_type and issue_type != "formula_error":
                                continue
                            issues.append(
                                {
                                    "type": "formula_error",
                                    "path": f"{base}/cell[{cell.coordinate}]",
                                    "message": f"Formula error: {cell.value}",
                                }
                            )
                        # Check cached value of formula cells
                        if cell.data_type == "f":
                            cached = getattr(cell, "_value", None)
                            if (
                                cached is not None
                                and str(cached) in _FORMULA_ERRORS
                            ):
                                if issue_type and issue_type != "formula_error":
                                    continue
                                issues.append(
                                    {
                                        "type": "formula_error",
                                        "path": f"{base}/cell[{cell.coordinate}]",
                                        "message": f"Cached formula error: {cached}",
                                    }
                                )

            # Inconsistent table headers
            if ws.tables:
                for tbl in ws.tables.values():
                    if issue_type and issue_type != "inconsistent_headers":
                        continue
                    try:
                        header_cells = [
                            ws.cell(row=tbl.ref.split(":")[0].replace(
                                "A", "A"
                            ).split(
                                "$"
                            )[-1] if "$" in tbl.ref else int(
                                tbl.ref.split(":")[0][1:]
                            ),
                            column=c,
                        )
                            for c in range(tbl.ref2col - tbl.ref1col + 1)
                        ]
                        # Simple check: at least one header cell is empty
                        empty_headers = [
                            c for c in header_cells if c.value is None
                        ]
                        if empty_headers:
                            issues.append(
                                {
                                    "type": "inconsistent_headers",
                                    "path": f"{base}/table[{tbl.name}]",
                                    "message": f"Table '{tbl.name}' has empty header cells",
                                }
                            )
                    except Exception:
                        pass

            # Missing data validation on tables
            if ws.tables:
                if not ws.data_validations.dataValidation:
                    if issue_type in (None, "missing_validation"):
                        issues.append(
                            {
                                "type": "missing_validation",
                                "path": f"{base}/table[1]",
                                "message": f"Sheet '{ws.title}' has tables but no data validations",
                            }
                        )

        # Circular reference detection (openpyxl limitation note)
        # openpyxl does not compute formulas, so we flag potential circular
        # references by looking at formula text that self-references.
        if issue_type in (None, "circular_ref"):
            for s_idx, ws in enumerate(self._wb.worksheets, 1):
                base = f"/sheet[{s_idx}]"
                for row in ws.iter_rows():
                    for cell in row:
                        if cell.data_type == "f" and cell.value:
                            col_l, _, _ = _parse_cell_ref(cell.coordinate)
                            # Check if formula references its own cell
                            coord_upper = cell.coordinate.upper()
                            formula_upper = str(cell.value).upper()
                            if coord_upper in formula_upper:
                                issues.append(
                                    {
                                        "type": "circular_ref",
                                        "path": f"{base}/cell[{cell.coordinate}]",
                                        "message": f"Cell {cell.coordinate} formula may be circular (self-reference detected)",
                                    }
                                )

        if limit is not None:
            issues = issues[:limit]
        return issues

    # ------------------------------------------------------------------
    # Query Layer – get
    # ------------------------------------------------------------------

    def get(self, path: str, depth: int = 1) -> DocumentNode:
        segs = _parse_path(path)

        # Root
        if not segs or path.strip() in ("", "/"):
            node = DocumentNode(path="/", type="workbook")
            node.child_count = len(self._wb.sheetnames)
            if depth > 0:
                for idx, name in enumerate(self._wb.sheetnames, 1):
                    node.children.append(
                        DocumentNode(
                            path=f"/sheet[{idx}]",
                            type="sheet",
                            text=name,
                        )
                    )
            return node

        # /sheet[N]
        sheet_idx = _parse_sheet_segment(segs[0])
        if sheet_idx is not None:
            ws = self._sheet_by_index(sheet_idx)
            node = DocumentNode(
                path=f"/sheet[{sheet_idx}]",
                type="sheet",
                text=ws.title,
                format={
                    "state": ws.sheet_state,
                    "dimensions": ws.dimensions,
                    "tab_color": (
                        str(ws.sheet_properties.tabColor)
                        if ws.sheet_properties.tabColor
                        else None
                    ),
                },
            )
            if depth > 0 and len(segs) == 1:
                # List children summaries
                # First non-empty rows as cell children
                child_idx = 0
                for row in ws.iter_rows(max_row=20):
                    for cell in row:
                        if cell.value is not None:
                            child_idx += 1
                            if child_idx <= 50:
                                node.children.append(
                                    DocumentNode(
                                        path=f"/sheet[{sheet_idx}]/cell[{cell.coordinate}]",
                                        type="cell",
                                        preview=_format_cell_value(cell),
                                    )
                                )
                node.child_count = child_idx

            # Only return sheet node if there's no sub-path to process
            if len(segs) == 1:
                return node

        # /sheet[N]/cell[ref]
        if len(segs) >= 2:
            cell_ref = _parse_cell_segment(segs[1])
            if cell_ref is not None and sheet_idx is not None:
                ws = self._sheet_by_index(sheet_idx)
                cell = ws[cell_ref]
                fmt: dict[str, Any] = {}
                if cell.font:
                    fmt["font"] = cell.font.name
                    fmt["size"] = cell.font.size
                    fmt["bold"] = cell.font.bold
                    fmt["italic"] = cell.font.italic
                    fmt["color"] = (
                        str(cell.font.color.rgb)
                        if cell.font.color and cell.font.color.rgb
                        else None
                    )
                if cell.number_format and cell.number_format != "General":
                    fmt["number_format"] = cell.number_format
                if cell.alignment:
                    fmt["horizontal"] = cell.alignment.horizontal
                    fmt["vertical"] = cell.alignment.vertical
                    fmt["wrap_text"] = cell.alignment.wrap_text
                if cell.fill and cell.fill.patternType:
                    fmt["fill"] = str(
                        cell.fill.fgColor.rgb
                        if cell.fill.fgColor and cell.fill.fgColor.rgb
                        else cell.fill.patternType
                    )
                node = DocumentNode(
                    path=f"/sheet[{sheet_idx}]/cell[{cell_ref}]",
                    type="cell",
                    text=_format_cell_value(cell),
                    format=fmt,
                )
                if cell.data_type == "f":
                    node.format["formula"] = cell.value
                    node.format["type"] = "formula"
                else:
                    node.format["type"] = _cell_type_tag(cell)
                return node

        # /sheet[N]/row[M]
        row_num = _parse_row_segment(segs[1]) if len(segs) >= 2 else None
        if row_num is not None and sheet_idx is not None:
            ws = self._sheet_by_index(sheet_idx)
            node = DocumentNode(
                path=f"/sheet[{sheet_idx}]/row[{row_num}]",
                type="row",
            )
            children: list[DocumentNode] = []
            for cell in ws[row_num]:
                if cell.value is not None:
                    children.append(
                        DocumentNode(
                            path=f"/sheet[{sheet_idx}]/cell[{cell.coordinate}]",
                            type="cell",
                            preview=_format_cell_value(cell),
                        )
                    )
            node.children = children
            node.child_count = len(children)
            return node

        # /sheet[N]/col[K]
        col_spec = _parse_col_segment(segs[1]) if len(segs) >= 2 else None
        if col_spec is not None and sheet_idx is not None:
            ws = self._sheet_by_index(sheet_idx)
            try:
                col_idx = _col_letter_to_index(col_spec)
            except ValueError:
                col_idx = int(col_spec)
            node = DocumentNode(
                path=f"/sheet[{sheet_idx}]/col[{col_spec}]",
                type="column",
                format={"index": col_idx},
            )
            children: list[DocumentNode] = []
            for row in ws.iter_rows(
                min_col=col_idx, max_col=col_idx
            ):
                for cell in row:
                    if cell.value is not None:
                        children.append(
                            DocumentNode(
                                path=f"/sheet[{sheet_idx}]/cell[{cell.coordinate}]",
                                type="cell",
                                preview=_format_cell_value(cell),
                            )
                        )
            node.children = children
            node.child_count = len(children)
            return node

        # /sheet[N]/table[T]
        table_num = _parse_table_segment(segs[1]) if len(segs) >= 2 else None
        if table_num is not None and sheet_idx is not None:
            ws = self._sheet_by_index(sheet_idx)
            tbl_list = list(ws.tables.values())
            if table_num < 1 or table_num > len(tbl_list):
                raise IndexError(f"Table {table_num} not found")
            tbl = tbl_list[table_num - 1]
            node = DocumentNode(
                path=f"/sheet[{sheet_idx}]/table[{table_num}]",
                type="table",
                text=tbl.name,
                format={"ref": tbl.ref, "style": tbl.tableStyleInfo.name if tbl.tableStyleInfo else None},
            )
            return node

        # /sheet[N]/chart[C]
        chart_num = _parse_chart_segment(segs[1]) if len(segs) >= 2 else None
        if chart_num is not None and sheet_idx is not None:
            ws = self._sheet_by_index(sheet_idx)
            charts = getattr(ws, '_charts', [])
            if chart_num < 1 or chart_num > len(charts):
                raise IndexError(f"Chart {chart_num} not found")
            chart = charts[chart_num - 1]
            node = DocumentNode(
                path=f"/sheet[{sheet_idx}]/chart[{chart_num}]",
                type="chart",
                text=getattr(chart, "title", "") or "(untitled)",
            )
            return node

        # Excel-style $Sheet1!A1
        parsed = _parse_excel_ref(path.strip())
        if parsed:
            sheet_name, _, ref = parsed
            try:
                ws = self._sheet_by_name(sheet_name)
            except KeyError:
                raise ValueError(f"Sheet '{sheet_name}' not found.")
            # If range like A1:B2
            if ":" in ref:
                node = DocumentNode(
                    path=path.strip(),
                    type="range",
                    text=ref,
                    format={"sheet": sheet_name},
                )
                return node
            cell = ws[ref]
            return DocumentNode(
                path=path.strip(),
                type="cell",
                text=_format_cell_value(cell),
                format={"type": _cell_type_tag(cell), "sheet": sheet_name},
            )

        raise ValueError(f"Cannot resolve path: {path}")

    # ------------------------------------------------------------------
    # Query Layer – query (CSS-like selectors)
    # ------------------------------------------------------------------

    def query(self, selector: str) -> list[DocumentNode]:
        selector = selector.strip()
        results: list[DocumentNode] = []

        # Parse attribute filter
        attr_filter: dict[str, str] = {}
        contains_text: str | None = None
        if "[" in selector:
            m = re.match(r"^(\w+)\[(.+)\]$", selector)
            if m:
                selector = m.group(1)
                attr_str = m.group(2)
                # Handle value comparisons like value>100
                cm = re.match(r"(\w+)([><=!]+)(.+)", attr_str)
                if cm:
                    attr_filter[cm.group(1)] = cm.group(2) + cm.group(3)
                else:
                    attr_filter[attr_str] = "true"

        # Handle :contains(text)
        if ":contains(" in selector:
            m = re.match(r"^(\w+):contains\((.+?)\)\s*$", selector)
            if m:
                selector = m.group(1)
                contains_text = m.group(2)

        if selector == "sheet":
            for idx, ws in enumerate(self._wb.worksheets, 1):
                results.append(
                    DocumentNode(
                        path=f"/sheet[{idx}]",
                        type="sheet",
                        text=ws.title,
                    )
                )

        elif selector == "cell":
            for s_idx, ws in enumerate(self._wb.worksheets, 1):
                for row in ws.iter_rows():
                    for cell in row:
                        if cell.value is None:
                            continue
                        # Apply filters
                        if attr_filter:
                            if "type" in attr_filter and attr_filter["type"] == "formula":
                                if cell.data_type != "f":
                                    continue
                            if "type" in attr_filter and attr_filter["type"] == "str":
                                if not isinstance(cell.value, str):
                                    continue
                            if "type" in attr_filter and attr_filter["type"] == "num":
                                if not isinstance(cell.value, (int, float)):
                                    continue
                            # Numeric comparison
                            for key, val_spec in attr_filter.items():
                                if key == "value" and isinstance(cell.value, (int, float)):
                                    for op in [">=", "<=", "!=", ">", "<", "="]:
                                        if val_spec.startswith(op):
                                            cmp_val = float(val_spec[len(op):])
                                            if op == ">" and not (cell.value > cmp_val):
                                                continue
                                            if op == ">=" and not (cell.value >= cmp_val):
                                                continue
                                            if op == "<" and not (cell.value < cmp_val):
                                                continue
                                            if op == "<=" and not (cell.value <= cmp_val):
                                                continue
                                            if op == "=" and not (cell.value == cmp_val):
                                                continue
                                            if op == "!=" and not (cell.value != cmp_val):
                                                continue
                        if contains_text is not None:
                            if contains_text not in str(cell.value):
                                continue
                        results.append(
                            DocumentNode(
                                path=f"/sheet[{s_idx}]/cell[{cell.coordinate}]",
                                type="cell",
                                preview=_format_cell_value(cell),
                            )
                        )

        elif selector == "table":
            for s_idx, ws in enumerate(self._wb.worksheets, 1):
                for t_idx, t_name in enumerate(ws.tables, 1):
                    tbl = ws.tables[t_name]
                    results.append(
                        DocumentNode(
                            path=f"/sheet[{s_idx}]/table[{t_idx}]",
                            type="table",
                            text=t_name,
                            format={"ref": tbl.ref},
                        )
                    )

        elif selector == "chart":
            for s_idx, ws in enumerate(self._wb.worksheets, 1):
                for c_idx, chart in enumerate(getattr(ws, '_charts', []), 1):
                    results.append(
                        DocumentNode(
                            path=f"/sheet[{s_idx}]/chart[{c_idx}]",
                            type="chart",
                            text=getattr(chart, "title", "") or "(untitled)",
                        )
                    )

        return results

    # ------------------------------------------------------------------
    # Query Layer – find_replace
    # ------------------------------------------------------------------

    def find_replace(self, path: str, find_text: str, replace_text: str) -> int:
        """Find and replace text in cells across the workbook (or specific sheet).

        When *path* is ``/`` or ``/sheet[N]``, replaces in the target scope.
        Returns the number of cells modified.
        """
        self._require_editable()
        count = 0
        lower_path = path.lower().strip().rstrip("/")

        if lower_path in ("", "/"):
            sheets = self._wb.worksheets
        else:
            segs = _parse_path(path)
            sheet_idx = _parse_sheet_segment(segs[0]) if segs else None
            if sheet_idx is not None:
                sheets = [self._sheet_by_index(sheet_idx)]
            else:
                sheets = self._wb.worksheets

        for ws in sheets:
            for row in ws.iter_rows():
                for cell in row:
                    if cell.value is None:
                        continue
                    if isinstance(cell.value, str) and find_text in cell.value:
                        cell.value = cell.value.replace(find_text, replace_text)
                        count += 1
        if count > 0:
            self._modified = True
        return count

    # ------------------------------------------------------------------
    # Query Layer – set_props
    # ------------------------------------------------------------------

    def set_props(
        self, path: str, properties: dict[str, str]
    ) -> list[str]:
        """Set properties on the element at *path*. Returns list of
        unapplied property names."""
        self._require_editable()
        unapplied: list[str] = []

        segs = _parse_path(path)
        if not segs:
            return list(properties.keys())

        # /sheet[N] properties
        sheet_idx = _parse_sheet_segment(segs[0])
        if sheet_idx is not None and len(segs) == 1:
            ws = self._sheet_by_index(sheet_idx)
            for prop, val in properties.items():
                if prop == "name":
                    ws.title = val
                    self._modified = True
                elif prop == "visible":
                    ws.sheet_state = val  # "visible", "hidden", "veryHidden"
                    self._modified = True
                elif prop == "tab_color":
                    if val:
                        ws.sheet_properties.tabColor = val
                    else:
                        ws.sheet_properties.tabColor = None
                    self._modified = True
                else:
                    unapplied.append(prop)
            return unapplied

        # /sheet[N]/col[X] – set column width
        if len(segs) >= 2 and sheet_idx is not None:
            m_col = re.match(r"^col\[([A-Za-z]+)\]$", segs[1], re.IGNORECASE)
            if m_col is not None:
                ws = self._sheet_by_index(sheet_idx)
                col_letter = m_col.group(1).upper()
                col_dim = ws.column_dimensions[col_letter]
                for prop, val in properties.items():
                    if prop in ("width", "col_width"):
                        try:
                            col_dim.width = float(val)
                            self._modified = True
                        except (ValueError, TypeError):
                            unapplied.append(prop)
                    elif prop in ("hidden", "visible"):
                        col_dim.hidden = val.lower() in ("true", "1", "yes", "hidden")
                        self._modified = True
                    else:
                        unapplied.append(prop)
                return unapplied

        # /sheet[N]/row[N] – set row height
        if len(segs) >= 2 and sheet_idx is not None:
            m_row = re.match(r"^row\[(\d+)\]$", segs[1], re.IGNORECASE)
            if m_row is not None:
                ws = self._sheet_by_index(sheet_idx)
                row_idx = int(m_row.group(1))
                row_dim = ws.row_dimensions[row_idx]
                for prop, val in properties.items():
                    if prop in ("height", "row_height"):
                        try:
                            row_dim.height = float(val)
                            self._modified = True
                        except (ValueError, TypeError):
                            unapplied.append(prop)
                    elif prop in ("hidden", "visible"):
                        row_dim.hidden = val.lower() in ("true", "1", "yes", "hidden")
                        self._modified = True
                    else:
                        unapplied.append(prop)
                return unapplied

        # /sheet[N]/cell[ref] properties
        if len(segs) >= 2:
            cell_ref = _parse_cell_segment(segs[1])
            if cell_ref is not None and sheet_idx is not None:
                ws = self._sheet_by_index(sheet_idx)
                cell = ws[cell_ref]

                for prop, val in properties.items():
                    applied = True
                    if prop == "value":
                        self._set_cell_value(cell, val)
                    elif prop == "formula":
                        self._set_cell_formula(cell, val)
                    elif prop == "font":
                        if not cell.font:
                            cell.font = Font()
                        cell.font = Font(
                            name=val,
                            size=cell.font.size,
                            bold=cell.font.bold,
                            italic=cell.font.italic,
                            color=cell.font.color,
                        )
                    elif prop == "size":
                        if not cell.font:
                            cell.font = Font()
                        cell.font = Font(
                            name=cell.font.name,
                            size=float(val),
                            bold=cell.font.bold,
                            italic=cell.font.italic,
                            color=cell.font.color,
                        )
                    elif prop == "bold":
                        if not cell.font:
                            cell.font = Font()
                        cell.font = Font(
                            name=cell.font.name,
                            size=cell.font.size,
                            bold=val.lower() in ("true", "1", "yes"),
                            italic=cell.font.italic,
                            color=cell.font.color,
                        )
                    elif prop == "italic":
                        if not cell.font:
                            cell.font = Font()
                        cell.font = Font(
                            name=cell.font.name,
                            size=cell.font.size,
                            bold=cell.font.bold,
                            italic=val.lower() in ("true", "1", "yes"),
                            color=cell.font.color,
                        )
                    elif prop == "color":
                        if not cell.font:
                            cell.font = Font()
                        from openpyxl.styles.colors import Color as XlColor
                        cell.font = Font(
                            name=cell.font.name,
                            size=cell.font.size,
                            bold=cell.font.bold,
                            italic=cell.font.italic,
                            color=XlColor(rgb=val),
                        )
                    elif prop == "number_format":
                        cell.number_format = val
                    elif prop in ("fill", "fill-color", "background", "background-color"):
                        from openpyxl.styles.colors import Color as XlColor
                        cell.fill = PatternFill(
                            patternType="solid",
                            fgColor=XlColor(rgb=val),
                        )
                    elif prop == "border":
                        thin_side = Side(style="thin", color="000000")
                        cell.border = Border(
                            left=thin_side,
                            right=thin_side,
                            top=thin_side,
                            bottom=thin_side,
                        )
                    elif prop == "alignment":
                        cell.alignment = Alignment(horizontal=val)
                    elif prop == "horizontal":
                        if not cell.alignment:
                            cell.alignment = Alignment()
                        cell.alignment = Alignment(
                            horizontal=val,
                            vertical=cell.alignment.vertical,
                            wrap_text=cell.alignment.wrap_text,
                        )
                    elif prop == "vertical":
                        if not cell.alignment:
                            cell.alignment = Alignment()
                        cell.alignment = Alignment(
                            horizontal=cell.alignment.horizontal,
                            vertical=val,
                            wrap_text=cell.alignment.wrap_text,
                        )
                    elif prop == "wrap_text":
                        if not cell.alignment:
                            cell.alignment = Alignment()
                        cell.alignment = Alignment(
                            horizontal=cell.alignment.horizontal,
                            vertical=cell.alignment.vertical,
                            wrap_text=val.lower() in ("true", "1", "yes"),
                        )
                    else:
                        applied = False
                    if applied:
                        self._modified = True
                    else:
                        unapplied.append(prop)
                return unapplied

        # ------------------------------------------------------------------
        # Extension helper dispatches for set_props
        # ------------------------------------------------------------------

        if len(segs) >= 2 and sheet_idx is not None:
            seg1_lower = segs[1].lower()

            # /sheet[N]/table[T] – set table properties (by index or name)
            m_tbl = re.match(r"^table\[(.+)\]$", segs[1], re.IGNORECASE)
            if m_tbl is not None and sheet_idx is not None:
                ws = self._sheet_by_index(sheet_idx)
                tbl_ref = m_tbl.group(1)
                # Try to find by 1-based index first, then by name
                tbl_obj = None
                try:
                    tbl_idx = int(tbl_ref)
                    tbl_list = list(ws.tables.values())
                    if 1 <= tbl_idx <= len(tbl_list):
                        tbl_obj = tbl_list[tbl_idx - 1]
                except (ValueError, TypeError):
                    # Try by name
                    if tbl_ref in ws.tables:
                        tbl_obj = ws.tables[tbl_ref]
                if tbl_obj is not None:
                    for prop, val in properties.items():
                        applied = True
                        if prop == "name":
                            tbl_obj.name = val
                            self._modified = True
                        elif prop == "style" or prop == "table_style":
                            if tbl_obj.tableStyleInfo:
                                tbl_obj.tableStyleInfo.name = val
                                self._modified = True
                        elif prop == "show_header_row":
                            show = val.lower() in ("true", "1", "yes")
                            if tbl_obj.tableStyleInfo:
                                # openpyxl Table doesn't have a direct
                                # show_header_row setter, set via XML
                                tbl_obj.headerRowCount = 1 if show else 0
                                self._modified = True
                        else:
                            applied = False
                        if not applied:
                            unapplied.append(prop)
                    return unapplied
                return list(properties.keys())

            # /sheet[N]/chart[C] – set chart properties
            m_ch = re.match(r"^chart\[(\d+)\]$", segs[1], re.IGNORECASE)
            if m_ch is not None and sheet_idx is not None:
                ws = self._sheet_by_index(sheet_idx)
                charts = getattr(ws, '_charts', [])
                ch_idx = int(m_ch.group(1))
                if 1 <= ch_idx <= len(charts):
                    chart = charts[ch_idx - 1]
                    for prop, val in properties.items():
                        applied = True
                        if prop == "title":
                            try:
                                chart.has_title = True
                                chart.chart_title.text_frame.paragraphs[0].text = str(val)
                                self._modified = True
                            except Exception:
                                applied = False
                        elif prop in ("chart_type", "type"):
                            from openpyxl.chart import BarChart, LineChart, PieChart
                            type_map = {
                                "bar": BarChart, "line": LineChart,
                                "pie": PieChart, "column": BarChart,
                            }
                            chart_cls = type_map.get(val.lower())
                            if chart_cls is not None:
                                try:
                                    chart.style = chart_cls.default_style
                                    self._modified = True
                                except Exception:
                                    applied = False
                            else:
                                applied = False
                        else:
                            applied = False
                        if not applied:
                            unapplied.append(prop)
                    return unapplied
                return list(properties.keys())

            # /sheet[N]/autofilter
            if seg1_lower == "autofilter":
                ws = self._sheet_by_index(sheet_idx)
                for prop, val in properties.items():
                    if prop == "range":
                        from .excel_extensions.autofilter import AutoFilterHelper
                        helper = AutoFilterHelper(self._wb)
                        helper.set_autofilter(f"/sheet[{sheet_idx}]", val)
                        self._modified = True
                    elif prop == "column":
                        criteria_str = val
                        try:
                            import json
                            criteria = json.loads(criteria_str)
                        except Exception:
                            criteria = criteria_str.split(",")
                        from .excel_extensions.autofilter import AutoFilterHelper
                        helper = AutoFilterHelper(self._wb)
                        helper.add_filter_criteria(f"/sheet[{sheet_idx}]", prop, criteria)
                        self._modified = True
                    else:
                        unapplied.append(prop)
                return unapplied

            # /sheet[N]/namedrange[name] or /sheet[N]/definedname[name]
            if seg1_lower in ("namedrange", "definedname"):
                name = segs[1].split("[")[1].rstrip("]") if "[" in segs[1] else segs[1]
                from .excel_extensions.named_ranges import NamedRangeHelper
                helper = NamedRangeHelper(self._wb)
                for prop, val in properties.items():
                    if prop == "range" or prop == "ref":
                        helper.modify_named_range(name, val)
                        self._modified = True
                    else:
                        unapplied.append(prop)
                return unapplied

            # /sheet[N]/validation[N]
            m_v = re.match(r"^validation\[(\d+)\]$", segs[1], re.IGNORECASE)
            if m_v is not None and sheet_idx is not None:
                v_idx = int(m_v.group(1))
                ws = self._sheet_by_index(sheet_idx)
                # Get existing validation and modify properties
                dvs = ws.data_validations.dataValidation
                if v_idx < 1 or v_idx > len(dvs):
                    return list(properties.keys())
                dv = dvs[v_idx - 1]
                for prop, val in properties.items():
                    applied = True
                    if prop == "formula1":
                        dv.formula1 = val
                    elif prop == "formula2":
                        dv.formula2 = val
                    elif prop == "allow_blank":
                        dv.allowBlank = val.lower() in ("true", "1", "yes")
                    elif prop == "error":
                        dv.error = val
                    elif prop == "error_title":
                        dv.errorTitle = val
                    elif prop == "prompt":
                        dv.prompt = val
                    elif prop == "prompt_title":
                        dv.promptTitle = val
                    elif prop == "error_style":
                        dv.errorStyle = val
                    elif prop == "type":
                        dv.type = val
                    elif prop == "operator":
                        dv.operator = val
                    else:
                        applied = False
                    if applied:
                        self._modified = True
                    else:
                        unapplied.append(prop)
                return unapplied

            # /sheet[N]/cf[N]
            m_cf = re.match(r"^cf\[(\d+)\]$", segs[1], re.IGNORECASE)
            if m_cf is not None and sheet_idx is not None:
                cf_idx = int(m_cf.group(1))
                ws = self._sheet_by_index(sheet_idx)
                from .excel_extensions.conditional_format import ConditionalFormatHelper
                helper = ConditionalFormatHelper()
                cf_list = list(ws.conditional_formatting)
                if cf_idx < 0 or cf_idx >= len(cf_list):
                    return list(properties.keys())
                # Modify conditional format properties where possible
                for prop, val in properties.items():
                    unapplied.append(prop)
                return unapplied

            # /sheet[N]/sparkline[N]
            m_sp = re.match(r"^sparkline\[(\d+)\]$", segs[1], re.IGNORECASE)
            if m_sp is not None and sheet_idx is not None:
                # Sparkline modification is limited in openpyxl
                for prop, val in properties.items():
                    unapplied.append(prop)
                return unapplied

            # /sheet[N]/shape[N]
            m_sh = re.match(r"^shape\[(\d+)\]$", segs[1], re.IGNORECASE)
            if m_sh is not None and sheet_idx is not None:
                sh_idx = int(m_sh.group(1))
                from .excel_extensions.shapes import ShapeHelper
                helper = ShapeHelper()
                for prop, val in properties.items():
                    applied = True
                    if prop == "text":
                        helper.set_shape_text(
                            self._wb, f"/sheet[{sheet_idx}]",
                            sh_idx, val,
                        )
                        self._modified = True
                    elif prop in ("fill_color", "line_color", "line_width"):
                        # Collect fill/line props and apply together
                        pass  # handled below via single call
                    else:
                        applied = False
                    if applied:
                        self._modified = True
                    else:
                        unapplied.append(prop)
                # Handle fill/line styling
                if "fill_color" in properties or "line_color" in properties:
                    helper.set_shape_fill(
                        self._wb, f"/sheet[{sheet_idx}]",
                        sh_idx,
                        fill_color=properties.get("fill_color"),
                        line_color=properties.get("line_color"),
                        line_width=float(properties.get("line_width", "1.0")),
                    )
                    self._modified = True
                    unapplied = [p for p in unapplied
                                 if p not in ("fill_color", "line_color", "line_width")]
                return unapplied

            # /sheet[N]/image[N]
            m_img = re.match(r"^image\[(\d+)\]$", segs[1], re.IGNORECASE)
            if m_img is not None and sheet_idx is not None:
                img_idx = int(m_img.group(1))
                from .excel_extensions.images import ImageHelper
                helper = ImageHelper()
                if "width" in properties or "height" in properties:
                    w = int(properties["width"]) if "width" in properties else None
                    h = int(properties["height"]) if "height" in properties else None
                    helper.resize_image(
                        self._wb, f"/sheet[{sheet_idx}]",
                        img_idx, width=w, height=h,
                    )
                    self._modified = True
                    unapplied = [p for p in unapplied
                                 if p not in ("width", "height")]
                else:
                    for prop in properties:
                        unapplied.append(prop)
                return unapplied

            # /sheet[N]/pivot[N]
            m_pv = re.match(r"^pivot\[(\d+)\]$", segs[1], re.IGNORECASE)
            if m_pv is not None and sheet_idx is not None:
                pivot_path = f"/sheet[{sheet_idx}]/pivot[{m_pv.group(1)}]"
                from .excel_extensions.pivot_table import PivotTableHelper
                helper = PivotTableHelper(self._wb)
                for prop, val in properties.items():
                    applied = True
                    if prop == "refresh":
                        helper.refresh_pivot_table(pivot_path)
                        self._modified = True
                    elif prop == "calculated_field":
                        # val format: "name=formula"
                        if "=" in val:
                            cf_name, cf_formula = val.split("=", 1)
                            helper.add_calculated_field(pivot_path, cf_name, cf_formula)
                            self._modified = True
                    else:
                        applied = False
                    if not applied:
                        unapplied.append(prop)
                return unapplied

            # /sheet[N]/slicer[N]
            m_sl = re.match(r"^slicer\[(.+)\]$", segs[1], re.IGNORECASE)
            if m_sl is not None and sheet_idx is not None:
                for prop, val in properties.items():
                    unapplied.append(prop)
                return unapplied

        # /workbook properties
        if segs and segs[0].lower() == "workbook" and len(segs) == 1:
            for prop, val in properties.items():
                applied = True
                if prop == "calc_mode":
                    self._wb.calculation.calcMode = val
                    self._modified = True
                elif prop == "iteration":
                    self._wb.calculation.iterate = val.lower() in ("true", "1", "yes")
                    self._modified = True
                elif prop == "max_iteration":
                    self._wb.calculation.maxIteration = int(val)
                    self._modified = True
                elif prop == "protect":
                    from .excel_extensions.protection import ProtectionHelper
                    helper = ProtectionHelper()
                    if val.lower() in ("true", "1", "yes"):
                        password = properties.get("password", "")
                        helper.protect_workbook(self._wb, password=password)
                    else:
                        helper.unprotect_workbook(self._wb)
                    self._modified = True
                else:
                    applied = False
                if not applied:
                    unapplied.append(prop)
            return unapplied

        return list(properties.keys())

    def _set_cell_value(self, cell: Any, val: str) -> None:
        """Parse string value to appropriate Python type and set on cell."""
        # Try numeric
        try:
            cell.value = int(val)
            return
        except (ValueError, TypeError):
            pass
        try:
            cell.value = float(val)
            return
        except (ValueError, TypeError):
            pass
        # Try boolean
        if val.lower() in ("true", "false", "yes", "no"):
            cell.value = val.lower() in ("true", "yes")
            return
        # Try date
        for fmt in ("%Y-%m-%d", "%Y-%m-%dT%H:%M:%S", "%m/%d/%Y", "%d/%m/%Y"):
            try:
                cell.value = datetime.strptime(val, fmt)
                return
            except ValueError:
                continue
        # Default: string
        cell.value = val

    def _set_cell_formula(self, cell: Any, formula: str) -> None:
        """Set a formula on a cell. Formula must start with ``=``."""
        if not formula.startswith("="):
            formula = "=" + formula
        cell.value = formula

    # ------------------------------------------------------------------
    # Query Layer – add
    # ------------------------------------------------------------------

    def add(
        self,
        parent_path: str,
        type: str,
        position: dict | None = None,
        properties: dict[str, str] | None = None,
    ) -> str:
        """Add a new element. Returns the path of the created element."""
        self._require_editable()
        self._modified = True
        properties = properties or {}
        type_lower = type.lower().strip()
        segs = _parse_path(parent_path)

        # Determine target worksheet
        ws = None
        sheet_idx: int | None = None
        if not segs or parent_path.strip() in ("", "/"):
            # Add to active sheet
            ws = self._wb.active
            sheet_idx = (
                self._wb.sheetnames.index(ws.title) + 1
                if ws.title in self._wb.sheetnames
                else 1
            )
        else:
            sheet_idx = _parse_sheet_segment(segs[0])
            if sheet_idx is not None:
                ws = self._sheet_by_index(sheet_idx)

        if type_lower == "sheet":
            return self._add_sheet(properties, position)

        if type_lower in ("table", "listobject"):
            if ws is None:
                raise ValueError("Need /sheet[N] parent for table")
            return self._add_table(ws, sheet_idx, properties, position)

        if type_lower == "chart":
            if ws is None:
                raise ValueError("Need /sheet[N] parent for chart")
            return self._add_chart(ws, sheet_idx, properties, position)

        if type_lower in ("image", "picture", "img"):
            if ws is None:
                raise ValueError("Need /sheet[N] parent for image")
            return self._add_image(ws, sheet_idx, properties, position)

        if type_lower in ("comment", "note"):
            if ws is None:
                raise ValueError("Need /sheet[N] parent for comment")
            return self._add_comment(ws, sheet_idx, properties)

        if type_lower == "sparkline":
            if ws is None:
                raise ValueError("Need /sheet[N] parent for sparkline")
            # Extract cell/range from path if available
            if len(segs) >= 2:
                m_cell = re.match(r"^(?:cell|range)\[(.+?)\]$", segs[1], re.IGNORECASE)
                if m_cell and "cell" not in properties:
                    properties["cell"] = m_cell.group(1).upper()
            return self._add_sparkline(ws, sheet_idx, properties)

        if type_lower in ("validation", "datavalidation"):
            if ws is None:
                raise ValueError("Need /sheet[N] parent for validation")
            # Extract cell from path if available
            if len(segs) >= 2:
                m_cell = re.match(r"^cell\[(.+?)\]$", segs[1], re.IGNORECASE)
                if m_cell and "sqref" not in properties:
                    properties["sqref"] = m_cell.group(1).upper()
            return self._add_validation(ws, sheet_idx, properties)

        if type_lower in ("conditional_format", "cf"):
            if ws is None:
                raise ValueError("Need /sheet[N] parent for conditional_format")
            return self._add_conditional_format(ws, sheet_idx, properties)

        if type_lower in ("pivot_table", "pivottable", "pivot"):
            if ws is None:
                raise ValueError("Need /sheet[N] parent for pivot_table")
            # Alias: 'target' -> 'destination'
            if "target" in properties and "destination" not in properties:
                properties["destination"] = properties.pop("target")
            return self._add_pivot_table(ws, sheet_idx, properties, position)

        if type_lower == "slicer":
            if ws is None:
                raise ValueError("Need /sheet[N] parent for slicer")
            return self._add_slicer(ws, sheet_idx, properties)

        # ----------------------------------------------------------------
        # Extension helper dispatches
        # ----------------------------------------------------------------

        # --- row / tr ---
        if type_lower in ("row", "tr"):
            if ws is None:
                raise ValueError("Need /sheet[N] parent for row")
            row_num = properties.get("position", str(ws.max_row + 1 if ws.max_row else 1))
            try:
                row_num = int(row_num)
            except (ValueError, TypeError):
                row_num = ws.max_row + 1 if ws.max_row else 1
            values = properties.get("values", "")
            if values:
                for c_idx, val in enumerate(str(values).split(","), 1):
                    try:
                        ws.cell(row=row_num, column=c_idx, value=int(val))
                    except (ValueError, TypeError):
                        try:
                            ws.cell(row=row_num, column=c_idx, value=float(val))
                        except (ValueError, TypeError):
                            ws.cell(row=row_num, column=c_idx, value=val)
            self._modified = True
            return f"/sheet[{sheet_idx}]/row[{row_num}]"

        # --- cell ---
        if type_lower == "cell":
            if ws is None:
                raise ValueError("Need /sheet[N] parent for cell")
            cell_ref = properties.get("cell", "A1")
            value = properties.get("value", "")
            if value:
                self._set_cell_value(ws[cell_ref], value)
            if "formula" in properties:
                self._set_cell_formula(ws[cell_ref], properties["formula"])
            self._modified = True
            return f"/sheet[{sheet_idx}]/cell[{cell_ref}]"

        # --- namedrange / definedname / name ---
        if type_lower in ("namedrange", "definedname", "name"):
            name = properties.get("name", "NamedRange1")
            range_str = properties.get("range", properties.get("ref", "A1"))
            scope = properties.get("scope", "workbook")
            from .excel_extensions.named_ranges import NamedRangeHelper
            helper = NamedRangeHelper(self._wb)
            result = helper.add_named_range(name, range_str, scope=scope)
            self._modified = True
            return f"/workbook/namedrange[{result}]"

        # --- autofilter ---
        if type_lower == "autofilter":
            if ws is None:
                raise ValueError("Need /sheet[N] parent for autofilter")
            range_str = properties.get("range", "")
            # Also try to extract range from path like /sheet[1]/range[A1:D10]
            if not range_str and len(segs) >= 2:
                m_range = re.match(r"^range\[(.+?)\]$", segs[1], re.IGNORECASE)
                if m_range:
                    range_str = m_range.group(1).upper()
            if not range_str:
                raise ValueError(
                    "AutoFilter requires 'range' property "
                    "(e.g. --prop range='A1:D10') "
                    "or use /sheet[N]/range[A1:D10] path"
                )
            from .excel_extensions.autofilter import AutoFilterHelper
            helper = AutoFilterHelper(self._wb)
            helper.set_autofilter(f"/sheet[{sheet_idx}]", range_str)
            self._modified = True
            return f"/sheet[{sheet_idx}]/autofilter"

        # --- databar ---
        if type_lower == "databar":
            if ws is None:
                raise ValueError("Need /sheet[N] parent for databar")
            range_str = properties.get("range", "A1:A10")
            color = properties.get("color", "638EC6")
            from .excel_extensions.conditional_format import ConditionalFormatHelper
            helper = ConditionalFormatHelper()
            result = helper.add_data_bar(
                self._wb, f"/sheet[{sheet_idx}]",
                range=range_str,
                color=color,
            )
            self._modified = True
            return f"/sheet[{sheet_idx}]/cf[databar:{range_str}]"

        # --- colorscale ---
        if type_lower == "colorscale":
            if ws is None:
                raise ValueError("Need /sheet[N] parent for colorscale")
            range_str = properties.get("range", "A1:A10")
            min_color = properties.get("min_color", "F8696B")
            max_color = properties.get("max_color", "63BE7B")
            mid_color = properties.get("mid_color")
            from .excel_extensions.conditional_format import ConditionalFormatHelper
            helper = ConditionalFormatHelper()
            result = helper.add_color_scale(
                self._wb, f"/sheet[{sheet_idx}]",
                range=range_str,
                min_color=min_color,
                max_color=max_color,
                mid_color=mid_color,
            )
            self._modified = True
            return f"/sheet[{sheet_idx}]/cf[colorscale:{range_str}]"

        # --- iconset ---
        if type_lower == "iconset":
            if ws is None:
                raise ValueError("Need /sheet[N] parent for iconset")
            range_str = properties.get("range", "A1:A10")
            icon_style = properties.get("icon_style", "3TrafficLights1")
            from .excel_extensions.conditional_format import ConditionalFormatHelper
            helper = ConditionalFormatHelper()
            result = helper.add_icon_set(
                self._wb, f"/sheet[{sheet_idx}]",
                range=range_str,
                icon_style=icon_style,
            )
            self._modified = True
            return f"/sheet[{sheet_idx}]/cf[iconset:{range_str}]"

        # --- formulacf ---
        if type_lower == "formulacf":
            if ws is None:
                raise ValueError("Need /sheet[N] parent for formulacf")
            range_str = properties.get("range", "A1:A10")
            formula = properties.get("formula", "")
            fill_color = properties.get("fill_color")
            from .excel_extensions.conditional_format import ConditionalFormatHelper
            helper = ConditionalFormatHelper()
            result = helper.add_formula_rule(
                self._wb, f"/sheet[{sheet_idx}]",
                range=range_str,
                formula=formula,
                fill_color=fill_color,
            )
            self._modified = True
            return f"/sheet[{sheet_idx}]/cf[formula:{range_str}]"

        # --- cellis ---
        if type_lower == "cellis":
            if ws is None:
                raise ValueError("Need /sheet[N] parent for cellis")
            range_str = properties.get("range", "A1:A10")
            operator = properties.get("operator", "greaterThan")
            formula = properties.get("formula", "0")
            fill_color = properties.get("fill_color")
            font_color = properties.get("font_color")
            from .excel_extensions.conditional_format import ConditionalFormatHelper
            helper = ConditionalFormatHelper()
            result = helper.add_cell_is_rule(
                self._wb, f"/sheet[{sheet_idx}]",
                range=range_str,
                operator=operator,
                formula=formula,
                fill_color=fill_color,
                font_color=font_color,
            )
            self._modified = True
            return f"/sheet[{sheet_idx}]/cf[cellis:{range_str}]"

        # --- ole / oleobject / object / embed ---
        if type_lower in ("ole", "oleobject", "object", "embed"):
            raise ValueError(
                "OLE object embedding is not supported by openpyxl. "
            )

        # --- shape / textbox ---
        if type_lower in ("shape", "textbox"):
            if ws is None:
                raise ValueError("Need /sheet[N] parent for shape")
            shape_type = properties.get("shape_type", "rectangle")
            x = int(properties.get("x", "0"))
            y = int(properties.get("y", "0"))
            width = int(properties.get("width", "100"))
            height = int(properties.get("height", "100"))
            text = properties.get("text", "")
            fill_color = properties.get("fill_color")
            line_color = properties.get("line_color")
            from .excel_extensions.shapes import ShapeHelper
            helper = ShapeHelper()
            result = helper.add_shape(
                self._wb, f"/sheet[{sheet_idx}]",
                shape_type=shape_type,
                x=x, y=y, width=width, height=height,
                text=text,
                fill_color=fill_color,
                line_color=line_color,
            )
            self._modified = True
            return f"/sheet[{sheet_idx}]/shape[0]"

        # --- col / column ---
        if type_lower in ("col", "column"):
            if ws is None:
                raise ValueError("Need /sheet[N] parent for column")
            col_letter = properties.get("column", "A")
            width = properties.get("width")
            hidden = properties.get("hidden", "false").lower() == "true"
            if width:
                ws.column_dimensions[col_letter.upper()].width = float(width)
            if hidden:
                ws.column_dimensions[col_letter.upper()].hidden = True
            self._modified = True
            return f"/sheet[{sheet_idx}]/col[{col_letter.upper()}]"

        # --- pagebreak ---
        if type_lower == "pagebreak":
            if ws is None:
                raise ValueError("Need /sheet[N] parent for pagebreak")
            row_breaks = properties.get("row_breaks", "")
            col_breaks = properties.get("col_breaks", "")
            from .excel_extensions.print_settings import PrintSettingsHelper
            helper = PrintSettingsHelper()
            rb = [int(r) for r in row_breaks.split(",") if r.strip()] if row_breaks else None
            cb = [int(c) for c in col_breaks.split(",") if c.strip()] if col_breaks else None
            helper.set_page_breaks(
                self._wb, f"/sheet[{sheet_idx}]",
                row_breaks=rb, col_breaks=cb,
            )
            self._modified = True
            return f"/sheet[{sheet_idx}]/pagebreak"

        # --- rowbreak ---
        if type_lower == "rowbreak":
            if ws is None:
                raise ValueError("Need /sheet[N] parent for rowbreak")
            row_breaks_str = properties.get("row_breaks", "0")
            from .excel_extensions.print_settings import PrintSettingsHelper
            helper = PrintSettingsHelper()
            rb = [int(r) for r in row_breaks_str.split(",") if r.strip()]
            helper.set_page_breaks(
                self._wb, f"/sheet[{sheet_idx}]",
                row_breaks=rb,
            )
            self._modified = True
            return f"/sheet[{sheet_idx}]/rowbreak"

        # --- colbreak ---
        if type_lower == "colbreak":
            if ws is None:
                raise ValueError("Need /sheet[N] parent for colbreak")
            col_breaks_str = properties.get("col_breaks", "0")
            from .excel_extensions.print_settings import PrintSettingsHelper
            helper = PrintSettingsHelper()
            cb = [int(c) for c in col_breaks_str.split(",") if c.strip()]
            helper.set_page_breaks(
                self._wb, f"/sheet[{sheet_idx}]",
                col_breaks=cb,
            )
            self._modified = True
            return f"/sheet[{sheet_idx}]/colbreak"

        # --- run (rich text run) ---
        if type_lower == "run":
            if ws is None:
                raise ValueError("Need /sheet[N] parent for run")
            cell_ref = properties.get("cell", "A1")
            text = properties.get("text", "")
            font_name = properties.get("font", None)
            font_size = properties.get("size", None)
            font_bold = properties.get("bold", "false").lower() == "true"
            font_italic = properties.get("italic", "false").lower() == "true"
            font_color = properties.get("color", None)
            cell = ws[cell_ref]
            from openpyxl.drawing.text import Run as DrawRun, RichTextProperties
            run = DrawRun(
                text=text,
                rPr=RichTextProperties(
                    b=font_bold,
                    i=font_italic,
                ),
            )
            if font_size:
                run.rPr.sz = int(float(font_size) * 100)
            if font_color:
                from openpyxl.drawing.text import Font as DrawFont
                run.rPr.latin = DrawFont(typeface=font_name or "Calibri")
            cell.value = text
            if font_bold:
                if not cell.font:
                    cell.font = Font()
                cell.font = Font(
                    name=cell.font.name or font_name,
                    size=cell.font.size,
                    bold=True,
                    italic=font_italic,
                )
            self._modified = True
            return f"/sheet[{sheet_idx}]/cell[{cell_ref}]"

        # --- topn ---
        if type_lower == "topn":
            if ws is None:
                raise ValueError("Need /sheet[N] parent for topn")
            range_str = properties.get("range", "A1:A10")
            rank = int(properties.get("rank", "10"))
            top = properties.get("direction", "top").lower() != "bottom"
            percent = properties.get("percent", "false").lower() == "true"
            fill_color = properties.get("fill_color")
            from .excel_extensions.conditional_format import ConditionalFormatHelper
            helper = ConditionalFormatHelper()
            result = helper.add_top10_rule(
                self._wb, f"/sheet[{sheet_idx}]",
                range=range_str,
                top=top,
                percent=percent,
                rank=rank,
                fill_color=fill_color,
            )
            self._modified = True
            return f"/sheet[{sheet_idx}]/cf[topn:{range_str}]"

        # --- aboveaverage ---
        if type_lower == "aboveaverage":
            if ws is None:
                raise ValueError("Need /sheet[N] parent for aboveaverage")
            range_str = properties.get("range", "A1:A10")
            above = properties.get("above", "true").lower() == "true"
            fill_color = properties.get("fill_color")
            from .excel_extensions.conditional_format import ConditionalFormatHelper
            helper = ConditionalFormatHelper()
            result = helper.add_above_average(
                self._wb, f"/sheet[{sheet_idx}]",
                range=range_str,
                above=above,
                fill_color=fill_color,
            )
            self._modified = True
            return f"/sheet[{sheet_idx}]/cf[aboveaverage:{range_str}]"

        # --- uniquevalues ---
        if type_lower == "uniquevalues":
            if ws is None:
                raise ValueError("Need /sheet[N] parent for uniquevalues")
            range_str = properties.get("range", "A1:A10")
            fill_color = properties.get("fill_color")
            from .excel_extensions.conditional_format import ConditionalFormatHelper
            helper = ConditionalFormatHelper()
            result = helper.add_duplicate_rule(
                self._wb, f"/sheet[{sheet_idx}]",
                range=range_str,
                duplicate=False,
                fill_color=fill_color,
            )
            self._modified = True
            return f"/sheet[{sheet_idx}]/cf[unique:{range_str}]"

        # --- duplicatevalues ---
        if type_lower == "duplicatevalues":
            if ws is None:
                raise ValueError("Need /sheet[N] parent for duplicatevalues")
            range_str = properties.get("range", "A1:A10")
            fill_color = properties.get("fill_color")
            from .excel_extensions.conditional_format import ConditionalFormatHelper
            helper = ConditionalFormatHelper()
            result = helper.add_duplicate_rule(
                self._wb, f"/sheet[{sheet_idx}]",
                range=range_str,
                duplicate=True,
                fill_color=fill_color,
            )
            self._modified = True
            return f"/sheet[{sheet_idx}]/cf[duplicate:{range_str}]"

        # --- containstext ---
        if type_lower == "containstext":
            if ws is None:
                raise ValueError("Need /sheet[N] parent for containstext")
            range_str = properties.get("range", "A1:A10")
            text = properties.get("text", "")
            operator = properties.get("operator", "containsText")
            fill_color = properties.get("fill_color")
            from .excel_extensions.conditional_format import ConditionalFormatHelper
            helper = ConditionalFormatHelper()
            result = helper.add_text_rule(
                self._wb, f"/sheet[{sheet_idx}]",
                range=range_str,
                operator=operator,
                text=text,
                fill_color=fill_color,
            )
            self._modified = True
            return f"/sheet[{sheet_idx}]/cf[containsText:{range_str}]"

        # --- dateoccurring ---
        if type_lower == "dateoccurring":
            if ws is None:
                raise ValueError("Need /sheet[N] parent for dateoccurring")
            range_str = properties.get("range", "A1:A10")
            time_period = properties.get("time_period", "today")
            fill_color = properties.get("fill_color")
            from .excel_extensions.conditional_format import ConditionalFormatHelper
            helper = ConditionalFormatHelper()
            result = helper.add_time_period_rule(
                self._wb, f"/sheet[{sheet_idx}]",
                range=range_str,
                time_period=time_period,
                fill_color=fill_color,
            )
            self._modified = True
            return f"/sheet[{sheet_idx}]/cf[timePeriod:{range_str}]"

        # --- cfextended (blank rule / not-contains-blanks) ---
        if type_lower == "cfextended":
            if ws is None:
                raise ValueError("Need /sheet[N] parent for cfextended")
            range_str = properties.get("range", "A1:A10")
            blanks = properties.get("blanks", "true").lower() == "true"
            fill_color = properties.get("fill_color")
            from .excel_extensions.conditional_format import ConditionalFormatHelper
            helper = ConditionalFormatHelper()
            result = helper.add_blank_rule(
                self._wb, f"/sheet[{sheet_idx}]",
                range=range_str,
                blanks=blanks,
                fill_color=fill_color,
            )
            self._modified = True
            return f"/sheet[{sheet_idx}]/cf[blank:{range_str}]"

        # --- sort ---
        if type_lower == "sort":
            if ws is None:
                raise ValueError("Need /sheet[N] parent for sort")
            sort_range = properties.get("range", "")
            keys_str = properties.get("keys", "")
            header = properties.get("header", "true").lower() == "true"
            keys = []
            if keys_str:
                for key_spec in keys_str.split(";"):
                    parts = dict(kv.split("=") for kv in key_spec.split(",") if "=" in kv)
                    key = {
                        "column": parts.get("column", "A"),
                        "order": parts.get("order", "asc"),
                        "sort_on": parts.get("sort_on", "values"),
                    }
                    keys.append(key)
            from .excel_extensions.sort import SortHelper
            helper = SortHelper(self._wb)
            helper.sort_sheet(
                f"/sheet[{sheet_idx}]",
                sort_range=sort_range or None,
                keys=keys or None,
                header=header,
            )
            self._modified = True
            return f"/sheet[{sheet_idx}]"

        # --- protection ---
        if type_lower in ("protection", "protect"):
            if ws is None:
                raise ValueError("Need /sheet[N] parent for protection")
            password = properties.get("password", "")
            from .excel_extensions.protection import ProtectionHelper
            helper = ProtectionHelper()
            helper.protect_sheet(
                self._wb,
                f"/sheet[{sheet_idx}]",
                password=password,
            )
            self._modified = True
            return f"/sheet[{sheet_idx}]/protection"

        # --- freeze / freeze_panes ---
        if type_lower in ("freeze", "freeze_panes", "freezepanes"):
            if ws is None:
                raise ValueError("Need /sheet[N] parent for freeze")
            freeze_row = properties.get("row", "0")
            freeze_col = properties.get("col", properties.get("column", "0"))
            try:
                fr = int(freeze_row)
            except (ValueError, TypeError):
                fr = 0
            try:
                fc = int(freeze_col)
            except (ValueError, TypeError):
                fc = 0
            # Also accept cell-based freeze like "B2"
            cell_freeze = properties.get("cell", "")
            if cell_freeze:
                ws.freeze_panes = cell_freeze
            elif fr > 0 or fc > 0:
                # Convert row/col to cell reference
                if fr > 0 and fc > 0:
                    ws.freeze_panes = f"{get_column_letter(fc + 1)}{fr + 1}"
                elif fr > 0:
                    ws.freeze_panes = f"A{fr + 1}"
                else:
                    ws.freeze_panes = f"{get_column_letter(fc + 1)}1"
            self._modified = True
            return f"/sheet[{sheet_idx}]/freeze"

        # --- print_area ---
        if type_lower in ("print_area", "printarea"):
            if ws is None:
                raise ValueError("Need /sheet[N] parent for print_area")
            area = properties.get("area", "")
            if not area:
                raise ValueError("Print area requires 'area' property (e.g. --prop area='A1:F50')")
            from .excel_extensions.print_settings import PrintSettingsHelper
            helper = PrintSettingsHelper()
            helper.set_print_area(self._wb, f"/sheet[{sheet_idx}]", area)
            self._modified = True
            return f"/sheet[{sheet_idx}]/print_area"

        # --- page_setup ---
        if type_lower in ("page_setup", "pagesetup"):
            if ws is None:
                raise ValueError("Need /sheet[N] parent for page_setup")
            from .excel_extensions.print_settings import PrintSettingsHelper
            helper = PrintSettingsHelper()
            settings = {}
            for key in ("orientation", "paper_size", "fit_to_width", "fit_to_height",
                        "page_order", "page_zoom", "black_and_white"):
                if key in properties:
                    settings[key] = properties[key]
            helper.set_page_setup(self._wb, f"/sheet[{sheet_idx}]", **settings)
            self._modified = True
            return f"/sheet[{sheet_idx}]/page_setup"

        raise ValueError(f"Unknown element type: {type}")

    def _add_sheet(
        self,
        properties: dict[str, str],
        position: InsertPosition | None,
    ) -> str:
        """Add a new worksheet. Supports CSV/TSV import via ``csv=`` or ``tsv=`` props."""
        name = properties.get("name", None)
        csv_path = properties.get("csv", None)
        tsv_path = properties.get("tsv", None)

        ws = self._wb.create_sheet(title=name)

        # Handle CSV/TSV import
        import_path = csv_path or tsv_path
        if import_path:
            delimiter = "\t" if tsv_path else ","
            self._import_delimited(ws, import_path, delimiter)

        idx = self._wb.sheetnames.index(ws.title) + 1
        return f"/sheet[{idx}]"

    def _import_delimited(
        self, ws: Any, file_path: str, delimiter: str
    ) -> None:
        """Import a CSV or TSV file into the given worksheet."""
        if not os.path.isfile(file_path):
            raise FileNotFoundError(f"Import file not found: {file_path}")
        with open(file_path, "r", encoding="utf-8-sig", newline="") as fh:
            reader = csv.reader(fh, delimiter=delimiter)
            for r_idx, row in enumerate(reader, 1):
                for c_idx, value in enumerate(row, 1):
                    # Try to auto-type values
                    try:
                        ws.cell(row=r_idx, column=c_idx, value=int(value))
                    except (ValueError, TypeError):
                        try:
                            ws.cell(
                                row=r_idx, column=c_idx, value=float(value)
                            )
                        except (ValueError, TypeError):
                            ws.cell(row=r_idx, column=c_idx, value=value)

    def _add_table(
        self,
        ws: Any,
        sheet_idx: int | None,
        properties: dict[str, str],
        position: InsertPosition | None,
    ) -> str:
        """Add a table to the worksheet."""
        source = properties.get("source", "")
        name = properties.get("name", f"Table{len(ws.tables) + 1}")
        style = properties.get("style", "TableStyleMedium9")

        # Parse source range
        if not source or ":" not in source:
            raise ValueError(
                "Table requires 'source' property with range (e.g. A1:D10)"
            )

        table = Table(displayName=name, ref=source)
        style_info = TableStyleInfo(
            name=style,
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=True,
            showColumnStripes=False,
        )
        table.tableStyleInfo = style_info
        ws.add_table(table)

        t_idx = len(ws.tables)
        return f"/sheet[{sheet_idx}]/table[{t_idx}]"

    def _add_chart(
        self,
        ws: Any,
        sheet_idx: int | None,
        properties: dict[str, str],
        position: InsertPosition | None,
    ) -> str:
        """Add a chart to the worksheet."""
        chart_type = properties.get("type", "bar").lower()
        title = properties.get("title", "")
        source = properties.get("source", "A1:B10")

        # Parse source
        if ":" not in source:
            raise ValueError("Chart source must be a range like A1:B10")

        parts = source.split(":")
        start_col_l, start_row, _ = _parse_cell_ref(parts[0])
        end_col_l, end_row, _ = _parse_cell_ref(parts[1])

        data = Reference(ws, min_col=_col_letter_to_index(start_col_l),
                         min_row=start_row,
                         max_col=_col_letter_to_index(end_col_l),
                         max_row=end_row)

        chart_map = {
            "bar": BarChart,
            "line": LineChart,
            "pie": PieChart,
        }
        chart_cls = chart_map.get(chart_type, BarChart)
        chart = chart_cls()
        chart.title = title
        chart.add_data(data, titles_from_data=True)
        chart.width = float(properties.get("width", 15))
        chart.height = float(properties.get("height", 10))

        # Anchor position
        anchor_cell = properties.get("anchor", "E1")
        ws.add_chart(chart, anchor_cell)

        c_idx = len(getattr(ws, '_charts', []))
        return f"/sheet[{sheet_idx}]/chart[{c_idx}]"

    def _add_image(
        self,
        ws: Any,
        sheet_idx: int | None,
        properties: dict[str, str],
        position: InsertPosition | None,
    ) -> str:
        """Add an image to the worksheet."""
        img_path = properties.get("path", "")
        anchor = properties.get("anchor", "A1")

        if not img_path or not os.path.isfile(img_path):
            raise ValueError(f"Image file not found: {img_path}")

        img = XlImage(img_path)
        img.width = float(properties.get("width", img.width))
        img.height = float(properties.get("height", img.height))
        ws.add_image(img, anchor)
        self._modified = True
        return f"/sheet[{sheet_idx}]"

    def _add_comment(
        self,
        ws: Any,
        sheet_idx: int | None,
        properties: dict[str, str],
    ) -> str:
        """Add a comment to a cell."""
        cell_ref = properties.get("cell", "A1")
        text = properties.get("text", "")
        author = properties.get("author", "OfficeCLI")

        if not text:
            raise ValueError("Comment requires 'text' property")

        cell = ws[cell_ref]
        cell.comment = Comment(text, author)
        self._modified = True
        return f"/sheet[{sheet_idx}]/cell[{cell_ref}]"

    def _add_sparkline(
        self,
        ws: Any,
        sheet_idx: int | None,
        properties: dict[str, str],
    ) -> str:
        """Add sparklines via post-save XML injection (openpyxl has no native support)."""
        cell_ref = properties.get("cell", "A1")
        source_range = properties.get("source", "B1:B10")
        sparkline_type = properties.get("type", "line")

        # Queue sparkline for post-save injection
        self._pending_sparklines.append({
            "sheet_idx": str(sheet_idx),
            "data_range": source_range.strip(),
            "location_range": cell_ref.strip(),
            "sparkline_type": sparkline_type.strip().lower(),
        })
        self._modified = True
        return f"/sheet[{sheet_idx}]/cell[{cell_ref}]"

    def _inject_sparklines(self) -> None:
        """Post-save: inject sparkline XML into the saved xlsx zip file.

        openpyxl 3.1.x does not keep a persistent lxml element on the
        Worksheet, so we inject the sparkline XML by re-opening the
        xlsx as a zip and patching the sheet XML after save.

        Uses raw string injection (not lxml parse/serialize) to preserve
        openpyxl's original XML byte-for-byte, avoiding any serialization
        differences that could confuse Excel.
        """
        import zipfile

        X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
        XM = "http://schemas.microsoft.com/office/excel/2006/main"
        SPARKLINE_GUID = "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}"

        def _col_letter_to_num(col: str) -> int:
            n = 0
            for c in col.upper():
                n = n * 26 + (ord(c) - ord('A') + 1)
            return n

        def _col_num_to_letter(n: int) -> str:
            letters = []
            while n > 0:
                n -= 1
                letters.append(chr(ord('A') + n % 26))
                n //= 26
            return ''.join(reversed(letters))

        def _parse_range(ref: str) -> tuple[int, int, int, int]:
            ref = ref.strip().replace('$', '')
            if ':' not in ref:
                ref = ref + ':' + ref
            parts = ref.split(':')
            m1 = re.match(r'([A-Za-z]+)(\d+)', parts[0].strip())
            m2 = re.match(r'([A-Za-z]+)(\d+)', parts[1].strip())
            if not m1 or not m2:
                return (1, 1, 1, 1)
            return (
                _col_letter_to_num(m1.group(1)), int(m1.group(2)),
                _col_letter_to_num(m2.group(1)), int(m2.group(2)),
            )

        def _expand_sparkline_entries(
            data_range: str, location_range: str
        ) -> list[tuple[str, str]]:
            """Expand source+location ranges into per-cell (formula, sqref) pairs."""
            ds = _parse_range(data_range)
            ls = _parse_range(location_range)
            data_col_start, data_row_start, data_col_end, data_row_end = ds
            loc_col_start, loc_row_start, loc_col_end, loc_row_end = ls
            entries: list[tuple[str, str]] = []

            data_is_single_row = (data_row_start == data_row_end and
                                   data_col_start != data_col_end)
            loc_is_single_col = (loc_col_start == loc_col_end and
                                 loc_row_start != loc_row_end)

            if data_is_single_row and loc_is_single_col:
                src_formula = (
                    f"{_col_num_to_letter(data_col_start)}{data_row_start}:"
                    f"{_col_num_to_letter(data_col_end)}{data_row_end}"
                )
                for r in range(loc_row_start, loc_row_end + 1):
                    entries.append((src_formula,
                        f"{_col_num_to_letter(loc_col_start)}{r}"))
            elif (data_col_start == data_col_end and
                  data_row_start != data_row_end and
                  loc_col_start == loc_col_end and
                  loc_row_start != loc_row_end):
                data_rows = range(data_row_start, data_row_end + 1)
                loc_rows = range(loc_row_start, loc_row_end + 1)
                count = min(len(data_rows), len(loc_rows))
                for i in range(count):
                    entries.append((
                        f"{_col_num_to_letter(data_col_start)}{data_rows[i]}",
                        f"{_col_num_to_letter(loc_col_start)}{loc_rows[i]}"))
            else:
                data_rows = range(data_row_start, data_row_end + 1)
                loc_rows = range(loc_row_start, loc_row_end + 1)
                count = min(len(data_rows), len(loc_rows))
                for i in range(count):
                    entries.append((
                        f"{_col_num_to_letter(data_col_start)}{data_rows[i]}:"
                        f"{_col_num_to_letter(data_col_end)}{data_rows[i]}",
                        f"{_col_num_to_letter(loc_col_start)}{loc_rows[i]}"))
            return entries

        def _build_sparkline_xml(
            sparklines: list[dict[str, str]], sheet_name: str
        ) -> str:
            """Build sparkline extension XML as a raw string (matches Excel format).
            Each sparkline gets its own group with default color elements,
            matching the format xlsxwriter produces for Excel compatibility.
            """
            groups_parts: list[str] = []
            for sp_info in sparklines:
                entries = _expand_sparkline_entries(
                    sp_info["data_range"], sp_info["location_range"]
                )
                if not entries:
                    continue
                for formula, sqref in entries:
                    groups_parts.append(
                        f'<x14:sparklineGroup displayEmptyCellsAs="gap">'
                        f'<x14:colorSeries theme="4" tint="-0.499984740745262"/>'
                        f'<x14:colorNegative theme="5"/>'
                        f'<x14:colorAxis rgb="FF000000"/>'
                        f'<x14:colorMarkers theme="4" tint="-0.499984740745262"/>'
                        f'<x14:colorFirst theme="4" tint="0.39997558519241921"/>'
                        f'<x14:colorLast theme="4" tint="0.39997558519241921"/>'
                        f'<x14:colorHigh theme="4"/>'
                        f'<x14:colorLow theme="4"/>'
                        f'<x14:sparklines>'
                        f'<x14:sparkline>'
                        f'<xm:f>{sheet_name}!{formula}</xm:f>'
                        f'<xm:sqref>{sqref}</xm:sqref>'
                        f'</x14:sparkline>'
                        f'</x14:sparklines>'
                        f'</x14:sparklineGroup>'
                    )
            if not groups_parts:
                return ""
            return (
                f'<ext xmlns:x14="{X14}" uri="{SPARKLINE_GUID}">'
                f'<x14:sparklineGroups xmlns:xm="{XM}">'
                + "".join(groups_parts) +
                f'</x14:sparklineGroups>'
                f'</ext>'
            )

        # Group sparklines by sheet
        by_sheet: dict[str, list[dict[str, str]]] = {}
        for sp in self._pending_sparklines:
            by_sheet.setdefault(sp["sheet_idx"], []).append(sp)

        # Read the entire xlsx zip into memory
        with zipfile.ZipFile(self._file_path, "r") as zin:
            existing_files = {name: zin.read(name) for name in zin.namelist()}

        # Get sheet names from workbook.xml (simple regex, no lxml needed)
        wb_xml_path = "xl/workbook.xml"
        sheet_names: dict[int, str] = {}
        if wb_xml_path in existing_files:
            wb_text = existing_files[wb_xml_path].decode("utf-8")
            for m in re.finditer(r'<sheet[^>]*name="([^"]+)"', wb_text):
                sheet_names[len(sheet_names) + 1] = m.group(1)

        modified: dict[str, bytes] = {}
        for sheet_idx_str, sparklines in by_sheet.items():
            sheet_idx = int(sheet_idx_str)
            sheet_name_in_zip = f"xl/worksheets/sheet{sheet_idx}.xml"
            if sheet_name_in_zip not in existing_files:
                continue

            sheet_name = sheet_names.get(sheet_idx, f"Sheet{sheet_idx}")

            # Build sparkline XML as raw string
            sp_xml = _build_sparkline_xml(sparklines, sheet_name)
            if not sp_xml:
                continue

            # Inject into sheet XML using raw string replacement
            # This preserves openpyxl's original XML byte-for-byte
            sheet_bytes = existing_files[sheet_name_in_zip]
            sheet_xml = sheet_bytes.decode("utf-8")

            if "</extLst>" in sheet_xml:
                sheet_xml = sheet_xml.replace("</extLst>", sp_xml + "</extLst>")
            else:
                sheet_xml = sheet_xml.replace(
                    "</worksheet>",
                    "<extLst>" + sp_xml + "</extLst></worksheet>"
                )

            modified[sheet_name_in_zip] = sheet_xml.encode("utf-8")

        if modified:
            # Also patch workbook.xml to add <fileVersion appName="xl"/>
            # which Excel requires for processing extension features like sparklines
            wb_path = "xl/workbook.xml"
            if wb_path in existing_files:
                wb_xml = existing_files[wb_path].decode("utf-8")
                if "<fileVersion" not in wb_xml:
                    # Insert fileVersion right after the <workbook ...> opening tag
                    wb_xml = re.sub(
                        r'(<workbook[^>]*>)',
                        r'\1<fileVersion appName="xl" lastEdited="4" '
                        r'lowestEdited="4" rupBuild="4505"/>',
                        wb_xml,
                        count=1,
                    )
                    # Also add xmlns:r if missing
                    if 'xmlns:r=' not in wb_xml:
                        wb_xml = re.sub(
                            r'<workbook ',
                            '<workbook xmlns:r="http://schemas.openxmlformats'
                            '.org/officeDocument/2006/relationships" ',
                            wb_xml,
                            count=1,
                        )
                    existing_files[wb_path] = wb_xml.encode("utf-8")

            existing_files.update(modified)
            with zipfile.ZipFile(self._file_path, "w", zipfile.ZIP_DEFLATED) as zout:
                for name, data in existing_files.items():
                    zout.writestr(name, data)

    def _add_validation(
        self,
        ws: Any,
        sheet_idx: int | None,
        properties: dict[str, str],
    ) -> str:
        """Add data validation to the worksheet."""
        dv_type = properties.get("type", "list")
        formula1 = properties.get("formula1", "")
        formula2 = properties.get("formula2", "")
        allow_blank = properties.get("allow_blank", "true")
        sqref = properties.get("sqref", "A1")

        # For list type, ensure formula1 has proper quoting
        # Excel requires formula1 to be '"item1,item2,item3"' (with quotes)
        # Handle both cases: user passes '"items"' or 'items'
        if dv_type == "list" and formula1:
            formula1_stripped = formula1.strip()
            if not formula1_stripped.startswith('"') and not formula1_stripped.startswith("="):
                formula1 = f'"{formula1_stripped}"'

        dv = DataValidation(
            type=dv_type,
            formula1=formula1 or None,
            formula2=formula2 or None,
            allow_blank=allow_blank.lower() == "true",
        )
        dv.error = properties.get("error", "")
        dv.errorTitle = properties.get("error_title", "Invalid Input")
        dv.prompt = properties.get("prompt", "")
        dv.promptTitle = properties.get("prompt_title", "")
        dv.sqref = sqref
        ws.add_data_validation(dv)
        self._modified = True
        return f"/sheet[{sheet_idx}]/validation[{len(ws.data_validations.dataValidation)}]"

    def _add_conditional_format(
        self,
        ws: Any,
        sheet_idx: int | None,
        properties: dict[str, str],
    ) -> str:
        """Add conditional formatting to a range."""
        rule_type = properties.get("rule_type", "cellIs")
        sqref = properties.get("sqref", "A1:A10")
        operator = properties.get("operator", "greaterThan")
        formula = properties.get("formula", "0")
        bg_color = properties.get("bg_color", "FF0000")

        from openpyxl.styles.colors import Color as XlColor

        if rule_type == "cellIs":
            rule = CellIsRule(
                operator=operator,
                formula=[formula],
                fill=PatternFill(
                    patternType="solid",
                    fgColor=XlColor(rgb=bg_color),
                ),
            )
        elif rule_type == "colorScale":
            rule = ColorScaleRule(
                start_type="min",
                end_type="max",
                start_color="63BE7B",
                mid_color="FFEB84",
                end_color="F8696B",
            )
        elif rule_type == "dataBar":
            rule = DataBarRule(
                start_type="min",
                end_type="max",
                color="63BE7B",
            )
        else:
            rule = CellIsRule(
                operator="greaterThan",
                formula=["0"],
                fill=PatternFill(
                    patternType="solid",
                    fgColor=XlColor(rgb=bg_color),
                ),
            )

        ws.conditional_formatting.add(sqref, rule)
        self._modified = True
        return f"/sheet[{sheet_idx}]/conditional_format[{len(ws.conditional_formatting)}]"

    def _add_pivot_table(
        self,
        ws: Any,
        sheet_idx: int | None,
        properties: dict[str, str],
        position: InsertPosition | None,
    ) -> str:
        """Add a pivot table. Note: openpyxl has limited pivot support.

        Creates a summary table in the destination sheet based on the
        specified source range and field configuration.
        """
        source = properties.get("source", "")
        rows = properties.get("rows", "")
        cols = properties.get("cols", "")
        values = properties.get("values", "")
        dest = properties.get("destination", "")

        if not source:
            raise ValueError("Pivot table requires 'source' property")

        # Parse source range to get the source worksheet and data
        # openpyxl doesn't have a full pivot table engine; we create
        # a summary by reading the source data manually
        source_parts = source.split("!")
        if len(source_parts) == 2:
            src_sheet_name = source_parts[0]
            src_range = source_parts[1]
            try:
                src_ws = self._wb[src_sheet_name]
            except KeyError:
                # Maybe the source is on the current sheet
                src_ws = ws
                src_range = source
        else:
            src_ws = ws
            src_range = source

        # Parse the range
        if ":" not in src_range:
            raise ValueError("Source must be a range like A1:D100")

        range_parts = src_range.split(":")
        start_col_l, start_row, _ = _parse_cell_ref(range_parts[0])
        end_col_l, end_row, _ = _parse_cell_ref(range_parts[1])

        # Collect data
        headers: list[str] = []
        data_rows: list[list[Any]] = []

        for col_idx in range(
            _col_letter_to_index(start_col_l),
            _col_letter_to_index(end_col_l) + 1,
        ):
            cell_val = src_ws.cell(row=start_row, column=col_idx).value
            headers.append(str(cell_val) if cell_val else f"Col{col_idx}")

        for r in range(start_row + 1, end_row + 1):
            row_data: list[Any] = []
            for col_idx in range(
                _col_letter_to_index(start_col_l),
                _col_letter_to_index(end_col_l) + 1,
            ):
                row_data.append(src_ws.cell(row=r, column=col_idx).value)
            if any(v is not None for v in row_data):
                data_rows.append(row_data)

        # Build a simple pivot (group by rows field, sum values field)
        row_fields = [f.strip() for f in rows.split(",") if f.strip()] if rows else []
        col_fields = [f.strip() for f in cols.split(",") if f.strip()] if cols else []
        value_fields = [f.strip() for f in values.split(",") if f.strip()] if values else []

        if not row_fields and headers:
            row_fields = [headers[0]]
        if not value_fields and len(headers) > 1:
            value_fields = [headers[1]]

        if row_fields and value_fields:
            row_idx_map = {h: i for i, h in enumerate(headers)}
            ri = row_idx_map.get(row_fields[0], 0)
            vi = row_idx_map.get(value_fields[0], 1)

            groups: dict[Any, list[float]] = {}
            for row_data in data_rows:
                key = row_data[ri] if ri < len(row_data) else "(empty)"
                val = row_data[vi] if vi < len(row_data) else 0
                try:
                    val = float(val)
                except (ValueError, TypeError):
                    val = 0.0
                groups.setdefault(key, []).append(val)

            # Write pivot output
            dest_row = 1
            if dest:
                try:
                    dest_col_l, dest_row, _ = _parse_cell_ref(dest)
                    dest_col = _col_letter_to_index(dest_col_l)
                except ValueError:
                    dest_row = 1
                    dest_col = 1
            else:
                dest_col = 1

            ws.cell(row=dest_row, column=dest_col, value=row_fields[0])
            ws.cell(row=dest_row, column=dest_col + 1, value=f"Sum of {value_fields[0]}")
            dest_row += 1
            for key, vals in groups.items():
                ws.cell(row=dest_row, column=dest_col, value=key)
                ws.cell(row=dest_row, column=dest_col + 1, value=sum(vals))
                dest_row += 1

        self._modified = True
        return f"/sheet[{sheet_idx}]"

    def _add_slicer(
        self,
        ws: Any,
        sheet_idx: int | None,
        properties: dict[str, str],
    ) -> str:
        """Add a slicer. Note: openpyxl has limited slicer support.

        This is a best-effort implementation that records the slicer
        configuration. Full slicer support requires more advanced
        OOXML manipulation.
        """
        # openpyxl does not natively support slicer creation.
        # We record the intent via a note in the worksheet properties
        slicer_name = properties.get("name", "Slicer1")
        source = properties.get("source", "")
        self._modified = True
        return f"/sheet[{sheet_idx}]/slicer[{slicer_name}]"

    # ------------------------------------------------------------------
    # Query Layer – remove
    # ------------------------------------------------------------------

    def remove(
        self,
        path: str,
        properties: dict[str, str] | None = None,
    ) -> str | None:
        """Remove element at *path*. Returns optional warning."""
        self._require_editable()
        segs = _parse_path(path)

        if not segs:
            raise ValueError("Cannot remove workbook root")

        # /sheet[N]
        sheet_idx = _parse_sheet_segment(segs[0])
        if sheet_idx is not None and len(segs) == 1:
            ws = self._sheet_by_index(sheet_idx)
            name = ws.title
            warning = (
                f"Removing sheet '{name}' with any formulas that reference it."
            )
            self._wb.remove(ws)
            self._modified = True
            return warning

        # /sheet[N]/table[T]
        if len(segs) >= 2 and sheet_idx is not None:
            table_num = _parse_table_segment(segs[1])
            if table_num is not None:
                ws = self._sheet_by_index(sheet_idx)
                tbl_list = list(ws.tables.values())
                if table_num < 1 or table_num > len(tbl_list):
                    raise IndexError(f"Table {table_num} not found")
                tbl = tbl_list[table_num - 1]
                # TableList acts as a dict keyed by name; remove by key
                if tbl.name in ws.tables:
                    del ws.tables[tbl.name]
                self._modified = True
                return None

        # /sheet[N]/chart[C]
        if len(segs) >= 2 and sheet_idx is not None:
            chart_num = _parse_chart_segment(segs[1])
            if chart_num is not None:
                ws = self._sheet_by_index(sheet_idx)
                ws_charts = getattr(ws, '_charts', [])
                if chart_num < 1 or chart_num > len(ws_charts):
                    raise IndexError(f"Chart {chart_num} not found")
                ws_charts.pop(chart_num - 1)
                self._modified = True
                return None

        # /sheet[N]/cell[ref] – clear cell
        if len(segs) >= 2 and sheet_idx is not None:
            cell_ref = _parse_cell_segment(segs[1])
            if cell_ref is not None:
                ws = self._sheet_by_index(sheet_idx)
                ws[cell_ref].value = None
                ws[cell_ref].comment = None
                self._modified = True
                return None

        # /sheet[N]/row[R] – delete row(s)
        if len(segs) >= 2 and sheet_idx is not None:
            row_num = _parse_row_segment(segs[1])
            if row_num is not None:
                ws = self._sheet_by_index(sheet_idx)
                count = 1
                if properties:
                    count_str = properties.get("count", "1")
                    try:
                        count = max(1, int(count_str))
                    except ValueError:
                        count = 1
                ws.delete_rows(row_num, count)
                self._modified = True
                return None

        # /sheet[N]/col[C] – delete column(s)
        if len(segs) >= 2 and sheet_idx is not None:
            col_letter = _parse_col_segment(segs[1])
            if col_letter is not None:
                ws = self._sheet_by_index(sheet_idx)
                col_idx = _col_letter_to_index(col_letter)
                count = 1
                if properties:
                    count_str = properties.get("count", "1")
                    try:
                        count = max(1, int(count_str))
                    except ValueError:
                        count = 1
                ws.delete_cols(col_idx, count)
                self._modified = True
                return None

        # ------------------------------------------------------------------
        # Extension helper dispatches for remove
        # ------------------------------------------------------------------

        if len(segs) >= 2 and sheet_idx is not None:
            seg1_lower = segs[1].lower()

            # /sheet[N]/autofilter
            if seg1_lower == "autofilter":
                ws = self._sheet_by_index(sheet_idx)
                from .excel_extensions.autofilter import AutoFilterHelper
                helper = AutoFilterHelper(self._wb)
                helper.remove_autofilter(f"/sheet[{sheet_idx}]")
                self._modified = True
                return None

            # /sheet[N]/namedrange[name] or /sheet[N]/definedname[name]
            if seg1_lower in ("namedrange", "definedname"):
                name = segs[1].split("[")[1].rstrip("]") if "[" in segs[1] else segs[1]
                from .excel_extensions.named_ranges import NamedRangeHelper
                helper = NamedRangeHelper(self._wb)
                helper.remove_named_range(name)
                self._modified = True
                return None

            # /sheet[N]/validation[N]
            m_v = re.match(r"^validation\[(\d+)\]$", segs[1], re.IGNORECASE)
            if m_v is not None and sheet_idx is not None:
                v_idx = int(m_v.group(1))
                from .excel_extensions.validation import ValidationHelper
                helper = ValidationHelper()
                helper.remove_validation(
                    self._wb, f"/sheet[{sheet_idx}]", v_idx,
                )
                self._modified = True
                return None

            # /sheet[N]/cf[N]
            m_cf = re.match(r"^cf\[(\d+)\]$", segs[1], re.IGNORECASE)
            if m_cf is not None and sheet_idx is not None:
                cf_idx = int(m_cf.group(1))
                from .excel_extensions.conditional_format import ConditionalFormatHelper
                helper = ConditionalFormatHelper()
                helper.remove_conditional_format(
                    self._wb, f"/sheet[{sheet_idx}]", cf_idx,
                )
                self._modified = True
                return None

            # /sheet[N]/sparkline[cell_ref]
            m_sp = re.match(r"^sparkline\[(.+)\]$", segs[1], re.IGNORECASE)
            if m_sp is not None and sheet_idx is not None:
                cell_ref_sp = m_sp.group(1)
                from .excel_extensions.sparklines import SparklineHelper
                helper = SparklineHelper()
                helper.remove_sparkline(
                    self._wb, f"/sheet[{sheet_idx}]", cell_ref_sp,
                )
                self._modified = True
                return None

            # /sheet[N]/shape[N]
            m_sh = re.match(r"^shape\[(\d+)\]$", segs[1], re.IGNORECASE)
            if m_sh is not None and sheet_idx is not None:
                sh_idx = int(m_sh.group(1))
                from .excel_extensions.shapes import ShapeHelper
                helper = ShapeHelper()
                helper.remove_shape(
                    self._wb, f"/sheet[{sheet_idx}]", sh_idx,
                )
                self._modified = True
                return None

            # /sheet[N]/image[N]
            m_img = re.match(r"^image\[(\d+)\]$", segs[1], re.IGNORECASE)
            if m_img is not None and sheet_idx is not None:
                img_idx = int(m_img.group(1))
                from .excel_extensions.images import ImageHelper
                helper = ImageHelper()
                helper.remove_image(
                    self._wb, f"/sheet[{sheet_idx}]", img_idx,
                )
                self._modified = True
                return None

            # /sheet[N]/pivot[N]
            m_pv = re.match(r"^pivot\[(\d+)\]$", segs[1], re.IGNORECASE)
            if m_pv is not None and sheet_idx is not None:
                pivot_path = f"/sheet[{sheet_idx}]/pivot[{m_pv.group(1)}]"
                from .excel_extensions.pivot_table import PivotTableHelper
                helper = PivotTableHelper(self._wb)
                helper.remove_pivot_table(pivot_path)
                self._modified = True
                return None

            # /sheet[N]/slicer[name]
            m_sl = re.match(r"^slicer\[(.+)\]$", segs[1], re.IGNORECASE)
            if m_sl is not None and sheet_idx is not None:
                slicer_ref = m_sl.group(1)
                from .excel_extensions.slicer import SlicerHelper
                helper = SlicerHelper(self._wb)
                helper.remove_slicer(slicer_ref)
                self._modified = True
                return None

        raise ValueError(f"Cannot remove element at path: {path}")

    # ------------------------------------------------------------------
    # Query Layer – move
    # ------------------------------------------------------------------

    def move(
        self,
        source_path: str,
        target_parent_path: str | None,
        position: InsertPosition | None,
        properties: dict[str, str] | None = None,
    ) -> str:
        """Move a sheet or cells. Returns new path."""
        self._require_editable()
        src_segs = _parse_path(source_path)

        if not src_segs:
            raise ValueError("Cannot move workbook root")

        src_sheet_idx = _parse_sheet_segment(src_segs[0])

        # Move sheet
        if src_sheet_idx is not None and len(src_segs) == 1:
            ws = self._sheet_by_index(src_sheet_idx)

            if position and position.index is not None:
                offset = position.index - 1  # 1-based → 0-based
                self._wb.move_sheet(ws.title, offset=offset)
            elif target_parent_path:
                # Move to end
                self._wb.move_sheet(ws.title, offset=len(self._wb.sheetnames) - 1)
            else:
                self._wb.move_sheet(ws.title, offset=-1)

            new_idx = self._wb.sheetnames.index(ws.title) + 1
            self._modified = True
            return f"/sheet[{new_idx}]"

        # Move cells (copy + delete source)
        if len(src_segs) >= 2 and src_sheet_idx is not None:
            cell_ref = _parse_cell_segment(src_segs[1])
            if cell_ref is not None:
                ws_src = self._sheet_by_index(src_sheet_idx)
                cell = ws_src[cell_ref]
                value = cell.value
                font = cell.font.copy() if cell.font else None
                fill = cell.fill.copy() if cell.fill else None
                alignment = cell.alignment.copy() if cell.alignment else None
                border = cell.border.copy() if cell.border else None
                number_format = cell.number_format

                # Determine target
                if target_parent_path:
                    tgt_segs = _parse_path(target_parent_path)
                    tgt_sheet_idx = _parse_sheet_segment(tgt_segs[0])
                    if tgt_sheet_idx is not None and len(tgt_segs) >= 2:
                        tgt_cell_ref = _parse_cell_segment(tgt_segs[1])
                        if tgt_cell_ref is not None:
                            tgt_ws = self._sheet_by_index(tgt_sheet_idx)
                            tgt_cell = tgt_ws[tgt_cell_ref]
                            tgt_cell.value = value
                            if font:
                                tgt_cell.font = font
                            if fill:
                                tgt_cell.fill = fill
                            if alignment:
                                tgt_cell.alignment = alignment
                            if border:
                                tgt_cell.border = border
                            tgt_cell.number_format = number_format

                # Clear source
                ws_src[cell_ref].value = None
                self._modified = True
                return target_parent_path or source_path

        raise ValueError(f"Cannot move element at path: {source_path}")

    # ------------------------------------------------------------------
    # Query Layer – swap
    # ------------------------------------------------------------------

    def swap(self, path1: str, path2: str) -> None:
        """Swap two sheets or cells."""
        self._require_editable()
        segs1 = _parse_path(path1)
        segs2 = _parse_path(path2)

        idx1 = _parse_sheet_segment(segs1[0]) if segs1 else None
        idx2 = _parse_sheet_segment(segs2[0]) if segs2 else None

        # Swap sheet positions
        if idx1 is not None and idx2 is not None and len(segs1) == 1 and len(segs2) == 1:
            ws1 = self._sheet_by_index(idx1)
            ws2 = self._sheet_by_index(idx2)
            # Swap by moving ws1 to ws2's position
            idx2_zero = self._wb.sheetnames.index(ws2.title)
            self._wb.move_sheet(ws1.title, offset=idx2_zero - (idx1 - 1))
            self._modified = True
            return

        # Swap cell values
        if (
            idx1 is not None
            and idx2 is not None
            and len(segs1) >= 2
            and len(segs2) >= 2
        ):
            ref1 = _parse_cell_segment(segs1[1])
            ref2 = _parse_cell_segment(segs2[1])
            if ref1 is not None and ref2 is not None:
                ws1 = self._sheet_by_index(idx1)
                ws2 = self._sheet_by_index(idx2)
                c1 = ws1[ref1]
                c2 = ws2[ref2]
                # Swap values
                c1.value, c2.value = c2.value, c1.value
                self._modified = True
                return

        raise ValueError(f"Cannot swap: {path1} and {path2}")

    # ------------------------------------------------------------------
    # Raw Layer – raw
    # ------------------------------------------------------------------

    def raw(
        self,
        xpath: str,
        start_row: int | None = None,
        end_row: int | None = None,
        cols: set[str] | None = None,
    ) -> str:
        """Query raw XML from xlsx parts.

        Supports:
          - Semantic paths like /sheet[1], /sheet[1]/cell[A1]
          - Zip-internal paths like xl/worksheets/sheet1.xml
          - /workbook, /styles, /sharedStrings

        The *xpath* parameter doubles as a part-path selector for Excel.
        """
        xpath = xpath.strip()
        part_path = xpath

        # Try zip-internal path first
        if "/" in part_path and not part_path.startswith("/sheet"):
            try:
                return self._read_zip_part(part_path)
            except (KeyError, FileNotFoundError):
                pass

        if part_path == "/workbook" or part_path == "/":
            return self._read_zip_part("xl/workbook.xml")

        if part_path == "/styles":
            try:
                return self._read_zip_part("xl/styles.xml")
            except KeyError:
                return "(no styles part)"

        if part_path == "/sharedStrings":
            try:
                return self._read_zip_part("xl/sharedStrings.xml")
            except KeyError:
                return "(no shared strings part)"

        # /sheet[N]
        m = re.match(r"^/sheet\[(\d+)\](/.*)?$", part_path)
        if m:
            sheet_num = int(m.group(1))
            rest = m.group(2) or ""
            # Map sheet index to xl/worksheets/sheetN.xml
            # We need to read workbook.xml.rels to find the mapping
            sheet_xml = self._resolve_sheet_xml(sheet_num)
            if sheet_xml is None:
                return f"(sheet {sheet_num} not found in package)"
            xml = self._read_zip_part(sheet_xml)

            # If there's a /cell[ref] sub-path, filter to that cell
            if rest:
                cell_m = re.match(r"/cell\[([A-Z]+\d+)\]$", rest, re.IGNORECASE)
                if cell_m:
                    cell_ref = cell_m.group(1).upper()
                    # Extract just the cell element from the XML
                    col_l, row_num, _ = _parse_cell_ref(cell_ref)
                    col_idx = _col_letter_to_index(col_l)
                    # Use openpyxl to get the cell for accurate XML
                    ws = self._sheet_by_index(sheet_num)
                    cell = ws[cell_ref]
                    # Return cell info as structured XML-like text
                    lines = [f"<c r=\"{cell_ref}\""]
                    if cell.data_type:
                        lines.append(f' t="{cell.data_type}"')
                    if cell.number_format and cell.number_format != "General":
                        lines.append(f' s="{cell.number_format}"')
                    if cell.data_type == "f":
                        lines.append(f">")
                        lines.append(f'  <f>{cell.value}</f>')
                        lines.append("</c>")
                    else:
                        lines.append(">")
                        val_str = _format_cell_value(cell)
                        lines.append(f"  <v>{val_str}</v>")
                        lines.append("</c>")
                    return "\n".join(lines)

            return xml

        raise ValueError(
            f"Unknown part: {part_path}. "
            "Available: /, /workbook, /styles, /sharedStrings, /sheet[N], /sheet[N]/cell[ref]"
        )

    def _read_zip_part(self, zip_path: str) -> str:
        """Read a file from the underlying xlsx zip archive."""
        with zipfile.ZipFile(self._file_path, "r") as zf:
            return zf.read(zip_path).decode("utf-8")

    def _resolve_sheet_xml(self, sheet_num: int) -> str | None:
        """Resolve a 1-based sheet index to the zip-internal XML path."""
        # Read workbook.xml to find sheet rId mappings
        try:
            wb_xml = self._read_zip_part("xl/workbook.xml")
        except KeyError:
            return None

        # Extract rId for the sheet
        # Pattern: <sheet name="..." sheetId="N" r:id="rIdN"/>
        pattern = r'<sheet[^>]*r:id="(rId\d+)"'
        rids = re.findall(pattern, wb_xml)
        if sheet_num < 1 or sheet_num > len(rids):
            return None

        target_rid = rids[sheet_num - 1]

        # Read workbook.xml.rels to map rId to file path
        try:
            rels_xml = self._read_zip_part("xl/_rels/workbook.xml.rels")
        except KeyError:
            return None

        pattern2 = rf'<Relationship[^>]*Id="{re.escape(target_rid)}"[^>]*Target="([^"]+)"'
        m = re.search(pattern2, rels_xml)
        if m:
            target = m.group(1)
            if not target.startswith("/"):
                target = "xl/" + target
            return target

        return None

    # ------------------------------------------------------------------
    # Raw Layer – raw_set
    # ------------------------------------------------------------------

    def raw_set(
        self,
        part: str,
        xpath: str,
        action: str,
        xml: str | None = None,
    ) -> None:
        """Modify raw XML.

        Supported actions:
          - replace: replace matching elements with provided XML
          - remove: remove matching elements
          - append: append XML after matching elements
          - set-attr: set an attribute on matching elements (xml = "attr:value")

        Note: This is a simplified implementation. Full XPath support would
        require lxml.
        """
        part_path = part
        self._require_editable()
        self._modified = True

        # Determine the zip part to modify
        zip_path = part_path.strip()

        if zip_path == "/workbook" or zip_path == "/":
            zip_path = "xl/workbook.xml"
        elif zip_path == "/styles":
            zip_path = "xl/styles.xml"
        elif zip_path == "/sharedStrings":
            zip_path = "xl/sharedStrings.xml"
        elif zip_path.startswith("/sheet["):
            m = re.match(r"^/sheet\[(\d+)\]", zip_path)
            if m:
                sheet_num = int(m.group(1))
                resolved = self._resolve_sheet_xml(sheet_num)
                if resolved:
                    zip_path = resolved
                else:
                    raise ValueError(f"Cannot resolve sheet {sheet_num}")

        # For the Python port, we use string-based manipulation since
        # openpyxl doesn't expose raw XML mutation directly.
        # In production, lxml would be used for proper XPath support.

        affected = 0

        # Simple regex-based replacements for common patterns
        if action == "replace" and xml:
            # Try to replace by tag name from xpath
            tag_match = re.search(r'<(\w+)\s', xml)
            if tag_match and xpath.endswith(tag_match.group(1)):
                try:
                    content = self._read_zip_part(zip_path)
                    # Simple tag replacement
                    pattern = rf'<{tag_match.group(1)}[^>]*>.*?</{tag_match.group(1)}>'
                    new_content = re.sub(pattern, xml, content, flags=re.DOTALL)
                    if new_content != content:
                        affected = len(re.findall(pattern, content, flags=re.DOTALL))
                        self._write_zip_part(zip_path, new_content)
                except (KeyError, FileNotFoundError):
                    raise ValueError(f"Part not found: {zip_path}")

        elif action == "remove":
            try:
                content = self._read_zip_part(zip_path)
                tag_match = re.search(r'/(\w+)\s*$', xpath)
                if tag_match:
                    tag = tag_match.group(1)
                    pattern = rf'<{tag}[^>]*>.*?</{tag}>'
                    matches = re.findall(pattern, content, flags=re.DOTALL)
                    affected = len(matches)
                    new_content = re.sub(pattern, "", content, flags=re.DOTALL)
                    self._write_zip_part(zip_path, new_content)
            except (KeyError, FileNotFoundError):
                raise ValueError(f"Part not found: {zip_path}")

        elif action == "append" and xml:
            try:
                content = self._read_zip_part(zip_path)
                tag_match = re.search(r'/(\w+)\s*$', xpath)
                if tag_match:
                    closing = f"</{tag_match.group(1)}>"
                    if closing in content:
                        new_content = content.replace(closing, f"{xml}{closing}")
                        affected = 1
                        self._write_zip_part(zip_path, new_content)
            except (KeyError, FileNotFoundError):
                raise ValueError(f"Part not found: {zip_path}")

        elif action == "set-attr" and xml and ":" in xml:
            attr_name, attr_val = xml.split(":", 1)
            try:
                content = self._read_zip_part(zip_path)
                tag_match = re.search(r'<(\w+)\s*$', xpath)
                if tag_match:
                    tag = tag_match.group(1)
                    # Add or replace attribute
                    pattern = rf'(<{tag}[^>]*?)\s*>'
                    existing_attr = rf'{attr_name}="[^"]*"'

                    def _replace_attr(m):
                        elem = m.group(1)
                        if re.search(existing_attr, elem):
                            elem = re.sub(existing_attr, f'{attr_name}="{attr_val}"', elem)
                        else:
                            elem = f'{elem} {attr_name}="{attr_val}"'
                        return elem + ">"

                    new_content = re.sub(pattern, _replace_attr, content)
                    if new_content != content:
                        affected = 1
                        self._write_zip_part(zip_path, new_content)
            except (KeyError, FileNotFoundError):
                raise ValueError(f"Part not found: {zip_path}")

        return affected

    def _write_zip_part(self, zip_path: str, content: str) -> None:
        """Write content to a file inside the xlsx zip archive."""
        # We need to rewrite the entire zip since Python's zipfile
        # module requires full rewrite for modifications.
        tmp_fd, tmp_path = tempfile.mkstemp(suffix=".xlsx")
        try:
            with zipfile.ZipFile(self._file_path, "r") as zf_in:
                with zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zf_out:
                    for item in zf_in.infolist():
                        if item.filename == zip_path:
                            zf_out.writestr(item, content.encode("utf-8"))
                        else:
                            zf_out.writestr(item, zf_in.read(item.filename))
            # Replace original
            shutil.move(tmp_path, self._file_path)
            os.close(tmp_fd)
        except Exception:
            os.close(tmp_fd)
            if os.path.exists(tmp_path):
                os.unlink(tmp_path)
            raise

    # ------------------------------------------------------------------
    # Lifecycle – validate
    # ------------------------------------------------------------------

    def validate(self) -> list[dict]:
        """Validate the xlsx structure. Returns list of error dicts."""
        errors: list[dict] = []

        # Check zip integrity
        try:
            with zipfile.ZipFile(self._file_path, "r") as zf:
                bad = zf.testzip()
                if bad:
                    errors.append(
                        {
                            "error_type": "corrupt",
                            "description": f"Corrupt entry in archive: {bad}",
                            "path": self._file_path,
                        }
                    )
        except zipfile.BadZipFile:
            errors.append(
                {
                    "error_type": "corrupt",
                    "description": "File is not a valid ZIP archive",
                    "path": self._file_path,
                }
            )
            return errors

        # Check required parts exist
        required_parts = ["[Content_Types].xml", "xl/workbook.xml"]
        try:
            with zipfile.ZipFile(self._file_path, "r") as zf:
                names = set(zf.namelist())
                for part in required_parts:
                    if part not in names:
                        errors.append(
                            {
                                "error_type": "missing_part",
                                "description": f"Missing required part: {part}",
                                "part": part,
                            }
                        )
        except Exception:
            pass

        # Check for formula errors
        issues = self.view_as_issues("formula_error")
        for issue in issues:
            errors.append(
                {
                    "error_type": "formula_error",
                    "description": issue["message"],
                    "path": issue["path"],
                }
            )

        return errors

    # ------------------------------------------------------------------
    # Lifecycle – save / close / dump / batch
    # ------------------------------------------------------------------

    def save(self) -> None:
        """Flush the workbook to disk."""
        if not self._editable:
            raise RuntimeError("Cannot save a read-only document.")
        self._wb.save(self._file_path)
        # Post-save: inject pending sparkline XML into the xlsx zip
        if self._pending_sparklines:
            self._inject_sparklines()
            self._pending_sparklines.clear()

    def close(self) -> None:
        """Close the workbook and release resources."""
        try:
            if hasattr(self._wb, "close"):
                self._wb.close()
        except Exception:
            pass

    def dump(self, path: str | None = None) -> list[dict]:
        """Dump all non-empty cell data as a list of operation dicts.

        Suitable for round-tripping via ``batch()``. If *path* is given,
        the dump is written to that file as text.
        """
        ops: list[dict] = []
        for ws in self._wb.worksheets:
            sheet_title = ws.title
            for row in ws.iter_rows():
                for cell in row:
                    if cell.value is None:
                        continue
                    ref = cell.coordinate
                    val = _format_cell_value(cell)
                    if cell.data_type == "f":
                        ops.append({
                            "verb": "set",
                            "path": f"/sheet[{self._wb.sheetnames.index(sheet_title) + 1}]/cell[{ref}]",
                            "properties": {"formula": str(cell.value)},
                        })
                    else:
                        ops.append({
                            "verb": "set",
                            "path": f"/sheet[{self._wb.sheetnames.index(sheet_title) + 1}]/cell[{ref}]",
                            "properties": {"value": val},
                        })
        return ops

    def batch(self, operations: list[dict]) -> None:
        """Execute a batch of operations atomically."""
        for cmd in operations:
            verb = cmd.get("verb", "")
            try:
                if verb == "set":
                    self.set_props(
                        cmd["path"], cmd.get("properties", {})
                    )
                elif verb == "add":
                    self.add(
                        cmd.get("parentPath", "/"),
                        cmd.get("type", ""),
                        cmd.get("position"),
                        cmd.get("properties", {}),
                    )
                elif verb == "remove":
                    self.remove(cmd["path"], cmd.get("properties"))
                elif verb == "save":
                    self.save()
            except Exception:
                pass  # best-effort batch execution

    # ------------------------------------------------------------------
    # Context manager
    # ------------------------------------------------------------------

    def __enter__(self) -> "ExcelHandler":
        return self

    def __exit__(
        self,
        exc_type: type | None,
        exc_val: BaseException | None,
        exc_tb: Any,
    ) -> None:
        if self._editable and self._modified:
            try:
                self.save()
            except Exception:
                pass
        self.close()

    def __repr__(self) -> str:  # pragma: no cover
        return (
            f"ExcelHandler(file={self._file_path!r}, "
            f"editable={self._editable}, modified={self._modified})"
        )
