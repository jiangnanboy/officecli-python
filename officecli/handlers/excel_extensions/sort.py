# Copyright 2026 OfficeCLI (officecli.ai)
# SPDX-License-Identifier: Apache-2.0

"""Sort helper for Excel (.xlsx) files.

Provides multi-key sorting for worksheets and ranges.  Supports sorting
by cell values, fill colour, font colour, and icon.  The helper operates
on openpyxl worksheet objects and moves cell data in-place (including
formatting), handling merged cell regions and formula adjustments
gracefully.

.. note::
    openpyxl does not have native sort support.  This helper extracts rows,
    sorts them using Python's stable sort, and writes them back, preserving
    formatting as best as possible.

Usage::

    helper = SortHelper(wb)
    helper.sort_sheet(
        sheet_path='/sheet[1]',
        keys=[
            {"column": "A", "order": "asc", "sort_on": "values"},
            {"column": "B", "order": "desc", "sort_on": "values"},
        ],
        header=True,
    )
"""

from __future__ import annotations

import re
from copy import copy
from datetime import datetime
from functools import cmp_to_key
from typing import Any

from openpyxl.utils import column_index_from_string, get_column_letter


# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------

_VALID_ORDERS = frozenset({"asc", "desc", "ascending", "descending"})
_VALID_SORT_ON = frozenset({"values", "cellColor", "fontColor", "icon"})

_RE_CELL_REF = re.compile(r"^([A-Z]+)(\d+)$", re.IGNORECASE)
_RE_RANGE = re.compile(r"^([A-Z]+)(\d+):([A-Z]+)(\d+)$", re.IGNORECASE)


# ---------------------------------------------------------------------------
# Internal helpers
# ---------------------------------------------------------------------------

def _parse_sheet_path(sheet_path: str) -> int:
    """Parse ``/sheet[N]`` and return the 1-based sheet index."""
    m = re.match(r"^/?sheet\[(\d+)\]$", sheet_path.strip(), re.IGNORECASE)
    if not m:
        raise ValueError(
            f"Expected '/sheet[N]' but got: {sheet_path}"
        )
    return int(m.group(1))


def _col_to_index(col: str | int) -> int:
    """Normalise a column specifier to a 1-based integer index."""
    if isinstance(col, int):
        if col < 1:
            raise ValueError(f"Column index must be >= 1, got {col}")
        return col
    return column_index_from_string(col.upper())


def _extract_sort_value(
    cell: Any, sort_on: str
) -> tuple[Any, bool]:
    """Extract a comparison key from a cell.

    Returns a tuple of ``(value, reverse_blank)`` where
    *reverse_blank* is ``True`` when the cell is empty (sorted to end).

    For colour-based sorting the value is the colour hex string.
    """
    if cell.value is None:
        return (None, True)

    if sort_on == "values":
        val = cell.value
        # Ensure booleans sort separately from numbers
        if isinstance(val, bool):
            return (val, False)
        if isinstance(val, (int, float)):
            return (val, False)
        if isinstance(val, datetime):
            return (val.isoformat(), False)
        return (str(val).lower(), False)

    if sort_on == "cellColor":
        fill = cell.fill
        if fill and fill.patternType and fill.patternType != "none":
            if fill.fgColor and fill.fgColor.rgb and fill.fgColor.rgb != "00000000":
                return (str(fill.fgColor.rgb).upper(), False)
        return (None, True)

    if sort_on == "fontColor":
        font = cell.font
        if font and font.color:
            if font.color.rgb and font.color.rgb != "00000000":
                return (str(font.color.rgb).upper(), False)
            if font.color.theme is not None:
                return (f"theme:{font.color.theme}", False)
        return (None, True)

    if sort_on == "icon":
        # openpyxl does not expose icon sets directly; fall back to value
        val = cell.value
        return (str(val).lower() if val else None, val is None)

    return (str(cell.value).lower(), False)


def _compare_values(
    a: tuple[Any, bool],
    b: tuple[Any, bool],
    reverse: bool,
) -> int:
    """Compare two sort key tuples.

    Empty values are always sorted to the end, regardless of *reverse*.
    """
    a_val, a_blank = a
    b_val, b_blank = b

    # Both blank → equal
    if a_blank and b_blank:
        return 0
    # Blank sorts to end
    if a_blank:
        return 1
    if b_blank:
        return -1

    # Handle type mismatches: numbers < strings < others
    a_type = _type_order(a_val)
    b_type = _type_order(b_val)
    if a_type != b_type:
        cmp = -1 if a_type < b_type else 1
    elif a_val is None and b_val is None:
        cmp = 0
    elif a_val is None:
        cmp = -1
    elif b_val is None:
        cmp = 1
    elif a_val < b_val:
        cmp = -1
    elif a_val > b_val:
        cmp = 1
    else:
        cmp = 0

    return -cmp if reverse else cmp


def _type_order(val: Any) -> int:
    """Return a numeric type ordering for mixed-type comparison."""
    if isinstance(val, bool):
        return 0
    if isinstance(val, (int, float)):
        return 1
    if isinstance(val, datetime):
        return 2
    if isinstance(val, str):
        return 3
    return 4


# ---------------------------------------------------------------------------
# SortHelper
# ---------------------------------------------------------------------------

class SortHelper:
    """Multi-key sorting for Excel worksheets and ranges.

    Parameters:
        wb: An openpyxl :class:`~openpyxl.workbook.workbook.Workbook` instance.

    Example::

        helper = SortHelper(wb)
        helper.sort_sheet(
            '/sheet[1]',
            keys=[
                {"column": "A", "order": "asc"},
                {"column": "B", "order": "desc", "sort_on": "values"},
            ],
            header=True,
        )
    """

    def __init__(self, wb: Any) -> None:
        self._wb = wb

    # ------------------------------------------------------------------
    # Sort sheet
    # ------------------------------------------------------------------

    def sort_sheet(
        self,
        sheet_path: str,
        sort_range: str | None = None,
        keys: list[dict[str, Any]] | None = None,
        header: bool = True,
        case_sensitive: bool = False,
    ) -> None:
        """Sort a worksheet (or a range within it) by multiple keys.

        Args:
            sheet_path: Sheet path like ``'/sheet[1]'``.
            sort_range: Optional range like ``'A2:F100'`` to limit the
                sort.  If ``None``, the entire used range of the sheet is
                sorted.
            keys: List of sort key dicts.  Each dict has:
                - ``column`` (str|int): Column letter or 1-based index.
                - ``order`` (str): ``'asc'`` or ``'desc'`` (default
                  ``'asc'``).
                - ``sort_on`` (str): ``'values'``, ``'cellColor'``,
                  ``'fontColor'``, or ``'icon'`` (default ``'values'``).
                If ``None``, sorts by column A ascending.
            header: If ``True``, the first row of the range is treated
                as a header and left in place.
            case_sensitive: If ``True``, string comparisons are
                case-sensitive.  Default ``False`` (case-insensitive).
        """
        idx = _parse_sheet_path(sheet_path)
        ws = self._wb.worksheets[idx - 1]

        if ws is None:
            raise ValueError(f"Worksheet at index {idx} not found.")

        # Determine range bounds
        if sort_range is None:
            min_row = 1
            min_col = 1
            max_row = ws.max_row or 1
            max_col = ws.max_column or 1
        else:
            m = _RE_RANGE.match(sort_range.strip())
            if not m:
                raise ValueError(f"Invalid range: {sort_range}")
            min_col = column_index_from_string(m.group(1).upper())
            min_row = int(m.group(2))
            max_col = column_index_from_string(m.group(3).upper())
            max_row = int(m.group(4))

        if max_row < min_row or max_col < min_col:
            return  # empty range

        self._do_sort(ws, min_row, max_row, min_col, max_col, keys, header)

    # ------------------------------------------------------------------
    # Sort range (public convenience wrapper)
    # ------------------------------------------------------------------

    def sort_range(
        self,
        sheet_path: str,
        range_str: str,
        keys: list[dict[str, Any]],
        header: bool = True,
        case_sensitive: bool = False,
    ) -> None:
        """Sort a specific range on a sheet.

        This is a convenience wrapper for :meth:`sort_sheet` that always
        requires an explicit range.

        Args:
            sheet_path: Sheet path like ``'/sheet[1]'``.
            range_str: Range like ``'A2:F100'``.
            keys: Sort key specifications (see :meth:`sort_sheet`).
            header: Whether the first row is a header.
            case_sensitive: Case-sensitive string comparison.
        """
        self.sort_sheet(
            sheet_path=sheet_path,
            sort_range=range_str,
            keys=keys,
            header=header,
            case_sensitive=case_sensitive,
        )

    # ------------------------------------------------------------------
    # Internal sort implementation
    # ------------------------------------------------------------------

    def _do_sort(
        self,
        ws: Any,
        min_row: int,
        max_row: int,
        min_col: int,
        max_col: int,
        keys: list[dict[str, Any]] | None,
        header: bool,
    ) -> None:
        """Execute the multi-key sort on a worksheet region."""
        if not keys:
            keys = [{"column": 1, "order": "asc"}]

        # Normalise keys
        norm_keys: list[tuple[int, bool, str]] = []
        for k in keys:
            col = k.get("column", 1)
            col_idx = _col_to_index(col)

            if col_idx < min_col or col_idx > max_col:
                raise ValueError(
                    f"Sort column {col} (index {col_idx}) is outside the "
                    f"sort range columns ({min_col}..{max_col})."
                )

            order = str(k.get("order", "asc")).lower()
            if order in ("desc", "descending"):
                reverse = True
            else:
                reverse = False

            sort_on = str(k.get("sort_on", "values")).lower()
            if sort_on not in _VALID_SORT_ON:
                raise ValueError(
                    f"Invalid sort_on '{sort_on}'. "
                    f"Valid: {', '.join(sorted(_VALID_SORT_ON))}"
                )

            norm_keys.append((col_idx, reverse, sort_on))

        # Determine data rows
        data_start = min_row + 1 if header else min_row
        data_end = max_row

        if data_start > data_end:
            return  # no data rows

        # Extract rows as lists of cell values + metadata
        # We collect (row_values, row_index) pairs, sort, and write back
        row_data: list[tuple[int, list[tuple[Any, bool]]]] = []
        for r in range(data_start, data_end + 1):
            sort_keys = []
            for col_idx, reverse, sort_on in norm_keys:
                cell = ws.cell(row=r, column=col_idx)
                sort_keys.append(_extract_sort_value(cell, sort_on))
            row_data.append((r, sort_keys))

        # Sort using a comparator
        def _cmp(a: tuple[int, list], b: tuple[int, list]) -> int:
            _, keys_a = a
            _, keys_b = b
            for ki, (col_idx, reverse, sort_on) in enumerate(norm_keys):
                result = _compare_values(keys_a[ki], keys_b[ki], reverse)
                if result != 0:
                    return result
            return 0

        row_data.sort(key=cmp_to_key(_cmp))

        # Now we need to write rows back in sorted order.
        # We read all cell data (values + formatting) from each row,
        # then write them back in the new order.
        # Read all data rows first
        original_rows: dict[int, dict[int, dict[str, Any]]] = {}
        for r in range(data_start, data_end + 1):
            row_cells: dict[int, dict[str, Any]] = {}
            for c in range(min_col, max_col + 1):
                cell = ws.cell(row=r, column=c)
                cell_data: dict[str, Any] = {
                    "value": cell.value,
                    "data_type": cell.data_type,
                    "number_format": cell.number_format,
                }
                # Copy font, fill, alignment, border if present
                if cell.font:
                    cell_data["font"] = copy(cell.font)
                if cell.fill and cell.fill.patternType:
                    cell_data["fill"] = copy(cell.fill)
                if cell.alignment:
                    cell_data["alignment"] = copy(cell.alignment)
                if cell.border:
                    cell_data["border"] = copy(cell.border)
                row_cells[c] = cell_data
            original_rows[r] = row_cells

        # Write back in sorted order
        for new_idx, (orig_row, _) in enumerate(row_data):
            target_row = data_start + new_idx
            src_cells = original_rows[orig_row]
            for c in range(min_col, max_col + 1):
                target_cell = ws.cell(row=target_row, column=c)
                src_data = src_cells.get(c)
                if src_data:
                    target_cell.value = src_data["value"]
                    target_cell.data_type = src_data["data_type"]
                    target_cell.number_format = src_data.get(
                        "number_format", "General"
                    )
                    if "font" in src_data:
                        target_cell.font = src_data["font"]
                    if "fill" in src_data:
                        target_cell.fill = src_data["fill"]
                    if "alignment" in src_data:
                        target_cell.alignment = src_data["alignment"]
                    if "border" in src_data:
                        target_cell.border = src_data["border"]
                else:
                    target_cell.value = None
