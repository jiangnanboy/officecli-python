# Copyright 2026 OfficeCLI (officecli.ai)
# SPDX-License-Identifier: Apache-2.0

"""AutoFilter helper for Excel (.xlsx) files.

Provides high-level operations for managing auto-filters on worksheets,
including setting/removing filters, adding filter criteria (value lists,
top-10, above/below average, custom operators, dates, blanks, colours),
and introspecting existing filter configurations.

Usage::

    helper = AutoFilterHelper(wb)
    helper.set_autofilter('/sheet[1]', 'A1:F100')
    helper.add_filter_criteria('/sheet[1]', 'A', ['East', 'West', 'North'])
    helper.add_filter_criteria('/sheet[1]', 'C', {
        'type': 'top10', 'value': 10, 'filterVal': 'topPercent',
    })
"""

from __future__ import annotations

import re
from datetime import datetime
from typing import Any

from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.worksheet.filters import (
    AutoFilter,
    ColorFilter,
    CustomFilter,
    CustomFilters,
    DynamicFilter,
    Filters,
    FilterColumn,
    Top10,
)


# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------

_VALID_CUSTOM_OPERATORS = frozenset(
    {
        "equal",
        "notEqual",
        "greaterThan",
        "greaterThanOrEqual",
        "lessThan",
        "lessThanOrEqual",
        "between",
        "notBetween",
    }
)

_VALID_DYNAMIC_TYPES = frozenset(
    {
        "null",
        "aboveAverage",
        "belowAverage",
        "tomorrow",
        "today",
        "yesterday",
        "nextWeek",
        "thisWeek",
        "lastWeek",
        "nextMonth",
        "thisMonth",
        "lastMonth",
        "nextQuarter",
        "thisQuarter",
        "lastQuarter",
        "nextYear",
        "thisYear",
        "lastYear",
        "Q1",
        "Q2",
        "Q3",
        "Q4",
        "M1",
        "M2",
        "M3",
        "M4",
        "M5",
        "M6",
        "M7",
        "M8",
        "M9",
        "M10",
        "M11",
        "M12",
    }
)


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


def _col_to_letter(col: str | int) -> str:
    """Normalise a column specifier to a column letter."""
    if isinstance(col, str):
        return col.upper()
    return get_column_letter(col)


def _ensure_autofilter(ws: Any, range_str: str | None = None) -> AutoFilter:
    """Ensure an auto-filter exists on the worksheet.

    If the worksheet already has an auto-filter, return it.
    Otherwise create one with the given range (or the used range).
    """
    if ws.auto_filter.ref:
        return ws.auto_filter

    if range_str:
        ws.auto_filter.ref = range_str
    elif ws.dimensions:
        ws.auto_filter.ref = ws.dimensions
    else:
        raise ValueError(
            "No range specified and the sheet has no data dimensions."
        )
    return ws.auto_filter


def _get_filter_col_index(
    ws: Any, col: str | int, range_ref: str
) -> int:
    """Get the 0-based column index relative to the auto-filter range.

    The auto-filter's ``colId`` is 0-based relative to the first column
    of the filter range.
    """
    m = re.match(
        r"^([A-Z]+)(\d+):([A-Z]+)(\d+)$",
        range_ref.upper(),
        re.IGNORECASE,
    )
    if not m:
        raise ValueError(f"Cannot parse auto-filter range: {range_ref}")

    col_letter = _col_to_letter(col)
    col_abs = column_index_from_string(col_letter)
    range_start = column_index_from_string(m.group(1))

    return col_abs - range_start


# ---------------------------------------------------------------------------
# AutoFilterHelper
# ---------------------------------------------------------------------------

class AutoFilterHelper:
    """AutoFilter operations on Excel worksheets.

    Parameters:
        wb: An openpyxl :class:`~openpyxl.workbook.workbook.Workbook` instance.

    Example::

        from openpyxl import load_workbook
        wb = load_workbook('data.xlsx')
        helper = AutoFilterHelper(wb)
        helper.set_autofilter('/sheet[1]', 'A1:H500')
        helper.add_filter_criteria('/sheet[1]', 'B', ['Sales', 'Marketing'])
        helper.add_filter_criteria('/sheet[1]', 'D', {
            'type': 'custom',
            'operator': 'greaterThan',
            'value': 1000,
        })
        wb.save('data_filtered.xlsx')
    """

    def __init__(self, wb: Any) -> None:
        self._wb = wb

    # ------------------------------------------------------------------
    # Set / remove auto-filter
    # ------------------------------------------------------------------

    def set_autofilter(
        self, sheet_path: str, range_str: str
    ) -> None:
        """Enable auto-filter on a range.

        Args:
            sheet_path: Sheet path like ``'/sheet[1]'``.
            range_str: Range like ``'A1:H500'``.  Must include the
                header row.
        """
        idx = _parse_sheet_path(sheet_path)
        ws = self._wb.worksheets[idx - 1]
        ws.auto_filter.ref = range_str.strip()

    def remove_autofilter(self, sheet_path: str) -> None:
        """Remove auto-filter from a sheet.

        Args:
            sheet_path: Sheet path like ``'/sheet[1]'``.
        """
        idx = _parse_sheet_path(sheet_path)
        ws = self._wb.worksheets[idx - 1]
        ws.auto_filter.ref = None

    # ------------------------------------------------------------------
    # Add filter criteria
    # ------------------------------------------------------------------

    def add_filter_criteria(
        self,
        sheet_path: str,
        column: str | int,
        criteria: list[str] | dict[str, Any],
    ) -> None:
        """Add filter criteria for a column.

        Args:
            sheet_path: Sheet path like ``'/sheet[1]'``.
            column: Column letter (``'A'``) or 1-based index.
            criteria: Either a list of values to filter by, or a dict
                describing the filter type:

                * **List filter** (list): ``['val1', 'val2']``
                * **Top 10** (dict): ``{'type': 'top10', 'value': 10,
                  'filterVal': 'topPercent'}`` where *filterVal* is
                  ``'top'``, ``'bottom'``, ``'topPercent'``, or
                  ``'bottomPercent'``.
                * **Above average** (dict): ``{'type': 'aboveAverage'}``
                * **Below average** (dict): ``{'type': 'belowAverage'}``
                * **Custom** (dict): ``{'type': 'custom', 'operator':
                  'greaterThan', 'value': 100}``
                * **Custom (two conditions)** (dict): ``{'type': 'custom',
                  'conditions': [{'operator': 'greaterThan', 'value': 10},
                  {'operator': 'lessThan', 'value': 100}]}``
                * **Date** (dict): ``{'type': 'date', 'year': 2024,
                  'month': 1}``  (mapped to dynamic filter).
                * **Blank** (dict): ``{'type': 'blank'}``
                * **Not blank** (dict): ``{'type': 'notBlank'}``
                * **Colour** (dict): ``{'type': 'color', 'color':
                  'FF0000'}`` (hex without #).
        """
        idx = _parse_sheet_path(sheet_path)
        ws = self._wb.worksheets[idx - 1]
        af = _ensure_autofilter(ws)

        if not af.ref:
            raise RuntimeError(
                "Auto-filter has no range set. "
                "Call set_autofilter() first."
            )

        col_id = _get_filter_col_index(ws, column, af.ref)

        # Build the filter column and append directly.
        # We bypass AutoFilter.add_filter_column() because it only
        # supports simple value-list filters, not top10/custom/dynamic.
        fc = self._build_filter_column(col_id, criteria)
        existing = list(af.filterColumn) if af.filterColumn else []
        existing.append(fc)
        object.__setattr__(af, "filterColumn", existing)

    # ------------------------------------------------------------------
    # Clear filters
    # ------------------------------------------------------------------

    def clear_filter(
        self,
        sheet_path: str,
        column: str | int | None = None,
    ) -> None:
        """Clear filter for a specific column, or all columns.

        Args:
            sheet_path: Sheet path like ``'/sheet[1]'``.
            column: Column to clear.  If ``None``, clears all filter
                criteria while keeping the auto-filter enabled.
        """
        idx = _parse_sheet_path(sheet_path)
        ws = self._wb.worksheets[idx - 1]

        if not ws.auto_filter.ref:
            return  # nothing to clear

        if column is None:
            # Clear all filter columns by replacing with empty tuple
            object.__setattr__(ws.auto_filter, "filterColumn", [])
            return

        col_id = _get_filter_col_index(ws, column, ws.auto_filter.ref)

        # Find and remove the matching filter column
        remaining: list[FilterColumn] = []
        for fc in ws.auto_filter.filterColumn:
            if fc.col_id != col_id:
                remaining.append(fc)
        object.__setattr__(ws.auto_filter, "filterColumn", remaining)

    # ------------------------------------------------------------------
    # Get / list auto-filters
    # ------------------------------------------------------------------

    def get_autofilter(self, sheet_path: str) -> dict[str, Any]:
        """Get auto-filter configuration for a sheet.

        Args:
            sheet_path: Sheet path like ``'/sheet[1]'``.

        Returns:
            A dict with ``range`` and ``filters`` (list of per-column
            filter info).
        """
        idx = _parse_sheet_path(sheet_path)
        ws = self._wb.worksheets[idx - 1]

        result: dict[str, Any] = {
            "path": sheet_path,
            "sheet": ws.title,
            "range": ws.auto_filter.ref,
            "filters": [],
        }

        if not ws.auto_filter.ref:
            return result

        # Parse range start column for mapping col_id to letter
        m = re.match(
            r"^([A-Z]+)(\d+)",
            ws.auto_filter.ref.upper(),
        )
        range_start_col = column_index_from_string(m.group(1)) if m else 1

        for fc in ws.auto_filter.filterColumn:
            col_letter = get_column_letter(range_start_col + fc.col_id)
            col_info: dict[str, Any] = {
                "column": col_letter,
                "col_id": fc.col_id,
            }

            if fc.filters and fc.filters.filter:
                col_info["values"] = list(fc.filters.filter)
            if fc.filters and fc.filters.blank is not None:
                col_info["blank"] = fc.filters.blank
            if fc.top10:
                col_info["top10"] = {
                    "top": fc.top10.top,
                    "percent": fc.top10.percent,
                    "val": fc.top10.val,
                    "filterVal": fc.top10.filterVal,
                }
            if fc.customFilters:
                conditions = []
                for cf in fc.customFilters.customFilter:
                    conditions.append({
                        "operator": cf.operator,
                        "value": cf.val,
                    })
                col_info["custom"] = {
                    "and": fc.customFilters._and,
                    "conditions": conditions,
                }
            if fc.dynamicFilter:
                col_info["dynamic"] = {
                    "type": fc.dynamicFilter.type,
                    "val": fc.dynamicFilter.val,
                }
            if fc.colorFilter:
                col_info["color"] = {
                    "dxfId": fc.colorFilter.dxfId,
                    "cellColor": fc.colorFilter.cellColor,
                }

            result["filters"].append(col_info)

        return result

    def list_autofilters(self) -> list[dict[str, Any]]:
        """List auto-filters across all sheets.

        Returns:
            A list of dicts with ``sheet``, ``path``, ``range``, and
            ``filter_count`` for each sheet that has an auto-filter.
        """
        results: list[dict[str, Any]] = []
        for ws in self._wb.worksheets:
            if ws.auto_filter.ref:
                idx = self._wb.sheetnames.index(ws.title) + 1
                results.append(
                    {
                        "path": f"/sheet[{idx}]",
                        "sheet": ws.title,
                        "range": ws.auto_filter.ref,
                        "filter_count": len(ws.auto_filter.filterColumn),
                    }
                )
        return results

    # ------------------------------------------------------------------
    # Internal: build filter column from criteria
    # ------------------------------------------------------------------

    def _build_filter_column(
        self,
        col_id: int,
        criteria: list[str] | dict[str, Any],
    ) -> FilterColumn:
        """Build a :class:`FilterColumn` from a criteria specification."""
        fc = FilterColumn(colId=col_id, showButton=True)

        if isinstance(criteria, list):
            # Simple list filter
            blank = None
            vals = []
            for v in criteria:
                if v == "" or v is None:
                    blank = True
                else:
                    vals.append(str(v))
            fc.filters = Filters(filter=tuple(vals), blank=blank)
            return fc

        if not isinstance(criteria, dict):
            raise TypeError(
                f"Criteria must be a list or dict, got {type(criteria).__name__}"
            )

        filter_type = criteria.get("type")

        # ---- Top 10 filter ----
        if filter_type == "top10":
            top = criteria.get("top", True)
            percent = criteria.get("percent", False)
            val = criteria.get("value", 10)
            filter_val = criteria.get("filterVal", "top")
            if isinstance(top, str):
                top = top.lower() not in ("false", "0", "no")
            if isinstance(percent, str):
                percent = percent.lower() not in ("false", "0", "no")

            # filterVal is a float code in OOXML:
            #   0.0 = top items, 0.1 = bottom items
            #   1.0 = top percent, 1.1 = bottom percent
            fv = str(filter_val).lower()
            if fv in ("bottom", "bottompercent"):
                top = False
                filter_val_num = 0.1
                percent = "percent" in fv or percent
            elif fv == "toppercent":
                filter_val_num = 1.0
                percent = True
            elif fv == "bottompercent":
                filter_val_num = 1.1
                top = False
                percent = True
            else:
                filter_val_num = 0.0

            fc.top10 = Top10(
                top=bool(top),
                percent=bool(percent),
                val=float(val),
                filterVal=filter_val_num,
            )
            return fc

        # ---- Above / below average ----
        if filter_type in ("above_average", "aboveAverage"):
            fc.dynamicFilter = DynamicFilter(type="aboveAverage")
            return fc
        if filter_type in ("below_average", "belowAverage"):
            fc.dynamicFilter = DynamicFilter(type="belowAverage")
            return fc

        # ---- Blank / not blank ----
        if filter_type == "blank":
            fc.filters = Filters(blank=True)
            return fc
        if filter_type == "notBlank":
            fc.filters = Filters(blank=False)
            return fc

        # ---- Custom filter ----
        if filter_type == "custom":
            conditions = criteria.get("conditions")
            if conditions:
                # Multi-condition custom filter
                custom_filters = []
                for cond in conditions:
                    op = cond.get("operator", "equal")
                    val = cond.get("value")
                    # openpyxl requires val as a string
                    val_str = str(val) if val is not None else None
                    custom_filters.append(
                        CustomFilter(operator=op, val=val_str)
                    )
                and_op = criteria.get("and", True)
                fc.customFilters = CustomFilters(
                    _and=and_op,
                    customFilter=tuple(custom_filters),
                )
            else:
                # Single-condition custom filter
                op = criteria.get("operator", "equal")
                if op not in _VALID_CUSTOM_OPERATORS:
                    raise ValueError(
                        f"Invalid operator '{op}'. "
                        f"Valid: {', '.join(sorted(_VALID_CUSTOM_OPERATORS))}"
                    )
                val = criteria.get("value")
                # openpyxl requires val as a string
                val_str = str(val) if val is not None else None
                fc.customFilters = CustomFilters(
                    customFilter=(CustomFilter(operator=op, val=val_str),)
                )
            return fc

        # ---- Date filter ----
        if filter_type == "date":
            year = criteria.get("year")
            month = criteria.get("month")
            day = criteria.get("day")

            # Map to dynamic filter type
            if year is not None and month is not None and day is not None:
                # Specific date → use M1..M12 or Q1..Q4 + year context
                dt = datetime(year, month, day)
                fc.dynamicFilter = DynamicFilter(
                    type="thisYear" if year == datetime.now().year else "null",
                    valIso=dt.isoformat(),
                    val=dt.toordinal(),
                )
            elif month is not None and 1 <= month <= 12:
                fc.dynamicFilter = DynamicFilter(type=f"M{month}")
            else:
                fc.dynamicFilter = DynamicFilter(type="null")
            return fc

        # ---- Colour filter ----
        if filter_type == "color":
            cell_color = criteria.get("cellColor", True)
            # openpyxl ColorFilter uses dxfId (int) to reference a
            # differential format record, not a hex colour string.
            # We store the colour as a dxfId=None placeholder and
            # attach the original color string as metadata for
            # introspection via get_autofilter().
            dxf_id = criteria.get("dxfId")
            cf = ColorFilter(cellColor=bool(cell_color))
            if dxf_id is not None:
                cf.dxfId = int(dxf_id)
            fc.colorFilter = cf
            # Store color for introspection
            fc._user_color = criteria.get("color", "").upper()
            return fc

        # ---- Fallback: treat as value list ----
        raise ValueError(
            f"Unknown filter type '{filter_type}'. "
            f"Valid types: top10, above_average, below_average, custom, "
            f"date, blank, notBlank, color, or a list of values."
        )
