# Copyright 2026 OfficeCLI (officecli.ai)
# SPDX-License-Identifier: Apache-2.0

"""Pivot table helper for Excel (.xlsx) files.

Provides full pivot table support using openpyxl's low-level OOXML pivot
table API.  Handles pivot cache creation, field mapping, aggregation
functions, calculated fields, layout modes, and more.

Usage::

    from openpyxl import Workbook
    wb = Workbook()
    # ... populate data sheet ...

    helper = PivotTableHelper(wb)
    helper.add_pivot_table(
        sheet_path='/sheet[2]',
        source_range='Data!A1:E1000',
        rows='Region,Category',
        cols='Quarter',
        values='Revenue:sum,Units:avg',
    )
"""

from __future__ import annotations

import re
from typing import Any

from openpyxl.utils import (
    column_index_from_string,
    get_column_letter,
)
from openpyxl.pivot.cache import (
    CacheDefinition,
    CacheField,
    CacheSource,
    Number as _PN,
    SharedItems,
    String as _PS,
    WorksheetSource,
)
from openpyxl.pivot.table import (
    DataField,
    FieldItem,
    Location,
    PageField,
    PivotField,
    RowColField,
    TableDefinition,
)

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------

# Mapping from user-friendly aggregation names to openpyxl subtotal tokens.
_AGG_MAP: dict[str, str] = {
    "sum": "sum",
    "count": "count",
    "average": "average",
    "avg": "average",
    "min": "min",
    "max": "max",
    "product": "product",
    "countNums": "countNums",
    "stdDev": "stdDev",
    "stdDevP": "stdDevp",
    "var": "var",
    "varP": "varp",
}

_VALID_SHOW_DATA_AS = frozenset(
    {
        "normal",
        "differenceFrom",
        "percentOfDifferenceFrom",
        "percentOfTotal",
        "percentOfRow",
        "percentOfColumn",
        "percentOfParentRow",
        "percentOfParentColumn",
        "runningTotal",
        "percentOfRunningTotal",
        "rankAscending",
        "rankDescending",
    }
)

_VALID_LAYOUTS = frozenset({"compact", "outline", "tabular"})


# ---------------------------------------------------------------------------
# Internal helpers
# ---------------------------------------------------------------------------

def _parse_sheet_path(sheet_path: str) -> int:
    """Parse ``/sheet[N]`` and return the 1-based sheet index.

    Raises:
        ValueError: If the path does not match the expected pattern.
    """
    m = re.match(r"^/?sheet\[(\d+)\]$", sheet_path.strip(), re.IGNORECASE)
    if not m:
        raise ValueError(
            f"Expected sheet path like '/sheet[1]' but got: {sheet_path}"
        )
    return int(m.group(1))


def _split_fields(field_spec: str | list[str] | None) -> list[str]:
    """Normalise a field specifier into a list of trimmed field names.

    Accepts comma-separated strings, lists of strings, or ``None`` (→ empty).
    """
    if not field_spec:
        return []
    if isinstance(field_spec, list):
        return [f.strip() for f in field_spec if f.strip()]
    return [f.strip() for f in field_spec.split(",") if f.strip()]


def _parse_value_spec(spec: str) -> tuple[str, str]:
    """Parse ``'FieldName:agg'`` into ``(field_name, agg)``.

    Defaults to ``'sum'`` when no aggregation is given.
    """
    if ":" in spec:
        field, agg = spec.rsplit(":", 1)
        agg = agg.strip().lower()
        if agg not in _AGG_MAP:
            raise ValueError(
                f"Unknown aggregation '{agg}'. "
                f"Valid: {', '.join(sorted(_AGG_MAP))}"
            )
        return field.strip(), _AGG_MAP[agg]
    return spec.strip(), "sum"


def _parse_source_range(source_range: str) -> tuple[str, str, str]:
    """Parse a source range like ``'Data!A1:E1000'`` into
    ``(sheet_name, from_cell, to_cell)``.
    """
    if "!" not in source_range:
        raise ValueError(
            f"Source range must include sheet name: 'Sheet!A1:E1000', "
            f"got: {source_range}"
        )
    sheet_part, range_part = source_range.split("!", 1)
    sheet_name = sheet_part.strip().strip("'\"")
    if ":" not in range_part:
        raise ValueError(
            f"Source range must be a range 'A1:E1000', got: {range_part}"
        )
    from_cell, to_cell = range_part.split(":", 1)
    return sheet_name, from_cell.strip(), to_cell.strip()


def _get_field_values(
    ws: Any,
    field_name: str,
    header_row: int,
    min_col: int,
    max_col: int,
    max_row: int,
) -> list[str]:
    """Extract all unique string values from a column in the source data.

    Returns the values as strings, with numeric values formatted as their
    string representation.
    """
    col_idx: int | None = None
    for c in range(min_col, max_col + 1):
        cell_val = ws.cell(row=header_row, column=c).value
        if cell_val is not None and str(cell_val).strip() == field_name:
            col_idx = c
            break
    if col_idx is None:
        return []

    values: list[str] = []
    seen: set[str] = set()
    for row in range(header_row + 1, max_row + 1):
        val = ws.cell(row=row, column=col_idx).value
        if val is None:
            s = ""
        else:
            s = str(val)
        if s not in seen:
            seen.add(s)
            values.append(s)
    return values


def _guess_value_type(values: list[str]) -> str:
    """Guess the primary type of a list of stringified values.

    Returns ``'numeric'`` if *all* non-empty values are parseable as numbers,
    ``'string'`` otherwise.
    """
    for v in values:
        if v == "":
            continue
        try:
            float(v)
        except (ValueError, TypeError):
            return "string"
    return "numeric"


def _build_shared_items(values: list[str]) -> tuple[SharedItems, list[FieldItem]]:
    """Build a :class:`SharedItems` and a corresponding list of
    :class:`FieldItem` entries for a pivot field."""
    val_type = _guess_value_type(values)
    items = []
    for v in values:
        if val_type == "numeric" and v != "":
            try:
                items.append(_PN(v=float(v)))
            except (ValueError, TypeError):
                items.append(_PS(v=v))
        else:
            items.append(_PS(v=v))

    shared = SharedItems()
    # Work around openpyxl's read-only tuple by assigning directly
    object.__setattr__(shared, "_fields", tuple(items))

    # Build corresponding FieldItem list (one per shared item)
    field_items: list[FieldItem] = []
    for idx, v in enumerate(values):
        field_items.append(FieldItem(x=idx, t="data"))

    return shared, field_items


# ---------------------------------------------------------------------------
# PivotTableHelper
# ---------------------------------------------------------------------------

class PivotTableHelper:
    """Create and manage Excel pivot tables.

    Wraps openpyxl's low-level pivot table API to provide a high-level
    interface for creating, listing, and manipulating pivot tables.

    Parameters:
        wb: An openpyxl :class:`~openpyxl.workbook.workbook.Workbook` instance.

    Example::

        from openpyxl import load_workbook
        wb = load_workbook('report.xlsx')
        helper = PivotTableHelper(wb)
        helper.add_pivot_table(
            sheet_path='/sheet[2]',
            source_range='Data!A1:E10000',
            rows='Region,Category',
            cols='Quarter',
            values='Revenue:sum,Units:avg',
            show_data_as='percentOfTotal',
            layout='tabular',
        )
        wb.save('report_with_pivot.xlsx')
    """

    def __init__(self, wb: Any) -> None:
        self._wb = wb

    # ------------------------------------------------------------------
    # Create pivot table
    # ------------------------------------------------------------------

    def add_pivot_table(
        self,
        sheet_path: str,
        source_range: str,
        rows: str | list[str] = "",
        cols: str | list[str] = "",
        filters: str | list[str] = "",
        values: str | list[str] = "",
        show_data_as: str = "normal",
        layout: str = "compact",
        name: str | None = None,
        destination: str | None = None,
    ) -> str:
        """Add a pivot table from a source data range.

        Args:
            sheet_path: Target sheet path like ``'/sheet[2]'``.
            source_range: Source data range like ``'Data!A1:E10000'``.
            rows: Comma-separated field names for the row axis.
            cols: Comma-separated field names for the column axis.
            filters: Comma-separated field names for the filter (page) axis.
            values: Comma-separated ``'field:agg'`` pairs.
                Aggregation options: ``sum``, ``count``, ``average`` (or
                ``avg``), ``min``, ``max``, ``product``, ``countNums``,
                ``stdDev``, ``stdDevP``, ``var``, ``varP``.
            show_data_as: Display mode for data fields.  One of ``normal``,
                ``percentOfTotal``, ``percentOfRow``, ``percentOfColumn``,
                ``percentOfParentRow``, ``percentOfParentColumn``,
                ``differenceFrom``, ``percentOfDifferenceFrom``,
                ``runningTotal``, ``rankAscending``, ``rankDescending``,
                ``percentOfRunningTotal``.
            layout: Pivot layout style — ``compact``, ``outline``, or
                ``tabular``.
            name: Optional pivot table name.  Auto-generated if ``None``.
            destination: Where to place the pivot table.  If ``None``, a
                new sheet named ``'PivotTableN'`` is created.

        Returns:
            The path of the sheet containing the pivot table.

        Example::

            path = helper.add_pivot_table(
                sheet_path='/sheet[2]',
                source_range='Data!A1:E10000',
                rows='Region,Category',
                cols='Quarter',
                values='Revenue:sum,Units:avg',
                show_data_as='percentOfTotal',
            )
        """
        # ---- Validate arguments ----
        if show_data_as not in _VALID_SHOW_DATA_AS:
            raise ValueError(
                f"Invalid show_data_as '{show_data_as}'. "
                f"Valid: {', '.join(sorted(_VALID_SHOW_DATA_AS))}"
            )
        if layout not in _VALID_LAYOUTS:
            raise ValueError(
                f"Invalid layout '{layout}'. "
                f"Valid: {', '.join(sorted(_VALID_LAYOUTS))}"
            )

        row_fields = _split_fields(rows)
        col_fields = _split_fields(cols)
        page_fields = _split_fields(filters)
        value_specs = _split_fields(values)

        # Parse source range
        source_sheet_name, from_cell, to_cell = _parse_source_range(source_range)

        # Resolve source worksheet
        if source_sheet_name not in self._wb.sheetnames:
            raise KeyError(f"Source sheet '{source_sheet_name}' not found.")
        source_ws = self._wb[source_sheet_name]

        # Determine source data bounds
        from openpyxl.utils import column_index_from_string, get_column_letter
        m = re.match(r"^([A-Z]+)(\d+)$", from_cell.upper())
        if not m:
            raise ValueError(f"Invalid from_cell: {from_cell}")
        min_col = column_index_from_string(m.group(1))
        header_row = int(m.group(2))

        m2 = re.match(r"^([A-Z]+)(\d+)$", to_cell.upper())
        if not m2:
            raise ValueError(f"Invalid to_cell: {to_cell}")
        max_col = column_index_from_string(m2.group(1))
        max_row = int(m2.group(2))

        # Collect all field names from the header row
        all_fields: list[str] = []
        for c in range(min_col, max_col + 1):
            val = source_ws.cell(row=header_row, column=c).value
            if val is not None:
                all_fields.append(str(val).strip())
            else:
                all_fields.append(f"Column{c}")

        # Validate requested fields exist in the header
        for f in row_fields + col_fields + page_fields:
            if f not in all_fields:
                raise ValueError(
                    f"Field '{f}' not found in source header row. "
                    f"Available: {', '.join(all_fields)}"
                )
        for v_spec in value_specs:
            v_field, _ = _parse_value_spec(v_spec)
            if v_field not in all_fields:
                raise ValueError(
                    f"Value field '{v_field}' not found in source header row. "
                    f"Available: {', '.join(all_fields)}"
                )

        # ---- Build pivot cache ----
        cache_fields: list[CacheField] = []
        field_values_map: dict[str, list[str]] = {}
        for field_name in all_fields:
            vals = _get_field_values(
                source_ws, field_name, header_row, min_col, max_col, max_row
            )
            field_values_map[field_name] = vals
            shared, _ = _build_shared_items(vals)
            cache_fields.append(
                CacheField(name=field_name, sharedItems=shared)
            )

        # Use sheet index for WorksheetSource
        source_sheet_idx = self._wb.sheetnames.index(source_sheet_name) + 1
        # openpyxl WorksheetSource: sheet can be name or index
        cache_source = CacheSource(
            type="worksheet",
            worksheetSource=WorksheetSource(
                ref=f"{from_cell}:{to_cell}",
                sheet=source_ws.title,
            ),
        )

        cache_def = CacheDefinition(
            cacheSource=cache_source,
            cacheFields=cache_fields,
            refreshOnLoad=True,
        )

        # ---- Build pivot table definition ----
        pivot_fields: list[PivotField] = []
        pivot_data_fields: list[DataField] = []
        row_col_fields: list[RowColField] = []
        page_field_defs: list[PageField] = []

        # Keep track of which field index goes to which axis
        field_index_map: dict[str, int] = {}
        all_axis_fields = row_fields + col_fields + page_fields
        for v_spec in value_specs:
            v_field, _ = _parse_value_spec(v_spec)
            if v_field not in all_axis_fields:
                all_axis_fields.append(v_field)

        for idx, field_name in enumerate(all_fields):
            field_index_map[field_name] = idx
            vals = field_values_map[field_name]
            _, field_items = _build_shared_items(vals)

            is_row = field_name in row_fields
            is_col = field_name in col_fields
            is_page = field_name in page_fields
            is_value = any(
                _parse_value_spec(vs)[0] == field_name for vs in value_specs
            )

            axis = None
            if is_row:
                axis = "axisRow"
            elif is_col:
                axis = "axisCol"
            elif is_page:
                axis = "axisPage"

            # Determine subtotal
            if is_value:
                subtotal = "sum"
            else:
                subtotal = "default"

            pf = PivotField(
                name=field_name,
                axis=axis,
                items=field_items,
                showAll=False,
                dataField=is_value,
                defaultSubtotal=(subtotal == "default"),
            )

            # Set layout-specific flags
            if layout == "compact":
                pf.compact = True
                pf.outline = False
            elif layout == "outline":
                pf.compact = False
                pf.outline = True
            elif layout == "tabular":
                pf.compact = False
                pf.outline = False
                pf.subtotalTop = False

            pivot_fields.append(pf)

        # Row axis field references
        for i, field_name in enumerate(row_fields):
            row_col_fields.append(
                RowColField(x=field_index_map[field_name])
            )

        # Column axis field references
        for field_name in col_fields:
            row_col_fields.append(
                RowColField(x=field_index_map[field_name])
            )

        # Page (filter) field references
        for i, field_name in enumerate(page_fields):
            page_field_defs.append(
                PageField(
                    fld=field_index_map[field_name],
                    hier=-1,
                    name=field_name,
                )
            )

        # Data fields (values)
        for v_spec in value_specs:
            v_field, agg = _parse_value_spec(v_spec)
            df = DataField(
                name=v_field,
                fld=field_index_map[v_field],
                subtotal=agg,
                showDataAs=show_data_as,
            )
            pivot_data_fields.append(df)

        # ---- Determine destination ----
        if destination is not None:
            # destination can be "SheetName!A1" or just "A1"
            if "!" in destination:
                dest_sheet_name = destination.split("!", 1)[0].strip().strip("'\"")
                dest_cell = destination.split("!", 1)[1].strip()
            else:
                dest_cell = destination.strip()
                dest_sheet_name = None
        else:
            dest_cell = "A3"

        if destination is None or dest_sheet_name is None:
            # Create a new sheet for the pivot table
            n = 1
            while f"PivotTable{n}" in self._wb.sheetnames:
                n += 1
            pivot_sheet_name = f"PivotTable{n}"
            pivot_ws = self._wb.create_sheet(pivot_sheet_name)
        else:
            if dest_sheet_name not in self._wb.sheetnames:
                raise KeyError(
                    f"Destination sheet '{dest_sheet_name}' not found."
                )
            pivot_ws = self._wb[dest_sheet_name]

        # Generate pivot table name
        if name is None:
            name = f"PivotTable{n}"

        # ---- Build and attach the table definition ----
        # openpyxl requires pivotTableStyle as a plain string,
        # Location with integer row/col hints, and cacheId as int.
        pivot_table = TableDefinition(
            name=name,
            cacheId=0,
            dataOnRows=False,
            dataCaption="Values",
            rowGrandTotals=True,
            colGrandTotals=True,
            showHeaders=True,
            pivotFields=pivot_fields,
            rowFields=row_col_fields,
            colFields=[RowColField(x=-2)] if not col_fields else [],
            dataFields=pivot_data_fields,
            pageFields=page_field_defs,
            location=Location(
                ref=dest_cell,
                firstHeaderRow=1,
                firstDataRow=2,
                firstDataCol=1,
            ),
            pivotTableStyle="PivotStyleMedium9",
        )

        # Work around openpyxl not exposing colFields as a mutable list
        # by using object.__setattr__ on the tuple-backed attribute.
        if col_fields:
            col_rc_fields = [
                RowColField(x=field_index_map[f]) for f in col_fields
            ]
            object.__setattr__(pivot_table, "colFields", col_rc_fields)
        if not row_fields and not col_fields:
            object.__setattr__(pivot_table, "rowFields", [])
            object.__setattr__(pivot_table, "colFields", [])

        # Assign cache
        object.__setattr__(pivot_table, "cache", cache_def)

        # Attach pivot table to the worksheet
        pivot_ws._pivots.append(pivot_table)

        # Find the sheet index for the return path
        sheet_idx = self._wb.sheetnames.index(pivot_ws.title) + 1
        return f"/sheet[{sheet_idx}]"

    # ------------------------------------------------------------------
    # List / get pivot tables
    # ------------------------------------------------------------------

    def list_pivot_tables(
        self, sheet_path: str | None = None
    ) -> list[dict[str, Any]]:
        """List pivot tables, optionally filtered to a single sheet.

        Args:
            sheet_path: If given, only list pivot tables on that sheet
                (e.g. ``'/sheet[1]'``).  ``None`` lists all.

        Returns:
            A list of dicts with keys ``name``, ``sheet``, ``location``,
            ``source_range``, ``data_fields``, ``row_fields``,
            ``col_fields``, ``page_fields``.
        """
        results: list[dict[str, Any]] = []

        if sheet_path is not None:
            idx = _parse_sheet_path(sheet_path)
            ws = self._wb.worksheets[idx - 1]
            self._collect_pivots_for_ws(ws, results)
        else:
            for ws in self._wb.worksheets:
                self._collect_pivots_for_ws(ws, results)

        return results

    def get_pivot_table(self, path: str) -> dict[str, Any]:
        """Get details of a specific pivot table by path.

        Path format: ``'/sheet[N]/pivot[M]'`` where *M* is 1-based pivot
        table index on that sheet.

        Raises:
            ValueError: If the path is malformed or the pivot table does not exist.
        """
        segs = path.strip().strip("/").split("/")
        if len(segs) < 2:
            raise ValueError(
                f"Expected '/sheet[N]/pivot[M]' but got: {path}"
            )
        sheet_idx = _parse_sheet_path(f"/{segs[0]}")
        m = re.match(r"^pivot\[(\d+)\]$", segs[1], re.IGNORECASE)
        if not m:
            raise ValueError(f"Invalid pivot segment: {segs[1]}")
        pivot_idx = int(m.group(1))

        ws = self._wb.worksheets[sheet_idx - 1]
        pivots = ws._pivots
        if pivot_idx < 1 or pivot_idx > len(pivots):
            raise IndexError(
                f"Pivot table index {pivot_idx} out of range "
                f"(1..{len(pivots)}) on sheet '{ws.title}'"
            )
        return self._pivot_to_dict(ws, pivots[pivot_idx - 1], pivot_idx)

    def remove_pivot_table(self, path: str) -> None:
        """Remove a pivot table by path.

        Path format: ``'/sheet[N]/pivot[M]'``.
        """
        segs = path.strip().strip("/").split("/")
        sheet_idx = _parse_sheet_path(f"/{segs[0]}")
        m = re.match(r"^pivot\[(\d+)\]$", segs[1], re.IGNORECASE)
        if not m:
            raise ValueError(f"Invalid pivot segment: {segs[1]}")
        pivot_idx = int(m.group(1))

        ws = self._wb.worksheets[sheet_idx - 1]
        pivots = ws._pivots
        if pivot_idx < 1 or pivot_idx > len(pivots):
            raise IndexError(
                f"Pivot table index {pivot_idx} out of range "
                f"(1..{len(pivots)}) on sheet '{ws.title}'"
            )
        pivots.pop(pivot_idx - 1)

    def refresh_pivot_table(self, path: str) -> None:
        """Mark a pivot table for refresh on open.

        Since openpyxl cannot compute pivot data, this sets the
        ``refreshOnLoad`` flag on the underlying cache so that Excel will
        recalculate the pivot when the file is opened.

        Path format: ``'/sheet[N]/pivot[M]'``.
        """
        segs = path.strip().strip("/").split("/")
        sheet_idx = _parse_sheet_path(f"/{segs[0]}")
        m = re.match(r"^pivot\[(\d+)\]$", segs[1], re.IGNORECASE)
        if not m:
            raise ValueError(f"Invalid pivot segment: {segs[1]}")
        pivot_idx = int(m.group(1))

        ws = self._wb.worksheets[sheet_idx - 1]
        pivots = ws._pivots
        if pivot_idx < 1 or pivot_idx > len(pivots):
            raise IndexError(
                f"Pivot table index {pivot_idx} out of range "
                f"(1..{len(pivots)}) on sheet '{ws.title}'"
            )
        pt = pivots[pivot_idx - 1]
        cache = pt.cache
        if cache is not None:
            cache.refreshOnLoad = True

    # ------------------------------------------------------------------
    # Calculated fields
    # ------------------------------------------------------------------

    def add_calculated_field(
        self, pivot_path: str, name: str, formula: str
    ) -> None:
        """Add a calculated field to an existing pivot table.

        The formula should use field names as references, e.g.
        ``'=Revenue - Cost'``.  The leading ``=`` is optional.

        Args:
            pivot_path: Path to the pivot table (``'/sheet[N]/pivot[M]'``).
            name: Name for the calculated field.
            formula: Formula string (e.g. ``'=Revenue-Cost'``).
        """
        segs = pivot_path.strip().strip("/").split("/")
        sheet_idx = _parse_sheet_path(f"/{segs[0]}")
        m = re.match(r"^pivot\[(\d+)\]$", segs[1], re.IGNORECASE)
        if not m:
            raise ValueError(f"Invalid pivot segment: {segs[1]}")
        pivot_idx = int(m.group(1))

        ws = self._wb.worksheets[sheet_idx - 1]
        pivots = ws._pivots
        if pivot_idx < 1 or pivot_idx > len(pivots):
            raise IndexError(
                f"Pivot table index {pivot_idx} out of range "
                f"(1..{len(pivots)}) on sheet '{ws.title}'"
            )
        pt = pivots[pivot_idx - 1]

        # Normalise formula
        formula = formula.strip()
        if not formula.startswith("="):
            formula = "=" + formula

        # Add to cache fields as a calculated field
        cache = pt.cache
        if cache is None:
            raise RuntimeError("Pivot table has no cache attached.")

        # Create a new cache field for the calculated field
        calc_field = CacheField(
            name=name,
            formula=formula,
            databaseField=False,
        )
        object.__setattr__(calc_field, "sharedItems", SharedItems())
        existing = list(cache.cacheFields) if cache.cacheFields else []
        existing.append(calc_field)
        object.__setattr__(cache, "cacheFields", tuple(existing))

        # Add a data field referencing the new calculated field
        field_idx = len(existing) - 1
        df = DataField(
            name=name,
            fld=field_idx,
            subtotal="sum",
        )
        existing_df = list(pt.dataFields) if pt.dataFields else []
        existing_df.append(df)
        object.__setattr__(pt, "dataFields", existing_df)

    # ------------------------------------------------------------------
    # Internal helpers
    # ------------------------------------------------------------------

    @staticmethod
    def _collect_pivots_for_ws(
        ws: Any, results: list[dict[str, Any]]
    ) -> None:
        """Append pivot table info dicts for a worksheet to *results*."""
        pivots = ws._pivots
        for idx, pt in enumerate(pivots, 1):
            results.append(PivotTableHelper._pivot_to_dict(ws, pt, idx))

    @staticmethod
    def _pivot_to_dict(
        ws: Any, pt: TableDefinition, idx: int
    ) -> dict[str, Any]:
        """Convert a :class:`TableDefinition` to a serialisable dict."""
        info: dict[str, Any] = {
            "path": f"/sheet[{ws.title}]/pivot[{idx}]",
            "name": pt.name,
            "sheet": ws.title,
            "location": pt.location.ref if pt.location else None,
        }

        # Source range from cache
        cache = pt.cache
        if cache and cache.cacheSource:
            ws_src = cache.cacheSource.worksheetSource
            if ws_src:
                src = ""
                if ws_src.sheet:
                    src += ws_src.sheet
                src += "!" if src else ""
                if ws_src.ref:
                    src += ws_src.ref
                info["source_range"] = src

        # Data fields
        if pt.dataFields:
            info["data_fields"] = [
                {
                    "name": df.name,
                    "field": df.fld,
                    "subtotal": df.subtotal,
                    "showDataAs": df.showDataAs,
                }
                for df in pt.dataFields
            ]

        # Row fields
        if pt.rowFields:
            info["row_fields"] = [
                rf.x for rf in pt.rowFields if isinstance(rf.x, int)
            ]

        # Column fields
        if pt.colFields:
            info["col_fields"] = [
                cf.x for cf in pt.colFields if isinstance(cf.x, int)
            ]

        # Page fields
        if pt.pageFields:
            info["page_fields"] = [
                {"field": pf.fld, "name": pf.name}
                for pf in pt.pageFields
            ]

        return info
