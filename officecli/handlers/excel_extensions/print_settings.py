# Copyright 2026 OfficeCLI (officecli.ai)
# SPDX-License-Identifier: Apache-2.0

"""Print and page setup helper for Excel worksheets.

Provides operations for configuring page layout, margins, print areas,
repeating titles, page breaks, and related print settings via openpyxl.
"""

from __future__ import annotations

import re
from typing import Any

from openpyxl.worksheet.worksheet import Worksheet
from openpyxl.worksheet.page import PageMargins
from openpyxl.worksheet.pagebreak import Break
from openpyxl.worksheet.properties import PageSetupProperties

from ...core.exceptions import CliException, InvalidValueException

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------

_ORIENTATIONS = frozenset({"portrait", "landscape"})

# Paper sizes – maps common names to openpyxl integer constants
_PAPER_SIZES: dict[str, int] = {
    "letter": 1,
    "letterSmall": 2,
    "tabloid": 3,
    "ledger": 4,
    "legal": 5,
    "statement": 6,
    "executive": 7,
    "a3": 8,
    "a4": 9,
    "a4Small": 10,
    "a5": 11,
    "b4": 12,
    "b5": 13,
    "folio": 14,
    "quarto": 15,
    "standard1": 16,
    "standard2": 17,
    "note": 18,
    "9": 19,
    "10": 20,
    "11": 21,
    "csheet": 24,
    "dsheet": 25,
    "esheet": 26,
    "envelopeDL": 27,
    "envelopeC5": 28,
    "envelopeC3": 29,
    "envelopeC4": 30,
    "envelopeC6": 31,
    "envelopeB4": 33,
    "envelopeB5": 34,
    "envelopeB6": 35,
    "envelopeItaly": 36,
    "envelopeMonarch": 37,
    "envelopePersonal": 38,
    "fanfoldUS": 39,
    "fanfoldGerman": 40,
    "fanfoldGermanLegal": 41,
    "b4JIS": 44,
    "b5JIS": 45,
}

_PAGE_ORDERS = frozenset({"downThenOver", "overThenDown"})


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------


def _resolve_sheet(workbook: Any, sheet_path: str) -> Worksheet:
    """Resolve *sheet_path* to an openpyxl ``Worksheet``."""
    if not sheet_path:
        raise CliException(
            "Sheet path is required.",
            code="invalid_path",
            suggestion='Provide a path like "/sheet[1]" or a sheet name.',
        )

    m = re.match(r"^/?sheet\[(\d+)\]$", sheet_path.strip(), re.IGNORECASE)
    if m:
        idx = int(m.group(1))
        sheets = list(workbook.worksheets)
        if idx < 1 or idx > len(sheets):
            raise CliException(
                f"Sheet index {idx} out of range (1..{len(sheets)}).",
                code="not_found",
            )
        return sheets[idx - 1]

    if sheet_path in workbook.sheetnames:
        return workbook[sheet_path]

    raise CliException(
        f"Sheet '{sheet_path}' not found.",
        code="not_found",
        suggestion="Check the sheet name or index.",
    )


def _resolve_paper_size(size_str: str | int) -> int:
    """Resolve a paper size name or integer to the openpyxl constant."""
    if isinstance(size_str, int):
        return size_str

    key = size_str.strip()
    # Try exact match
    if key in _PAPER_SIZES:
        return _PAPER_SIZES[key]

    # Case-insensitive
    key_lower = key.lower()
    for name, code in _PAPER_SIZES.items():
        if name.lower() == key_lower:
            return code

    # Try direct integer parse
    try:
        return int(key)
    except ValueError:
        pass

    raise InvalidValueException(
        size_str,
        reason=(
            f"Unknown paper size '{size_str}'. "
            f"Supported: {', '.join(sorted(_PAPER_SIZES.keys()))}"
        ),
    )


# ---------------------------------------------------------------------------
# PrintSettingsHelper
# ---------------------------------------------------------------------------


class PrintSettingsHelper:
    """Print and page setup operations for Excel worksheets."""

    def set_page_setup(
        self,
        workbook: Any,
        sheet_path: str,
        **settings: Any,
    ) -> None:
        """Set page setup properties on a sheet.

        Accepted keyword arguments:

        orientation : str
            ``portrait`` or ``landscape``.
        paper_size : str | int
            Paper size name (e.g. ``A4``, ``Letter``) or integer constant.
        fit_to_width : int | None
            Number of pages wide (0 or None = use as many as needed).
        fit_to_height : int | None
            Number of pages tall.
        page_order : str
            ``downThenOver`` or ``overThenDown``.
        page_zoom : int
            Zoom percentage (10–400).
        black_and_white : bool
            Print in black and white.
        """
        ws = _resolve_sheet(workbook, sheet_path)
        ps = ws.page_setup

        if "orientation" in settings:
            orient = settings["orientation"]
            if orient not in _ORIENTATIONS:
                raise InvalidValueException(
                    orient,
                    reason=f"Must be one of: {', '.join(sorted(_ORIENTATIONS))}",
                )
            ps.orientation = orient

        if "paper_size" in settings:
            ps.paperSize = _resolve_paper_size(settings["paper_size"])

        if "fit_to_width" in settings:
            val = settings["fit_to_width"]
            if val is not None:
                ps.fitToWidth = int(val)
                ws.page_setup.fitToPage = True
            else:
                ps.fitToWidth = 0
                ws.page_setup.fitToPage = False

        if "fit_to_height" in settings:
            val = settings["fit_to_height"]
            if val is not None:
                ps.fitToHeight = int(val)
                ws.page_setup.fitToPage = True
            else:
                ps.fitToHeight = 0
                ws.page_setup.fitToPage = False

        if "page_order" in settings:
            order = settings["page_order"]
            if order not in _PAGE_ORDERS:
                raise InvalidValueException(
                    order,
                    reason=f"Must be one of: {', '.join(sorted(_PAGE_ORDERS))}",
                )
            ps.pageOrder = order

        if "page_zoom" in settings:
            zoom = int(settings["page_zoom"])
            if zoom < 10 or zoom > 400:
                raise InvalidValueException(
                    zoom,
                    reason="Zoom must be between 10 and 400.",
                )
            ps.zoom = zoom

        if "black_and_white" in settings:
            ws.print_options.blackAndWhite = bool(settings["black_and_white"])

    def set_margins(
        self,
        workbook: Any,
        sheet_path: str,
        left: float = 0.75,
        right: float = 0.75,
        top: float = 1.0,
        bottom: float = 1.0,
        header: float = 0.3,
        footer: float = 0.3,
    ) -> None:
        """Set print margins in inches.

        Parameters
        ----------
        left, right, top, bottom : float
            Page margins in inches (default 0.75 / 1.0).
        header, footer : float
            Header/footer distance from edge in inches (default 0.3).
        """
        ws = _resolve_sheet(workbook, sheet_path)

        for name, val in [
            ("left", left),
            ("right", right),
            ("top", top),
            ("bottom", bottom),
            ("header", header),
            ("footer", footer),
        ]:
            if val < 0:
                raise InvalidValueException(val, reason=f"Margin '{name}' must be non-negative.")

        ws.page_margins = PageMargins(
            left=left,
            right=right,
            top=top,
            bottom=bottom,
            header=header,
            footer=footer,
        )

    def set_print_title_rows(self, workbook: Any, sheet_path: str, rows: str) -> None:
        """Set repeating rows for printing.

        Parameters
        ----------
        rows : str
            Row range expression, e.g. ``'$1:$2'``.  Must contain ``$``.
        """
        ws = _resolve_sheet(workbook, sheet_path)

        if not rows or "$" not in rows:
            raise InvalidValueException(
                rows,
                reason="Must be a row range like '$1:$2' (with $ signs).",
            )

        ws.print_title_rows = rows

    def set_print_title_cols(self, workbook: Any, sheet_path: str, cols: str) -> None:
        """Set repeating columns for printing.

        Parameters
        ----------
        cols : str
            Column range expression, e.g. ``'$A:$B'``.  Must contain ``$``.
        """
        ws = _resolve_sheet(workbook, sheet_path)

        if not cols or "$" not in cols:
            raise InvalidValueException(
                cols,
                reason="Must be a column range like '$A:$B' (with $ signs).",
            )

        ws.print_title_cols = cols

    def set_print_area(self, workbook: Any, sheet_path: str, area: str) -> None:
        """Set the print area.

        Parameters
        ----------
        area : str
            Cell range, e.g. ``'A1:F50'``.
        """
        ws = _resolve_sheet(workbook, sheet_path)

        if not area:
            raise InvalidValueException(area, reason="Print area must not be empty.")

        ws.print_area = area

    def clear_print_area(self, workbook: Any, sheet_path: str) -> None:
        """Clear the print area for a sheet."""
        ws = _resolve_sheet(workbook, sheet_path)
        ws.print_area = ""

    def set_page_breaks(
        self,
        workbook: Any,
        sheet_path: str,
        row_breaks: list[int] | None = None,
        col_breaks: list[int] | None = None,
    ) -> None:
        """Set page breaks at specific rows and/or columns.

        Parameters
        ----------
        row_breaks : list[int] | None
            0-indexed row numbers where horizontal breaks occur.
        col_breaks : list[int] | None
            0-indexed column numbers where vertical breaks occur.
        """
        ws = _resolve_sheet(workbook, sheet_path)

        # Row breaks
        if row_breaks is not None:
            # Clear existing and add new
            ws.row_breaks = ws.row_breaks.__class__()
            for r in row_breaks:
                if r < 0:
                    raise InvalidValueException(r, reason="Row break must be non-negative.")
                ws.row_breaks.append(Break(id=r, max=ws.max_row or 1))

        if col_breaks is not None:
            ws.col_breaks = ws.col_breaks.__class__()
            for c in col_breaks:
                if c < 0:
                    raise InvalidValueException(c, reason="Column break must be non-negative.")
                ws.col_breaks.append(Break(id=c, max=ws.max_column or 1))

    def get_page_setup(self, workbook: Any, sheet_path: str) -> dict[str, Any]:
        """Return the current page setup as a dict.

        Returns
        -------
        dict
            Keys include ``orientation``, ``paper_size``, ``margins``,
            ``print_area``, ``print_title_rows``, ``print_title_cols``,
            ``fit_to_width``, ``fit_to_height``, ``page_order``, ``zoom``,
            ``row_breaks``, ``col_breaks``.
        """
        ws = _resolve_sheet(workbook, sheet_path)
        ps = ws.page_setup
        pm = ws.page_margins

        # Determine paper size name
        paper_size_int = ps.paperSize
        paper_name = str(paper_size_int)
        for name, code in _PAPER_SIZES.items():
            if code == paper_size_int:
                paper_name = name
                break

        # Row breaks
        rb_list: list[int] = []
        if ws.row_breaks:
            for brk in ws.row_breaks.brk:
                rb_list.append(int(brk.id))

        # Col breaks
        cb_list: list[int] = []
        if ws.col_breaks:
            for brk in ws.col_breaks.brk:
                cb_list.append(int(brk.id))

        return {
            "orientation": ps.orientation or "portrait",
            "paper_size": paper_name,
            "paper_size_code": paper_size_int,
            "margins": {
                "left": pm.left,
                "right": pm.right,
                "top": pm.top,
                "bottom": pm.bottom,
                "header": pm.header,
                "footer": pm.footer,
            },
            "print_area": ws.print_area,
            "print_title_rows": ws.print_title_rows,
            "print_title_cols": ws.print_title_cols,
            "fit_to_width": ps.fitToWidth,
            "fit_to_height": ps.fitToHeight,
            "fit_to_page": ps.fitToPage,
            "page_order": ps.pageOrder,
            "scale": ps.scale,
            "row_breaks": rb_list,
            "col_breaks": cb_list,
        }
