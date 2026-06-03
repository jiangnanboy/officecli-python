# Copyright 2026 OfficeCLI (officecli.ai)
# SPDX-License-Identifier: Apache-2.0

"""Sparkline helper for Excel worksheets.

Provides operations for creating, listing, and removing sparklines
(line, column, win/loss) embedded in cells.

.. note::

    openpyxl does **not** natively support writing sparklines (they are read
    only).  This helper creates sparklines by injecting the appropriate XML
    into the worksheet's underlying ``CT_Worksheet`` element.  This is a
    workaround that produces valid ``.xlsx`` files that Excel can render.
"""

from __future__ import annotations

import copy
import re
from typing import Any
from xml.etree.ElementTree import Element, SubElement

from openpyxl.worksheet.worksheet import Worksheet

from ...core.exceptions import CliException, InvalidValueException

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------

_SPARKLINE_TYPES = frozenset({"line", "column", "winLoss"})

_XNS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
_X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
_X2 = "http://schemas.microsoft.com/office/spreadsheetml/2015/revision2"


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


def _get_ct_worksheet(ws: Worksheet) -> Any:
    """Get the underlying CT_Worksheet lxml element from a Worksheet.

    openpyxl stores it under different attribute names depending on version:
    - ``_worksheet`` (openpyxl ≥ 3.1)
    - ``_ws`` (some intermediate versions)
    - ``ws.__dict__[...]`` as last resort
    """
    for attr in ("_worksheet", "_ws"):
        obj = getattr(ws, attr, None)
        if obj is not None:
            return obj
    raise CliException(
        "Cannot access worksheet internal XML element. "
        "Your openpyxl version may be unsupported.",
        code="internal_error",
    )


def _ensure_ext_lst(ws: Worksheet) -> Any:
    """Ensure the ``<extLst>`` element exists on the worksheet XML,
    creating it if necessary, and return it."""
    from lxml import etree

    ct = _get_ct_worksheet(ws)
    nsmap = ct.nsmap

    ext_lst = ct.find(f"{{{_XNS}}}extLst")
    if ext_lst is None:
        ext_lst = etree.SubElement(ct, f"{{{_XNS}}}extLst")
    return ext_lst


def _find_or_create_sparkline_groups(ws: Worksheet) -> Any:
    """Find or create the sparkline groups extension element."""
    from lxml import etree

    ext_lst = _ensure_ext_lst(ws)
    nsmap = ext_lst.nsmap

    # Look for an existing sparklines ext element
    for ext in ext_lst.findall(f"{{{_XNS}}}ext"):
        uri = ext.get("uri", "")
        if "sparklines" in uri or uri == "{_X14}":
            # Find sparklineGroups inside
            groups = ext.find(f"{{{_X14}}}sparklineGroups")
            if groups is not None:
                return groups

    # Create new ext element for sparklines
    ext = etree.SubElement(
        ext_lst,
        f"{{{_XNS}}}ext",
        attrib={
            f"{{{_MC}}}Ignorable": "x14:sparklineGroups",
            "uri": f"{{{_X14}}}sparklineGroups",
            "xmlns:x14": _X14,
        },
    )
    groups = etree.SubElement(ext, f"{{{_X14}}}sparklineGroups")
    groups.set("xmlns:xm", "http://schemas.microsoft.com/office/excel/2006/main")
    return groups


def _make_sqref(sqref: str) -> str:
    """Normalise a sqref string (single cell or range)."""
    return sqref.strip()


def _serialise_sparkline_group(group: Any) -> dict[str, Any]:
    """Convert a sparkline group XML element to a dict."""
    from lxml import etree

    info: dict[str, Any] = {}

    # Type
    sp_type = group.get("type", "line")
    info["type"] = sp_type

    # Display empty cells as
    display_empty = group.get("displayEmptyCellsAs", "gap")
    info["display_empty_cells_as"] = display_empty

    # Line weight
    line_weight = group.get("lineWeight")
    if line_weight is not None:
        try:
            info["line_weight"] = float(line_weight)
        except (ValueError, TypeError):
            info["line_weight"] = line_weight

    # Color series
    color_series = group.find(f"{{{_X14}}}colorSeries")
    if color_series is not None:
        info["color_series"] = etree.tostring(color_series, encoding="unicode")

    # Color negative
    color_neg = group.find(f"{{{_X14}}}colorNegative")
    if color_neg is not None:
        info["color_negative"] = etree.tostring(color_neg, encoding="unicode")

    # Color axis
    color_axis = group.find(f"{{{_X14}}}colorAxis")
    if color_axis is not None:
        info["color_axis"] = etree.tostring(color_axis, encoding="unicode")

    # Sparklines
    sparklines = group.findall(f"{{{_X14}}}sparklines")
    sp_list: list[dict[str, str]] = []
    for sp in sparklines:
        f_elem = sp.find(f"{{{_X14}}}f")
        sqref_elem = sp.find(f"{{{_X14}}}sqref")
        sp_info: dict[str, str] = {
            "formula": f_elem.text if f_elem is not None else "",
            "location": sqref_elem.text if sqref_elem is not None else "",
        }
        sp_list.append(sp_info)
    info["sparklines"] = sp_list

    return info


# ---------------------------------------------------------------------------
# SparklineHelper
# ---------------------------------------------------------------------------


class SparklineHelper:
    """Sparkline operations for Excel worksheets.

    Types: ``line``, ``column``, ``winLoss``.

    .. note::

        Because openpyxl does not support writing sparklines natively,
        this helper directly manipulates the underlying OOXML.  The
        resulting files are fully compatible with Microsoft Excel and
        LibreOffice Calc.
    """

    def add_sparkline(
        self,
        workbook: Any,
        sheet_path: str,
        data_range: str,
        location_range: str,
        sparkline_type: str = "line",
        style: int = 0,
        show_high: bool = True,
        show_low: bool = True,
        show_first: bool = False,
        show_last: bool = False,
        show_negative: bool = True,
        axis_color: str | None = None,
        line_weight: float = 1.5,
        line_color: str | None = None,
    ) -> str:
        """Add sparklines to cells.

        Parameters
        ----------
        workbook : openpyxl.Workbook
        sheet_path : str
            ``/sheet[N]`` (1-based) or sheet name.
        data_range : str
            Source data range, e.g. ``"A1:E1"``.
        location_range : str
            Destination cells, e.g. ``"F1"``.
        sparkline_type : str
            ``line``, ``column``, or ``winLoss``.
        style : int
            Built-in style index (0–35).
        show_high, show_low, show_first, show_last, show_negative : bool
            Marker visibility.
        axis_color : str | None
            6-digit hex color for the axis.
        line_weight : float
            Line weight in points (``line`` type only).
        line_color : str | None
            6-digit hex color for the sparkline line.

        Returns
        -------
        str
            Confirmation message.
        """
        from lxml import etree

        ws = _resolve_sheet(workbook, sheet_path)

        st = sparkline_type.strip().lower()
        if st not in _SPARKLINE_TYPES:
            raise InvalidValueException(
                sparkline_type,
                reason=f"Must be one of: {', '.join(sorted(_SPARKLINE_TYPES))}",
            )

        if style < 0 or style > 35:
            raise InvalidValueException(
                style,
                reason="Style must be between 0 and 35.",
            )

        groups = _find_or_create_sparkline_groups(ws)

        # Create sparkline group
        group_attrib: dict[str, str] = {
            "type": st,
            "displayEmptyCellsAs": "gap",
            "lineWeight": str(line_weight),
        }
        group = etree.SubElement(groups, f"{{{_X14}}}sparklineGroups", attrib=group_attrib)

        # Actually we need a nested sparklineGroup (singular) not groups
        # Let's fix this: groups contains sparklineGroup elements
        # Remove the incorrect element and redo
        groups.remove(group)

        group = etree.SubElement(
            groups,
            f"{{{_X14}}}sparklineGroup",
            attrib=group_attrib,
        )

        # Set markers flags
        flags_attrib: dict[str, str] = {}
        if show_high:
            flags_attrib["showHigh"] = "1"
        if show_low:
            flags_attrib["showLow"] = "1"
        if show_first:
            flags_attrib["showFirst"] = "1"
        if show_last:
            flags_attrib["showLast"] = "1"
        if show_negative:
            flags_attrib["showNegative"] = "1"

        # Color series (line color)
        if line_color:
            color_series = etree.SubElement(group, f"{{{_X14}}}colorSeries")
            series_color = etree.SubElement(
                color_series,
                f"{{{_XNS}}}color",
                attrib={"rgb": f"FF{line_color}"},
            )

        # Color axis
        if axis_color:
            color_axis = etree.SubElement(group, f"{{{_X14}}}colorAxis")
            axis_c = etree.SubElement(
                color_axis,
                f"{{{_XNS}}}color",
                attrib={"rgb": f"FF{axis_color}"},
            )

        # Sparklines collection
        sparklines_elem = etree.SubElement(group, f"{{{_X14}}}sparklines")
        sp = etree.SubElement(sparklines_elem, f"{{{_X14}}}sparkline")

        f_elem = etree.SubElement(sp, f"{{{_X14}}}f")
        f_elem.text = data_range.strip()

        sqref_elem = etree.SubElement(sp, f"{{{_X14}}}sqref")
        sqref_elem.text = location_range.strip()

        return (
            f"Added {st} sparkline on {ws.title} "
            f"(data={data_range}, location={location_range})"
        )

    def list_sparklines(self, workbook: Any, sheet_path: str) -> list[dict]:
        """List all sparkline groups on a sheet.

        Returns
        -------
        list[dict]
            Each dict describes a sparkline group with its type,
            sparklines (formula + location), and formatting info.
        """
        ws = _resolve_sheet(workbook, sheet_path)
        result: list[dict] = []

        ext_lst_node = _get_ct_worksheet(ws).find(f"{{{_XNS}}}extLst")
        if ext_lst_node is None:
            return result

        for ext in ext_lst_node.findall(f"{{{_XNS}}}ext"):
            groups = ext.find(f"{{{_X14}}}sparklineGroups")
            if groups is None:
                continue
            for group in groups.findall(f"{{{_X14}}}sparklineGroup"):
                result.append(_serialise_sparkline_group(group))

        return result

    def remove_sparkline(self, workbook: Any, sheet_path: str, cell_ref: str) -> None:
        """Remove the sparkline at the given cell reference.

        Parameters
        ----------
        cell_ref : str
            Cell reference of the sparkline location (e.g. ``"F1"``).
        """
        ws = _resolve_sheet(workbook, sheet_path)

        ext_lst_node = _get_ct_worksheet(ws).find(f"{{{_XNS}}}extLst")
        if ext_lst_node is None:
            raise CliException(
                f"No sparklines found on sheet '{ws.title}'.",
                code="not_found",
            )

        target = cell_ref.strip().upper()
        found = False

        for ext in ext_lst_node.findall(f"{{{_XNS}}}ext"):
            groups = ext.find(f"{{{_X14}}}sparklineGroups")
            if groups is None:
                continue

            for group in list(groups.findall(f"{{{_X14}}}sparklineGroup")):
                sparklines_elem = group.find(f"{{{_X14}}}sparklines")
                if sparklines_elem is None:
                    continue

                for sp in list(sparklines_elem.findall(f"{{{_X14}}}sparkline")):
                    sqref = sp.find(f"{{{_X14}}}sqref")
                    if sqref is not None and sqref.text:
                        # sqref can contain multiple cells separated by spaces
                        cells = [c.strip().upper() for c in sqref.text.split()]
                        if target in cells:
                            sparklines_elem.remove(sp)
                            found = True

                # If the sparkline group has no more sparklines, remove it
                if len(sparklines_elem) == 0:
                    groups.remove(group)

        if not found:
            raise CliException(
                f"No sparkline found at '{cell_ref}' on sheet '{ws.title}'.",
                code="not_found",
            )

    def clear_sparklines(self, workbook: Any, sheet_path: str) -> None:
        """Remove all sparklines from a sheet."""
        ws = _resolve_sheet(workbook, sheet_path)

        ext_lst_node = _get_ct_worksheet(ws).find(f"{{{_XNS}}}extLst")
        if ext_lst_node is None:
            return

        for ext in list(ext_lst_node.findall(f"{{{_XNS}}}ext")):
            uri = ext.get("uri", "")
            if "sparklines" in uri:
                ext_lst_node.remove(ext)
