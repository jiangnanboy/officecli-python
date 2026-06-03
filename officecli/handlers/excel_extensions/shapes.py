# Copyright 2026 OfficeCLI (officecli.ai)
# SPDX-License-Identifier: Apache-2.0

"""Shape helper for Excel worksheets.

Provides operations for adding, listing, removing, and styling shapes
(rectangles, ovals, triangles, arrows, etc.) in Excel worksheets.

.. note::

    openpyxl does not have a high-level shape API like python-pptx.  This
    helper injects the necessary drawing XML into the worksheet to create
    shapes that render correctly in Microsoft Excel and LibreOffice Calc.
"""

from __future__ import annotations

import re
from typing import Any

from openpyxl.drawing.spreadsheet_drawing import SpreadsheetDrawing
from openpyxl.utils.cell import coordinate_from_string, column_index_from_string
from openpyxl.worksheet.worksheet import Worksheet

from ...core.exceptions import CliException, InvalidValueException
from ...core.units import parse_color

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------

# Map of shape names to OOXML preset geometry names
_SHAPE_MAP: dict[str, str] = {
    "rectangle": "rect",
    "roundedRectangle": "roundRect",
    "oval": "ellipse",
    "circle": "ellipse",
    "triangle": "triangle",
    "diamond": "diamond",
    "pentagon": "pentagon",
    "hexagon": "hexagon",
    "heptagon": "heptagon",
    "octagon": "octagon",
    "star": "star5",          # 5-pointed star
    "star4": "star4",
    "star5": "star5",
    "star6": "star6",
    "star8": "star8",
    "star10": "star10",
    "star12": "star12",
    "star16": "star16",
    "star24": "star24",
    "star32": "star32",
    "arrow": "bentArrow",
    "rightArrow": "rightArrow",
    "leftArrow": "leftArrow",
    "upArrow": "upArrow",
    "downArrow": "downArrow",
    "leftRightArrow": "leftRightArrow",
    "upDownArrow": "upDownArrow",
    "chevron": "chevron",
    "heart": "heart",
    "lightning": "lightningBolt",
    "sun": "sun",
    "moon": "moon",
    "cloud": "cloud",
    "cross": "cross",
    "plus": "plus",
    "minus": "minus",
    "parallelogram": "parallelogram",
    "trapezoid": "trapezoid",
    "isocTriangle": "isocelesTriangle",
    "noSmoking": "noSmoking",
    "blockArc": "blockArc",
    "foldedCorner": "foldedCorner",
    "smileyFace": "smileyFace",
    "frame": "frame",
    "wedgeRect": "wedgeRect",
}

_VALID_SHAPE_TYPES = frozenset(_SHAPE_MAP.keys())

# OOXML namespaces
_A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
_X_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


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


def _emu(val: int) -> int:
    """Convert a value to EMU (assume pixels → EMU at 96 DPI)."""
    # 1 pixel = 9525 EMU
    return int(val * 9525)


def _get_or_create_drawing(ws: Worksheet) -> SpreadsheetDrawing:
    """Ensure the worksheet has a drawing and return it."""
    if ws._drawing is None:
        ws._drawing = SpreadsheetDrawing()
    return ws._drawing


def _find_shape_by_index(ws: Worksheet, index: int) -> Any:
    """Find a shape (twoCellAnchor) in the worksheet drawing by 0-based index."""
    drawing = _get_or_create_drawing(ws)

    # Iterate over anchors in the drawing's XML
    from lxml import etree

    anchors = list(drawing)
    # Filter to twoCellAnchor elements
    anchors = [a for a in anchors if "twoCellAnchor" in a.tag]

    if index < 0 or index >= len(anchors):
        raise CliException(
            f"Shape index {index} out of range (0..{len(anchors) - 1}).",
            code="not_found",
        )
    return anchors[index]


def _list_shape_anchors(ws: Worksheet) -> list[Any]:
    """List all twoCellAnchor elements containing shapes."""
    drawing = _get_or_create_drawing(ws)
    from lxml import etree

    anchors = []
    for child in drawing:
        if "twoCellAnchor" in child.tag:
            anchors.append(child)
    return anchors


def _shape_info_from_anchor(anchor: Any) -> dict[str, Any]:
    """Extract shape information from a twoCellAnchor element."""
    from lxml import etree

    info: dict[str, Any] = {}

    # From/to positions
    from_elem = anchor.find(f"{{{_X_NS}}}from")
    to_elem = anchor.find(f"{{{_X_NS}}}to")

    if from_elem is not None:
        col = from_elem.find(f"{{{_X_NS}}}col")
        row = from_elem.find(f"{{{_X_NS}}}row")
        if col is not None:
            info["from_col"] = int(col.text)
        if row is not None:
            info["from_row"] = int(row.text)

    if to_elem is not None:
        col = to_elem.find(f"{{{_X_NS}}}col")
        row = to_elem.find(f"{{{_X_NS}}}row")
        if col is not None:
            info["to_col"] = int(col.text)
        if row is not None:
            info["to_row"] = int(row.text)

    # Shape preset / spPr
    sp = anchor.find(f".//{{{_A_NS}}}sp")
    if sp is not None:
        sp_pr = sp.find(f"{{{_A_NS}}}spPr")
        if sp_pr is not None:
            prst = sp_pr.find(f"{{{_A_NS}}}prstGeom")
            if prst is not None:
                info["preset"] = prst.get("prst", "unknown")

        # Text body
        txBody = sp.find(f"{{{_A_NS}}}txBody")
        if txBody is not None:
            text_parts = []
            for p in txBody.findall(f"{{{_A_NS}}}p"):
                for r in p.findall(f"{{{_A_NS}}}r"):
                    t = r.find(f"{{{_A_NS}}}t")
                    if t is not None and t.text:
                        text_parts.append(t.text)
            info["text"] = "".join(text_parts)

    return info


# ---------------------------------------------------------------------------
# ShapeHelper
# ---------------------------------------------------------------------------


class ShapeHelper:
    """Excel shape operations.

    Supported shape types include ``rectangle``, ``roundedRectangle``,
    ``oval``, ``triangle``, ``diamond``, ``pentagon``, ``hexagon``, ``star``,
    ``arrow``, ``heart``, ``chevron``, and many more.

    Positions and dimensions are specified in pixels (converted to EMU
    internally at 96 DPI).
    """

    def add_shape(
        self,
        workbook: Any,
        sheet_path: str,
        shape_type: str,
        x: int,
        y: int,
        width: int,
        height: int,
        text: str = "",
        fill_color: str | None = None,
        line_color: str | None = None,
    ) -> str:
        """Add a shape to a sheet.

        Parameters
        ----------
        workbook : openpyxl.Workbook
        sheet_path : str
            ``/sheet[N]`` (1-based) or sheet name.
        shape_type : str
            Name of the shape (e.g. ``rectangle``, ``oval``, ``star``).
        x, y : int
            Top-left position in pixels (column/row offset).
        width, height : int
            Dimensions in pixels.
        text : str
            Text displayed inside the shape.
        fill_color, line_color : str | None
            6-digit hex, named colour, or ``rgb()`` notation.

        Returns
        -------
        str
            Confirmation message.
        """
        from lxml import etree

        ws = _resolve_sheet(workbook, sheet_path)

        st = shape_type.strip()
        if st not in _VALID_SHAPE_TYPES:
            raise InvalidValueException(
                shape_type,
                reason=(
                    f"Unknown shape type '{st}'. "
                    f"Supported: {', '.join(sorted(_VALID_SHAPE_TYPES))}"
                ),
            )

        preset = _SHAPE_MAP[st]
        drawing = _get_or_create_drawing(ws)

        # Create twoCellAnchor
        anchor = etree.SubElement(drawing, f"{{{_X_NS}}}twoCellAnchor")

        # From position (convert pixel x,y to column/row approximation)
        # We use the EMU values directly as offsets within cells
        from_elem = etree.SubElement(anchor, f"{{{_X_NS}}}from")
        col_elem = etree.SubElement(from_elem, f"{{{_X_NS}}}col")
        col_elem.text = str(x // 64)  # Approximate column
        col_off = etree.SubElement(from_elem, f"{{{_X_NS}}}colOff")
        col_off.text = str(_emu(x % 64))
        row_elem = etree.SubElement(from_elem, f"{{{_X_NS}}}row")
        row_elem.text = str(y // 20)  # Approximate row
        row_off = etree.SubElement(from_elem, f"{{{_X_NS}}}rowOff")
        row_off.text = str(_emu(y % 20))

        # To position
        to_elem = etree.SubElement(anchor, f"{{{_X_NS}}}to")
        col2 = etree.SubElement(to_elem, f"{{{_X_NS}}}col")
        col2.text = str((x + width) // 64 + 1)
        col_off2 = etree.SubElement(to_elem, f"{{{_X_NS}}}colOff")
        col_off2.text = "0"
        row2 = etree.SubElement(to_elem, f"{{{_X_NS}}}row")
        row2.text = str((y + height) // 20 + 1)
        row_off2 = etree.SubElement(to_elem, f"{{{_X_NS}}}rowOff")
        row_off2.text = "0"

        # Shape element (sp)
        sp = etree.SubElement(anchor, f"{{{_A_NS}}}sp")
        etree.SubElement(sp, f"{{{_A_NS}}}nvSpPr")

        # Shape properties
        sp_pr = etree.SubElement(sp, f"{{{_A_NS}}}spPr")

        # Preset geometry
        prst_geom = etree.SubElement(
            sp_pr,
            f"{{{_A_NS}}}prstGeom",
            attrib={"prst": preset},
        )
        etree.SubElement(prst_geom, f"{{{_A_NS}}}avLst")

        # Fill
        if fill_color:
            try:
                hex_color = parse_color(fill_color)
            except ValueError as exc:
                raise InvalidValueException(fill_color, reason=str(exc)) from exc
            solid_fill = etree.SubElement(sp_pr, f"{{{_A_NS}}}solidFill")
            etree.SubElement(
                solid_fill,
                f"{{{_A_NS}}}srgbClr",
                attrib={"val": hex_color},
            )
        else:
            # Default: no fill (transparent)
            etree.SubElement(sp_pr, f"{{{_A_NS}}}noFill")

        # Line / border
        ln = etree.SubElement(sp_pr, f"{{{_A_NS}}}ln")
        if line_color:
            try:
                hex_color = parse_color(line_color)
            except ValueError as exc:
                raise InvalidValueException(line_color, reason=str(exc)) from exc
            solid_fill = etree.SubElement(ln, f"{{{_A_NS}}}solidFill")
            etree.SubElement(
                solid_fill,
                f"{{{_A_NS}}}srgbClr",
                attrib={"val": hex_color},
            )
            # Default line width
            w = etree.SubElement(ln, f"{{{_A_NS}}}w")
            w.text = "12700"  # 1pt in EMU
        else:
            etree.SubElement(ln, f"{{{_A_NS}}}noFill")

        # Text body
        txBody = etree.SubElement(sp, f"{{{_A_NS}}}txBody")
        bodyPr = etree.SubElement(
            txBody,
            f"{{{_A_NS}}}bodyPr",
            attrib={
                "anchor": "ctr",
                "wrap": "square",
            },
        )
        # Normal style
        lstStyle = etree.SubElement(txBody, f"{{{_A_NS}}}lstStyle")

        if text:
            p = etree.SubElement(txBody, f"{{{_A_NS}}}p")
            pPr = etree.SubElement(p, f"{{{_A_NS}}}pPr", attrib={"algn": "ctr"})
            r = etree.SubElement(p, f"{{{_A_NS}}}r")
            rPr = etree.SubElement(r, f"{{{_A_NS}}}rPr", attrib={"lang": "en-US", "dirty": "0"})
            t = etree.SubElement(r, f"{{{_A_NS}}}t")
            t.text = text
            # Preserve whitespace
            t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        else:
            # Empty paragraph
            p = etree.SubElement(txBody, f"{{{_A_NS}}}p")
            etree.SubElement(p, f"{{{_A_NS}}}endParaRPr", attrib={"lang": "en-US"})

        return f"Added {st} shape on {ws.title} at ({x}, {y})"

    def list_shapes(self, workbook: Any, sheet_path: str) -> list[dict]:
        """List all shapes on a sheet.

        Returns
        -------
        list[dict]
            Each dict contains shape metadata (preset, text, position).
        """
        ws = _resolve_sheet(workbook, sheet_path)
        anchors = _list_shape_anchors(ws)
        result: list[dict] = []
        for idx, anchor in enumerate(anchors):
            info = _shape_info_from_anchor(anchor)
            info["index"] = idx
            result.append(info)
        return result

    def remove_shape(self, workbook: Any, sheet_path: str, index: int) -> None:
        """Remove a shape by index.

        Parameters
        ----------
        index : int
            0-based index into the shape list.
        """
        ws = _resolve_sheet(workbook, sheet_path)
        drawing = _get_or_create_drawing(ws)
        anchors = _list_shape_anchors(ws)

        if index < 0 or index >= len(anchors):
            raise CliException(
                f"Shape index {index} out of range (0..{len(anchors) - 1}).",
                code="not_found",
            )

        drawing.remove(anchors[index])

    def set_shape_text(self, workbook: Any, sheet_path: str, index: int, text: str) -> None:
        """Set the text content of a shape.

        Parameters
        ----------
        index : int
            0-based shape index.
        text : str
            New text to display inside the shape.
        """
        from lxml import etree

        ws = _resolve_sheet(workbook, sheet_path)
        anchors = _list_shape_anchors(ws)

        if index < 0 or index >= len(anchors):
            raise CliException(
                f"Shape index {index} out of range (0..{len(anchors) - 1}).",
                code="not_found",
            )

        anchor = anchors[index]
        sp = anchor.find(f".//{{{_A_NS}}}sp")
        if sp is None:
            raise CliException(
                f"Element at index {index} is not a shape.",
                code="not_found",
            )

        # Remove existing text body
        existing_tb = sp.find(f"{{{_A_NS}}}txBody")
        if existing_tb is not None:
            sp.remove(existing_tb)

        # Create new text body
        txBody = etree.SubElement(sp, f"{{{_A_NS}}}txBody")
        etree.SubElement(
            txBody,
            f"{{{_A_NS}}}bodyPr",
            attrib={"anchor": "ctr", "wrap": "square"},
        )
        etree.SubElement(txBody, f"{{{_A_NS}}}lstStyle")

        if text:
            p = etree.SubElement(txBody, f"{{{_A_NS}}}p")
            etree.SubElement(p, f"{{{_A_NS}}}pPr", attrib={"algn": "ctr"})
            r = etree.SubElement(p, f"{{{_A_NS}}}r")
            etree.SubElement(r, f"{{{_A_NS}}}rPr", attrib={"lang": "en-US", "dirty": "0"})
            t = etree.SubElement(r, f"{{{_A_NS}}}t")
            t.text = text
            t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        else:
            p = etree.SubElement(txBody, f"{{{_A_NS}}}p")
            etree.SubElement(p, f"{{{_A_NS}}}endParaRPr", attrib={"lang": "en-US"})

    def set_shape_fill(
        self,
        workbook: Any,
        sheet_path: str,
        index: int,
        fill_color: str | None = None,
        line_color: str | None = None,
        line_width: float = 1.0,
    ) -> None:
        """Set the fill and/or line styling of a shape.

        Parameters
        ----------
        index : int
            0-based shape index.
        fill_color : str | None
            Fill colour (6-digit hex, named, or ``rgb()``). Pass ``None`` to
            set no fill (transparent).
        line_color : str | None
            Border colour.  Pass ``None`` to set no border.
        line_width : float
            Line width in points (only applies when *line_color* is set).
        """
        from lxml import etree

        ws = _resolve_sheet(workbook, sheet_path)
        anchors = _list_shape_anchors(ws)

        if index < 0 or index >= len(anchors):
            raise CliException(
                f"Shape index {index} out of range (0..{len(anchors) - 1}).",
                code="not_found",
            )

        anchor = anchors[index]
        sp = anchor.find(f".//{{{_A_NS}}}sp")
        if sp is None:
            raise CliException(
                f"Element at index {index} is not a shape.",
                code="not_found",
            )

        sp_pr = sp.find(f"{{{_A_NS}}}spPr")
        if sp_pr is None:
            sp_pr = etree.SubElement(sp, f"{{{_A_NS}}}spPr")

        # Remove existing fill elements
        for child in list(sp_pr):
            tag = child.tag.split("}")[-1] if "}" in child.tag else child.tag
            if tag in ("solidFill", "noFill", "gradFill", "pattFill"):
                sp_pr.remove(child)

        # Insert fill after presetGeom (or at start if no preset)
        insert_idx = 0
        prst_geom = sp_pr.find(f"{{{_A_NS}}}prstGeom")
        if prst_geom is not None:
            insert_idx = list(sp_pr).index(prst_geom) + 1

        if fill_color:
            try:
                hex_color = parse_color(fill_color)
            except ValueError as exc:
                raise InvalidValueException(fill_color, reason=str(exc)) from exc
            solid_fill = etree.Element(f"{{{_A_NS}}}solidFill")
            etree.SubElement(
                solid_fill,
                f"{{{_A_NS}}}srgbClr",
                attrib={"val": hex_color},
            )
            sp_pr.insert(insert_idx, solid_fill)
        else:
            no_fill = etree.Element(f"{{{_A_NS}}}noFill")
            sp_pr.insert(insert_idx, no_fill)

        # Handle line
        ln = sp_pr.find(f"{{{_A_NS}}}ln")
        if ln is None:
            ln = etree.SubElement(sp_pr, f"{{{_A_NS}}}ln")

        # Remove existing fill from line
        for child in list(ln):
            tag = child.tag.split("}")[-1] if "}" in child.tag else child.tag
            if tag in ("solidFill", "noFill", "gradFill"):
                ln.remove(child)

        # Remove existing width
        existing_w = ln.find(f"{{{_A_NS}}}w")
        if existing_w is not None:
            ln.remove(existing_w)

        if line_color:
            try:
                hex_color = parse_color(line_color)
            except ValueError as exc:
                raise InvalidValueException(line_color, reason=str(exc)) from exc
            solid_fill = etree.SubElement(ln, f"{{{_A_NS}}}solidFill")
            etree.SubElement(
                solid_fill,
                f"{{{_A_NS}}}srgbClr",
                attrib={"val": hex_color},
            )
            w = etree.SubElement(ln, f"{{{_A_NS}}}w")
            # Convert pt to EMU: 1pt = 12700 EMU
            w.text = str(int(line_width * 12700))
        else:
            etree.SubElement(ln, f"{{{_A_NS}}}noFill")
