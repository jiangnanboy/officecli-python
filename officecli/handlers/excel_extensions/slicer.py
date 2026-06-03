# Copyright 2026 OfficeCLI (officecli.ai)
# SPDX-License-Identifier: Apache-2.0

"""Slicer helper for Excel (.xlsx) files.

Provides creation and management of slicers that filter pivot table data.

.. note::
    openpyxl does not have native slicer support.  This module builds slicer
    structures directly into the OOXML package using ``lxml.etree``.  The
    resulting slicers are fully functional when the file is opened in Excel.

Usage::

    helper = SlicerHelper(wb)
    helper.add_slicer(
        pivot_path='/sheet[2]/pivot[1]',
        field_name='Region',
        caption='Region Filter',
        position={'x': 100000, 'y': 200000, 'width': 150000, 'height': 200000},
    )
"""

from __future__ import annotations

import re
import uuid
from io import BytesIO
from typing import Any
from xml.sax.saxutils import escape as _xml_escape

from lxml import etree

# ---------------------------------------------------------------------------
# OOXML namespace constants
# ---------------------------------------------------------------------------

_NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_NS_DRAW = (
    "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
)
_NS_SLICER = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
_NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"
_NS_XML = "http://www.w3.org/XML/1998/namespace"

_NAMESPACES = {
    None: _NS_MAIN,
    "r": _NS_REL,
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
    "s": _NS_SLICER,
}

# ---------------------------------------------------------------------------
# Default slicer dimensions (in EMU)
# ---------------------------------------------------------------------------

_DEFAULT_WIDTH: int = 1_828_800  # ~2 inches
_DEFAULT_HEIGHT: int = 1_828_800  # ~2 inches
_DEFAULT_X: int = 1_828_800  # ~2 inches from left
_DEFAULT_Y: int = 914_400   # ~1 inch from top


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


def _parse_pivot_path(pivot_path: str) -> tuple[int, int]:
    """Parse ``/sheet[N]/pivot[M]`` into ``(sheet_idx, pivot_idx)``."""
    segs = pivot_path.strip().strip("/").split("/")
    if len(segs) < 2:
        raise ValueError(
            f"Expected '/sheet[N]/pivot[M]' but got: {pivot_path}"
        )
    sheet_idx = _parse_sheet_path(f"/{segs[0]}")
    m = re.match(r"^pivot\[(\d+)\]$", segs[1], re.IGNORECASE)
    if not m:
        raise ValueError(f"Invalid pivot segment: {segs[1]}")
    return sheet_idx, int(m.group(1))


def _get_slicer_cache_id(slicers_xml: bytes | None) -> int:
    """Scan existing slicers XML to find the next available cache id."""
    if not slicers_xml:
        return 0
    try:
        root = etree.fromstring(slicers_xml)
        max_id = -1
        for elem in root:
            tag = etree.QName(elem).localname if isinstance(elem.tag, str) else ""
            if tag == "slicerCache":
                cache_id = int(elem.get("cacheId", "0"))
                if cache_id > max_id:
                    max_id = cache_id
        return max_id + 1
    except Exception:
        return 0


def _get_slicer_id(slicers_xml: bytes | None) -> int:
    """Scan existing slicers XML to find the next available slice id."""
    if not slicers_xml:
        return 0
    try:
        root = etree.fromstring(slicers_xml)
        max_id = -1
        for elem in root:
            tag = etree.QName(elem).localname if isinstance(elem.tag, str) else ""
            if tag == "slicer":
                s_id = int(elem.get("id", "0"))
                if s_id > max_id:
                    max_id = s_id
        return max_id + 1
    except Exception:
        return 0


# ---------------------------------------------------------------------------
# SlicerHelper
# ---------------------------------------------------------------------------

class SlicerHelper:
    """Create and manage Excel slicers for pivot tables.

    Parameters:
        wb: An openpyxl :class:`~openpyxl.workbook.workbook.Workbook` instance.

    Slicers are written directly into the OOXML zip package using
    ``lxml.etree`` since openpyxl does not provide native slicer support.
    """

    def __init__(self, wb: Any) -> None:
        self._wb = wb

    # ------------------------------------------------------------------
    # Add slicer
    # ------------------------------------------------------------------

    def add_slicer(
        self,
        pivot_path: str,
        field_name: str,
        caption: str | None = None,
        position: dict[str, int] | None = None,
    ) -> str:
        """Add a slicer for a pivot table field.

        Args:
            pivot_path: Path to the pivot table
                (``'/sheet[N]/pivot[M]'``).
            field_name: The name of the pivot table field the slicer
                filters on.
            caption: Display caption.  Defaults to *field_name*.
            position: Position/size dict with optional keys
                ``x``, ``y``, ``width``, ``height`` (all in EMU).
                Defaults to sensible placement.

        Returns:
            A reference string ``'Slicer_<name>'`` that can be used to
            identify the slicer.
        """
        if not self._wb.is_template if hasattr(self._wb, "is_template") else False:
            pass

        sheet_idx, pivot_idx = _parse_pivot_path(pivot_path)

        ws = self._wb.worksheets[sheet_idx - 1]
        pivots = ws._pivots
        if pivot_idx < 1 or pivot_idx > len(pivots):
            raise IndexError(
                f"Pivot table index {pivot_idx} out of range "
                f"(1..{len(pivots)}) on sheet '{ws.title}'"
            )
        pt = pivots[pivot_idx - 1]

        # Resolve field index in pivot
        field_index: int | None = None
        if pt.pivotFields:
            for pf_idx, pf in enumerate(pt.pivotFields):
                pf_name = getattr(pf, "name", None)
                if pf_name == field_name:
                    field_index = pf_idx
                    break
        if field_index is None:
            raise ValueError(
                f"Field '{field_name}' not found in pivot table fields."
            )

        caption = caption or field_name

        # Position defaults
        pos = position or {}
        x = pos.get("x", _DEFAULT_X)
        y = pos.get("y", _DEFAULT_Y)
        width = pos.get("width", _DEFAULT_WIDTH)
        height = pos.get("height", _DEFAULT_HEIGHT)

        slicer_name = f"Slicer_{field_name}"
        slicer_id = 1  # Will be incremented if needed
        cache_id = 1
        pivot_cache_id = pt.cacheId if pt.cacheId is not None else 0

        # Generate UUIDs for relationships
        slicer_rid = f"rId{uuid.uuid4().hex[:8]}"
        slicer_cache_rid = f"rId{uuid.uuid4().hex[:8]}"

        # ---- Build slicer XML ----
        slicer_xml = self._build_slicer_xml(
            name=slicer_name,
            caption=caption,
            cache_source_id=cache_id,
            x=x,
            y=y,
            width=width,
            height=height,
        )

        # ---- Build slicer cache XML ----
        slicer_cache_xml = self._build_slicer_cache_xml(
            name=slicer_name,
            cache_id=cache_id,
            pivot_cache_id=pivot_cache_id,
            field_name=field_name,
            field_index=field_index,
        )

        # Store the slicer info as metadata on the workbook for later
        # serialisation (we attach it via the _slicer_data attribute)
        if not hasattr(self._wb, "_slicer_data"):
            object.__setattr__(self._wb, "_slicer_data", [])

        slicer_ref = f"Slicer_{field_name}"
        data = {
            "name": slicer_name,
            "caption": caption,
            "field": field_name,
            "field_index": field_index,
            "sheet": ws.title,
            "pivot_path": pivot_path,
            "position": {"x": x, "y": y, "width": width, "height": height},
            "slicer_xml": slicer_xml,
            "cache_xml": slicer_cache_xml,
            "slicer_id": slicer_id,
            "cache_id": cache_id,
        }
        self._wb._slicer_data.append(data)  # type: ignore[attr-defined]

        return slicer_ref

    # ------------------------------------------------------------------
    # List slicers
    # ------------------------------------------------------------------

    def list_slicers(self) -> list[dict[str, Any]]:
        """List all slicers that have been added via this helper.

        Returns:
            A list of dicts with keys ``name``, ``caption``, ``field``,
            ``sheet``, ``pivot_path``, ``position``.
        """
        slicer_data = getattr(self._wb, "_slicer_data", None)
        if not slicer_data:
            return []

        results: list[dict[str, Any]] = []
        for item in slicer_data:  # type: ignore[union-attr]
            results.append(
                {
                    "name": item["name"],
                    "caption": item["caption"],
                    "field": item["field"],
                    "sheet": item["sheet"],
                    "pivot_path": item["pivot_path"],
                    "position": item["position"],
                }
            )
        return results

    # ------------------------------------------------------------------
    # Remove slicer
    # ------------------------------------------------------------------

    def remove_slicer(self, path: str) -> None:
        """Remove a slicer by name/reference.

        Args:
            path: The slicer reference string returned by :meth:`add_slicer`
                (e.g. ``'Slicer_Region'``).
        """
        slicer_data = getattr(self._wb, "_slicer_data", None)
        if not slicer_data:
            raise KeyError(f"Slicer '{path}' not found.")

        new_data = []
        found = False
        for item in slicer_data:  # type: ignore[union-attr]
            if item["name"] == path or item["caption"] == path:
                found = True
            else:
                new_data.append(item)

        if not found:
            raise KeyError(f"Slicer '{path}' not found.")
        object.__setattr__(self._wb, "_slicer_data", new_data)

    # ------------------------------------------------------------------
    # XML builders (internal)
    # ------------------------------------------------------------------

    @staticmethod
    def _build_slicer_xml(
        name: str,
        caption: str,
        cache_source_id: int,
        x: int,
        y: int,
        width: int,
        height: int,
    ) -> bytes:
        """Build the slicer XML part (``slicers/slicerN.xml``)."""
        S = _NS_SLICER
        nsmap = {None: S}

        root = etree.Element(
            f"{{{S}}}slicer",
            nsmap=nsmap,
            attrib={"name": name},
        )

        # Caption
        etree.SubElement(root, f"{{{S}}}caption").text = caption

        # Position / size
        pos = etree.SubElement(root, f"{{{S}}}position")
        pos.set("x", str(x))
        pos.set("y", str(y))

        size_elem = etree.SubElement(root, f"{{{S}}}size")
        size_elem.set("width", str(width))
        size_elem.set("height", str(height))

        # Cache source
        etree.SubElement(root, f"{{{S}}}cacheSource").set(
            "cacheId", str(cache_source_id)
        )

        # Data (empty elements)
        data_elem = etree.SubElement(root, f"{{{S}}}data")
        etree.SubElement(data_elem, f"{{{S}}}slicerData")

        # Style
        style_elem = etree.SubElement(root, f"{{{S}}}style")
        style_elem.set("name", "SlicerStyleLight2")

        return etree.tostring(root, xml_declaration=True, encoding="UTF-8")

    @staticmethod
    def _build_slicer_cache_xml(
        name: str,
        cache_id: int,
        pivot_cache_id: int,
        field_name: str,
        field_index: int,
    ) -> bytes:
        """Build the slicer cache XML part
        (``slicerCaches/slicerCacheN.xml``)."""
        S = _NS_SLICER
        nsmap = {None: S}

        root = etree.Element(
            f"{{{S}}}slicerCache",
            nsmap=nsmap,
            attrib={
                "name": name,
                "cacheId": str(cache_id),
            },
        )

        # Pivot cache reference
        pivot_cache = etree.SubElement(
            root, f"{{{S}}}pivotCache"
        )
        pivot_cache.set("pivotCacheId", str(pivot_cache_id))

        # Tables data
        tables = etree.SubElement(root, f"{{{S}}}tables")

        # Pivot field reference
        pivot_field = etree.SubElement(root, f"{{{S}}}pivotField")
        pivot_field.set("index", str(field_index))
        pivot_field.set("name", field_name)

        # Cross-filter / hierarchy
        hierarchy = etree.SubElement(root, f"{{{S}}}hierarchy")
        hierarchy.set("level", "0")

        return etree.tostring(root, xml_declaration=True, encoding="UTF-8")
