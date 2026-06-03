"""
Word section management extension.

Provides operations for document sections including page size, margins,
orientation, columns, headers/footers, and section breaks.
"""

from __future__ import annotations

import re
from typing import TYPE_CHECKING, Any

from docx.enum.section import WD_SECTION_START
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml
from docx.shared import Inches, Cm
from lxml import etree

from ...core.exceptions import (
    CliException,
    InvalidValueException,
    NotFoundException,
)
from ...core.units import parse_dimension, emu_to_cm, emu_to_inch

if TYPE_CHECKING:
    from docx.document import Document

# Map user-facing section type -> OOXML value
_SECTION_TYPE_MAP: dict[str, str] = {
    "nextpage": "nextPage",
    "next_page": "nextPage",
    "continuous": "continuous",
    "evenpage": "evenPage",
    "even_page": "evenPage",
    "oddpage": "oddPage",
    "odd_page": "oddPage",
    "newpage": "newPage",
    "new_page": "newPage",
    "column": "newColumn",
}

_ORIENTATION_MAP: dict[str, str] = {
    "portrait": "portrait",
    "landscape": "landscape",
}

# Default page sizes in EMU (ISO A4)
_DEFAULT_PAGE_WIDTH = 11906256
_DEFAULT_PAGE_HEIGHT = 16838143


class WordSectionHelper:
    """Manage Word document sections.

    Parameters
    ----------
    doc :
        The python-docx ``Document`` object to operate on.
    file_path :
        Path of the .docx file on disk.
    """

    def __init__(self, doc: Document, file_path: str) -> None:
        self._doc = doc
        self._file_path = file_path

    @staticmethod
    def _resolve_dimension(value: Any) -> int:
        """Resolve a dimension value to EMU."""
        if isinstance(value, int):
            return value
        if isinstance(value, float):
            return int(value)
        if isinstance(value, str):
            return parse_dimension(value)
        if isinstance(value, dict):
            raw = value.get("value", value.get("emu", 0))
            unit = value.get("unit", "emu").lower()
            if unit == "cm":
                from ...core.units import cm_to_emu
                return cm_to_emu(float(raw))
            elif unit in ("in", "inch"):
                from ...core.units import inch_to_emu
                return inch_to_emu(float(raw))
            elif unit == "pt":
                from ...core.units import pt_to_emu
                return pt_to_emu(float(raw))
            return int(raw)
        raise InvalidValueException(value, reason="cannot convert to EMU")

    @staticmethod
    def _resolve_section_type(section_type: str) -> str:
        """Normalise section type string to OOXML value."""
        key = section_type.lower().replace("_", "").replace("-", "")
        for k, v in _SECTION_TYPE_MAP.items():
            if k.replace("_", "").replace("-", "") == key:
                return v
        raise InvalidValueException(
            section_type,
            reason=f"must be one of {list(set(_SECTION_TYPE_MAP.values()))}",
        )

    @staticmethod
    def _resolve_orientation(orientation: str) -> str:
        """Normalise orientation string."""
        val = _ORIENTATION_MAP.get(orientation.lower())
        if val is None:
            raise InvalidValueException(
                orientation,
                reason="must be 'portrait' or 'landscape'",
            )
        return val

    # ------------------------------------------------------------------
    # Public API
    # ------------------------------------------------------------------

    def list_sections(self) -> list[dict]:
        """List all sections with their properties.

        Each dict contains *index*, *page_width*, *page_height* (EMU + human-readable),
        margins, orientation, columns, section type, header/footer presence, and
        page number settings.
        """
        sections = self._doc.sections
        result: list[dict] = []
        for i, section in enumerate(sections):
            info = self._extract_section_info(section, i + 1)
            result.append(info)
        return result

    def get_section(self, index: int) -> dict:
        """Get detailed properties of a section (1-based index).

        Raises :class:`NotFoundException` if *index* is out of range.
        """
        sections = self._doc.sections
        if index < 1 or index > len(sections):
            raise NotFoundException(
                f"section[{index}]",
                f"Section index {index} out of range (1-{len(sections)})",
            )
        return self._extract_section_info(sections[index - 1], index)

    def add_section(
        self,
        section_type: str = "nextPage",
        page_size: dict | None = None,
        margins: dict | None = None,
        orientation: str = "portrait",
        columns: int = 1,
        column_spacing: int | None = None,
        gutter: int | None = None,
    ) -> str:
        """Add a new section break to the document.

        Returns the path of the new section, e.g. ``"/sections/section[N]"``.
        """
        new_section = self._doc.add_section()
        section_index = len(self._doc.sections)

        # Apply section type
        break_type = self._resolve_section_type(section_type)
        enum_name = break_type.upper() if break_type.upper() in (
            "NEWPAGE", "CONTINUOUS", "EVENPAGE", "ODDPAGE",
            "NEW_COLUMN", "NEW_PAGE"
        ) else "NEW_PAGE"
        try:
            new_section.start_type = WD_SECTION_START[enum_name]
        except (KeyError, AttributeError):
            new_section.start_type = WD_SECTION_START.NEW_PAGE

        # Apply properties
        props = {}
        if page_size:
            if "width" in page_size:
                props["page_width"] = page_size["width"]
            if "height" in page_size:
                props["page_height"] = page_size["height"]
        if margins:
            for k in ("top", "bottom", "left", "right", "gutter"):
                if k in margins:
                    props[f"margin_{k}"] = margins[k]
        if orientation != "portrait":
            props["orientation"] = orientation
        if columns != 1:
            props["columns"] = columns
        if column_spacing is not None:
            props["column_spacing"] = column_spacing
        if gutter is not None:
            props["gutter"] = gutter

        if props:
            self.set_section_properties(section_index, **props)

        return f"/sections/section[{section_index}]"

    def set_section_properties(self, index: int, **properties: Any) -> None:
        """Set properties on a section.

        Supported keys: *page_width*, *page_height*, *margin_top*, *margin_bottom*,
        *margin_left*, *margin_right*, *orientation*, *columns*, *column_spacing*,
        *gutter*.
        """
        sections = self._doc.sections
        if index < 1 or index > len(sections):
            raise NotFoundException(
                f"section[{index}]",
                f"Section index {index} out of range (1-{len(sections)})",
            )

        section = sections[index - 1]
        sect_pr = section._sectPr

        # Page size
        pg_sz = sect_pr.find(qn("w:pgSz"))
        if pg_sz is None:
            pg_sz = parse_xml(f'<w:pgSz {nsdecls("w")}/>')
            sect_pr.insert(0, pg_sz)

        if "page_width" in properties:
            w = self._resolve_dimension(properties["page_width"])
            pg_sz.set(qn("w:w"), str(w))
        if "page_height" in properties:
            h = self._resolve_dimension(properties["page_height"])
            pg_sz.set(qn("w:h"), str(h))

        if "orientation" in properties:
            orient = self._resolve_orientation(properties["orientation"])
            pg_sz.set(qn("w:orient"), orient)

        # Margins
        pg_mar = sect_pr.find(qn("w:pgMar"))
        if pg_mar is None:
            pg_mar = parse_xml(
                f'<w:pgMar {nsdecls("w")}'
                f' w:top="1440" w:right="1440" w:bottom="1440" '
                f'w:left="1440" w:header="720" w:footer="720" '
                f'w:gutter="0"/>'
            )
            sect_pr.append(pg_mar)

        margin_map = {
            "margin_top": "w:top",
            "margin_bottom": "w:bottom",
            "margin_left": "w:left",
            "margin_right": "w:right",
            "margin_gutter": "w:gutter",
            "gutter": "w:gutter",
        }
        for prop, attr in margin_map.items():
            if prop in properties:
                emu = self._resolve_dimension(properties[prop])
                twips = int(emu / 635)
                pg_mar.set(qn(attr), str(twips))

        # Columns
        if "columns" in properties or "column_spacing" in properties:
            cols = sect_pr.find(qn("w:cols"))
            if cols is None:
                cols = parse_xml(f'<w:cols {nsdecls("w")} w:space="708"/>')
                sect_pr.append(cols)
            if "columns" in properties:
                cols.set(qn("w:num"), str(int(properties["columns"])))
            if "column_spacing" in properties:
                cols.set(qn("w:space"),
                         str(self._resolve_dimension(properties["column_spacing"])))

    def delete_section(self, index: int) -> None:
        """Delete a section break (merging it with the previous section).

        The last section cannot be deleted.
        """
        sections = self._doc.sections
        total = len(sections)
        if index < 1 or index > total:
            raise NotFoundException(
                f"section[{index}]",
                f"Section index {index} out of range (1-{total})",
            )
        if index == total:
            raise CliException(
                "Cannot delete the last section of a document",
                code="invalid_value",
            )

        target = sections[index - 1]
        sect_pr = target._sectPr
        pPr_parent = sect_pr.getparent()
        if pPr_parent is not None and pPr_parent.tag == qn("w:pPr"):
            pPr_parent.remove(sect_pr)

    # ------------------------------------------------------------------
    # Info extraction
    # ------------------------------------------------------------------

    def _extract_section_info(self, section: Any, index: int) -> dict:
        """Build a dict of section properties."""
        info: dict[str, Any] = {"index": index}

        try:
            info["page_width"] = section.page_width
            info["page_height"] = section.page_height
            info["page_width_cm"] = round(emu_to_cm(section.page_width), 2)
            info["page_height_cm"] = round(emu_to_cm(section.page_height), 2)
            info["page_width_in"] = round(emu_to_inch(section.page_width), 2)
            info["page_height_in"] = round(emu_to_inch(section.page_height), 2)
        except Exception:
            info["page_width"] = _DEFAULT_PAGE_WIDTH
            info["page_height"] = _DEFAULT_PAGE_HEIGHT

        try:
            info["orientation"] = section.orientation
        except Exception:
            info["orientation"] = "portrait"

        try:
            info["margin_top"] = section.top_margin
            info["margin_bottom"] = section.bottom_margin
            info["margin_left"] = section.left_margin
            info["margin_right"] = section.right_margin
            info["margin_gutter"] = section.gutter
            info["margin_top_cm"] = round(emu_to_cm(section.top_margin), 2)
            info["margin_bottom_cm"] = round(emu_to_cm(section.bottom_margin), 2)
            info["margin_left_cm"] = round(emu_to_cm(section.left_margin), 2)
            info["margin_right_cm"] = round(emu_to_cm(section.right_margin), 2)
        except Exception:
            pass

        try:
            sect_pr = section._sectPr
            cols = sect_pr.find(qn("w:cols"))
            if cols is not None:
                info["columns"] = int(cols.get(qn("w:num"), "1"))
                spacing = cols.get(qn("w:space"))
                if spacing:
                    info["column_spacing"] = int(spacing)
            else:
                info["columns"] = 1
        except Exception:
            info["columns"] = 1

        try:
            start = section.start_type
            info["section_type"] = str(start).replace("WD_SECTION_START.", "").lower()
        except Exception:
            info["section_type"] = None

        try:
            info["header_present"] = (
                section.header is not None
                and bool(list(section.header._element))
            )
        except Exception:
            info["header_present"] = False
        try:
            info["footer_present"] = (
                section.footer is not None
                and bool(list(section.footer._element))
            )
        except Exception:
            info["footer_present"] = False

        try:
            pg_num_type = section._sectPr.find(qn("w:pgNumType"))
            if pg_num_type is not None:
                fmt = pg_num_type.get(qn("w:fmt"))
                start_val = pg_num_type.get(qn("w:start"))
                info["page_number_format"] = fmt
                info["page_number_start"] = int(start_val) if start_val else None
            else:
                info["page_number_format"] = None
                info["page_number_start"] = None
        except Exception:
            info["page_number_format"] = None
            info["page_number_start"] = None

        return info
