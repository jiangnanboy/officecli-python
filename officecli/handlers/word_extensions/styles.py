"""
Word style management extension.

Provides full CRUD for document styles: list, create, modify, delete, and apply
paragraph/character/table/numbering styles via direct OOXML manipulation.
"""

from __future__ import annotations

import re
from typing import TYPE_CHECKING, Any

from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml
from lxml import etree

from ...core.exceptions import (
    CliException,
    InvalidValueException,
    NotFoundException,
)

if TYPE_CHECKING:
    from docx.document import Document

# Map of user-facing alignment names -> OOXML jc values
_ALIGNMENT_MAP: dict[str, str] = {
    "left": "left",
    "center": "center",
    "centre": "center",
    "right": "right",
    "justify": "both",
    "both": "both",
    "distribute": "distribute",
}

# Built-in styles that cannot be deleted
_BUILTIN_STYLES: frozenset[str] = frozenset({
    "Normal", "Heading1", "Heading2", "Heading3", "Heading4",
    "Heading5", "Heading6", "Heading7", "Heading8", "Heading9",
    "Title", "Subtitle", "ListParagraph", "ListBullet", "ListNumber",
    "FootnoteText", "EndnoteText", "Header", "Footer", "Caption",
    "TableNormal", "ToCHeading", "TOCHeading", "ToC1", "ToC2", "ToC3",
    "ToC4", "ToC5", "ToC6", "ToC7", "ToC8", "ToC9",
    "Quote", "IntenseQuote", "BlockText", "MacroText",
    "NoSpacing", "BodyText", "BodyText2", "BodyText3",
})


class WordStyleHelper:
    """Manage Word document styles (paragraph, character, table, numbering).

    Parameters
    ----------
    doc :
        The python-docx ``Document`` object to operate on.
    file_path :
        Path of the .docx file on disk (used for error messages).
    """

    def __init__(self, doc: Document, file_path: str) -> None:
        self._doc = doc
        self._file_path = file_path
        self._styles_element = doc.styles.element

    # ------------------------------------------------------------------
    # Internal helpers
    # ------------------------------------------------------------------

    def _get_style_element(self, name: str):
        """Return the ``<w:style>`` element for *name*, or *None*."""
        style_id = name
        for style_el in self._styles_element.findall(qn("w:style")):
            if style_el.get(qn("w:styleId")) == style_id:
                return style_el
            name_el = style_el.find(qn("w:name"))
            if name_el is not None and name_el.get(qn("w:val")) == name:
                return style_el
        # Case-insensitive fallback
        lower = name.lower()
        for style_el in self._styles_element.findall(qn("w:style")):
            sid = style_el.get(qn("w:styleId"), "")
            if sid.lower() == lower:
                return style_el
            name_el = style_el.find(qn("w:name"))
            if name_el is not None and name_el.get(qn("w:val"), "").lower() == lower:
                return style_el
        return None

    @staticmethod
    def _style_type_code(style_type: str) -> str:
        """Map human-readable *style_type* to OOXML ``w:type`` value."""
        mapping = {
            "paragraph": "paragraph",
            "character": "character",
            "table": "table",
            "numbering": "numbering",
        }
        val = mapping.get(style_type.lower())
        if val is None:
            raise InvalidValueException(
                style_type,
                reason=f"must be one of {list(mapping.keys())}",
            )
        return val

    @staticmethod
    def _parse_color(color: str | None) -> str | None:
        """Normalise a colour string to 6-digit hex (no leading ``#``)."""
        if color is None:
            return None
        c = color.strip().lstrip("#")
        if len(c) == 3:
            c = "".join(ch * 2 for ch in c)
        if not re.fullmatch(r"[0-9a-fA-F]{6}", c):
            raise InvalidValueException(color, reason="invalid hex color")
        return c.upper()

    # ------------------------------------------------------------------
    # Public API
    # ------------------------------------------------------------------

    def list_styles(self) -> list[dict]:
        """List all styles with their properties.

        Returns a list of dicts, each containing *name*, *style_id*, *type*,
        *based_on*, and optionally *font*, *size*, *bold*, *italic*, *color*,
        *alignment*.
        """
        result: list[dict] = []
        for style_el in self._styles_element.findall(qn("w:style")):
            info = self._extract_style_info(style_el)
            result.append(info)
        return result

    def get_style(self, name: str) -> dict:
        """Get detailed style definition by name or styleId.

        Raises :class:`NotFoundException` if the style does not exist.
        """
        style_el = self._get_style_element(name)
        if style_el is None:
            raise NotFoundException(name, f"Style not found: {name}")
        return self._extract_style_info(style_el, detailed=True)

    def create_style(
        self,
        name: str,
        base_style: str = "Normal",
        style_type: str = "paragraph",
        **properties: Any,
    ) -> str:
        """Create a new style.

        Parameters
        ----------
        name :
            Unique name for the new style.
        base_style :
            Name of the style to base the new style on.
        style_type :
            One of ``"paragraph"``, ``"character"``, ``"table"``, ``"numbering"``.
        **properties :
            Formatting properties: *font*, *size*, *bold*, *italic*, *color*,
            *alignment*, *spacing_before*, *spacing_after*, *line_spacing*,
            *indent_left*, *indent_right*, *indent_first_line*, *keep_with_next*,
            *page_break_before*.

        Returns the created style name.
        """
        if self._get_style_element(name) is not None:
            raise InvalidValueException(name, reason="style already exists")

        type_val = self._style_type_code(style_type)

        style_xml = (
            f'<w:style {nsdecls("w")} w:type="{type_val}" '
            f'w:styleId="{name}">'
            f'<w:name w:val="{name}"/>'
            f'<w:basedOn w:val="{base_style}"/>'
            f"</w:style>"
        )
        style_el = parse_xml(style_xml)

        self._apply_style_properties(style_el, properties)
        self._styles_element.append(style_el)
        return name

    def modify_style(self, name: str, **properties: Any) -> None:
        """Modify existing style properties.

        Accepts the same property keys as :meth:`create_style`.
        """
        style_el = self._get_style_element(name)
        if style_el is None:
            raise NotFoundException(name, f"Style not found: {name}")

        self._apply_style_properties(style_el, properties)

    def delete_style(self, name: str) -> None:
        """Delete a custom style.

        Built-in styles cannot be deleted and will raise :class:`CliException`.
        """
        style_el = self._get_style_element(name)
        if style_el is None:
            raise NotFoundException(name, f"Style not found: {name}")

        style_id = style_el.get(qn("w:styleId"), name)
        if style_id in _BUILTIN_STYLES or name in _BUILTIN_STYLES:
            raise CliException(
                f"Cannot delete built-in style: {name}",
                code="invalid_value",
            )

        self._styles_element.remove(style_el)

    def apply_style(self, paragraph_path: str, style_name: str) -> None:
        """Apply a style to a paragraph by its path.

        Parameters
        ----------
        paragraph_path :
            Document path like ``"/body/p[3]"`` or ``"/body/tbl[1]/tr[1]/tc[1]/p[1]"``.
        style_name :
            Name or styleId of the style to apply.
        """
        style_el = self._get_style_element(style_name)
        if style_el is None:
            raise NotFoundException(
                style_name, f"Style not found: {style_name}"
            )

        para = self._navigate_paragraph(paragraph_path)

        # Get or create pPr
        pPr = para.find(qn("w:pPr"))
        if pPr is None:
            pPr = parse_xml(f"<w:pPr {nsdecls('w')}></w:pPr>")
            para.insert(0, pPr)

        pStyle = pPr.find(qn("w:pStyle"))
        if pStyle is None:
            pStyle = parse_xml(
                f'<w:pStyle {nsdecls("w")} w:val="{style_name}"/>'
            )
            pPr.append(pStyle)
        else:
            pStyle.set(qn("w:val"), style_name)

    # ------------------------------------------------------------------
    # Style info extraction
    # ------------------------------------------------------------------

    def _extract_style_info(
        self, style_el: etree._Element, *, detailed: bool = False
    ) -> dict:
        """Build a dict of information from a ``<w:style>`` element."""
        info: dict[str, Any] = {}
        info["style_id"] = style_el.get(qn("w:styleId"), "")
        info["type"] = style_el.get(qn("w:type"), "paragraph")

        name_el = style_el.find(qn("w:name"))
        info["name"] = name_el.get(qn("w:val"), "") if name_el is not None else ""

        based_el = style_el.find(qn("w:basedOn"))
        info["based_on"] = (
            based_el.get(qn("w:val"), "") if based_el is not None else ""
        )

        if detailed:
            self._extract_rpr(style_el, info)
            self._extract_ppr(style_el, info)

        return info

    def _extract_rpr(self, style_el: etree._Element, info: dict) -> None:
        """Extract run properties from a style element."""
        rPr = style_el.find(qn("w:rPr"))
        if rPr is None:
            return

        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is not None:
            info["font"] = rFonts.get(qn("w:ascii"), "")
            info["font_eastasia"] = rFonts.get(qn("w:eastAsia"), "")
            info["font_cs"] = rFonts.get(qn("w:cs"), "")

        sz = rPr.find(qn("w:sz"))
        if sz is not None:
            val = sz.get(qn("w:val"))
            if val:
                try:
                    info["size"] = float(val) / 2.0
                except ValueError:
                    pass

        for prop, tag in [("bold", "w:b"), ("italic", "w:i"),
                          ("underline", "w:u"), ("strike", "w:strike")]:
            el = rPr.find(qn(tag))
            if el is not None:
                val = el.get(qn("w:val"))
                info[prop] = (val is None or val != "0")

        color_el = rPr.find(qn("w:color"))
        if color_el is not None:
            val = color_el.get(qn("w:val"))
            if val and val != "auto":
                info["color"] = val

    def _extract_ppr(self, style_el: etree._Element, info: dict) -> None:
        """Extract paragraph properties from a style element."""
        pPr = style_el.find(qn("w:pPr"))
        if pPr is None:
            return

        jc = pPr.find(qn("w:jc"))
        if jc is not None:
            info["alignment"] = jc.get(qn("w:val"), "")

        spacing = pPr.find(qn("w:spacing"))
        if spacing is not None:
            for attr, key in [("w:before", "spacing_before"),
                              ("w:after", "spacing_after"),
                              ("w:line", "line_spacing"),
                              ("w:beforeLines", "spacing_before_lines"),
                              ("w:afterLines", "spacing_after_lines")]:
                val = spacing.get(qn(attr))
                if val:
                    try:
                        v = int(val)
                        if attr in ("w:before", "w:after"):
                            info[key] = round(v / 20, 1)
                        else:
                            info[key] = v
                    except ValueError:
                        info[key] = val

        ind = pPr.find(qn("w:ind"))
        if ind is not None:
            for attr, key in [("w:left", "indent_left"),
                              ("w:right", "indent_right"),
                              ("w:firstLine", "indent_first_line"),
                              ("w:hanging", "indent_hanging")]:
                val = ind.get(qn(attr))
                if val:
                    try:
                        info[key] = round(int(val) / 20, 1)
                    except ValueError:
                        info[key] = val

        keep_next = pPr.find(qn("w:keepNext"))
        if keep_next is not None:
            info["keep_with_next"] = True

        pb = pPr.find(qn("w:pageBreakBefore"))
        if pb is not None:
            info["page_break_before"] = True

    # ------------------------------------------------------------------
    # Property application
    # ------------------------------------------------------------------

    def _apply_style_properties(
        self, style_el: etree._Element, properties: dict[str, Any]
    ) -> None:
        """Apply formatting properties to a style element."""
        stype = style_el.get(qn("w:type"), "paragraph")
        has_run_props = any(
            k in properties
            for k in ("font", "size", "bold", "italic", "underline",
                       "strike", "color", "small_caps", "all_caps",
                       "highlight", "underline_color")
        )
        has_para_props = any(
            k in properties
            for k in ("alignment", "spacing_before", "spacing_after",
                       "line_spacing", "indent_left", "indent_right",
                       "indent_first_line", "keep_with_next",
                       "page_break_before", "outline_level")
        )

        if has_run_props:
            self._apply_rpr(style_el, properties)

        if has_para_props and stype == "paragraph":
            self._apply_ppr(style_el, properties)

    def _apply_rpr(
        self, style_el: etree._Element, properties: dict[str, Any]
    ) -> None:
        """Apply run properties to a style element."""
        rPr = style_el.find(qn("w:rPr"))
        if rPr is None:
            rPr = parse_xml(f"<w:rPr {nsdecls('w')}></w:rPr>")
            name_el = style_el.find(qn("w:name"))
            if name_el is not None:
                name_el.addnext(rPr)
            else:
                style_el.insert(0, rPr)

        # Font
        if "font" in properties:
            rFonts = rPr.find(qn("w:rFonts"))
            if rFonts is None:
                rFonts = parse_xml(
                    f'<w:rFonts {nsdecls("w")}></w:rFonts>'
                )
                rPr.insert(0, rFonts)
            font_val = str(properties["font"])
            rFonts.set(qn("w:ascii"), font_val)
            rFonts.set(qn("w:hAnsi"), font_val)
            rFonts.set(qn("w:eastAsia"), font_val)
            rFonts.set(qn("w:cs"), font_val)

        # Size
        if "size" in properties:
            try:
                half_pt = str(int(float(properties["size"]) * 2))
            except (ValueError, TypeError):
                half_pt = str(properties["size"])
            sz = rPr.find(qn("w:sz"))
            if sz is None:
                sz = parse_xml(
                    f'<w:sz {nsdecls("w")} w:val="{half_pt}"/>'
                )
                rPr.append(sz)
            else:
                sz.set(qn("w:val"), half_pt)
            szCs = rPr.find(qn("w:szCs"))
            if szCs is None:
                szCs = parse_xml(
                    f'<w:szCs {nsdecls("w")} w:val="{half_pt}"/>'
                )
                rPr.append(szCs)
            else:
                szCs.set(qn("w:val"), half_pt)

        # Boolean formatting
        for prop, tag in [("bold", "w:b"), ("italic", "w:i"),
                          ("strike", "w:strike")]:
            if prop in properties:
                val = properties[prop]
                el = rPr.find(qn(tag))
                if val:
                    if el is None:
                        el = parse_xml(
                            f'<w:{tag.split(":")[-1]} {nsdecls("w")}/>'
                        )
                        rPr.append(el)
                    elif el.get(qn("w:val")) == "0":
                        del el.attrib[qn("w:val")]
                else:
                    if el is not None:
                        el.set(qn("w:val"), "0")

        # Underline
        if "underline" in properties:
            val = properties["underline"]
            u = rPr.find(qn("w:u"))
            if isinstance(val, bool) or (isinstance(val, str) and
                                          val.lower() in ("true", "1", "yes")):
                if val is True or val.lower() not in ("false", "0", "no", "none"):
                    if u is None:
                        u = parse_xml(
                            f'<w:u {nsdecls("w")} w:val="single"/>'
                        )
                        rPr.append(u)
                    else:
                        u.set(qn("w:val"), "single")
                else:
                    if u is not None:
                        u.set(qn("w:val"), "none")
            elif isinstance(val, str) and val.lower() in ("none", "false", "0"):
                if u is not None:
                    u.set(qn("w:val"), "none")
            elif isinstance(val, str):
                if u is None:
                    u = parse_xml(
                        f'<w:u {nsdecls("w")} w:val="{val}"/>'
                    )
                    rPr.append(u)
                else:
                    u.set(qn("w:val"), val)

        # Small caps / All caps
        for prop, tag in [("small_caps", "w:smallCaps"),
                          ("all_caps", "w:caps")]:
            if prop in properties:
                val = properties[prop]
                el = rPr.find(qn(tag))
                if val:
                    if el is None:
                        el = parse_xml(
                            f'<w:{tag.split(":")[-1]} {nsdecls("w")}/>'
                        )
                        rPr.append(el)
                    elif el.get(qn("w:val")) == "0":
                        del el.attrib[qn("w:val")]
                elif el is not None:
                    el.set(qn("w:val"), "0")

        # Color
        if "color" in properties:
            hex_color = self._parse_color(str(properties["color"]))
            if hex_color:
                color_el = rPr.find(qn("w:color"))
                if color_el is None:
                    color_el = parse_xml(
                        f'<w:color {nsdecls("w")} w:val="{hex_color}"/>'
                    )
                    rPr.append(color_el)
                else:
                    color_el.set(qn("w:val"), hex_color)

        # Highlight
        if "highlight" in properties:
            hl_val = str(properties["highlight"]).lower()
            hl = rPr.find(qn("w:highlight"))
            if hl is None:
                hl = parse_xml(
                    f'<w:highlight {nsdecls("w")} w:val="{hl_val}"/>'
                )
                rPr.append(hl)
            else:
                hl.set(qn("w:val"), hl_val)

    def _apply_ppr(
        self, style_el: etree._Element, properties: dict[str, Any]
    ) -> None:
        """Apply paragraph properties to a style element."""
        pPr = style_el.find(qn("w:pPr"))
        if pPr is None:
            pPr = parse_xml(f"<w:pPr {nsdecls('w')}></w:pPr>")
            name_el = style_el.find(qn("w:name"))
            if name_el is not None:
                name_el.addnext(pPr)
            else:
                style_el.insert(0, pPr)

        # Alignment
        if "alignment" in properties:
            align_str = str(properties["alignment"]).lower()
            jc_val = _ALIGNMENT_MAP.get(align_str, align_str)
            jc = pPr.find(qn("w:jc"))
            if jc is None:
                jc = parse_xml(
                    f'<w:jc {nsdecls("w")} w:val="{jc_val}"/>'
                )
                pPr.append(jc)
            else:
                jc.set(qn("w:val"), jc_val)

        # Spacing
        spacing_keys = {
            "spacing_before": "w:before",
            "spacing_after": "w:after",
            "line_spacing": "w:line",
        }
        has_spacing = any(k in properties for k in spacing_keys)
        if has_spacing:
            spacing = pPr.find(qn("w:spacing"))
            if spacing is None:
                spacing = parse_xml(
                    f'<w:spacing {nsdecls("w")}/>'
                )
                pPr.append(spacing)
            for prop, attr in spacing_keys.items():
                if prop in properties:
                    try:
                        val = float(properties[prop])
                        if prop in ("spacing_before", "spacing_after"):
                            twips = int(val * 20)
                            spacing.set(qn(attr), str(twips))
                        else:
                            if val <= 3.0:
                                spacing.set(qn(attr), str(int(val * 240)))
                            else:
                                spacing.set(qn(attr), str(int(val * 20)))
                    except (ValueError, TypeError):
                        spacing.set(qn(attr), str(properties[prop]))

        # Indentation
        indent_keys = {
            "indent_left": "w:left",
            "indent_right": "w:right",
            "indent_first_line": "w:firstLine",
        }
        has_indent = any(k in properties for k in indent_keys)
        if has_indent:
            ind = pPr.find(qn("w:ind"))
            if ind is None:
                ind = parse_xml(f'<w:ind {nsdecls("w")}/>')
                pPr.append(ind)
            for prop, attr in indent_keys.items():
                if prop in properties:
                    try:
                        twips = int(float(properties[prop]) * 20)
                        ind.set(qn(attr), str(twips))
                    except (ValueError, TypeError):
                        ind.set(qn(attr), str(properties[prop]))

        # Keep with next
        if "keep_with_next" in properties:
            val = properties["keep_with_next"]
            kn = pPr.find(qn("w:keepNext"))
            if val:
                if kn is None:
                    kn = parse_xml(
                        f'<w:keepNext {nsdecls("w")}/>'
                    )
                    pPr.append(kn)
            else:
                if kn is not None:
                    pPr.remove(kn)

        # Page break before
        if "page_break_before" in properties:
            val = properties["page_break_before"]
            pb = pPr.find(qn("w:pageBreakBefore"))
            if val:
                if pb is None:
                    pb = parse_xml(
                        f'<w:pageBreakBefore {nsdecls("w")}/>'
                    )
                    pPr.append(pb)
            else:
                if pb is not None:
                    pPr.remove(pb)

    # ------------------------------------------------------------------
    # Path navigation
    # ------------------------------------------------------------------

    def _navigate_paragraph(self, path: str) -> etree._Element:
        """Navigate to a paragraph element by path string."""
        parts = [p for p in path.split("/") if p]
        if not parts:
            raise InvalidValueException(path, "empty path")

        current: etree._Element | None = None

        if parts[0] == "body":
            current = self._doc.element.body
            parts = parts[1:]
        else:
            current = self._doc.element.body

        for seg in parts:
            if current is None:
                raise NotFoundException(path)

            m = re.match(r"tbl\[(\d+)\]", seg)
            if m:
                idx = int(m.group(1))
                children = [c for c in current if c.tag == qn("w:tbl")]
                if not children or idx < 1 or idx > len(children):
                    raise NotFoundException(path)
                current = children[idx - 1]
                continue

            m = re.match(r"tr\[(\d+)\]", seg)
            if m:
                idx = int(m.group(1))
                children = [c for c in current if c.tag == qn("w:tr")]
                if not children or idx < 1 or idx > len(children):
                    raise NotFoundException(path)
                current = children[idx - 1]
                continue

            m = re.match(r"tc\[(\d+)\]", seg)
            if m:
                idx = int(m.group(1))
                children = [c for c in current if c.tag == qn("w:tc")]
                if not children or idx < 1 or idx > len(children):
                    raise NotFoundException(path)
                current = children[idx - 1]
                continue

            m = re.match(r"p\[(\d+)\]", seg)
            if m:
                idx = int(m.group(1))
                children = [c for c in current if c.tag == qn("w:p")]
                if not children or idx < 1 or idx > len(children):
                    raise NotFoundException(path)
                return children[idx - 1]

            raise InvalidValueException(path, f"bad segment: {seg}")

        raise NotFoundException(path)
