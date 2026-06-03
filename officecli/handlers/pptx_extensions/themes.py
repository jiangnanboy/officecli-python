"""
ThemeHelper - Presentation theme operations for PowerPoint.

Provides methods to read and modify theme colours, fonts, colour
schemes, slide layouts, and apply them to presentations.

Operates on the OOXML ``a:theme`` part and the ``p:slideLayout``
elements via lxml.
"""

from __future__ import annotations

import re
from copy import deepcopy
from typing import Any, Optional

from lxml import etree
from pptx.oxml.ns import qn


# ---------------------------------------------------------------------------
# Theme colour name mapping (a:clrScheme child element order)
# ---------------------------------------------------------------------------

_THEME_COLOR_NAMES: list[str] = [
    "dk1",
    "lt1",
    "dk2",
    "lt2",
    "accent1",
    "accent2",
    "accent3",
    "accent4",
    "accent5",
    "accent6",
    "hlink",
    "folHlink",
]

# Aliases for theme colour names
_COLOR_ALIASES: dict[str, str] = {
    "dark1":       "dk1",
    "light1":      "lt1",
    "dark2":       "dk2",
    "light2":      "lt2",
    "hyperlink":   "hlink",
    "followedhyperlink": "folHlink",
    "followed":     "folHlink",
}

# Standard Office colour schemes
# Each scheme maps theme colour names → hex colours
_PREDEFINED_SCHEMES: dict[str, dict[str, str]] = {
    "office2007": {
        "dk1": "000000", "lt1": "FFFFFF",
        "dk2": "1F497D", "lt2": "EEECE1",
        "accent1": "4F81BD", "accent2": "C0504D",
        "accent3": "9BBB59", "accent4": "8064A2",
        "accent5": "4BACC6", "accent6": "F79646",
        "hlink": "0000FF", "folHlink": "800080",
    },
    "office2010": {
        "dk1": "000000", "lt1": "FFFFFF",
        "dk2": "44546A", "lt2": "E7E6E6",
        "accent1": "4472C4", "accent2": "ED7D31",
        "accent3": "A5A5A5", "accent4": "FFC000",
        "accent5": "5B9BD5", "accent6": "70AD47",
        "hlink": "0563C1", "folHlink": "954F72",
    },
    "blue": {
        "dk1": "000000", "lt1": "FFFFFF",
        "dk2": "3B3838", "lt2": "D2D2D2",
        "accent1": "4472C4", "accent2": "ED7D31",
        "accent3": "A5A5A5", "accent4": "FFC000",
        "accent5": "5B9BD5", "accent6": "70AD47",
        "hlink": "5B9BD5", "folHlink": "70AD47",
    },
    "orange": {
        "dk1": "000000", "lt1": "FFFFFF",
        "dk2": "434342", "lt2": "E2E2E2",
        "accent1": "ED7D31", "accent2": "4472C4",
        "accent3": "A5A5A5", "accent4": "FFC000",
        "accent5": "5B9BD5", "accent6": "70AD47",
        "hlink": "ED7D31", "folHlink": "4472C4",
    },
    "gray": {
        "dk1": "000000", "lt1": "FFFFFF",
        "dk2": "7F7F7F", "lt2": "D0CECE",
        "accent1": "A5A5A5", "accent2": "4472C4",
        "accent3": "5B9BD5", "accent4": "FFC000",
        "accent5": "70AD47", "accent6": "ED7D31",
        "hlink": "A5A5A5", "folHlink": "4472C4",
    },
    "yellow": {
        "dk1": "000000", "lt1": "FFFFFF",
        "dk2": "434342", "lt2": "FCFCFC",
        "accent1": "FFC000", "accent2": "4472C4",
        "accent3": "ED7D31", "accent4": "A5A5A5",
        "accent5": "5B9BD5", "accent6": "70AD47",
        "hlink": "FFC000", "folHlink": "4472C4",
    },
    "violet": {
        "dk1": "000000", "lt1": "FFFFFF",
        "dk2": "404040", "lt2": "D9D9D9",
        "accent1": "7030A0", "accent2": "4472C4",
        "accent3": "ED7D31", "accent4": "A5A5A5",
        "accent5": "FFC000", "accent6": "5B9BD5",
        "hlink": "7030A0", "folHlink": "4472C4",
    },
    "blueGreen": {
        "dk1": "000000", "lt1": "FFFFFF",
        "dk2": "1B4F6C", "lt2": "D6E4E9",
        "accent1": "2B7585", "accent2": "ED7D31",
        "accent3": "A5A5A5", "accent4": "FFC000",
        "accent5": "4472C4", "accent6": "70AD47",
        "hlink": "2B7585", "folHlink": "4472C4",
    },
}


# ---------------------------------------------------------------------------
# Internal helpers
# ---------------------------------------------------------------------------

def _mk(name: str, **attribs) -> etree._Element:
    el = etree.Element(qn(name))
    for k, v in attribs.items():
        el.set(k, str(v))
    return el


def _mk_text(name: str, text: str) -> etree._Element:
    el = etree.Element(qn(name))
    el.text = text
    return el


def _resolve_color_name(name: str) -> str:
    """Resolve colour name aliases to canonical form."""
    lower = name.lower().strip()
    return _COLOR_ALIASES.get(lower, lower)


def _parse_hex_from_element(clr_el: etree._Element) -> str | None:
    """Extract hex colour string from an a:srgbClr or a:sysClr element."""
    srgb = clr_el.find(qn("a:srgbClr"))
    if srgb is not None:
        return srgb.get("val", "")
    sys_clr = clr_el.find(qn("a:sysClr"))
    if sys_clr is not None:
        return sys_clr.get("lastClr", sys_clr.get("val", ""))
    prst_clr = clr_el.find(qn("a:prstClr"))
    if prst_clr is not None:
        return prst_clr.get("val", "")
    scheme_clr = clr_el.find(qn("a:schemeClr"))
    if scheme_clr is not None:
        return f"scheme:{scheme_clr.get('val', '')}"
    return None


# ---------------------------------------------------------------------------
# ThemeHelper
# ---------------------------------------------------------------------------

class ThemeHelper:
    """Presentation theme operations.

    Parameters
    ----------
    prs :
        A ``python-pptx`` :class:`~pptx.presentation.Presentation`.
    slides :
        ``prs.slides`` – kept as a separate reference.
    """

    def __init__(self, prs, slides) -> None:
        self._prs = prs
        self._slides = list(slides)

    # ------------------------------------------------------------------
    # Access the theme XML
    # ------------------------------------------------------------------

    def _get_theme_element(self) -> etree._Element | None:
        """Get the root ``a:theme`` element from the theme part."""
        try:
            # Access the theme part through the slide master
            for master in self._prs.slide_masters:
                theme_part = master.slide_layouts[0].slide_master.element  # noqa
                # Better: use the part relationship
                break

            # python-pptx stores theme in presentation part
            # Access via _package
            if hasattr(self._prs, "_package"):
                theme_part = None
                for rel in self._prs.part.rels.values():
                    if "theme" in rel.reltype:
                        theme_part = rel.target_part
                        break
                if theme_part is not None:
                    return theme_part._element

            # Fallback: try to access from slide master's theme
            for master in self._prs.slide_masters:
                try:
                    part = master.part
                    for rel in part.rels.values():
                        if "theme" in rel.reltype:
                            return rel.target_part._element
                except Exception:
                    continue

        except Exception:
            pass

        return None

    def _get_theme_element_v2(self) -> etree._Element | None:
        """Alternative approach to get theme element."""
        try:
            # python-pptx exposes theme via slide_masters
            for sm in self._prs.slide_masters:
                # Try accessing the master's element tree
                sldMaster = sm.element
                cSld = sldMaster.find(qn("p:cSld"))
                if cSld is not None:
                    bg = cSld.find(qn("p:bg"))
                    if bg is not None:
                        continue  # has custom bg, look for theme part

                # Access theme via part relationships
                try:
                    part = sm.part
                    if hasattr(part, 'rels'):
                        for rel_id, rel in part.rels.items():
                            if "theme" in rel.reltype.lower():
                                return rel.target_part._element
                except Exception:
                    pass
        except Exception:
            pass

        try:
            # Direct access through presentation part
            part = self._prs.part
            if hasattr(part, 'rels'):
                for rel_id, rel in part.rels.items():
                    if "theme" in rel.reltype.lower():
                        return rel.target_part._element
        except Exception:
            pass

        return None

    def _get_clr_scheme(self) -> etree._Element | None:
        """Get the ``a:clrScheme`` element."""
        theme = self._get_theme_element()
        if theme is None:
            theme = self._get_theme_element_v2()
        if theme is None:
            return None

        return theme.find(qn("a:clrScheme"))

    def _get_font_scheme(self) -> etree._Element | None:
        """Get the ``a:fontScheme`` element."""
        theme = self._get_theme_element()
        if theme is None:
            theme = self._get_theme_element_v2()
        if theme is None:
            return None

        return theme.find(qn("a:fontScheme"))

    # ------------------------------------------------------------------
    # Theme colours
    # ------------------------------------------------------------------

    def get_theme_colors(self) -> dict:
        """Get current theme colours.

        Returns
        -------
        dict
            Keys: ``dk1``, ``lt1``, ``dk2``, ``lt2``,
            ``accent1``–``accent6``, ``hlink``, ``folHlink``.
            Values are 6-digit hex colour strings (uppercase, no leading ``#``).
        """
        result: dict[str, str] = {}
        clr_scheme = self._get_clr_scheme()

        if clr_scheme is not None:
            for child in clr_scheme:
                tag = etree.QName(child.tag).localname if isinstance(child.tag, str) else ""
                if tag in _THEME_COLOR_NAMES:
                    hex_val = _parse_hex_from_element(child)
                    if hex_val and not hex_val.startswith("scheme:"):
                        result[tag] = hex_val
                    elif hex_val:
                        result[tag] = hex_val
                    else:
                        result[tag] = "000000"
        else:
            # Return default Office 2010 colours if theme not accessible
            result = dict(_PREDEFINED_SCHEMES.get("office2010", {}))

        return result

    def set_theme_color(self, color_name: str, hex_color: str) -> None:
        """Set a theme colour.

        Parameters
        ----------
        color_name :
            Canonical name (``"dk1"``, ``"accent1"``, ``"hlink"``, etc.)
            or alias (``"dark1"``, ``"hyperlink"``).
        hex_color :
            6-digit hex colour (e.g. ``"FF0000"``).
        """
        canonical = _resolve_color_name(color_name)
        if canonical not in _THEME_COLOR_NAMES:
            available = ", ".join(_THEME_COLOR_NAMES) + ", " + ", ".join(
                _COLOR_ALIASES.keys()
            )
            raise ValueError(
                f"Unknown theme colour: {color_name!r}. "
                f"Available: {available}"
            )

        # Validate hex colour
        s = hex_color.strip().lstrip("#")
        if not re.match(r"^[0-9A-Fa-f]{6}$", s):
            raise ValueError(
                f"Invalid hex colour: {hex_color!r}. "
                "Expected 6-digit hex string (e.g. 'FF0000')."
            )
        hex_color = s.upper()

        clr_scheme = self._get_clr_scheme()
        if clr_scheme is None:
            raise RuntimeError(
                "Cannot access theme colour scheme. "
                "The presentation may not have a theme part."
            )

        # Find or create the colour element
        clr_el = clr_scheme.find(qn(f"a:{canonical}"))
        if clr_el is not None:
            # Clear existing children
            for child in list(clr_el):
                clr_el.remove(child)
            # Set new srgbClr
            srgb = _mk("a:srgbClr", val=hex_color)
            clr_el.append(srgb)
        else:
            # This colour name doesn't exist in the scheme;
            # create it at the correct position
            srgb = _mk("a:srgbClr", val=hex_color)
            clr_el = etree.SubElement(clr_scheme, qn(f"a:{canonical}"))
            clr_el.append(srgb)

    # ------------------------------------------------------------------
    # Colour schemes
    # ------------------------------------------------------------------

    def apply_color_scheme(self, scheme: str) -> None:
        """Apply a predefined colour scheme.

        Parameters
        ----------
        scheme :
            Scheme name (e.g. ``"office2007"``, ``"office2010"``,
            ``"blue"``, ``"orange"``, ``"gray"``, ``"yellow"``,
            ``"violet"``, ``"blueGreen"``).
        """
        scheme_lower = scheme.lower().strip()
        if scheme_lower not in _PREDEFINED_SCHEMES:
            available = ", ".join(sorted(_PREDEFINED_SCHEMES.keys()))
            raise ValueError(
                f"Unknown colour scheme: {scheme!r}. "
                f"Available: {available}"
            )

        colors = _PREDEFINED_SCHEMES[scheme_lower]
        for color_name, hex_val in colors.items():
            self.set_theme_color(color_name, hex_val)

    # ------------------------------------------------------------------
    # Theme fonts
    # ------------------------------------------------------------------

    def get_theme_fonts(self) -> dict:
        """Get theme fonts (heading font and body font).

        Returns
        -------
        dict
            ``heading_font`` and ``body_font`` as strings.
        """
        result: dict[str, str] = {
            "heading_font": "",
            "body_font": "",
        }

        font_scheme = self._get_font_scheme()
        if font_scheme is None:
            # Default fonts
            return {
                "heading_font": "Calibri Light",
                "body_font": "Calibri",
            }

        # Heading font: a:majorFont → a:latin → typeface
        major = font_scheme.find(qn("a:majorFont"))
        if major is not None:
            latin = major.find(qn("a:latin"))
            if latin is not None:
                result["heading_font"] = latin.get("typeface", "")

        # Body font: a:minorFont → a:latin → typeface
        minor = font_scheme.find(qn("a:minorFont"))
        if minor is not None:
            latin = minor.find(qn("a:latin"))
            if latin is not None:
                result["body_font"] = latin.get("typeface", "")

        return result

    def set_theme_fonts(
        self,
        heading_font: str | None = None,
        body_font: str | None = None,
    ) -> None:
        """Set theme fonts.

        Parameters
        ----------
        heading_font :
            Font name for headings (e.g. ``"Calibri Light"``).
            *None* to keep current.
        body_font :
            Font name for body text (e.g. ``"Calibri"``).
            *None* to keep current.
        """
        if heading_font is None and body_font is None:
            return

        font_scheme = self._get_font_scheme()
        if font_scheme is None:
            raise RuntimeError(
                "Cannot access theme font scheme. "
                "The presentation may not have a theme part."
            )

        if heading_font is not None:
            major = font_scheme.find(qn("a:majorFont"))
            if major is not None:
                latin = major.find(qn("a:latin"))
                if latin is not None:
                    latin.set("typeface", heading_font)
                else:
                    latin = _mk("a:latin", typeface=heading_font)
                    major.append(latin)
                # Also update ea (East Asian) and cs (complex script) fonts
                ea = major.find(qn("a:ea"))
                if ea is not None:
                    ea.set("typeface", heading_font)
                cs = major.find(qn("a:cs"))
                if cs is not None:
                    cs.set("typeface", heading_font)

        if body_font is not None:
            minor = font_scheme.find(qn("a:minorFont"))
            if minor is not None:
                latin = minor.find(qn("a:latin"))
                if latin is not None:
                    latin.set("typeface", body_font)
                else:
                    latin = _mk("a:latin", typeface=body_font)
                    minor.append(latin)
                ea = minor.find(qn("a:ea"))
                if ea is not None:
                    ea.set("typeface", body_font)
                cs = minor.find(qn("a:cs"))
                if cs is not None:
                    cs.set("typeface", body_font)

    # ------------------------------------------------------------------
    # Slide layouts
    # ------------------------------------------------------------------

    def get_slide_layouts(self) -> list[dict]:
        """List all slide layouts with their properties.

        Returns
        -------
        list[dict]
            Each dict contains ``index``, ``name``, ``placeholder_count``,
            and ``placeholder_types``.
        """
        results: list[dict] = []
        for idx, layout in enumerate(self._prs.slide_layouts, start=1):
            placeholders = list(layout.placeholders)
            ph_types = []
            for ph in placeholders:
                try:
                    ph_type = ph.placeholder_format.type
                    ph_types.append(str(ph_type))
                except Exception:
                    ph_types.append("unknown")

            results.append({
                "index": idx,
                "name": layout.name,
                "placeholder_count": len(placeholders),
                "placeholder_types": ph_types,
            })
        return results

    def apply_layout(
        self,
        slide_path: str,
        layout_name: str,
    ) -> None:
        """Apply slide layout to a slide.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        layout_name :
            Layout name (exact match or fuzzy match).  Common names
            include ``"Title Slide"``, ``"Title and Content"``,
            ``"Blank"``, ``"Two Content"``, ``"Comparison"``,
            ``"Section Header"``, ``"Title Only"``.
        """
        m = re.match(r"^/slide\[(\d+)\]$", slide_path.strip())
        if not m:
            raise ValueError(
                f"Invalid slide path: {slide_path!r}. "
                "Expected format: /slide[N]"
            )
        slide_idx = int(m.group(1)) - 1
        if slide_idx < 0 or slide_idx >= len(self._slides):
            raise IndexError(
                f"Slide index out of range: {slide_idx + 1} "
                f"(1-{len(self._slides)})"
            )

        # Find matching layout
        layout_name_lower = layout_name.lower().strip()
        target_layout = None

        # 1. Exact match
        for layout in self._prs.slide_layouts:
            if layout.name.lower() == layout_name_lower:
                target_layout = layout
                break

        # 2. Contains match
        if target_layout is None:
            for layout in self._prs.slide_layouts:
                if layout_name_lower in layout.name.lower():
                    target_layout = layout
                    break

        # 3. Fuzzy keyword match
        if target_layout is None:
            keyword_patterns: dict[str, list[str]] = {
                "title": ["title slide", "title"],
                "title and content": ["title and content"],
                "blank": ["blank"],
                "section": ["section header"],
                "two content": ["two content"],
                "comparison": ["comparison"],
                "title only": ["title only"],
                "content with caption": ["content with caption"],
                "picture with caption": ["picture with caption"],
            }
            for keyword, patterns in keyword_patterns.items():
                if keyword in layout_name_lower:
                    for pattern in patterns:
                        for layout in self._prs.slide_layouts:
                            if pattern in layout.name.lower():
                                target_layout = layout
                                break
                        if target_layout is not None:
                            break
                if target_layout is not None:
                    break

        if target_layout is None:
            available = ", ".join(
                layout.name for layout in self._prs.slide_layouts
            )
            raise ValueError(
                f"Layout not found: {layout_name!r}. "
                f"Available layouts: {available}"
            )

        # Apply layout by copying the layout's relationship
        # python-pptx doesn't directly support changing layouts on
        # existing slides, so we manipulate the XML relationship.
        slide = self._slides[slide_idx]
        slide_element = slide._element

        # Get the layout relationship from the target layout's slide master
        # The slide references a layout via relationship
        try:
            # Get the slide's part
            slide_part = slide.part
            # Find the slideLayout relationship
            for rel_id, rel in slide_part.rels.items():
                if "slideLayout" in rel.reltype:
                    # Found the current layout relationship
                    # Get the target layout's relationship ID from its master
                    # We need to swap the target
                    new_layout_part = target_layout.part

                    # Create a new relationship to the target layout
                    # Remove old relationship
                    del slide_part.rels[rel_id]

                    # Add new relationship pointing to the new layout
                    slide_part.relate_to(
                        new_layout_part,
                        "http://schemas.openxmlformats.org/"
                        "officeDocument/2006/relationships/"
                        "slideLayout",
                    )
                    break
        except Exception as e:
            raise RuntimeError(
                f"Failed to apply layout '{layout_name}' to slide "
                f"{slide_idx + 1}: {e}"
            ) from e
