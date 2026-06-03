"""
PlaceholderHelper - Placeholder operations for PowerPoint.

Provides methods to add, set, list, and get placeholder shapes on
slides by manipulating OOXML ``p:ph`` elements and ``p:sp`` shapes
with placeholder indicators via lxml.

Supports all standard PowerPoint placeholder types: title, body,
centerTitle, subtitle, date, slideNumber, footer, header, chart,
table, picture, media, content, object.
"""

from __future__ import annotations

import re
from typing import Any, Optional

from lxml import etree
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt


# ---------------------------------------------------------------------------
# Placeholder type mappings
# ---------------------------------------------------------------------------

# User-friendly placeholder type names → OOXML type values
_PH_TYPE_MAP: dict[str, str] = {
    "title":        "title",
    "body":         "body",
    "centerTitle":  "ctrTitle",
    "subtitle":     "subTitle",
    "date":         "dt",
    "slideNumber":  "sldNum",
    "footer":       "ftr",
    "header":       "hdr",
    "chart":        "chart",
    "table":        "tbl",
    "picture":      "pic",
    "media":        "media",
    "content":      "body",      # content placeholder maps to body
    "object":       "obj",
    "dgm":          "dgm",       # diagram
    "clipArt":      "clipArt",
}

# Reverse map for display
_PH_TYPE_DISPLAY: dict[str, str] = {
    v: k for k, v in _PH_TYPE_MAP.items()
}

# Default index for each placeholder type (OOXML idx attribute)
_PH_DEFAULT_IDX: dict[str, int] = {
    "title":        0,
    "body":         1,
    "centerTitle":  0,
    "subtitle":     1,
    "date":         2,
    "slideNumber":  3,
    "footer":       4,
    "header":       5,
    "chart":        10,
    "table":        11,
    "picture":      12,
    "media":        13,
    "content":      1,
    "object":       14,
    "dgm":          15,
    "clipArt":      16,
}

# Placeholder position defaults (in EMU) for standard slide layouts
# Widescreen slide: 12192000 x 6858000
_SLIDE_W = 12192000
_SLIDE_H = 6858000

_PH_DEFAULTS: dict[str, dict[str, int]] = {
    "title": {
        "x": 457200, "y": 274638, "width": 11277600, "height": 1143000,
    },
    "centerTitle": {
        "x": 457200, "y": 274638, "width": 11277600, "height": 1143000,
    },
    "subtitle": {
        "x": 457200, "y": 1600200, "width": 11277600, "height": 1371600,
    },
    "body": {
        "x": 457200, "y": 1600200, "width": 11277600, "height": 4876800,
    },
    "date": {
        "x": 457200, "y": 6400800, "width": 3169200, "height": 365760,
    },
    "slideNumber": {
        "x": 9017000, "y": 6400800, "width": 2743200, "height": 365760,
    },
    "footer": {
        "x": 457200, "y": 6400800, "width": 5486400, "height": 365760,
    },
    "header": {
        "x": 457200, "y": 182880, "width": 11277600, "height": 365760,
    },
    "chart": {
        "x": 457200, "y": 457200, "width": 11277600, "height": 5943600,
    },
    "table": {
        "x": 457200, "y": 457200, "width": 11277600, "height": 5943600,
    },
    "picture": {
        "x": 457200, "y": 457200, "width": 5486400, "height": 3657600,
    },
    "media": {
        "x": 457200, "y": 457200, "width": 5486400, "height": 3657600,
    },
    "content": {
        "x": 457200, "y": 1600200, "width": 11277600, "height": 4876800,
    },
    "object": {
        "x": 457200, "y": 457200, "width": 11277600, "height": 5943600,
    },
    "dgm": {
        "x": 457200, "y": 457200, "width": 11277600, "height": 5943600,
    },
    "clipArt": {
        "x": 457200, "y": 457200, "width": 5486400, "height": 3657600,
    },
}


# ---------------------------------------------------------------------------
# Internal helpers
# ---------------------------------------------------------------------------

def _mk(tag_name: str, **attribs) -> etree._Element:
    """Create an lxml element with optional attributes."""
    el = etree.Element(qn(tag_name))
    for k, v in attribs.items():
        el.set(k, str(v))
    return el


def _mk_text(name: str, text: str) -> etree._Element:
    """Create an lxml element with text content."""
    el = etree.Element(qn(name))
    el.text = text
    return el


def _hex_color_el(hex_color: str) -> etree._Element:
    """Create an ``a:srgbClr`` element from a hex colour string."""
    s = hex_color.strip().lstrip("#").upper()
    return _mk("a:srgbClr", val=s)


def _get_sp_tree(slide) -> etree._Element:
    """Get the ``p:spTree`` element of a slide."""
    sld = slide._element
    c_sld = sld.find(qn("p:cSld"))
    if c_sld is None:
        raise RuntimeError("Slide has no cSld element")
    sp_tree = c_sld.find(qn("p:spTree"))
    if sp_tree is None:
        raise RuntimeError("Slide has no spTree element")
    return sp_tree


def _next_shape_id(slide) -> int:
    """Find the maximum shape ID on the slide and return max + 1."""
    max_id = 0
    sld = slide._element
    for el in sld.iter():
        tag = etree.QName(el.tag).localname if isinstance(el.tag, str) else ""
        if tag == "cNvPr":
            try:
                val = int(el.get("id", "0"))
                if val > max_id:
                    max_id = val
            except (ValueError, TypeError):
                pass
    return max_id + 1


def _get_or_create_txBody(sp: etree._Element) -> etree._Element:
    """Get or create ``p:txBody`` on a shape."""
    tx_body = sp.find(qn("p:txBody"))
    if tx_body is None:
        tx_body = _mk("p:txBody")
        body_pr = _mk("a:bodyPr")
        tx_body.append(body_pr)

        sp_pr = sp.find(qn("p:spPr"))
        if sp_pr is not None:
            sp_pr.addnext(tx_body)
        else:
            sp.append(tx_body)
    return tx_body


# ---------------------------------------------------------------------------
# PlaceholderHelper
# ---------------------------------------------------------------------------

class PlaceholderHelper:
    """Placeholder operations for PowerPoint slides.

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
    # Path resolution
    # ------------------------------------------------------------------

    def _resolve_slide(self, slide_path: str):
        """Parse ``/slide[N]`` and return the python-pptx slide object."""
        m = re.match(r"^/slide\[(\d+)\]$", slide_path.strip())
        if not m:
            raise ValueError(
                f"Invalid slide path: {slide_path!r}. "
                "Expected format: /slide[N]"
            )
        idx = int(m.group(1)) - 1
        if idx < 0 or idx >= len(self._slides):
            raise IndexError(
                f"Slide index out of range: {idx + 1} "
                f"(1-{len(self._slides)})"
            )
        return self._slides[idx]

    def _slide_index(self, slide) -> int:
        for i, s in enumerate(self._slides):
            if s is slide:
                return i + 1
        return len(self._slides)

    # ------------------------------------------------------------------
    # Add by placeholder type
    # ------------------------------------------------------------------

    def add_by_placeholder_type(
        self,
        slide_path: str,
        ph_type: str,
        text: str,
        properties: dict[str, Any] | None = None,
    ) -> str:
        """Add a shape with a specific placeholder type.

        Creates a ``p:sp`` element with a ``p:ph`` child indicating
        the placeholder type, optionally setting initial text and
        formatting properties.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        ph_type :
            Placeholder type string.  One of: ``"title"``,
            ``"body"``, ``"centerTitle"``, ``"subtitle"``,
            ``"date"``, ``"slideNumber"``, ``"footer"``,
            ``"header"``, ``"chart"``, ``"table"``, ``"picture"``,
            ``"media"``, ``"content"``, ``"object"``.
        text :
            Initial text content for the placeholder.
        properties :
            Optional dict of shape properties:

            * ``x``, ``y``, ``width``, ``height`` – position/size
              in EMU (defaults to type-specific presets).
            * ``font_name`` – font family name.
            * ``font_size`` – font size in points.
            * ``font_color`` – hex colour string.
            * ``bold`` – bool.
            * ``italic`` – bool.
            * ``alignment`` – ``"left"``, ``"center"``, ``"right"``,
              ``"justify"``.
            * ``placeholder_index`` – explicit OOXML ``idx`` value.

        Returns
        -------
        str
            Shape path, e.g. ``/slide[1]/shape[N]``.
        """
        if ph_type not in _PH_TYPE_MAP:
            available = ", ".join(sorted(_PH_TYPE_MAP.keys()))
            raise ValueError(
                f"Unknown placeholder type: {ph_type!r}. "
                f"Available: {available}"
            )

        slide = self._resolve_slide(slide_path)
        sp_tree = _get_sp_tree(slide)
        props = properties or {}

        # Resolve type and index
        oo_type = _PH_TYPE_MAP[ph_type]
        ph_idx = props.pop("placeholder_index", None)
        if ph_idx is None:
            ph_idx = _PH_DEFAULT_IDX.get(ph_type, 1)

        # Position defaults
        defaults = _PH_DEFAULTS.get(ph_type, {})
        x = props.pop("x", defaults.get("x", 457200))
        y = props.pop("y", defaults.get("y", 457200))
        width = props.pop("width", defaults.get("width", 5486400))
        height = props.pop("height", defaults.get("height", 3657600))

        shape_id = _next_shape_id(slide)

        # Build p:sp element
        sp = _mk("p:sp")

        # p:nvSpPr
        nv_sp_pr = _mk("p:nvSpPr")
        c_nv_pr = _mk("p:cNvPr", id=str(shape_id),
                       name=f"Placeholder {ph_type} {ph_idx}")
        nv_sp_pr.append(c_nv_pr)

        c_nv_sp_pr = _mk("p:cNvSpPr")

        # p:ph placeholder indicator
        ph_el = _mk("p:ph", type=oo_type)
        ph_el.set("idx", str(ph_idx))
        has_text = bool(text and text.strip())
        if not has_text:
            ph_el.set("hasTx", "0")
        c_nv_sp_pr.append(ph_el)
        nv_sp_pr.append(c_nv_sp_pr)

        # p:nvPr (empty, for completeness)
        nv_pr = _mk("p:nvPr")
        nv_sp_pr.append(nv_pr)
        sp.append(nv_sp_pr)

        # p:spPr
        sp_pr = _mk("p:spPr")
        xfrm = _mk("a:xfrm")
        xfrm.append(_mk("a:off", x=str(x), y=str(y)))
        xfrm.append(_mk("a:ext", cx=str(width), cy=str(height)))
        sp_pr.append(xfrm)
        prst_geom = _mk("a:prstGeom", prst="rect")
        prst_geom.append(_mk("a:avLst"))
        sp_pr.append(prst_geom)
        sp.append(sp_pr)

        # p:txBody (if text is provided)
        if has_text or oo_type in ("title", "body", "centerTitle",
                                     "subtitle", "ftr", "hdr", "dt",
                                     "sldNum"):
            tx_body = _mk("p:txBody")

            # Body properties
            wrap = "square" if oo_type in ("body", "content") else "square"
            anchor = "t" if oo_type in ("body", "content") else "ctr"
            body_pr = _mk("a:bodyPr", wrap=wrap, anchor=anchor,
                           lIns="91440", tIns="45720",
                           rIns="91440", bIns="45720")
            tx_body.append(body_pr)

            # Paragraph with text
            p = _mk("a:p")

            # Paragraph properties
            alignment = props.get("alignment", "")
            p_pr = _mk("a:pPr")
            if alignment:
                p_pr.set("algn", alignment)
            # Set default text alignment by placeholder type
            elif oo_type in ("title", "ctrTitle", "subtitle",
                              "sldNum"):
                p_pr.set("algn", "ctr")
            elif oo_type in ("dt", "hdr", "ftr"):
                p_pr.set("algn", "l")
            p.append(p_pr)

            # Build text run
            r = _mk("a:r")
            r_pr = _mk("a:rPr", lang="en-US", dirty="0")

            # Font properties
            font_size = props.get("font_size")
            if font_size:
                r_pr.set("sz", str(int(font_size * 100)))
            else:
                # Default sizes by type
                _DEFAULT_SIZES = {
                    "title": 44, "centerTitle": 44,
                    "subtitle": 32, "body": 18, "content": 18,
                    "date": 14, "slideNumber": 14,
                    "footer": 14, "header": 14,
                }
                default_sz = _DEFAULT_SIZES.get(ph_type, 18)
                r_pr.set("sz", str(default_sz * 100))

            if props.get("bold"):
                r_pr.set("b", "1")
            if props.get("italic"):
                r_pr.set("i", "1")

            font_name = props.get("font_name")
            if font_name:
                # Build a:latin / a:ea / a:cs for the font
                latin = _mk("a:latin", typeface=font_name)
                ea = _mk("a:ea", typeface=font_name)
                cs = _mk("a:cs", typeface=font_name)
                r_pr.append(latin)
                r_pr.append(ea)
                r_pr.append(cs)

            font_color = props.get("font_color")
            if font_color:
                sf = _mk("a:solidFill")
                sf.append(_hex_color_el(font_color))
                r_pr.append(sf)

            r.append(r_pr)
            r.append(_mk_text("a:t", text))
            p.append(r)

            # Add end-of-paragraph run
            end_r = _mk("a:r")
            end_r_pr = _mk("a:rPr", lang="en-US")
            if font_size:
                end_r_pr.set("sz", str(int(font_size * 100)))
            end_r.append(end_r_pr)
            end_r.append(_mk_text("a:t", ""))
            p.append(end_r)

            tx_body.append(p)
            sp.append(tx_body)

        sp_tree.append(sp)

        # Count sp elements in spTree to determine path
        shape_count = len(sp_tree.findall(qn("p:sp")))
        return f"/slide[{self._slide_index(slide)}]/shape[{shape_count}]"

    # ------------------------------------------------------------------
    # Set placeholder content
    # ------------------------------------------------------------------

    def set_placeholder(
        self,
        slide_path: str,
        ph_index: int,
        text: str,
        properties: dict[str, Any] | None = None,
    ) -> None:
        """Set the text content of a placeholder by its index.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        ph_index :
            1-based index of the placeholder on the slide (as returned
            by :meth:`list_placeholders`).
        text :
            New text content.  Use ``""`` or ``None`` to clear text.
        properties :
            Optional dict of formatting properties (same keys as
            :meth:`add_by_placeholder_type`).
        """
        slide = self._resolve_slide(slide_path)
        placeholders = self._find_placeholder_shapes(slide)

        if ph_index < 1 or ph_index > len(placeholders):
            raise IndexError(
                f"Placeholder index {ph_index} out of range "
                f"(1-{len(placeholders)})"
            )

        sp, _ph_el = placeholders[ph_index - 1]
        props = properties or {}

        # Update text
        tx_body = sp.find(qn("p:txBody"))
        if tx_body is None:
            tx_body = _mk("p:txBody")
            body_pr = _mk("a:bodyPr")
            tx_body.append(body_pr)
            sp.append(tx_body)

        # Clear existing paragraphs (keep bodyPr)
        body_pr = tx_body.find(qn("a:bodyPr"))
        tx_body.clear()
        if body_pr is not None:
            tx_body.append(body_pr)
        else:
            tx_body.append(_mk("a:bodyPr"))

        # Add new text as a paragraph
        if text is not None:
            p = _mk("a:p")

            alignment = props.get("alignment")
            p_pr = _mk("a:pPr")
            if alignment:
                p_pr.set("algn", alignment)
            p.append(p_pr)

            if text:
                r = _mk("a:r")
                r_pr = _mk("a:rPr", lang="en-US", dirty="0")

                font_size = props.get("font_size")
                if font_size:
                    r_pr.set("sz", str(int(font_size * 100)))

                if props.get("bold"):
                    r_pr.set("b", "1")
                if props.get("italic"):
                    r_pr.set("i", "1")

                font_name = props.get("font_name")
                if font_name:
                    latin = _mk("a:latin", typeface=font_name)
                    ea = _mk("a:ea", typeface=font_name)
                    cs = _mk("a:cs", typeface=font_name)
                    r_pr.append(latin)
                    r_pr.append(ea)
                    r_pr.append(cs)

                font_color = props.get("font_color")
                if font_color:
                    sf = _mk("a:solidFill")
                    sf.append(_hex_color_el(font_color))
                    r_pr.append(sf)

                r.append(r_pr)
                r.append(_mk_text("a:t", text))
                p.append(r)

            # End paragraph run
            end_r = _mk("a:r")
            end_r_pr = _mk("a:rPr", lang="en-US")
            if props.get("font_size"):
                end_r_pr.set("sz", str(int(props["font_size"] * 100)))
            end_r.append(end_r_pr)
            end_r.append(_mk_text("a:t", ""))
            p.append(end_r)

            tx_body.append(p)

        # Update ph element hasTx attribute
        nv_sp_pr = sp.find(qn("p:nvSpPr"))
        if nv_sp_pr is not None:
            c_nv_sp_pr = nv_sp_pr.find(qn("p:cNvSpPr"))
            if c_nv_sp_pr is not None:
                ph_el = c_nv_sp_pr.find(qn("p:ph"))
                if ph_el is not None:
                    has_text = "1" if (text and text.strip()) else "0"
                    ph_el.set("hasTx", has_text)

        # Update position/size if provided
        sp_pr = sp.find(qn("p:spPr"))
        if sp_pr is not None:
            xfrm = sp_pr.find(qn("a:xfrm"))
            if xfrm is not None:
                off = xfrm.find(qn("a:off"))
                ext = xfrm.find(qn("a:ext"))
                if off is not None:
                    if "x" in props:
                        off.set("x", str(props["x"]))
                    if "y" in props:
                        off.set("y", str(props["y"]))
                if ext is not None:
                    if "width" in props:
                        ext.set("cx", str(props["width"]))
                    if "height" in props:
                        ext.set("cy", str(props["height"]))

    # ------------------------------------------------------------------
    # List placeholders
    # ------------------------------------------------------------------

    def list_placeholders(self, slide_path: str) -> list[dict]:
        """List all placeholder shapes on a slide.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.

        Returns
        -------
        list[dict]
            Each dict contains ``index``, ``shape_index``, ``shape_id``,
            ``shape_name``, ``ph_type`` (OOXML value), ``ph_type_name``
            (user-friendly), ``ph_idx`` (OOXML idx), ``has_text``,
            ``text``, ``x``, ``y``, ``width``, ``height``.
        """
        slide = self._resolve_slide(slide_path)
        placeholders = self._find_placeholder_shapes(slide)

        results: list[dict] = []
        shape_count = 0

        # Get all sp elements in order for index resolution
        sp_tree = _get_sp_tree(slide)
        all_sps = list(sp_tree.findall(qn("p:sp")))

        for i, (sp, ph_el) in enumerate(placeholders, 1):
            info = self._parse_placeholder(sp, ph_el, slide)
            info["index"] = i

            # Find the global shape index (position among all sp elements)
            for j, candidate_sp in enumerate(all_sps):
                if candidate_sp is sp:
                    info["shape_index"] = j + 1
                    info["shape_path"] = (
                        f"/slide[{self._slide_index(slide)}]"
                        f"/shape[{j + 1}]"
                    )
                    break

            results.append(info)

        return results

    def _find_placeholder_shapes(
        self, slide
    ) -> list[tuple[etree._Element, etree._Element]]:
        """Find all shapes on a slide that contain a ``p:ph`` element.

        Returns a list of ``(sp_element, ph_element)`` tuples.
        """
        sld = slide._element
        c_sld = sld.find(qn("p:cSld"))
        if c_sld is None:
            return []

        sp_tree = c_sld.find(qn("p:spTree"))
        if sp_tree is None:
            return []

        results: list[tuple[etree._Element, etree._Element]] = []
        for sp in sp_tree.findall(qn("p:sp")):
            nv_sp_pr = sp.find(qn("p:nvSpPr"))
            if nv_sp_pr is None:
                continue
            c_nv_sp_pr = nv_sp_pr.find(qn("p:cNvSpPr"))
            if c_nv_sp_pr is None:
                continue
            ph = c_nv_sp_pr.find(qn("p:ph"))
            if ph is not None:
                results.append((sp, ph))

        return results

    def _parse_placeholder(
        self,
        sp: etree._Element,
        ph_el: etree._Element,
        slide,
    ) -> dict[str, Any]:
        """Parse a placeholder shape into an info dict."""
        nv_sp_pr = sp.find(qn("p:nvSpPr"))
        c_nv_pr = nv_sp_pr.find(qn("p:cNvPr")) if nv_sp_pr is not None else None

        shape_id = c_nv_pr.get("id", "?") if c_nv_pr is not None else "?"
        shape_name = c_nv_pr.get("name", "?") if c_nv_pr is not None else "?"

        ph_type = ph_el.get("type", "body")
        ph_idx = int(ph_el.get("idx", "0"))
        has_text = ph_el.get("hasTx", "1") == "1"

        # Display name
        ph_type_name = _PH_TYPE_DISPLAY.get(ph_type, ph_type)

        info: dict[str, Any] = {
            "shape_id": shape_id,
            "shape_name": shape_name,
            "ph_type": ph_type,
            "ph_type_name": ph_type_name,
            "ph_idx": ph_idx,
            "has_text": has_text,
        }

        # Extract text content
        text = ""
        tx_body = sp.find(qn("p:txBody"))
        if tx_body is not None:
            text_parts: list[str] = []
            for t_el in tx_body.iter(qn("a:t")):
                if t_el.text:
                    text_parts.append(t_el.text)
            text = "".join(text_parts).strip()
        info["text"] = text

        # Position and size from spPr
        sp_pr = sp.find(qn("p:spPr"))
        if sp_pr is not None:
            xfrm = sp_pr.find(qn("a:xfrm"))
            if xfrm is not None:
                off = xfrm.find(qn("a:off"))
                ext = xfrm.find(qn("a:ext"))
                if off is not None:
                    info["x"] = int(off.get("x", "0"))
                    info["y"] = int(off.get("y", "0"))
                if ext is not None:
                    info["width"] = int(ext.get("cx", "0"))
                    info["height"] = int(ext.get("cy", "0"))

        return info

    # ------------------------------------------------------------------
    # Get single placeholder
    # ------------------------------------------------------------------

    def get_placeholder(self, slide_path: str, ph_index: int) -> dict:
        """Get detailed information about a single placeholder.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        ph_index :
            1-based placeholder index on the slide.

        Returns
        -------
        dict
            Placeholder info (same structure as individual items in
            :meth:`list_placeholders`).
        """
        slide = self._resolve_slide(slide_path)
        placeholders = self._find_placeholder_shapes(slide)

        if ph_index < 1 or ph_index > len(placeholders):
            raise IndexError(
                f"Placeholder index {ph_index} out of range "
                f"(1-{len(placeholders)})"
            )

        sp, ph_el = placeholders[ph_index - 1]
        info = self._parse_placeholder(sp, ph_el, slide)

        # Resolve shape path using spTree (avoids iterating slide.shapes)
        sp_tree = _get_sp_tree(slide)
        all_sps = list(sp_tree.findall(qn("p:sp")))
        for j, candidate_sp in enumerate(all_sps):
            if candidate_sp is sp:
                info["shape_index"] = j + 1
                info["shape_path"] = (
                    f"/slide[{self._slide_index(slide)}]"
                    f"/shape[{j + 1}]"
                )
                break

        return info
