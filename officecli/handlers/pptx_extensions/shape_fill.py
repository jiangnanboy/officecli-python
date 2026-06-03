"""
ShapeFillHelper - Extended shape fill operations for PowerPoint.

Provides methods to set solid, gradient, pattern, texture, and no-fill
on shapes, as well as line (stroke) formatting with dash and compound
styles.  Operates on OOXML ``a:solidFill``, ``a:gradFill``,
``a:pattFill``, ``a:noFill``, and ``a:ln`` elements via lxml.

All numeric parameters follow PowerPoint conventions:
    - Angles: degrees (converted to 60 000ths of a degree for OOXML)
    - Percentages: 0.0-1.0 (converted to 0-100 000 for OOXML)
    - Line widths: points (converted to EMU for OOXML)
"""

from __future__ import annotations

import re
from typing import Any, Optional

from lxml import etree
from pptx.oxml.ns import qn
from pptx.util import Pt


# ---------------------------------------------------------------------------
# Constants and mappings
# ---------------------------------------------------------------------------

_EMU_PER_PT = 12700

# Pattern name mapping: user-friendly → OOXML prst value
_PATTERN_MAP: dict[str, str] = {
    "percent05":       "pct05",
    "percent10":       "pct10",
    "percent25":       "pct25",
    "percent50":       "pct50",
    "percent75":       "pct75",
    "horizontal":      "horz",
    "vertical":        "vert",
    "diagonal":        "diag",
    "cross":           "cross",
    "downdiagonal":    "dnDiag",
    "updiagonal":      "upDiag",
    "dotted":          "dotGrid",
    "largedots":       "lgDots",
    "outlinediamond":  "diamond",
    "diamond":         "diamond",
    "smallconfetti":   "smConfetti",
    "largeconfetti":   "lgConfetti",
    "zigzag":          "zigzag",
    "waves":           "wave",
    "trellis":         "trellis",
    "shingle":         "shingle",
    "weave":           "weave",
    "sphere":          "sphere",
}

# Valid pattern names (lower-cased)
_VALID_PATTERNS = set(_PATTERN_MAP.keys())

# Texture name → (tile_pattern, description)
# Since OOXML texture presets are actually tiled images stored in the
# PowerPoint package, we map texture names to visually-similar pattern
# presets for a self-contained implementation.
_TEXTURE_MAP: dict[str, str] = {
    "canvas":          "cross",
    "denim":           "diagonal",
    "grain":           "percent25",
    "granite":         "largedots",
    "paper":           "percent10",
    "parchment":       "percent05",
    "tissue":          "horizontal",
    "waterdroplets":   "smallconfetti",
}

_VALID_TEXTURES = set(_TEXTURE_MAP.keys())

# Dash style mapping: user-facing name (mixed case) → OOXML prst value
_DASH_MAP: dict[str, str] = {
    "solid":           "solid",
    "dash":            "dash",
    "dashDot":         "dashDot",
    "lgDash":          "lgDash",
    "sysDash":         "sysDash",
    "dot":             "dot",
    "lgDashDot":       "lgDashDot",
    "lgDashDotDot":    "lgDashDotDot",
    "sysDot":          "sysDot",
    "sysDashDot":      "sysDashDot",
    "sysDashDotDot":   "sysDashDotDot",
}

# Case-insensitive lookup: lowercase → OOXML value
_DASH_MAP_LOWER: dict[str, str] = {k.lower(): v for k, v in _DASH_MAP.items()}

# Line compound style mapping: user-facing name → OOXML cmpd value
_LINE_STYLE_MAP: dict[str, str] = {
    "single":            "sng",
    "thinThin":          "thinThin",
    "thinThick":         "thinThick",
    "thickThin":         "thickThin",
    "thickBetweenThin":  "thickBetweenThin",
}

# Case-insensitive lookup
_LINE_STYLE_MAP_LOWER: dict[str, str] = {k.lower(): v for k, v in _LINE_STYLE_MAP.items()}


# ---------------------------------------------------------------------------
# Internal XML helpers
# ---------------------------------------------------------------------------

def _mk(name: str, **attribs) -> etree._Element:
    """Create an lxml element with optional attributes."""
    el = etree.Element(qn(name))
    for k, v in attribs.items():
        el.set(k, str(v))
    return el


def _mk_text(name: str, text: str) -> etree._Element:
    """Create an lxml element with text content."""
    el = etree.Element(qn(name))
    el.text = text
    return el


def _hex_color_to_srgb(hex_color: str) -> etree._Element:
    """Build ``a:srgbClr`` element from a hex colour string."""
    s = hex_color.strip().lstrip("#").upper()
    return _mk("a:srgbClr", val=s)


def _pct_to_ooxml(pct: float) -> int:
    """Convert 0.0-1.0 percentage to OOXML 0-100 000."""
    return int(round(pct * 100000))


# ---------------------------------------------------------------------------
# ShapeFillHelper
# ---------------------------------------------------------------------------

class ShapeFillHelper:
    """Extended shape fill operations.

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

    def _resolve_shape_element(self, shape_path: str) -> etree._Element:
        """Parse ``/slide[N]/shape[M]`` and return the shape's XML element."""
        m = re.match(
            r"^/slide\[(\d+)\]/(?:shape|table|chart|picture|group|connector)"
            r"\[(\d+)\]$",
            shape_path.strip(),
        )
        if not m:
            raise ValueError(
                f"Invalid shape path: {shape_path!r}. "
                "Expected format: /slide[N]/shape[M]"
            )
        slide_idx = int(m.group(1)) - 1
        shape_idx = int(m.group(2)) - 1
        if slide_idx < 0 or slide_idx >= len(self._slides):
            raise IndexError(f"Slide {slide_idx + 1} out of range")
        slide = self._slides[slide_idx]
        shapes = list(slide.shapes)
        if shape_idx < 0 or shape_idx >= len(shapes):
            raise IndexError(
                f"Shape {shape_idx + 1} out of range on slide "
                f"{slide_idx + 1} (1-{len(shapes)})"
            )
        return shapes[shape_idx]._element

    # ------------------------------------------------------------------
    # SpPr helpers
    # ------------------------------------------------------------------

    def _get_or_create_sp_pr(self, sp_elem: etree._Element) -> etree._Element:
        """Get or create ``p:spPr`` (or ``p:grpSpPr``) on a shape."""
        sp_pr = sp_elem.find(qn("p:spPr"))
        if sp_pr is None:
            sp_pr = sp_elem.find(qn("p:grpSpPr"))
        if sp_pr is None:
            sp_pr = _mk("p:spPr")
            # Insert as first child after nvSpPr/nvPicPr
            nv = sp_elem.find(qn("p:nvSpPr"))
            if nv is None:
                nv = sp_elem.find(qn("p:nvPicPr"))
            if nv is None:
                nv = sp_elem.find(qn("p:nvGrpSpPr"))
            if nv is not None:
                nv.addnext(sp_pr)
            else:
                sp_elem.insert(0, sp_pr)
        return sp_pr

    def _remove_existing_fills(self, sp_pr: etree._Element) -> None:
        """Remove all existing fill elements from ``spPr``."""
        for tag in ("a:solidFill", "a:gradFill", "a:pattFill",
                     "a:noFill", "a:blipFill", "a:grpFill"):
            old = sp_pr.find(qn(tag))
            if old is not None:
                sp_pr.remove(old)

    # ------------------------------------------------------------------
    # Public API: Solid fill
    # ------------------------------------------------------------------

    def set_solid_fill(
        self,
        slide_path: str,
        shape_path: str,
        color: str,
        alpha: float | None = None,
    ) -> None:
        """Set a solid colour fill on a shape.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        shape_path :
            Path like ``/slide[1]/shape[2]``.
        color :
            Hex colour string (e.g. ``"FF0000"``, ``"4472C4"``).
        alpha :
            Opacity from 0.0 (fully transparent) to 1.0 (fully opaque).
            *None* = fully opaque (no alpha channel).
        """
        sp_elem = self._resolve_shape_element(shape_path)
        sp_pr = self._get_or_create_sp_pr(sp_elem)
        self._remove_existing_fills(sp_pr)

        solid_fill = _mk("a:solidFill")
        srgb = _hex_color_to_srgb(color)
        if alpha is not None:
            alpha_clamped = max(0.0, min(1.0, alpha))
            alpha_el = _mk("a:alpha", val=str(_pct_to_ooxml(alpha_clamped)))
            srgb.append(alpha_el)
        solid_fill.append(srgb)

        # Insert after xfrm
        xfrm = sp_pr.find(qn("a:xfrm"))
        if xfrm is not None:
            xfrm.addnext(solid_fill)
        else:
            sp_pr.insert(0, solid_fill)

    # ------------------------------------------------------------------
    # Public API: Gradient fill
    # ------------------------------------------------------------------

    def set_gradient_fill(
        self,
        slide_path: str,
        shape_path: str,
        color_stops: list[dict],
        angle: float = 0,
        linear: bool = True,
    ) -> None:
        """Set a gradient fill on a shape.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        shape_path :
            Path like ``/slide[1]/shape[2]``.
        color_stops :
            List of dicts with ``"color"`` (hex) and ``"position"``
            (0.0-1.0).  Example::

                [
                    {"color": "FF0000", "position": 0},
                    {"color": "0000FF", "position": 1.0},
                ]
        angle :
            Gradient angle in degrees.  Only applies when *linear*
            is *True*.
        linear :
            If *True*, use a linear gradient (``a:lin``).
            If *False*, use a path gradient (``a:path``) from centre.
        """
        if not color_stops:
            raise ValueError("color_stops must be a non-empty list")

        sp_elem = self._resolve_shape_element(shape_path)
        sp_pr = self._get_or_create_sp_pr(sp_elem)
        self._remove_existing_fills(sp_pr)

        grad_fill = _mk("a:gradFill")

        # Gradient stops
        gs_lst = _mk("a:gsLst")
        for stop in color_stops:
            pos = stop.get("position", 0)
            color = stop.get("color", "000000")
            pos_clamped = max(0.0, min(1.0, float(pos)))
            gs = _mk("a:gs", pos=str(int(pos_clamped * 100000)))
            srgb = _hex_color_to_srgb(color)

            # Support optional alpha on stops
            alpha = stop.get("alpha")
            if alpha is not None:
                alpha_el = _mk(
                    "a:alpha",
                    val=str(_pct_to_ooxml(max(0.0, min(1.0, alpha)))),
                )
                srgb.append(alpha_el)

            gs.append(srgb)
            gs_lst.append(gs)
        grad_fill.append(gs_lst)

        # Linear or path gradient
        if linear:
            # OOXML angle: clockwise from vertical, in 60 000ths of a degree
            # PowerPoint angle: counter-clockwise from horizontal
            # Convert: ooxml_angle = (90 - angle) * 60000
            ooxml_angle = int((90 - angle) % 360 * 60000)
            lin = _mk("a:lin", ang=str(ooxml_angle), scaled="1")
            grad_fill.append(lin)
        else:
            path_el = _mk("a:path", path="circle")
            fill_to_rect = _mk("a:fillToRect", l="50000", t="50000",
                               r="50000", b="50000")
            path_el.append(fill_to_rect)
            grad_fill.append(path_el)

        # Insert after xfrm
        xfrm = sp_pr.find(qn("a:xfrm"))
        if xfrm is not None:
            xfrm.addnext(grad_fill)
        else:
            sp_pr.insert(0, grad_fill)

    # ------------------------------------------------------------------
    # Public API: Pattern fill
    # ------------------------------------------------------------------

    def set_pattern_fill(
        self,
        slide_path: str,
        shape_path: str,
        pattern: str,
        fg_color: str,
        bg_color: str,
    ) -> None:
        """Set a pattern fill on a shape.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        shape_path :
            Path like ``/slide[1]/shape[2]``.
        pattern :
            Pattern name.  One of: ``"percent05"``, ``"percent10"``,
            ``"percent25"``, ``"percent50"``, ``"horizontal"``,
            ``"vertical"``, ``"diagonal"``, ``"cross"``,
            ``"downdiagonal"``, ``"updiagonal"``, ``"dotted"``,
            ``"largedots"``, ``"outlinediamond"``, ``"diamond"``,
            ``"smallconfetti"``, ``"largeconfetti"``, ``"zigzag"``,
            ``"waves"``, ``"trellis"``, ``"shingle"``, ``"weave"``,
            ``"sphere"``.
        fg_color :
            Foreground colour as hex string (e.g. ``"FF0000"``).
        bg_color :
            Background colour as hex string (e.g. ``"FFFFFF"``).
        """
        pattern_key = pattern.lower().strip()
        prst_val = _PATTERN_MAP.get(pattern_key)
        if prst_val is None:
            available = ", ".join(sorted(_VALID_PATTERNS))
            raise ValueError(
                f"Unknown pattern: {pattern!r}. "
                f"Available: {available}"
            )

        sp_elem = self._resolve_shape_element(shape_path)
        sp_pr = self._get_or_create_sp_pr(sp_elem)
        self._remove_existing_fills(sp_pr)

        patt_fill = _mk("a:pattFill", prst=prst_val)
        fg_clr = _mk("a:fgClr")
        fg_clr.append(_hex_color_to_srgb(fg_color))
        patt_fill.append(fg_clr)

        bg_clr = _mk("a:bgClr")
        bg_clr.append(_hex_color_to_srgb(bg_color))
        patt_fill.append(bg_clr)

        # Insert after xfrm
        xfrm = sp_pr.find(qn("a:xfrm"))
        if xfrm is not None:
            xfrm.addnext(patt_fill)
        else:
            sp_pr.insert(0, patt_fill)

    # ------------------------------------------------------------------
    # Public API: Texture fill
    # ------------------------------------------------------------------

    def set_texture_fill(
        self,
        slide_path: str,
        shape_path: str,
        texture_name: str,
        fg_color: str | None = None,
        bg_color: str | None = None,
    ) -> None:
        """Set a texture fill on a shape.

        OOXML texture presets are actually tiled images bundled with
        PowerPoint.  Since those built-in images are not available in
        a self-contained library, this implementation uses a visually
        similar ``a:pattFill`` pattern as a substitute.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        shape_path :
            Path like ``/slide[1]/shape[2]``.
        texture_name :
            Texture preset name.  One of: ``"canvas"``, ``"denim"``,
            ``"grain"``, ``"granite"``, ``"paper"``, ``"parchment"``,
            ``"tissue"``, ``"waterdroplets"``.
        fg_color :
            Foreground colour (optional, defaults to ``"808080"``).
        bg_color :
            Background colour (optional, defaults to ``"FFFFFF"``).
        """
        tex_key = texture_name.lower().strip()
        pattern_val = _TEXTURE_MAP.get(tex_key)
        if pattern_val is None:
            available = ", ".join(sorted(_VALID_TEXTURES))
            raise ValueError(
                f"Unknown texture: {texture_name!r}. "
                f"Available: {available}"
            )

        if fg_color is None:
            fg_color = "808080"
        if bg_color is None:
            bg_color = "FFFFFF"

        # Delegate to pattern fill with the mapped pattern
        self.set_pattern_fill(
            slide_path, shape_path, pattern_val, fg_color, bg_color,
        )

    # ------------------------------------------------------------------
    # Public API: No fill
    # ------------------------------------------------------------------

    def set_no_fill(
        self,
        slide_path: str,
        shape_path: str,
    ) -> None:
        """Remove any fill from a shape (make it transparent).

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        shape_path :
            Path like ``/slide[1]/shape[2]``.
        """
        sp_elem = self._resolve_shape_element(shape_path)
        sp_pr = self._get_or_create_sp_pr(sp_elem)
        self._remove_existing_fills(sp_pr)

        no_fill = _mk("a:noFill")

        # Insert after xfrm
        xfrm = sp_pr.find(qn("a:xfrm"))
        if xfrm is not None:
            xfrm.addnext(no_fill)
        else:
            sp_pr.insert(0, no_fill)

    # ------------------------------------------------------------------
    # Public API: Line (stroke) fill
    # ------------------------------------------------------------------

    def set_line_fill(
        self,
        slide_path: str,
        shape_path: str,
        color: str,
        width: float = 1.0,
        dash: str | None = None,
        style: str | None = None,
        cap: str | None = None,
    ) -> None:
        """Set the line (stroke) properties of a shape.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        shape_path :
            Path like ``/slide[1]/shape[2]``.
        color :
            Line colour as hex string (e.g. ``"000000"``).
        width :
            Line width in points.
        dash :
            Dash style.  One of: ``"solid"``, ``"dash"``,
            ``"dashDot"``, ``"lgDash"``, ``"sysDash"``, ``"dot"``,
            ``"lgDashDot"``, ``"lgDashDotDot"``.  *None* = solid.
        style :
            Compound line style.  One of: ``"single"``,
            ``"thinThin"``, ``"thinThick"``, ``"thickThin"``,
            ``"thickBetweenThin"``.  *None* = single.
        cap :
            Line cap style: ``"flat"``, ``"round"``, ``"square"``.
            *None* = flat.
        """
        sp_elem = self._resolve_shape_element(shape_path)
        sp_pr = self._get_or_create_sp_pr(sp_elem)

        # Remove existing line
        old_ln = sp_pr.find(qn("a:ln"))
        if old_ln is not None:
            sp_pr.remove(old_ln)

        ln = _mk("a:ln", w=str(int(round(width * _EMU_PER_PT))))

        # Compound line style
        if style is not None:
            style_key = style.lower().strip()
            compound = _LINE_STYLE_MAP_LOWER.get(style_key)
            if compound is None:
                available = ", ".join(sorted(_LINE_STYLE_MAP.keys()))
                raise ValueError(
                    f"Unknown line style: {style!r}. "
                    f"Available: {available}"
                )
            ln.set("cmpd", compound)

        # Solid fill for line colour
        sf = _mk("a:solidFill")
        sf.append(_hex_color_to_srgb(color))
        ln.append(sf)

        # Dash
        if dash is not None:
            dash_key = dash.lower().strip()
            dash_val = _DASH_MAP_LOWER.get(dash_key)
            if dash_val is None:
                available = ", ".join(sorted(_DASH_MAP.keys()))
                raise ValueError(
                    f"Unknown dash style: {dash!r}. "
                    f"Available: {available}"
                )
            prst_dash = _mk("a:prstDash", val=dash_val)
            ln.append(prst_dash)

        # Line cap (headEnd/tailEnd)
        if cap is not None:
            cap_key = cap.lower().strip()
            _CAP_MAP = {
                "flat": "flat",
                "round": "rnd",
                "square": "sq",
            }
            cap_val = _CAP_MAP.get(cap_key, "flat")
            # Use headEnd with type for cap
            ln.append(_mk("a:headEnd", type="none"))
            ln.append(_mk("a:tailEnd", type="none"))
            ln.append(_mk("a:round"))  # Round join
        else:
            # Default: flat cap with round join
            ln.append(_mk("a:round"))

        sp_pr.append(ln)

    # ------------------------------------------------------------------
    # Public API: Query fill
    # ------------------------------------------------------------------

    def get_shape_fill(self, slide_path: str, shape_path: str) -> dict:
        """Get the current fill settings of a shape.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        shape_path :
            Path like ``/slide[1]/shape[2]``.

        Returns
        -------
        dict
            Contains ``fill_type`` (``"solid"``, ``"gradient"``,
            ``"pattern"``, ``"noFill"``, ``"blipFill"``, or *None*)
            and type-specific details.
        """
        sp_elem = self._resolve_shape_element(shape_path)
        sp_pr = sp_elem.find(qn("p:spPr"))
        if sp_pr is None:
            sp_pr = sp_elem.find(qn("p:grpSpPr"))
        if sp_pr is None:
            return {"fill_type": None}

        # Check each fill type in order
        if sp_pr.find(qn("a:noFill")) is not None:
            return {"fill_type": "noFill"}

        solid = sp_pr.find(qn("a:solidFill"))
        if solid is not None:
            return self._parse_solid_fill(solid)

        grad = sp_pr.find(qn("a:gradFill"))
        if grad is not None:
            return self._parse_gradient_fill(grad)

        patt = sp_pr.find(qn("a:pattFill"))
        if patt is not None:
            return self._parse_pattern_fill(patt)

        blip = sp_pr.find(qn("a:blipFill"))
        if blip is not None:
            return {"fill_type": "blipFill"}

        return {"fill_type": None}

    def get_line_fill(self, slide_path: str, shape_path: str) -> dict:
        """Get the current line (stroke) settings of a shape.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        shape_path :
            Path like ``/slide[1]/shape[2]``.

        Returns
        -------
        dict
            Contains ``color``, ``width_pt``, ``dash``, ``style``,
            or *None* values if not set.
        """
        sp_elem = self._resolve_shape_element(shape_path)
        sp_pr = sp_elem.find(qn("p:spPr"))
        if sp_pr is None:
            sp_pr = sp_elem.find(qn("p:grpSpPr"))
        if sp_pr is None:
            return {"color": None, "width_pt": None, "dash": None, "style": None}

        ln = sp_pr.find(qn("a:ln"))
        if ln is None:
            return {"color": None, "width_pt": None, "dash": None, "style": None}

        info: dict[str, Any] = {
            "color": None,
            "width_pt": None,
            "dash": None,
            "style": None,
        }

        # Width
        w = ln.get("w")
        if w:
            info["width_pt"] = int(w) / _EMU_PER_PT

        # Compound style
        cmpd = ln.get("cmpd")
        if cmpd:
            reverse_style = {v: k for k, v in _LINE_STYLE_MAP.items()}
            info["style"] = reverse_style.get(cmpd, cmpd)

        # Colour
        sf = ln.find(qn("a:solidFill"))
        if sf is not None:
            srgb = sf.find(qn("a:srgbClr"))
            if srgb is not None:
                info["color"] = srgb.get("val", "")

        # Dash
        prst_dash = ln.find(qn("a:prstDash"))
        if prst_dash is not None:
            dash_val = prst_dash.get("val", "")
            reverse_dash = {v: k for k, v in _DASH_MAP.items()}
            info["dash"] = reverse_dash.get(dash_val, dash_val)

        return info

    # ------------------------------------------------------------------
    # Fill parsers
    # ------------------------------------------------------------------

    def _parse_solid_fill(self, solid: etree._Element) -> dict:
        info: dict[str, Any] = {"fill_type": "solid"}
        srgb = solid.find(qn("a:srgbClr"))
        if srgb is not None:
            info["color"] = srgb.get("val", "")
            alpha = srgb.find(qn("a:alpha"))
            if alpha is not None:
                info["alpha"] = int(alpha.get("val", "100000")) / 100000.0
            else:
                info["alpha"] = 1.0
        return info

    def _parse_gradient_fill(self, grad: etree._Element) -> dict:
        info: dict[str, Any] = {"fill_type": "gradient", "stops": []}

        # Stops
        gs_lst = grad.find(qn("a:gsLst"))
        if gs_lst is not None:
            for gs in gs_lst.findall(qn("a:gs")):
                stop: dict[str, Any] = {
                    "position": int(gs.get("pos", "0")) / 100000.0,
                    "color": "000000",
                }
                srgb = gs.find(qn("a:srgbClr"))
                if srgb is not None:
                    stop["color"] = srgb.get("val", "")
                info["stops"].append(stop)

        # Linear vs path
        lin = grad.find(qn("a:lin"))
        if lin is not None:
            ang = int(lin.get("ang", "0"))
            info["angle"] = (90 - ang / 60000.0) % 360
            info["linear"] = True
        else:
            info["linear"] = False

        return info

    def _parse_pattern_fill(self, patt: etree._Element) -> dict:
        info: dict[str, Any] = {"fill_type": "pattern"}
        prst = patt.get("prst", "")
        info["pattern"] = prst

        fg_clr = patt.find(qn("a:fgClr"))
        if fg_clr is not None:
            srgb = fg_clr.find(qn("a:srgbClr"))
            if srgb is not None:
                info["fg_color"] = srgb.get("val", "")

        bg_clr = patt.find(qn("a:bgClr"))
        if bg_clr is not None:
            srgb = bg_clr.find(qn("a:srgbClr"))
            if srgb is not None:
                info["bg_color"] = srgb.get("val", "")

        return info
