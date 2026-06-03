"""
ConnectorHelper - Connector operations between shapes for PowerPoint.

Provides methods to add, list, remove, and reroute connectors between
shapes by manipulating OOXML ``p:cxnSp`` elements via lxml.

Connectors are special shapes that visually link two other shapes.
They can be straight, elbow (angled), or curved.
"""

from __future__ import annotations

import re
from typing import Any, Optional

from lxml import etree
from pptx.enum.shapes import MSO_CONNECTOR_TYPE
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt


# ---------------------------------------------------------------------------
# Constants and mappings
# ---------------------------------------------------------------------------

CONNECTOR_TYPES: dict[str, MSO_CONNECTOR_TYPE] = {
    "straight": MSO_CONNECTOR_TYPE.STRAIGHT,
    "elbow":    MSO_CONNECTOR_TYPE.ELBOW,
    "curved":   MSO_CONNECTOR_TYPE.CURVE,
}

# OOXML connector type integer values (for prstGeom)
_CONNECTOR_PRESETS: dict[str, str] = {
    "straight": "line",
    "elbow":     "bentConnector3",  # Elbow uses bentConnector
    "curved":    "curvedConnector3",
}

# Arrow types for OOXML a:tailEnd / a:headEnd
_ARROW_TYPES: dict[str, str] = {
    "none":      "",
    "triangle":  "triangle",
    "openArrow": "arrow",
    "stealth":   "stealth",
    "diamond":   "diamond",
    "oval":      "oval",
}


# ---------------------------------------------------------------------------
# Internal helpers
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


def _hex_color_el(hex_color: str) -> etree._Element:
    """Create an ``a:srgbClr`` element from a hex colour string."""
    s = hex_color.strip().lstrip("#").upper()
    return _mk("a:srgbClr", val=s)


def _dash_style_el(dash_style: str | None) -> etree._Element | None:
    """Create an ``a:prstDash`` element for line dash patterns."""
    if dash_style is None:
        return None

    _DASH_MAP: dict[str, str] = {
        "solid":     "solid",
        "dash":      "dash",
        "dashDot":   "dashDot",
        "dot":       "dot",
        "lgDash":    "lgDash",
        "lgDashDot": "lgDashDot",
        "lgDashDotDot": "lgDashDotDot",
        "sysDash":   "sysDash",
        "sysDot":    "sysDot",
    }

    val = _DASH_MAP.get(dash_style)
    if val is None:
        return None
    return _mk("a:prstDash", val=val)


# ---------------------------------------------------------------------------
# ConnectorHelper
# ---------------------------------------------------------------------------

class ConnectorHelper:
    """Connector operations between shapes.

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
        self._next_connector_id = 100  # Start IDs above typical shape IDs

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

    def _resolve_shape_id(self, slide, identifier: str | int) -> int:
        """Resolve a shape identifier to its XML spid.

        Parameters
        ----------
        identifier :
            Either a shape path string (``/slide[N]/shape[M]``) or
            a shape ID (int).
        """
        if isinstance(identifier, int):
            return identifier

        # Parse path - extract slide and shape indices
        m = re.match(
            r"^/slide\[(\d+)\]/(?:shape|table|chart|picture|group|connector)"
            r"\[(\d+)\]$",
            str(identifier).strip(),
        )
        if not m:
            raise ValueError(
                f"Invalid shape identifier: {identifier!r}. "
                "Expected shape path or integer ID."
            )

        slide_idx = int(m.group(1)) - 1
        shape_idx = int(m.group(2)) - 1
        shapes = list(slide.shapes)
        if shape_idx < 0 or shape_idx >= len(shapes):
            raise IndexError(
                f"Shape {shape_idx + 1} out of range "
                f"(1-{len(shapes)})"
            )

        sp_elem = shapes[shape_idx]._element
        nv_sp_pr = sp_elem.find(qn("p:nvSpPr"))
        if nv_sp_pr is None:
            raise ValueError(
                f"Shape at index {shape_idx + 1} has no nvSpPr element"
            )
        c_nv_pr = nv_sp_pr.find(qn("p:cNvPr"))
        if c_nv_pr is None:
            raise ValueError(
                f"Shape at index {shape_idx + 1} has no cNvPr element"
            )
        spid = c_nv_pr.get("id")
        if spid is None:
            raise ValueError(
                f"Shape at index {shape_idx + 1} has no id attribute"
            )
        return int(spid)

    def _get_unique_id(self) -> int:
        """Get a unique connector ID, auto-incrementing."""
        conn_id = self._next_connector_id
        self._next_connector_id += 1
        return conn_id

    # ------------------------------------------------------------------
    # Add connector
    # ------------------------------------------------------------------

    def add_connector(
        self,
        slide_path: str,
        begin_shape: str | int,
        end_shape: str | int,
        connector_type: str = "straight",
        begin_x: float = 0,
        begin_y: float = 0,
        end_x: float = 0,
        end_y: float = 0,
        line_color: str | None = None,
        line_width: float = 1.0,
        line_dash: str | None = None,
        begin_arrow: str | None = None,
        end_arrow: str | None = None,
    ) -> str:
        """Add a connector between two shapes.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        begin_shape :
            Starting shape (path or integer ID).
        end_shape :
            Ending shape (path or integer ID).
        connector_type :
            ``"straight"``, ``"elbow"``, or ``"curved"``.
        begin_x / begin_y :
            Start point offset in EMU (0 = shape center connection).
        end_x / end_y :
            End point offset in EMU.
        line_color :
            Hex colour string (e.g. ``"4472C4"``). *None* = default.
        line_width :
            Line width in points.
        line_dash :
            Dash style: ``"solid"``, ``"dash"``, ``"dot"``,
            ``"dashDot"``, ``"lgDash"``, etc.
        begin_arrow :
            Arrow style at start: ``"triangle"``, ``"openArrow"``,
            ``"stealth"``, ``"diamond"``, ``"oval"``, or *None*.
        end_arrow :
            Arrow style at end.

        Returns
        -------
        str
            Connector path, e.g. ``/slide[1]/connector[N]``.
        """
        slide = self._resolve_slide(slide_path)

        if connector_type not in _CONNECTOR_PRESETS:
            available = ", ".join(sorted(_CONNECTOR_PRESETS.keys()))
            raise ValueError(
                f"Unknown connector type: {connector_type!r}. "
                f"Available: {available}"
            )

        # Resolve shape IDs
        begin_spid = self._resolve_shape_id(slide, begin_shape)
        end_spid = self._resolve_shape_id(slide, end_shape)

        # Generate unique IDs
        conn_id = self._get_unique_id()
        nv_id = self._get_unique_id()

        # Build the connector XML element (p:cxnSp)
        cxn_sp = _mk("p:cxnSp")

        # nvSpPr (non-visual properties)
        nv_sp_pr = _mk("p:nvSpPr")
        c_nv_pr = _mk("p:cNvPr", id=str(conn_id))
        c_nv_pr.set("name", f"Connector {conn_id}")
        nv_sp_pr.append(c_nv_pr)

        c_nv_cxn_sp_pr = _mk("p:cNvCxnSpPr")
        # Start and end connections
        st_cxn = _mk("a:stCxn", id=str(begin_spid))
        if begin_x != 0 or begin_y != 0:
            st_cxn.set("px", str(int(begin_x)))
            st_cxn.set("py", str(int(begin_y)))
        c_nv_cxn_sp_pr.append(st_cxn)

        end_cxn = _mk("a:endCxn", id=str(end_spid))
        if end_x != 0 or end_y != 0:
            end_cxn.set("px", str(int(end_x)))
            end_cxn.set("py", str(int(end_y)))
        c_nv_cxn_sp_pr.append(end_cxn)

        nv_sp_pr.append(c_nv_cxn_sp_pr)

        # nvPr (optional, add empty for completeness)
        nv_pr = _mk("p:nvPr")
        nv_sp_pr.append(nv_pr)

        # cxnSpPr (visual properties)
        sp_pr = _mk("p:spPr")

        # xfrm (transform) - position and size
        xfrm = _mk("a:xfrm")
        xfrm.append(_mk("a:off", x="0", y="0"))
        xfrm.append(_mk("a:ext", cx="0", cy="0"))
        sp_pr.append(xfrm)

        # prstGeom (preset geometry)
        prst_geom = _mk("a:prstGeom", prst=_CONNECTOR_PRESETS[connector_type])
        prst_geom.append(_mk("a:avLst"))
        sp_pr.append(prst_geom)

        # No fill for connectors
        no_fill = _mk("a:noFill")
        sp_pr.append(no_fill)

        # Line (stroke)
        ln = _mk("a:ln", w=str(int(Pt(line_width))))

        if line_color:
            sf = _mk("a:solidFill")
            sf.append(_hex_color_el(line_color))
            ln.append(sf)
        else:
            # Default: use scheme colour
            sf = _mk("a:solidFill")
            sf.append(_mk("a:schemeClr", val="tx1"))
            ln.append(sf)

        # Dash
        dash_el = _dash_style_el(line_dash)
        if dash_el is not None:
            ln.append(dash_el)

        # Round line cap and join
        ln.append(_mk("a:round"))
        ln.append(_mk("a:bevel"))

        # Head/tail end arrows
        if end_arrow and end_arrow in _ARROW_TYPES:
            arrow_type = _ARROW_TYPES[end_arrow]
            head_end = _mk("a:headEnd", type=arrow_type, w="med", len="med")
            ln.append(head_end)

        if begin_arrow and begin_arrow in _ARROW_TYPES:
            arrow_type = _ARROW_TYPES[begin_arrow]
            tail_end = _mk("a:tailEnd", type=arrow_type, w="med", len="med")
            ln.append(tail_end)

        sp_pr.append(ln)

        # Assemble connector element
        cxn_sp.append(nv_sp_pr)
        cxn_sp.append(sp_pr)

        # Add to slide's shape tree
        sld = slide._element
        c_sld = sld.find(qn("p:cSld"))
        if c_sld is None:
            raise RuntimeError(
                "Slide has no cSld element – cannot add connector"
            )
        sp_tree = c_sld.find(qn("p:spTree"))
        if sp_tree is None:
            raise RuntimeError(
                "Slide has no spTree element – cannot add connector"
            )

        sp_tree.append(cxn_sp)

        # Count connectors to generate path
        connector_count = self._count_connectors(slide)
        return f"/slide[{self._slide_index(slide)}]/connector[{connector_count}]"

    # ------------------------------------------------------------------
    # List connectors
    # ------------------------------------------------------------------

    def list_connectors(self, slide_path: str) -> list[dict]:
        """List all connectors on a slide.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.

        Returns
        -------
        list[dict]
            Each dict contains ``index``, ``id``, ``name``,
            ``connector_type``, ``begin_shape_id``,
            ``end_shape_id``, ``begin_x``, ``begin_y``,
            ``end_x``, ``end_y``, ``line_color``, ``line_width``,
            ``has_begin_arrow``, and ``has_end_arrow``.
        """
        slide = self._resolve_slide(slide_path)
        sld = slide._element
        c_sld = sld.find(qn("p:cSld"))
        if c_sld is None:
            return []

        sp_tree = c_sld.find(qn("p:spTree"))
        if sp_tree is None:
            return []

        results: list[dict] = []
        for cxn_sp in sp_tree.findall(qn("p:cxnSp")):
            info = self._parse_connector(cxn_sp)
            if info:
                results.append(info)

        return results

    def _parse_connector(self, cxn_sp: etree._Element) -> dict | None:
        """Parse a ``p:cxnSp`` element into a dict."""
        # Get ID and name
        nv_sp_pr = cxn_sp.find(qn("p:nvSpPr"))
        if nv_sp_pr is None:
            return None

        c_nv_pr = nv_sp_pr.find(qn("p:cNvPr"))
        conn_id = c_nv_pr.get("id", "?") if c_nv_pr is not None else "?"
        conn_name = c_nv_pr.get("name", "?") if c_nv_pr is not None else "?"

        info: dict[str, Any] = {
            "id": conn_id,
            "name": conn_name,
        }

        # Connection info
        c_nv_cxn_sp_pr = nv_sp_pr.find(qn("p:cNvCxnSpPr"))
        if c_nv_cxn_sp_pr is not None:
            st_cxn = c_nv_cxn_sp_pr.find(qn("a:stCxn"))
            if st_cxn is not None:
                info["begin_shape_id"] = st_cxn.get("id", "")
                info["begin_x"] = int(st_cxn.get("px", "0"))
                info["begin_y"] = int(st_cxn.get("py", "0"))

            end_cxn = c_nv_cxn_sp_pr.find(qn("a:endCxn"))
            if end_cxn is not None:
                info["end_shape_id"] = end_cxn.get("id", "")
                info["end_x"] = int(end_cxn.get("px", "0"))
                info["end_y"] = int(end_cxn.get("py", "0"))

        # Geometry type
        sp_pr = cxn_sp.find(qn("p:spPr"))
        if sp_pr is not None:
            prst_geom = sp_pr.find(qn("a:prstGeom"))
            if prst_geom is not None:
                prst = prst_geom.get("prst", "")
                info["connector_type"] = prst
                # Map preset name to friendly name
                reverse_presets = {
                    v: k for k, v in _CONNECTOR_PRESETS.items()
                }
                info["type"] = reverse_presets.get(prst, prst)

            # Line properties
            ln = sp_pr.find(qn("a:ln"))
            if ln is not None:
                info["line_width_pt"] = int(ln.get("w", "12700")) / 12700.0

                sf = ln.find(qn("a:solidFill"))
                if sf is not None:
                    srgb = sf.find(qn("a:srgbClr"))
                    if srgb is not None:
                        info["line_color"] = srgb.get("val", "")

                # Arrows
                head_end = ln.find(qn("a:headEnd"))
                if head_end is not None:
                    info["has_end_arrow"] = True
                    info["end_arrow_type"] = head_end.get("type", "")

                tail_end = ln.find(qn("a:tailEnd"))
                if tail_end is not None:
                    info["has_begin_arrow"] = True
                    info["begin_arrow_type"] = tail_end.get("type", "")

        return info

    # ------------------------------------------------------------------
    # Remove connector
    # ------------------------------------------------------------------

    def remove_connector(
        self,
        slide_path: str,
        index: int,
    ) -> None:
        """Remove a connector from a slide.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        index :
            1-based connector index on the slide.
        """
        slide = self._resolve_slide(slide_path)
        sld = slide._element
        c_sld = sld.find(qn("p:cSld"))
        if c_sld is None:
            raise IndexError(f"No connectors found on slide")

        sp_tree = c_sld.find(qn("p:spTree"))
        if sp_tree is None:
            raise IndexError(f"No connectors found on slide")

        connectors = list(sp_tree.findall(qn("p:cxnSp")))
        if index < 1 or index > len(connectors):
            raise IndexError(
                f"Connector index {index} out of range "
                f"(1-{len(connectors)})"
            )

        sp_tree.remove(connectors[index - 1])

    # ------------------------------------------------------------------
    # Reroute connector
    # ------------------------------------------------------------------

    def reroute_connector(
        self,
        slide_path: str,
        index: int,
    ) -> None:
        """Auto-reroute a connector.

        Note: Full auto-rerouting is performed by PowerPoint at render
        time.  This method recalculates the connector's position and
        resets the connection offsets, signalling PowerPoint to
        recompute the optimal path.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        index :
            1-based connector index on the slide.
        """
        slide = self._resolve_slide(slide_path)
        sld = slide._element
        c_sld = sld.find(qn("p:cSld"))
        if c_sld is None:
            raise IndexError(f"No connectors found on slide")

        sp_tree = c_sld.find(qn("p:spTree"))
        if sp_tree is None:
            raise IndexError(f"No connectors found on slide")

        connectors = list(sp_tree.findall(qn("p:cxnSp")))
        if index < 1 or index > len(connectors):
            raise IndexError(
                f"Connector index {index} out of range "
                f"(1-{len(connectors)})"
            )

        cxn_sp = connectors[index - 1]

        # Reset the xfrm to let PowerPoint recalculate
        sp_pr = cxn_sp.find(qn("p:spPr"))
        if sp_pr is not None:
            xfrm = sp_pr.find(qn("a:xfrm"))
            if xfrm is not None:
                xfrm.set("rot", "0")
                xfrm.set("flipH", "0")
                xfrm.set("flipV", "0")

        # Reset connection offsets to trigger auto-routing
        nv_sp_pr = cxn_sp.find(qn("p:nvSpPr"))
        if nv_sp_pr is not None:
            c_nv_cxn_sp_pr = nv_sp_pr.find(qn("p:cNvCxnSpPr"))
            if c_nv_cxn_sp_pr is not None:
                # Reset offsets
                for cxn in c_nv_cxn_sp_pr.findall(qn("a:stCxn")):
                    self._reset_cxn_offsets(cxn)
                for cxn in c_nv_cxn_sp_pr.findall(qn("a:endCxn")):
                    self._reset_cxn_offsets(cxn)

    # ------------------------------------------------------------------
    # Internal utilities
    # ------------------------------------------------------------------

    def _reset_cxn_offsets(self, cxn_el: etree._Element) -> None:
        """Reset px/py offsets on a connection element."""
        for attr in ("px", "py"):
            if attr in cxn_el.attrib:
                del cxn_el.attrib[attr]

    def _count_connectors(self, slide) -> int:
        """Count the number of connectors on a slide."""
        sld = slide._element
        c_sld = sld.find(qn("p:cSld"))
        if c_sld is None:
            return 0
        sp_tree = c_sld.find(qn("p:spTree"))
        if sp_tree is None:
            return 0
        return len(sp_tree.findall(qn("p:cxnSp")))
