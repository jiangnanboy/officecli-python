"""
PptxHyperlinkHelper - Hyperlink operations for PowerPoint.

Provides methods to add, remove, query, and manage hyperlinks on slides
by manipulating OOXML ``a:hlinkClick`` and ``a:action`` elements via lxml.

Supports:
    - External URL hyperlinks (with tooltip and target frame)
    - Internal slide-to-slide links
    - Internal section links

Hyperlinks are attached to shapes through their ``p:nvPr`` element and
backed by OPC relationships (for external URLs) or inline action
references (for internal navigation).
"""

from __future__ import annotations

import re
from datetime import datetime
from typing import Any, Optional

from lxml import etree
from pptx.oxml.ns import qn


# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------

_HYPERLINK_REL_TYPE = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
    "hyperlink"
)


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


# ---------------------------------------------------------------------------
# PptxHyperlinkHelper
# ---------------------------------------------------------------------------

class PptxHyperlinkHelper:
    """Hyperlink operations for PowerPoint slides.

    Parameters
    ----------
    prs :
        A ``python-pptx`` :class:`~pptx.presentation.Presentation`.
    file_path :
        Path to the ``.pptx`` file (kept for reference; not used
        directly in XML manipulation).
    """

    def __init__(self, prs, file_path: str) -> None:
        self._prs = prs
        self._file_path = file_path
        self._slides = list(prs.slides)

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
            r"^/slide\[(\d+)\]/(?:shape|table|chart|picture|group|"
            r"connector)\[(\d+)\]$",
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

    def _slide_index(self, slide) -> int:
        """Return the 1-based index of *slide*."""
        for i, s in enumerate(self._slides):
            if s is slide:
                return i + 1
        return len(self._slides)

    # ------------------------------------------------------------------
    # Shape nvPr helpers
    # ------------------------------------------------------------------

    @staticmethod
    def _get_or_create_nvPr(sp_elem: etree._Element) -> etree._Element:
        """Get or create the ``p:nvPr`` element on a shape."""
        nv_sp_pr = sp_elem.find(qn("p:nvSpPr"))
        if nv_sp_pr is None:
            nv_sp_pr = _mk("p:nvSpPr")
            # Insert as first child if possible, otherwise append
            sp_elem.insert(0, nv_sp_pr)

        nv_pr = nv_sp_pr.find(qn("p:nvPr"))
        if nv_pr is None:
            nv_pr = _mk("p:nvPr")
            nv_sp_pr.append(nv_pr)
        return nv_pr

    # ------------------------------------------------------------------
    # add_hyperlink
    # ------------------------------------------------------------------

    def add_hyperlink(
        self,
        slide_path: str,
        shape_or_text_path: str,
        url: str,
        tooltip: str | None = None,
        target_frame: str | None = None,
    ) -> str:
        """Add an external URL hyperlink to a shape.

        Creates an OPC relationship of type *HYPERLINK* from the slide
        part to the target URL, then injects an ``a:hlinkClick`` element
        into the shape's non-visual properties.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        shape_or_text_path :
            Path like ``/slide[1]/shape[2]``.
        url :
            The target URL (e.g. ``"https://example.com"``).
        tooltip :
            Optional tooltip text shown on hover.
        target_frame :
            Optional target frame (e.g. ``"_blank"``).

        Returns
        -------
        str
            Link path like ``/slide[1]/hyperlink/rId2``.
        """
        slide = self._resolve_slide(slide_path)
        sp_elem = self._resolve_shape_element(shape_or_text_path)

        # Create OPC hyperlink relationship
        rel = slide.part.relate_to(url, _HYPERLINK_REL_TYPE, is_external=True)
        r_id = rel if isinstance(rel, str) else rel.rId

        # Get or create nvPr on the shape
        nv_pr = self._get_or_create_nvPr(sp_elem)

        # Remove any existing hlinkClick on the shape
        for old in list(nv_pr.findall(qn("a:hlinkClick"))):
            nv_pr.remove(old)

        # Build a:hlinkClick element
        hlink = _mk("a:hlinkClick", **{qn("r:id"): r_id})
        if tooltip:
            hlink.set("tooltip", tooltip)
        if target_frame:
            hlink.set("tgtFrame", target_frame)
        nv_pr.append(hlink)

        # Also add to text runs if the shape has a txBody, so text
        # renders with link styling (underline + blue).
        self._style_text_as_link(sp_elem, r_id, url)

        return f"/slide[{self._slide_index(slide)}]/hyperlink/{r_id}"

    # ------------------------------------------------------------------
    # add_slide_link
    # ------------------------------------------------------------------

    def add_slide_link(
        self,
        slide_path: str,
        shape_path: str,
        target_slide_index: int,
        tooltip: str | None = None,
    ) -> str:
        """Add an internal slide-to-slide link.

        Uses an ``a:action`` element with
        ``ppaction://hlinksldjump`` so PowerPoint navigates to the
        target slide on click.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        shape_path :
            Path like ``/slide[1]/shape[2]``.
        target_slide_index :
            1-based index of the destination slide.
        tooltip :
            Optional tooltip text.

        Returns
        -------
        str
            Link path like ``/slide[1]/slideLink/3``.
        """
        slide = self._resolve_slide(slide_path)
        sp_elem = self._resolve_shape_element(shape_path)

        nv_pr = self._get_or_create_nvPr(sp_elem)

        # Remove existing action / hlinkClick
        for old in list(nv_pr.findall(qn("a:action"))):
            nv_pr.remove(old)
        for old in list(nv_pr.findall(qn("a:hlinkClick"))):
            nv_pr.remove(old)

        # Build a:action for slide jump
        action = _mk("a:action", action="ppaction://hlinksldjump")
        sld_tgt = _mk("a:sldTgt", idx=str(target_slide_index))
        action.append(sld_tgt)
        if tooltip:
            action.set("tooltip", tooltip)
        nv_pr.append(action)

        return (
            f"/slide[{self._slide_index(slide)}]/slideLink/"
            f"{target_slide_index}"
        )

    # ------------------------------------------------------------------
    # add_section_link
    # ------------------------------------------------------------------

    def add_section_link(
        self,
        slide_path: str,
        shape_path: str,
        target_section_index: int,
        tooltip: str | None = None,
    ) -> str:
        """Add an internal section navigation link.

        Uses an ``a:action`` element with a ``a:custShowTgt`` child
        pointing to the section index.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        shape_path :
            Path like ``/slide[1]/shape[2]``.
        target_section_index :
            0-based index of the destination section.
        tooltip :
            Optional tooltip text.

        Returns
        -------
        str
            Link path like ``/slide[1]/sectionLink/0``.
        """
        slide = self._resolve_slide(slide_path)
        sp_elem = self._resolve_shape_element(shape_path)

        nv_pr = self._get_or_create_nvPr(sp_elem)

        # Remove existing action
        for old in list(nv_pr.findall(qn("a:action"))):
            nv_pr.remove(old)

        # Build a:action for section jump
        action = _mk("a:action", action="ppaction://hlinksection")
        cust_tgt = _mk("a:custShowTgt", idx=str(target_section_index))
        action.append(cust_tgt)
        if tooltip:
            action.set("tooltip", tooltip)
        nv_pr.append(action)

        return (
            f"/slide[{self._slide_index(slide)}]/sectionLink/"
            f"{target_section_index}"
        )

    # ------------------------------------------------------------------
    # remove_hyperlink
    # ------------------------------------------------------------------

    def remove_hyperlink(self, slide_path: str, path: str) -> None:
        """Remove a hyperlink from a slide.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        path :
            Link path returned by ``add_hyperlink``, ``add_slide_link``,
            or ``add_section_link`` (e.g.
            ``/slide[1]/hyperlink/rId2`` or
            ``/slide[1]/slideLink/3``).
        """
        slide = self._resolve_slide(slide_path)
        sld = slide._element
        c_sld = sld.find(qn("p:cSld"))
        if c_sld is None:
            return
        sp_tree = c_sld.find(qn("p:spTree"))
        if sp_tree is None:
            return

        # Parse the path to determine what to remove
        r_id_match = re.search(r"hyperlink/(rId\d+)", path)
        target_match = re.search(
            r"(?:slideLink|sectionLink)/(\d+)", path
        )

        for sp in sp_tree.findall(qn("p:sp")):
            nv_sp_pr = sp.find(qn("p:nvSpPr"))
            if nv_sp_pr is None:
                continue
            nv_pr = nv_sp_pr.find(qn("p:nvPr"))
            if nv_pr is None:
                continue

            if r_id_match:
                r_id = r_id_match.group(1)
                for hlink in list(nv_pr.findall(qn("a:hlinkClick"))):
                    if hlink.get(qn("r:id")) == r_id:
                        nv_pr.remove(hlink)
                # Also clean from text runs
                self._remove_hlink_from_text(sp, r_id)

            elif target_match:
                tgt_idx = target_match.group(1)
                is_slide = "slideLink" in path
                for action in list(nv_pr.findall(qn("a:action"))):
                    if is_slide:
                        sld_tgt = action.find(qn("a:sldTgt"))
                        if (sld_tgt is not None
                                and sld_tgt.get("idx") == tgt_idx):
                            nv_pr.remove(action)
                    else:
                        cust_tgt = action.find(qn("a:custShowTgt"))
                        if (cust_tgt is not None
                                and cust_tgt.get("idx") == tgt_idx):
                            nv_pr.remove(action)

    # ------------------------------------------------------------------
    # list_hyperlinks
    # ------------------------------------------------------------------

    def list_hyperlinks(self, slide_path: str) -> list[dict]:
        """List all hyperlinks on a slide.

        Scans every shape's ``p:nvPr`` for ``a:hlinkClick`` and
        ``a:action`` elements, and every text run for inline
        ``a:hlinkClick`` elements.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.

        Returns
        -------
        list[dict]
            Each dict contains ``shape_id``, ``shape_name``, ``type``,
            and type-specific fields (``url``, ``r_id``, ``tooltip``,
            ``target_frame`` for external links; ``target_slide_index``
            for slide links; ``target_section_index`` for section links).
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
        for sp in sp_tree.findall(qn("p:sp")):
            self._scan_shape_links(sp, slide, results)
        # Also scan graphicFrame elements
        for gf in sp_tree.findall(qn("p:graphicFrame")):
            self._scan_graphic_frame_links(gf, slide, results)

        return results

    def get_hyperlink(self, slide_path: str, path: str) -> dict:
        """Get a specific hyperlink from a slide.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        path :
            Link path returned by an add method.

        Returns
        -------
        dict
            Hyperlink metadata.

        Raises
        ------
        KeyError
            If the hyperlink is not found.
        """
        all_links = self.list_hyperlinks(slide_path)
        r_id_match = re.search(r"hyperlink/(rId\d+)", path)
        target_match = re.search(
            r"(?:slideLink|sectionLink)/(\d+)", path
        )

        for link in all_links:
            if r_id_match and link.get("r_id") == r_id_match.group(1):
                return link
            if target_match:
                if "slideLink" in path:
                    if str(link.get("target_slide_index", "")) == target_match.group(1):
                        return link
                elif "sectionLink" in path:
                    if str(link.get("target_section_index", "")) == target_match.group(1):
                        return link

        raise KeyError(f"Hyperlink not found: {path}")

    # ------------------------------------------------------------------
    # Internal scanning helpers
    # ------------------------------------------------------------------

    def _scan_shape_links(
        self, sp: etree._Element, slide, results: list[dict],
    ) -> None:
        """Extract hyperlink info from a single ``p:sp`` element."""
        nv_sp_pr = sp.find(qn("p:nvSpPr"))
        sp_name = "?"
        sp_id = "?"
        if nv_sp_pr is not None:
            c_nv_pr = nv_sp_pr.find(qn("p:cNvPr"))
            if c_nv_pr is not None:
                sp_name = c_nv_pr.get("name", "?")
                sp_id = c_nv_pr.get("id", "?")

        nv_pr = None
        if nv_sp_pr is not None:
            nv_pr = nv_sp_pr.find(qn("p:nvPr"))

        if nv_pr is not None:
            # External hyperlinks
            for hlink in nv_pr.findall(qn("a:hlinkClick")):
                r_id = hlink.get(qn("r:id"), "")
                url = self._resolve_rel_url(slide, r_id)
                results.append({
                    "shape_id": sp_id,
                    "shape_name": sp_name,
                    "type": "hyperlink",
                    "r_id": r_id,
                    "url": url,
                    "tooltip": hlink.get("tooltip", ""),
                    "target_frame": hlink.get("tgtFrame", ""),
                })

            # Internal slide / section links
            for action in nv_pr.findall(qn("a:action")):
                act = action.get("action", "")
                if "hlinksldjump" in act:
                    sld_tgt = action.find(qn("a:sldTgt"))
                    idx = (sld_tgt.get("idx", "0")
                           if sld_tgt is not None else "0")
                    results.append({
                        "shape_id": sp_id,
                        "shape_name": sp_name,
                        "type": "slide_link",
                        "target_slide_index": int(idx),
                        "tooltip": action.get("tooltip", ""),
                    })
                elif "hlinksection" in act:
                    cust_tgt = action.find(qn("a:custShowTgt"))
                    idx = (cust_tgt.get("idx", "0")
                           if cust_tgt is not None else "0")
                    results.append({
                        "shape_id": sp_id,
                        "shape_name": sp_name,
                        "type": "section_link",
                        "target_section_index": int(idx),
                        "tooltip": action.get("tooltip", ""),
                    })

        # Scan text runs for inline a:hlinkClick
        tx_body = sp.find(qn("p:txBody"))
        if tx_body is not None:
            for rpr in tx_body.iter(qn("a:rPr")):
                for hlink in rpr.findall(qn("a:hlinkClick")):
                    r_id = hlink.get(qn("r:id"), "")
                    url = self._resolve_rel_url(slide, r_id)
                    results.append({
                        "shape_id": sp_id,
                        "shape_name": sp_name,
                        "type": "text_hyperlink",
                        "r_id": r_id,
                        "url": url,
                        "tooltip": hlink.get("tooltip", ""),
                        "target_frame": hlink.get("tgtFrame", ""),
                    })

    def _scan_graphic_frame_links(
        self, gf: etree._Element, slide, results: list[dict],
    ) -> None:
        """Extract hyperlink info from a ``p:graphicFrame`` element."""
        nv_gf_pr = gf.find(qn("p:nvGraphicFramePr"))
        if nv_gf_pr is None:
            return
        nv_pr = nv_gf_pr.find(qn("p:nvPr"))
        if nv_pr is None:
            return

        c_nv_pr = nv_gf_pr.find(qn("p:cNvPr"))
        sp_id = c_nv_pr.get("id", "?") if c_nv_pr is not None else "?"
        sp_name = (c_nv_pr.get("name", "?")
                   if c_nv_pr is not None else "?")

        for hlink in nv_pr.findall(qn("a:hlinkClick")):
            r_id = hlink.get(qn("r:id"), "")
            url = self._resolve_rel_url(slide, r_id)
            results.append({
                "shape_id": sp_id,
                "shape_name": sp_name,
                "type": "hyperlink",
                "r_id": r_id,
                "url": url,
                "tooltip": hlink.get("tooltip", ""),
                "target_frame": hlink.get("tgtFrame", ""),
            })

    @staticmethod
    def _resolve_rel_url(slide, r_id: str) -> str:
        """Resolve a relationship ID to its target URL."""
        if not r_id:
            return ""
        try:
            rel = slide.part.rels[r_id]
            return rel.target_ref
        except (KeyError, AttributeError):
            return ""

    # ------------------------------------------------------------------
    # Text styling helpers
    # ------------------------------------------------------------------

    def _style_text_as_link(
        self, sp_elem: etree._Element, r_id: str, url: str = "",
    ) -> None:
        """Apply hyperlink styling (underline + blue) to text runs."""
        tx_body = sp_elem.find(qn("p:txBody"))
        if tx_body is None:
            # Shape has no text body — create one with anchor text
            tx_body = _mk("p:txBody")
            sp_body = sp_elem.find(qn("p:spPr"))
            tx_body.append(_mk("a:bodyPr"))
            tx_body.append(_mk("a:lstStyle"))
            p_elem = _mk("a:p")
            r_elem = _mk("a:r")
            r_pr = _mk("a:rPr", lang="en-US", dirty="0", smtClean="0")
            r_pr.set("u", "s")
            sf = _mk("a:solidFill")
            sf.append(_mk("a:schemeClr", val="hyperlink"))
            r_pr.append(sf)
            r_elem.append(r_pr)
            r_elem.append(_mk("a:t"))
            r_elem[-1].text = url if url else "Link"
            p_elem.append(r_elem)
            tx_body.append(p_elem)
            sp_elem.append(tx_body)
            return
        for r in tx_body.iter(qn("a:r")):
            r_pr = r.find(qn("a:rPr"))
            if r_pr is None:
                r_pr = _mk("a:rPr")
                r.insert(0, r_pr)
            r_pr.set("u", "s")  # underline single
            r_pr.set("smtClean", "0")

            # Add link colour (blue) if no fill colour set
            if r_pr.find(qn("a:solidFill")) is None:
                sf = _mk("a:solidFill")
                sf.append(_mk("a:schemeClr", val="hyperlink"))
                r_pr.append(sf)

            # Add a:hlinkClick to the run if not already present
            if r_pr.find(qn("a:hlinkClick")) is None:
                hlink = _mk("a:hlinkClick", **{qn("r:id"): r_id})
                r_pr.append(hlink)

    @staticmethod
    def _remove_hlink_from_text(
        sp: etree._Element, r_id: str,
    ) -> None:
        """Remove ``a:hlinkClick`` elements matching *r_id* from text."""
        tx_body = sp.find(qn("p:txBody"))
        if tx_body is None:
            return
        for rpr in tx_body.iter(qn("a:rPr")):
            for hlink in list(rpr.findall(qn("a:hlinkClick"))):
                if hlink.get(qn("r:id")) == r_id:
                    rpr.remove(hlink)
