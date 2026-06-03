"""
SlideHeaderFooterHelper - Slide header / footer operations for PowerPoint.

Provides methods to set, get, and manage slide headers, footers,
date placeholders, and slide number placeholders by manipulating
OOXML ``p:sp`` placeholder shapes via lxml.

In PPTX, headers, footers, dates, and slide numbers on slides are
implemented as placeholder shapes (``type="hdr"``, ``type="ftr"``,
``type="dt"``, ``type="sldNum"``) within the slide's shape tree.
These placeholders inherit styling from the slide master / layout.

This helper finds or creates these placeholder shapes and sets their
text content.
"""

from __future__ import annotations

import re
from datetime import datetime
from typing import Any, Optional

from lxml import etree
from pptx.oxml.ns import qn


# ---------------------------------------------------------------------------
# Placeholder type constants
# ---------------------------------------------------------------------------

_PH_HDR = "hdr"
_PH_FTR = "ftr"
_PH_DT = "dt"
_PH_SLDNUM = "sldNum"

# Placeholder size options
_PH_SZ_QUARTER = "quarter"
_PH_SZ_HALF = "half"
_PH_SZ_FULL = "whole"

# Mapping of placeholder type → default size
_DEFAULT_SIZES: dict[str, str] = {
    _PH_HDR: _PH_SZ_QUARTER,
    _PH_FTR: _PH_SZ_QUARTER,
    _PH_DT: _PH_SZ_HALF,
    _PH_SLDNUM: _PH_SZ_QUARTER,
}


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
# SlideHeaderFooterHelper
# ---------------------------------------------------------------------------

class SlideHeaderFooterHelper:
    """Slide header, footer, date, and slide number operations.

    Parameters
    ----------
    prs :
        A ``python-pptx`` :class:`~pptx.presentation.Presentation`.
    file_path :
        Path to the ``.pptx`` file (kept for reference).
    """

    def __init__(self, prs, file_path: str) -> None:
        self._prs = prs
        self._file_path = file_path
        self._slides = list(prs.slides)
        self._next_ph_id: int = 2000  # Start placeholder IDs high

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
        """Return the 1-based index of *slide*."""
        for i, s in enumerate(self._slides):
            if s is slide:
                return i + 1
        return len(self._slides)

    def _get_unique_id(self) -> int:
        """Get a unique placeholder ID."""
        pid = self._next_ph_id
        self._next_ph_id += 1
        return pid

    # ------------------------------------------------------------------
    # Placeholder shape helpers
    # ------------------------------------------------------------------

    def _find_placeholder_sp(
        self, sld: etree._Element, ph_type: str,
    ) -> etree._Element | None:
        """Find a placeholder shape by type in the slide's shape tree.

        Searches for ``p:sp`` elements whose ``p:ph`` child has
        ``type`` matching *ph_type*.
        """
        c_sld = sld.find(qn("p:cSld"))
        if c_sld is None:
            return None
        sp_tree = c_sld.find(qn("p:spTree"))
        if sp_tree is None:
            return None

        for sp in sp_tree.findall(qn("p:sp")):
            nv_sp_pr = sp.find(qn("p:nvSpPr"))
            if nv_sp_pr is None:
                continue
            nv_pr = nv_sp_pr.find(qn("p:nvPr"))
            if nv_pr is None:
                continue
            ph = nv_pr.find(qn("p:ph"))
            if ph is not None and ph.get("type") == ph_type:
                return sp
        return None

    def _get_or_create_placeholder(
        self, sld: etree._Element, ph_type: str, ph_idx: int = 0,
    ) -> etree._Element:
        """Find or create a placeholder shape of the given type.

        Creates a ``p:sp`` with the appropriate ``p:ph`` placeholder
        definition and a text body.
        """
        existing = self._find_placeholder_sp(sld, ph_type)
        if existing is not None:
            return existing

        c_sld = sld.find(qn("p:cSld"))
        if c_sld is None:
            raise RuntimeError("Slide has no cSld element")
        sp_tree = c_sld.find(qn("p:spTree"))
        if sp_tree is None:
            raise RuntimeError("Slide has no spTree element")

        sp_id = self._get_unique_id()
        size = _DEFAULT_SIZES.get(ph_type, _PH_SZ_QUARTER)
        ph_name = {
            _PH_HDR: "Header",
            _PH_FTR: "Footer",
            _PH_DT: "Date",
            _PH_SLDNUM: "Slide Number",
        }.get(ph_type, "Placeholder")

        # Build the placeholder shape
        sp = _mk("p:sp")

        # Non-visual properties
        nv_sp_pr = _mk("p:nvSpPr")
        c_nv_pr = _mk(
            "p:cNvPr", id=str(sp_id), name=ph_name,
        )
        # Make it hidden (not selectable by user)
        c_nv_pr.set("hidden", "1")
        nv_sp_pr.append(c_nv_pr)

        c_nv_sp_pr = _mk("p:cNvSpPr")
        locks = _mk("a:spLocks")
        locks.set("noGrp", "1")
        c_nv_sp_pr.append(locks)
        nv_sp_pr.append(c_nv_sp_pr)

        nv_pr = _mk("p:nvPr")
        ph = _mk("p:ph", type=ph_type)
        if ph_idx > 0:
            ph.set("idx", str(ph_idx))
        nv_pr.append(ph)
        nv_sp_pr.append(nv_pr)

        sp.append(nv_sp_pr)

        # Shape properties (empty transform for placeholders)
        sp_pr = _mk("p:spPr")
        sp.append(sp_pr)

        # Text body
        tx_body = _mk("p:txBody")
        body_pr = _mk("a:bodyPr")
        tx_body.append(body_pr)
        lst_style = _mk("a:lstStyle")
        tx_body.append(lst_style)
        # Empty paragraph
        tx_body.append(_mk("a:p"))
        sp.append(tx_body)

        # Insert into shape tree (at the end, before extLst)
        sp_tree.append(sp)

        return sp

    def _set_placeholder_text(
        self, sld: etree._Element, ph_type: str, text: str,
        ph_idx: int = 0,
    ) -> None:
        """Set the text of a placeholder shape."""
        sp = self._get_or_create_placeholder(sld, ph_type, ph_idx)
        tx_body = sp.find(qn("p:txBody"))
        if tx_body is None:
            tx_body = _mk("p:txBody")
            sp.append(tx_body)
            tx_body.append(_mk("a:bodyPr"))
            tx_body.append(_mk("a:lstStyle"))

        # Preserve bodyPr and lstStyle
        body_pr = tx_body.find(qn("a:bodyPr"))
        lst_style = tx_body.find(qn("a:lstStyle"))

        # Clear existing paragraphs
        for child in list(tx_body):
            tx_body.remove(child)

        # Re-add preserved elements
        if body_pr is not None:
            tx_body.append(body_pr)
        else:
            tx_body.append(_mk("a:bodyPr"))
        if lst_style is not None:
            tx_body.append(lst_style)

        # Add text paragraph
        p = _mk("a:p")
        p_pr = _mk("a:pPr")
        p.append(p_pr)

        if text:
            run = _mk("a:r")
            r_pr = _mk("a:rPr", lang="en-US", smtClean="0")
            run.append(r_pr)
            t = _mk_text("a:t", text)
            t.set(
                "{http://www.w3.org/XML/1998/namespace}space",
                "preserve",
            )
            run.append(t)
            p.append(run)

        tx_body.append(p)

    def _get_placeholder_text(
        self, sld: etree._Element, ph_type: str,
    ) -> str:
        """Get the text of a placeholder shape."""
        sp = self._find_placeholder_sp(sld, ph_type)
        if sp is None:
            return ""
        tx_body = sp.find(qn("p:txBody"))
        if tx_body is None:
            return ""
        return self._extract_text_body(tx_body)

    @staticmethod
    def _extract_text_body(tx_body: etree._Element) -> str:
        """Extract plain text from a ``p:txBody`` element."""
        parts: list[str] = []
        for p in tx_body.findall(qn("a:p")):
            para_parts: list[str] = []
            for r in p.findall(qn("a:r")):
                t = r.find(qn("a:t"))
                if t is not None and t.text:
                    para_parts.append(t.text)
            # Handle field elements
            for fld in p.findall(qn("a:fld")):
                t = fld.find(qn("a:t"))
                if t is not None and t.text:
                    para_parts.append(t.text)
            parts.append("".join(para_parts))
        return "\n".join(parts)

    # ------------------------------------------------------------------
    # Public API: set_slide_header
    # ------------------------------------------------------------------

    def set_slide_header(self, slide_path: str, text: str) -> None:
        """Set the header text for a slide.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        text :
            Header text to display.
        """
        slide = self._resolve_slide(slide_path)
        sld = slide._element
        self._set_placeholder_text(sld, _PH_HDR, text)

    # ------------------------------------------------------------------
    # Public API: set_slide_footer
    # ------------------------------------------------------------------

    def set_slide_footer(self, slide_path: str, text: str) -> None:
        """Set the footer text for a slide.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        text :
            Footer text to display.
        """
        slide = self._resolve_slide(slide_path)
        sld = slide._element
        self._set_placeholder_text(sld, _PH_FTR, text)

    # ------------------------------------------------------------------
    # Public API: set_slide_date
    # ------------------------------------------------------------------

    def set_slide_date(
        self,
        slide_path: str,
        text: str,
        use_fixed_date: bool = True,
    ) -> None:
        """Set the date text for a slide.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        text :
            Date text to display (e.g. ``"January 1, 2026"``).
        use_fixed_date :
            If *True*, the date text is fixed.  If *False*, a date
            field element is inserted so PowerPoint auto-updates it.
        """
        slide = self._resolve_slide(slide_path)
        sld = slide._element
        sp = self._get_or_create_placeholder(sld, _PH_DT)
        tx_body = sp.find(qn("p:txBody"))
        if tx_body is None:
            tx_body = _mk("p:txBody")
            sp.append(tx_body)
            tx_body.append(_mk("a:bodyPr"))
            tx_body.append(_mk("a:lstStyle"))

        # Preserve bodyPr and lstStyle
        body_pr = tx_body.find(qn("a:bodyPr"))
        lst_style = tx_body.find(qn("a:lstStyle"))

        # Clear existing paragraphs
        for child in list(tx_body):
            tx_body.remove(child)

        if body_pr is not None:
            tx_body.append(body_pr)
        else:
            tx_body.append(_mk("a:bodyPr"))
        if lst_style is not None:
            tx_body.append(lst_style)

        p = _mk("a:p")
        p_pr = _mk("a:pPr")
        # Right-align date for standard layouts
        p_pr.set("algn", "r")
        p.append(p_pr)

        if use_fixed_date:
            # Fixed text
            run = _mk("a:r")
            r_pr = _mk("a:rPr", lang="en-US", smtClean="0")
            run.append(r_pr)
            t = _mk_text("a:t", text)
            t.set(
                "{http://www.w3.org/XML/1998/namespace}space",
                "preserve",
            )
            run.append(t)
            p.append(run)
        else:
            # Auto-updating date field
            fld = _mk("a:fld", id="{CE8E4D26-AB5E-42C2-AE00-E85A9EB80B37}")
            # Date type
            fld.set("type", "datetimeFig")
            pt_lst = _mk("a:ptLst")
            pt = _mk("a:pt", idx="0")
            r = _mk("a:r")
            r_pr = _mk("a:rPr", lang="en-US", smtClean="0")
            r.append(r_pr)
            t = _mk_text("a:t", text)
            t.set(
                "{http://www.w3.org/XML/1998/namespace}space",
                "preserve",
            )
            r.append(t)
            pt.append(r)
            pt_lst.append(pt)
            fld.append(pt_lst)

            # EndParaRPr
            end_r_pr = _mk("a:endParaRPr", lang="en-US")
            fld.append(end_r_pr)
            p.append(fld)

        tx_body.append(p)

    # ------------------------------------------------------------------
    # Public API: set_slide_number
    # ------------------------------------------------------------------

    def set_slide_number(
        self,
        slide_path: str,
        visible: bool = True,
        fmt: str = "X",
    ) -> None:
        """Set the slide number visibility and format.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        visible :
            Whether to show the slide number.
        fmt :
            Format string for the slide number.  Common values:
            ``"X"`` (1, 2, 3), ``"X of Y"`` (1 of 10),
            ``"Slide X"`` (Slide 1).
        """
        slide = self._resolve_slide(slide_path)
        sld = slide._element
        sp = self._get_or_create_placeholder(sld, _PH_SLDNUM)

        if not visible:
            # Hide the placeholder by setting hidden attribute
            nv_sp_pr = sp.find(qn("p:nvSpPr"))
            if nv_sp_pr is not None:
                c_nv_pr = nv_sp_pr.find(qn("p:cNvPr"))
                if c_nv_pr is not None:
                    c_nv_pr.set("hidden", "1")
            # Clear text
            tx_body = sp.find(qn("p:txBody"))
            if tx_body is not None:
                body_pr = tx_body.find(qn("a:bodyPr"))
                lst_style = tx_body.find(qn("a:lstStyle"))
                for child in list(tx_body):
                    tx_body.remove(child)
                if body_pr is not None:
                    tx_body.append(body_pr)
                else:
                    tx_body.append(_mk("a:bodyPr"))
                if lst_style is not None:
                    tx_body.append(lst_style)
                tx_body.append(_mk("a:p"))
            return

        # Make visible
        nv_sp_pr = sp.find(qn("p:nvSpPr"))
        if nv_sp_pr is not None:
            c_nv_pr = nv_sp_pr.find(qn("p:cNvPr"))
            if c_nv_pr is not None:
                c_nv_pr.set("hidden", "0")

        # Set text with slide number field
        tx_body = sp.find(qn("p:txBody"))
        if tx_body is None:
            tx_body = _mk("p:txBody")
            sp.append(tx_body)
            tx_body.append(_mk("a:bodyPr"))
            tx_body.append(_mk("a:lstStyle"))

        body_pr = tx_body.find(qn("a:bodyPr"))
        lst_style = tx_body.find(qn("a:lstStyle"))

        for child in list(tx_body):
            tx_body.remove(child)

        if body_pr is not None:
            tx_body.append(body_pr)
        else:
            tx_body.append(_mk("a:bodyPr"))
        if lst_style is not None:
            tx_body.append(lst_style)

        p = _mk("a:p")
        p_pr = _mk("a:pPr")
        p.append(p_pr)

        # Create the formatted slide number text
        slide_idx = self._slide_index(slide)
        if "of" in fmt.lower() or "Of" in fmt:
            total = len(self._slides)
            display_text = fmt.replace("X", str(slide_idx)).replace(
                "Y", str(total)
            )
        else:
            display_text = fmt.replace("X", str(slide_idx))

        run = _mk("a:r")
        r_pr = _mk("a:rPr", lang="en-US", smtClean="0")
        run.append(r_pr)
        t = _mk_text("a:t", display_text)
        t.set(
            "{http://www.w3.org/XML/1998/namespace}space",
            "preserve",
        )
        run.append(t)
        p.append(run)

        tx_body.append(p)

    # ------------------------------------------------------------------
    # Public API: get_slide_header_footer
    # ------------------------------------------------------------------

    def get_slide_header_footer(self, slide_path: str) -> dict:
        """Get all header/footer info for a slide.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.

        Returns
        -------
        dict
            Keys: ``header``, ``footer``, ``date``, ``slide_number``,
            ``slide_number_visible``, ``slide_number_format``.
        """
        slide = self._resolve_slide(slide_path)
        sld = slide._element

        header = self._get_placeholder_text(sld, _PH_HDR)
        footer = self._get_placeholder_text(sld, _PH_FTR)
        date_text = self._get_placeholder_text(sld, _PH_DT)
        sld_num_text = self._get_placeholder_text(sld, _PH_SLDNUM)

        # Check if slide number is visible
        sld_num_sp = self._find_placeholder_sp(sld, _PH_SLDNUM)
        sld_num_visible = True
        if sld_num_sp is not None:
            nv_sp_pr = sld_num_sp.find(qn("p:nvSpPr"))
            if nv_sp_pr is not None:
                c_nv_pr = nv_sp_pr.find(qn("p:cNvPr"))
                if c_nv_pr is not None:
                    sld_num_visible = (
                        c_nv_pr.get("hidden", "0") != "1"
                    )

        return {
            "header": header,
            "footer": footer,
            "date": date_text,
            "slide_number": sld_num_text,
            "slide_number_visible": sld_num_visible,
            "slide_number_format": "X",
        }

    # ------------------------------------------------------------------
    # Public API: set_all_slides_header
    # ------------------------------------------------------------------

    def set_all_slides_header(self, text: str) -> None:
        """Set the header text on all slides.

        Parameters
        ----------
        text :
            Header text to set on every slide.
        """
        for slide in self._slides:
            sld = slide._element
            self._set_placeholder_text(sld, _PH_HDR, text)

    # ------------------------------------------------------------------
    # Public API: set_all_slides_footer
    # ------------------------------------------------------------------

    def set_all_slides_footer(self, text: str) -> None:
        """Set the footer text on all slides.

        Parameters
        ----------
        text :
            Footer text to set on every slide.
        """
        for slide in self._slides:
            sld = slide._element
            self._set_placeholder_text(sld, _PH_FTR, text)
