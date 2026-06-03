"""
NotesRtlHelper - Notes (speaker notes) operations for PowerPoint.

Provides methods to get, set, append, clear speaker notes, and control
RTL (right-to-left) text direction on notes slides by manipulating
OOXML ``p:notesSlide`` elements via lxml.

Speaker notes are stored in ``p:notesSlide`` parts associated with each
slide.  The notes text body lives inside a placeholder shape with
``type="body"`` and ``idx="1"``.

RTL support sets the ``rtl`` attribute on ``a:bodyPr`` and optionally
on individual ``a:rPr`` elements within the notes text body.
"""

from __future__ import annotations

import re
from typing import Any, Optional

from lxml import etree
from pptx.oxml.ns import qn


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
# NotesRtlHelper
# ---------------------------------------------------------------------------

class NotesRtlHelper:
    """Speaker notes operations with RTL support.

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

    # ------------------------------------------------------------------
    # Notes slide helpers
    # ------------------------------------------------------------------

    def _get_notes_slide(self, slide):
        """Get or create the notes slide for a given slide.

        Returns the ``NotesSlide`` python-pptx object or *None* if
        unavailable (e.g. when there is no notes master).
        """
        try:
            return slide.notes_slide
        except AttributeError:
            return None

    def _get_notes_slide_element(self, slide) -> etree._Element | None:
        """Get the ``p:notesSlide`` XML element for a slide."""
        notes_slide = self._get_notes_slide(slide)
        if notes_slide is None:
            return None
        return notes_slide._element

    def _ensure_notes_slide(self, slide):
        """Ensure a notes slide exists and return its element."""
        notes_slide = self._get_notes_slide(slide)
        if notes_slide is not None:
            return notes_slide._element

        # Try to create notes slide via python-pptx
        try:
            notes_slide = slide.notes_slide
            return notes_slide._element
        except Exception:
            raise RuntimeError(
                f"Cannot create notes slide for slide "
                f"{self._slide_index(slide)}. "
                "A notes master may be required."
            )

    def _find_notes_body(self, notes_sld: etree._Element) -> etree._Element | None:
        """Find the notes body placeholder (``type=body``, ``idx=1``)."""
        c_sld = notes_sld.find(qn("p:cSld"))
        if c_sld is None:
            return None
        sp_tree = c_sld.find(qn("p:spTree"))
        if sp_tree is None:
            return None

        # Find the body placeholder shape
        for sp in sp_tree.findall(qn("p:sp")):
            nv_pr = sp.find(qn("p:nvSpPr"))
            if nv_pr is None:
                continue
            nvpr = nv_pr.find(qn("p:nvPr"))
            if nvpr is None:
                continue
            ph = nvpr.find(qn("p:ph"))
            if ph is not None:
                ph_type = ph.get("type", "")
                ph_idx = ph.get("idx", "")
                if ph_type == "body" and ph_idx == "1":
                    return sp.find(qn("p:txBody"))

        # Fallback: return the first text body found (excluding the
        # slide image shape)
        for sp in sp_tree.findall(qn("p:sp")):
            tx_body = sp.find(qn("p:txBody"))
            if tx_body is not None:
                # Skip if this is the slide image placeholder
                nv_pr = sp.find(qn("p:nvSpPr"))
                if nv_pr is not None:
                    nvpr = nv_pr.find(qn("p:nvPr"))
                    if nvpr is not None:
                        ph = nvpr.find(qn("p:ph"))
                        if ph is not None and ph.get("type") == "sldImg":
                            continue
                return tx_body

        return None

    # ------------------------------------------------------------------
    # set_notes_rtl
    # ------------------------------------------------------------------

    def set_notes_rtl(self, slide_path: str, rtl: bool = True) -> None:
        """Set RTL (right-to-left) direction for the notes text body.

        Sets the ``rtl`` attribute on the ``a:bodyPr`` element and on
        all ``a:rPr`` elements inside the notes text body.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        rtl :
            *True* to enable RTL, *False* to disable (LTR).
        """
        notes_sld = self._ensure_notes_slide(
            self._resolve_slide(slide_path)
        )
        tx_body = self._find_notes_body(notes_sld)
        if tx_body is None:
            raise RuntimeError("Notes text body not found on slide")

        # Set rtl on bodyPr
        body_pr = tx_body.find(qn("a:bodyPr"))
        if body_pr is None:
            body_pr = _mk("a:bodyPr")
            tx_body.insert(0, body_pr)
        body_pr.set("rtl", "1" if rtl else "0")

        # Set rtl on all run properties
        rtl_val = "1" if rtl else "0"
        for r_pr in tx_body.iter(qn("a:rPr")):
            r_pr.set("rtl", rtl_val)

        # Set rtl on default paragraph properties if present
        def_p_pr = tx_body.find(qn("a:pPr"))
        if def_p_pr is None:
            # Try lstStyle/pPr
            lst_style = tx_body.find(qn("a:lstStyle"))
            if lst_style is not None:
                def_p_pr = lst_style.find(qn("a:pPr"))
        if def_p_pr is not None:
            def_p_pr.set("rtl", rtl_val)

    # ------------------------------------------------------------------
    # set_notes_language
    # ------------------------------------------------------------------

    def set_notes_language(self, slide_path: str, lang_tag: str) -> None:
        """Set the language tag for all text runs in the notes.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        lang_tag :
            BCP-47 language tag (e.g. ``"ar-SA"``, ``"he-IL"``,
            ``"en-US"``).
        """
        notes_sld = self._ensure_notes_slide(
            self._resolve_slide(slide_path)
        )
        tx_body = self._find_notes_body(notes_sld)
        if tx_body is None:
            raise RuntimeError("Notes text body not found on slide")

        # Set language on all run properties
        for r_pr in tx_body.iter(qn("a:rPr")):
            r_pr.set("lang", lang_tag)
            r_pr.set("altLang", lang_tag)

        # Set language on default text run properties in lstStyle
        lst_style = tx_body.find(qn("a:lstStyle"))
        if lst_style is None:
            lst_style = _mk("a:lstStyle")
            tx_body.insert(1, lst_style)  # after bodyPr

        def_r_pr = lst_style.find(qn("a:defRPr"))
        if def_r_pr is None:
            def_r_pr = _mk("a:defRPr")
            lst_style.append(def_r_pr)
        def_r_pr.set("lang", lang_tag)
        def_r_pr.set("altLang", lang_tag)

    # ------------------------------------------------------------------
    # get_notes
    # ------------------------------------------------------------------

    def get_notes(self, slide_path: str) -> dict:
        """Get the notes text and metadata for a slide.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.

        Returns
        -------
        dict
            Contains ``slide``, ``text`` (plain text string),
            ``rtl`` (bool), ``language`` (str), and ``paragraphs``
            (list of paragraph text strings).
        """
        slide = self._resolve_slide(slide_path)
        notes_sld = self._get_notes_slide_element(slide)

        if notes_sld is None:
            return {
                "slide": slide_path,
                "text": "",
                "rtl": False,
                "language": "",
                "paragraphs": [],
            }

        tx_body = self._find_notes_body(notes_sld)
        if tx_body is None:
            return {
                "slide": slide_path,
                "text": "",
                "rtl": False,
                "language": "",
                "paragraphs": [],
            }

        # Extract text from paragraphs
        paragraphs: list[str] = []
        all_text_parts: list[str] = []
        for p in tx_body.findall(qn("a:p")):
            para_text = self._extract_para_text(p)
            paragraphs.append(para_text)
            all_text_parts.append(para_text)

        full_text = "\n".join(all_text_parts)

        # RTL status
        body_pr = tx_body.find(qn("a:bodyPr"))
        rtl = False
        if body_pr is not None:
            rtl = body_pr.get("rtl", "0") == "1"

        # Language
        language = ""
        for r_pr in tx_body.iter(qn("a:rPr")):
            lang = r_pr.get("lang", "")
            if lang:
                language = lang
                break

        return {
            "slide": slide_path,
            "text": full_text,
            "rtl": rtl,
            "language": language,
            "paragraphs": paragraphs,
        }

    # ------------------------------------------------------------------
    # set_notes
    # ------------------------------------------------------------------

    def set_notes(self, slide_path: str, text: str) -> None:
        """Replace all notes text on a slide.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        text :
            The new notes text.  Newline characters (``\\n``) create
            separate paragraphs.
        """
        notes_sld = self._ensure_notes_slide(
            self._resolve_slide(slide_path)
        )
        tx_body = self._find_notes_body(notes_sld)
        if tx_body is None:
            raise RuntimeError("Notes text body not found on slide")

        # Preserve bodyPr and lstStyle, clear everything else
        body_pr = tx_body.find(qn("a:bodyPr"))
        lst_style = tx_body.find(qn("a:lstStyle"))

        # Remove all children
        for child in list(tx_body):
            tx_body.remove(child)

        # Re-add bodyPr
        if body_pr is not None:
            tx_body.append(body_pr)
        else:
            tx_body.append(_mk("a:bodyPr"))

        # Re-add lstStyle
        if lst_style is not None:
            tx_body.append(lst_style)

        # Add paragraphs from text
        lines = text.split("\n")
        for line in lines:
            self._add_text_paragraph(tx_body, line)

    # ------------------------------------------------------------------
    # append_notes
    # ------------------------------------------------------------------

    def append_notes(self, slide_path: str, text: str) -> None:
        """Append text to existing notes on a slide.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        text :
            Text to append.  A new paragraph is added after existing
            content.
        """
        notes_sld = self._ensure_notes_slide(
            self._resolve_slide(slide_path)
        )
        tx_body = self._find_notes_body(notes_sld)
        if tx_body is None:
            raise RuntimeError("Notes text body not found on slide")

        # Check if there are existing paragraphs
        existing_paras = tx_body.findall(qn("a:p"))
        lines = text.split("\n")

        if not existing_paras:
            # No existing content – add new paragraphs
            for line in lines:
                self._add_text_paragraph(tx_body, line)
        else:
            # Append to last paragraph, then add remaining as new
            # paragraphs
            last_p = existing_paras[-1]
            first_line = lines[0] if lines else ""
            if first_line:
                # Add a line break if last para has content
                if self._extract_para_text(last_p).strip():
                    br = _mk("a:br")
                    last_p.append(br)
                # Append run
                run = _mk("a:r")
                r_pr = self._get_or_create_rpr(last_p)
                run.append(r_pr)
                t = _mk_text("a:t", first_line)
                run.append(t)
                last_p.append(run)

            # Remaining lines as new paragraphs
            for line in lines[1:]:
                self._add_text_paragraph(tx_body, line)

    # ------------------------------------------------------------------
    # clear_notes
    # ------------------------------------------------------------------

    def clear_notes(self, slide_path: str) -> None:
        """Remove all text from the notes of a slide.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        """
        notes_sld = self._ensure_notes_slide(
            self._resolve_slide(slide_path)
        )
        tx_body = self._find_notes_body(notes_sld)
        if tx_body is None:
            return

        # Preserve bodyPr and lstStyle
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

        # Add one empty paragraph (PowerPoint expects at least one)
        tx_body.append(_mk("a:p"))

    # ------------------------------------------------------------------
    # list_all_notes
    # ------------------------------------------------------------------

    def list_all_notes(self) -> list[dict]:
        """List notes for all slides in the presentation.

        Returns
        -------
        list[dict]
            Each dict contains ``slide``, ``text``, ``rtl``,
            ``language``, and ``paragraphs``.  Slides without notes
            return empty strings.
        """
        results: list[dict] = []
        for i, slide in enumerate(self._slides):
            slide_path = f"/slide[{i + 1}]"
            info = self.get_notes(slide_path)
            results.append(info)
        return results

    # ------------------------------------------------------------------
    # Internal text helpers
    # ------------------------------------------------------------------

    @staticmethod
    def _extract_para_text(p: etree._Element) -> str:
        """Extract plain text from a paragraph element."""
        parts: list[str] = []
        for r in p.findall(qn("a:r")):
            t = r.find(qn("a:t"))
            if t is not None and t.text:
                parts.append(t.text)
            # Handle field elements (fld)
        for fld in p.findall(qn("a:fld")):
            t = fld.find(qn("a:t"))
            if t is not None and t.text:
                parts.append(t.text)
        return "".join(parts)

    def _add_text_paragraph(
        self, tx_body: etree._Element, text: str,
    ) -> None:
        """Add a paragraph with a text run to *tx_body*."""
        p = _mk("a:p")
        p_pr = _mk("a:pPr")
        # Get existing RTL setting
        body_pr = tx_body.find(qn("a:bodyPr"))
        if body_pr is not None and body_pr.get("rtl", "0") == "1":
            p_pr.set("rtl", "1")
        p.append(p_pr)

        if text:
            run = _mk("a:r")
            r_pr = _mk("a:rPr", lang="en-US", smtClean="0")

            # Inherit RTL from bodyPr
            if body_pr is not None and body_pr.get("rtl", "0") == "1":
                r_pr.set("rtl", "1")

            # Inherit language from existing default if available
            lst_style = tx_body.find(qn("a:lstStyle"))
            if lst_style is not None:
                def_r_pr = lst_style.find(qn("a:defRPr"))
                if def_r_pr is not None:
                    lang = def_r_pr.get("lang", "")
                    if lang:
                        r_pr.set("lang", lang)
                        r_pr.set("altLang", lang)

            run.append(r_pr)
            t = _mk_text("a:t", text)
            # Preserve whitespace
            t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            run.append(t)
            p.append(run)

        tx_body.append(p)

    @staticmethod
    def _get_or_create_rpr(p: etree._Element) -> etree._Element:
        """Get or create ``a:rPr`` inside the first ``a:r`` of *p*,
        or return a default rPr element."""
        r = p.find(qn("a:r"))
        if r is not None:
            r_pr = r.find(qn("a:rPr"))
            if r_pr is not None:
                return r_pr
            r_pr = _mk("a:rPr", lang="en-US", smtClean="0")
            r.insert(0, r_pr)
            return r_pr
        # No run yet – return a default rPr
        return _mk("a:rPr", lang="en-US", smtClean="0")
