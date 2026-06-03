"""
CommentsRtlHelper - Comment operations for PowerPoint.

Provides methods to add, reply to, resolve, list, and remove slide
comments by manipulating OOXML ``p:cm`` (legacy comment) and modern
``p:cm`` elements within ``p:cmLst`` via lxml.

Legacy comments are stored directly in the slide XML as ``p:cmLst``
children of ``p:sld``.  Each ``p:cm`` element contains the comment
text, author reference, position, and timestamp.

This helper also manages the author list (``p:authorLst``) associated
with each comment list.
"""

from __future__ import annotations

import re
import uuid
from datetime import datetime, timezone
from typing import Any, Optional

from lxml import etree
from pptx.oxml.ns import qn


# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------

# Default author for new comments
_DEFAULT_AUTHOR = "OfficeCLI"
_DEFAULT_INITIALS = "OC"

# Date format used in OOXML comment timestamps
_DATETIME_FMT = "%Y-%m-%dT%H:%M:%S"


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
# CommentsRtlHelper
# ---------------------------------------------------------------------------

class CommentsRtlHelper:
    """Comment operations for PowerPoint slides.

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
        # Auto-incrementing comment ID counter
        self._next_comment_id: int = self._scan_max_comment_id()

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
    # Comment list helpers
    # ------------------------------------------------------------------

    def _get_or_create_cm_lst(
        self, sld: etree._Element,
    ) -> etree._Element:
        """Get or create the ``p:cmLst`` element on a slide."""
        cm_lst = sld.find(qn("p:cmLst"))
        if cm_lst is None:
            cm_lst = _mk("p:cmLst")
            # Insert after p:clrMapOvr if present, before p:timing
            clr_map = sld.find(qn("p:clrMapOvr"))
            if clr_map is not None:
                clr_map.addnext(cm_lst)
            else:
                # Insert before p:timing or p:extLst, or append
                timing = sld.find(qn("p:timing"))
                if timing is not None:
                    timing.addprevious(cm_lst)
                else:
                    sld.append(cm_lst)
        return cm_lst

    def _get_or_create_author_lst(
        self, cm_lst: etree._Element,
    ) -> etree._Element:
        """Get or create ``p:authorLst`` as the first child of
        ``p:cmLst``."""
        author_lst = cm_lst.find(qn("p:authorLst"))
        if author_lst is None:
            author_lst = _mk("p:authorLst")
            cm_lst.insert(0, author_lst)
        return author_lst

    def _get_or_add_author(
        self,
        cm_lst: etree._Element,
        author: str,
        initials: str | None = None,
    ) -> int:
        """Get or add an author to the author list. Returns author ID."""
        author_lst = self._get_or_create_author_lst(cm_lst)

        # Check if author already exists
        for author_el in author_lst.findall(qn("p:author")):
            if author_el.get("name") == author:
                return int(author_el.get("id", "0"))

        # Determine next author ID
        max_id = 0
        for author_el in author_lst.findall(qn("p:author")):
            try:
                aid = int(author_el.get("id", "0"))
                if aid > max_id:
                    max_id = aid
            except (ValueError, TypeError):
                pass
        new_id = max_id + 1

        # Create initials from name if not provided
        if initials is None:
            initials = "".join(
                w[0].upper() for w in author.split()[:2]
                if w
            ) or "U"

        author_el = _mk(
            "p:author",
            id=str(new_id),
            name=author,
            initials=initials,
            lastIdx="0",
        )
        # Add a unique userId
        author_el.set("userId", str(uuid.uuid4()))
        author_lst.append(author_el)

        return new_id

    # ------------------------------------------------------------------
    # ID management
    # ------------------------------------------------------------------

    def _scan_max_comment_id(self) -> int:
        """Scan all slides for existing comment IDs and return max + 1."""
        max_id = 0
        for slide in self._slides:
            sld = slide._element
            cm_lst = sld.find(qn("p:cmLst"))
            if cm_lst is None:
                continue
            for cm in cm_lst.findall(qn("p:cm")):
                try:
                    cid = int(cm.get("id", "0"))
                    if cid > max_id:
                        max_id = cid
                except (ValueError, TypeError):
                    pass
        return max_id + 1

    def _get_next_id(self) -> int:
        """Get next unique comment ID."""
        cid = self._next_comment_id
        self._next_comment_id += 1
        return cid

    # ------------------------------------------------------------------
    # Position helpers
    # ------------------------------------------------------------------

    @staticmethod
    def _shape_position(sp_elem: etree._Element) -> tuple[int, int]:
        """Get the x, y position of a shape in EMU."""
        sp_pr = sp_elem.find(qn("p:spPr"))
        if sp_pr is None:
            sp_pr = sp_elem.find(qn("p:txBody"))
        xfrm = None
        if sp_pr is not None:
            xfrm = sp_pr.find(qn("a:xfrm"))
        if xfrm is None:
            return (0, 0)
        off = xfrm.find(qn("a:off"))
        if off is None:
            return (0, 0)
        x = int(off.get("x", "0"))
        y = int(off.get("y", "0"))
        return (x, y)

    def _resolve_shape_element(self, shape_path: str) -> etree._Element:
        """Parse ``/slide[N]/shape[M]`` and return shape XML element."""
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

    # ------------------------------------------------------------------
    # add_comment
    # ------------------------------------------------------------------

    def add_comment(
        self,
        slide_path: str,
        shape_path: str | None = None,
        text: str = "",
        author: str = _DEFAULT_AUTHOR,
        position: tuple[int, int] | None = None,
    ) -> str:
        """Add a comment to a slide.

        Creates a ``p:cm`` element with the comment text, author
        reference, timestamp, and position.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        shape_path :
            Optional shape path to associate the comment with.
            If provided, the comment position defaults to the shape's
            top-left corner unless *position* is specified.
        text :
            The comment text.
        author :
            Author name (default ``"OfficeCLI"``).
        position :
            ``(x, y)`` tuple in EMU for the comment marker position.
            If *None* and *shape_path* is provided, uses the shape's
            position.  If both are *None*, defaults to ``(0, 0)``.

        Returns
        -------
        str
            Comment path like ``/slide[1]/comment/42``.
        """
        slide = self._resolve_slide(slide_path)
        sld = slide._element
        cm_lst = self._get_or_create_cm_lst(sld)

        # Determine position
        if position is not None:
            x, y = position
        elif shape_path is not None:
            sp_elem = self._resolve_shape_element(shape_path)
            x, y = self._shape_position(sp_elem)
            # Offset slightly so the comment marker is visible
            y -= 50000  # 50,000 EMU above the shape
        else:
            x, y = 0, 0

        # Register author
        author_id = self._get_or_add_author(cm_lst, author)
        initials = "".join(w[0].upper() for w in author.split()[:2]) or "U"

        # Generate unique ID
        comment_id = self._get_next_id()
        now = datetime.now(timezone.utc)
        dt_str = now.strftime(_DATETIME_FMT)

        # Determine idx (index within this slide's comments)
        existing_cms = cm_lst.findall(qn("p:cm"))
        idx = len(existing_cms)

        # Build p:cm element
        cm = _mk(
            "p:cm",
            id=str(comment_id),
            authorId=str(author_id),
            idx=str(idx),
            dt=dt_str,
        )
        cm.set("name", author)

        # Position
        pos = _mk("p:pos", x=str(x), y=str(y))
        cm.append(pos)

        # Comment text
        text_el = _mk("p:text")
        p = _mk("a:p")
        run = _mk("a:r")
        r_pr = _mk("a:rPr", lang="en-US", smtClean="0")
        r_pr.set("dirty", "0")
        run.append(r_pr)
        t = _mk_text("a:t", text)
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        run.append(t)
        p.append(run)
        text_el.append(p)
        cm.append(text_el)

        # Shape reference (optional - point to the associated shape)
        if shape_path is not None:
            sp_elem = self._resolve_shape_element(shape_path)
            nv_sp_pr = sp_elem.find(qn("p:nvSpPr"))
            if nv_sp_pr is not None:
                c_nv_pr = nv_sp_pr.find(qn("p:cNvPr"))
                if c_nv_pr is not None:
                    spid = c_nv_pr.get("id", "")
                    # Store shape reference in a private extension
                    # (not standard OOXML but useful for tracking)
                    sp_ref = _mk("p:spPr")
                    sp_ref.set("spid", spid)
                    # Actually, let's just store in a comment extension
                    # to avoid breaking the XML structure
                    # We'll add a custom ext element
                    # Actually, let's skip this to keep things clean

        cm_lst.append(cm)

        return f"/slide[{self._slide_index(slide)}]/comment/{comment_id}"

    # ------------------------------------------------------------------
    # reply_to_comment
    # ------------------------------------------------------------------

    def reply_to_comment(
        self,
        slide_path: str,
        comment_id: str,
        text: str,
        author: str = _DEFAULT_AUTHOR,
    ) -> str:
        """Reply to an existing comment.

        Creates a new ``p:cm`` element that references the parent
        comment via the ``p:cm`` parent ID mechanism.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        comment_id :
            ID of the comment to reply to (as returned by
            ``add_comment``).
        text :
            The reply text.
        author :
            Reply author name.

        Returns
        -------
        str
            Reply comment path like ``/slide[1]/comment/43``.
        """
        slide = self._resolve_slide(slide_path)
        sld = slide._element
        cm_lst = self._get_or_create_cm_lst(sld)

        # Find the parent comment
        parent_cm = None
        for cm in cm_lst.findall(qn("p:cm")):
            if cm.get("id") == str(comment_id):
                parent_cm = cm
                break

        if parent_cm is None:
            raise ValueError(
                f"Parent comment {comment_id} not found on {slide_path}"
            )

        # Get parent position (replies share the same position)
        parent_pos = parent_cm.find(qn("p:pos"))
        x = int(parent_pos.get("x", "0")) if parent_pos is not None else 0
        y = int(parent_pos.get("y", "0")) if parent_pos is not None else 0

        # Register author
        author_id = self._get_or_add_author(cm_lst, author)

        # Generate new ID
        reply_id = self._get_next_id()
        now = datetime.now(timezone.utc)
        dt_str = now.strftime(_DATETIME_FMT)

        # Determine idx
        idx = len(cm_lst.findall(qn("p:cm")))

        # Build reply p:cm
        cm = _mk(
            "p:cm",
            id=str(reply_id),
            authorId=str(author_id),
            idx=str(idx),
            dt=dt_str,
        )
        cm.set("name", author)
        # In OOXML, replies reference the parent via a parent ID
        # attribute or extension.  Some implementations use
        # p:cmLst/p:cm@pParId for the parent reference.
        cm.set("pParId", str(comment_id))

        pos = _mk("p:pos", x=str(x), y=str(y))
        cm.append(pos)

        text_el = _mk("p:text")
        p = _mk("a:p")
        run = _mk("a:r")
        r_pr = _mk("a:rPr", lang="en-US", smtClean="0")
        r_pr.set("dirty", "0")
        run.append(r_pr)
        t = _mk_text("a:t", text)
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        run.append(t)
        p.append(run)
        text_el.append(p)
        cm.append(text_el)

        cm_lst.append(cm)

        return f"/slide[{self._slide_index(slide)}]/comment/{reply_id}"

    # ------------------------------------------------------------------
    # resolve_comment
    # ------------------------------------------------------------------

    def resolve_comment(
        self, slide_path: str, comment_id: str,
    ) -> None:
        """Mark a comment as resolved.

        Sets the ``resolved`` attribute on the comment's extension
        element.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        comment_id :
            ID of the comment to resolve.
        """
        slide = self._resolve_slide(slide_path)
        sld = slide._element
        cm_lst = sld.find(qn("p:cmLst"))
        if cm_lst is None:
            raise ValueError(f"No comments found on {slide_path}")

        cm = None
        for c in cm_lst.findall(qn("p:cm")):
            if c.get("id") == str(comment_id):
                cm = c
                break

        if cm is None:
            raise ValueError(
                f"Comment {comment_id} not found on {slide_path}"
            )

        # Set resolved attribute (PowerPoint 2013+ uses extLst)
        # First check for existing extLst
        ext_lst = cm.find(qn("p:extLst"))
        if ext_lst is None:
            ext_lst = _mk("p:extLst")
            cm.append(ext_lst)

        # Add or update the resolved extension
        # PowerPoint uses a specific extension URI for resolution
        resolved_ext = None
        for ext in ext_lst.findall(qn("p:ext")):
            if ext.get("uri") == (
                "{7798A31E-2B64-4B32-A02E-97797087B6C0}"
            ):
                resolved_ext = ext
                break

        if resolved_ext is None:
            resolved_ext = _mk("p:ext")
            resolved_ext.set(
                "uri", "{7798A31E-2B64-4B32-A02E-97797087B6C0}"
            )
            ext_lst.append(resolved_ext)

        # The resolved state is typically indicated by a child element
        # or attribute.  We set a custom marker.
        resolved_el = _mk("p15:cmAuthor")
        resolved_el.set("resolved", "1")
        resolved_ext.append(resolved_el)

    # ------------------------------------------------------------------
    # list_comments
    # ------------------------------------------------------------------

    def list_comments(self, slide_path: str) -> list[dict]:
        """List all comments on a slide.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.

        Returns
        -------
        list[dict]
            Each dict contains ``id``, ``author``, ``author_id``,
            ``text``, ``datetime``, ``x``, ``y``, ``idx``,
            ``parent_id``, and ``resolved``.
        """
        slide = self._resolve_slide(slide_path)
        sld = slide._element
        cm_lst = sld.find(qn("p:cmLst"))
        if cm_lst is None:
            return []

        # Build author lookup from authorLst
        authors: dict[int, str] = {}
        author_lst = cm_lst.find(qn("p:authorLst"))
        if author_lst is not None:
            for author_el in author_lst.findall(qn("p:author")):
                aid = int(author_el.get("id", "0"))
                authors[aid] = author_el.get("name", "")

        results: list[dict] = []
        for cm in cm_lst.findall(qn("p:cm")):
            info = self._parse_comment(cm, authors)
            results.append(info)

        return results

    # ------------------------------------------------------------------
    # remove_comment
    # ------------------------------------------------------------------

    def remove_comment(
        self, slide_path: str, comment_id: str,
    ) -> None:
        """Remove a comment (and its replies) from a slide.

        When a parent comment is removed, all comments referencing it
        as their parent (``pParId``) are also removed.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        comment_id :
            ID of the comment to remove.
        """
        slide = self._resolve_slide(slide_path)
        sld = slide._element
        cm_lst = sld.find(qn("p:cmLst"))
        if cm_lst is None:
            raise ValueError(f"No comments found on {slide_path}")

        # Remove the comment itself
        removed = False
        for cm in list(cm_lst.findall(qn("p:cm"))):
            if cm.get("id") == str(comment_id):
                cm_lst.remove(cm)
                removed = True
                break

        if not removed:
            raise ValueError(
                f"Comment {comment_id} not found on {slide_path}"
            )

        # Remove replies that reference this comment as parent
        for cm in list(cm_lst.findall(qn("p:cm"))):
            if cm.get("pParId") == str(comment_id):
                cm_lst.remove(cm)

        # Clean up empty cmLst
        remaining = cm_lst.findall(qn("p:cm"))
        if not remaining:
            sld.remove(cm_lst)

    # ------------------------------------------------------------------
    # Internal parsers
    # ------------------------------------------------------------------

    @staticmethod
    def _parse_comment(
        cm: etree._Element, authors: dict[int, str],
    ) -> dict:
        """Parse a ``p:cm`` element into a dict."""
        cm_id = cm.get("id", "?")
        author_id = int(cm.get("authorId", "0"))
        idx = int(cm.get("idx", "0"))
        dt = cm.get("dt", "")
        parent_id = cm.get("pParId", "")

        info: dict[str, Any] = {
            "id": cm_id,
            "author_id": author_id,
            "author": authors.get(author_id, cm.get("name", "")),
            "datetime": dt,
            "idx": idx,
            "parent_id": parent_id if parent_id else None,
            "resolved": False,
        }

        # Position
        pos = cm.find(qn("p:pos"))
        if pos is not None:
            info["x"] = int(pos.get("x", "0"))
            info["y"] = int(pos.get("y", "0"))
        else:
            info["x"] = 0
            info["y"] = 0

        # Text
        text_el = cm.find(qn("p:text"))
        if text_el is not None:
            info["text"] = CommentsRtlHelper._extract_comment_text(
                text_el
            )
        else:
            info["text"] = ""

        # Check resolved status
        ext_lst = cm.find(qn("p:extLst"))
        if ext_lst is not None:
            for ext in ext_lst.findall(qn("p:ext")):
                if ext.get("uri") == (
                    "{7798A31E-2B64-4B32-A02E-97797087B6C0}"
                ):
                    info["resolved"] = True
                    break

        return info

    @staticmethod
    def _extract_comment_text(text_el: etree._Element) -> str:
        """Extract plain text from a ``p:text`` element."""
        parts: list[str] = []
        for r in text_el.iter(qn("a:r")):
            t = r.find(qn("a:t"))
            if t is not None and t.text:
                parts.append(t.text)
        return "".join(parts)
