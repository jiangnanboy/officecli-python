"""Word document bookmark operations.

Provides :class:`WordBookmarkHelper` for adding, removing, querying, and
listing bookmarks in a Word (.docx) document.

OOXML bookmark XML structure::

    <w:bookmarkStart w:id="0" w:name="bookmarkName"/>
    <w:r><w:t>text in bookmark</w:t></w:r>
    <w:bookmarkEnd w:id="0"/>
"""

from __future__ import annotations

import re
from typing import TYPE_CHECKING

from docx.oxml.ns import qn
from lxml import etree

from ...core.exceptions import CliException, NotFoundException

if TYPE_CHECKING:
    from docx.document import Document


class WordBookmarkHelper:
    """Handles bookmark operations in Word documents.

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

    # ------------------------------------------------------------------
    # Internal helpers
    # ------------------------------------------------------------------

    def _get_element_text(self, element) -> str:
        """Extract all ``w:t`` text from an lxml element tree."""
        parts: list[str] = []
        stack = [element]
        while stack:
            el = stack.pop()
            local = el.tag.split("}")[-1] if "}" in el.tag else el.tag
            if local == "t" and el.tag.startswith("{"):
                if el.text:
                    parts.append(el.text)
            elif local in ("instrText", "delText"):
                if el.text:
                    parts.append(el.text)
            for child in reversed(list(el)):
                stack.append(child)
        return "".join(parts).strip()

    def _find_paragraph_by_path(self, paragraph_path: str):
        """Navigate to a paragraph element using the ``/body/p[N]`` path."""
        if not paragraph_path.startswith("/body/p["):
            raise NotFoundException(
                paragraph_path,
                message=f"Invalid paragraph path: {paragraph_path}. Expected /body/p[N].",
            )
        m = re.search(r"p\[(\d+)\]", paragraph_path)
        if not m:
            raise NotFoundException(
                paragraph_path,
                message=f"Cannot parse paragraph index from path: {paragraph_path}",
            )
        idx = int(m.group(1))
        paras = [c for c in self._doc.element.body if c.tag == qn("w:p")]
        if idx < 1 or idx > len(paras):
            raise NotFoundException(
                paragraph_path,
                message=f"Paragraph index {idx} out of range (1-{len(paras)})",
            )
        return paras[idx - 1]

    def _next_bookmark_id(self) -> int:
        """Calculate the next available bookmark ID for the document.

        Scans the entire body for ``w:bookmarkStart`` elements and returns
        ``max(existing_ids) + 1``, or ``0`` if none exist.
        """
        max_id = -1
        for bms in self._doc.element.body.iter(qn("w:bookmarkStart")):
            bid = bms.get(qn("w:id"))
            if bid is not None:
                try:
                    max_id = max(max_id, int(bid))
                except ValueError:
                    pass
        return max_id + 1

    def _bookmark_exists(self, name: str) -> bool:
        """Return ``True`` if a bookmark with *name* already exists."""
        for bms in self._doc.element.body.iter(qn("w:bookmarkStart")):
            if bms.get(qn("w:name")) == name:
                return True
        return False

    def _paragraph_index_of(self, para_element) -> int:
        """Return the 1-based paragraph index of *para_element* in the body."""
        idx = 0
        for child in self._doc.element.body:
            if child.tag == qn("w:p"):
                idx += 1
                if child is para_element:
                    return idx
        return -1

    # ------------------------------------------------------------------
    # Public API
    # ------------------------------------------------------------------

    def add_bookmark(
        self,
        paragraph_path: str,
        name: str,
        text: str | None = None,
    ) -> str:
        """Add a bookmark around content in a paragraph.

        If *text* is provided, a new run with that text is inserted into
        the paragraph and wrapped in bookmark markers.  If *text* is
        ``None``, bookmark markers are placed around the existing content
        of the paragraph.

        Parameters
        ----------
        paragraph_path :
            Path of the target paragraph, e.g. ``/body/p[3]``.
        name :
            Bookmark name (must be unique within the document).
        text :
            Optional text to insert inside the bookmark.  When ``None``,
            the entire paragraph content is bookmarked.

        Returns
        -------
        str
            The bookmark name.
        """
        if not name:
            raise CliException(
                "Bookmark name cannot be empty",
                code="invalid_value",
            )

        if self._bookmark_exists(name):
            raise CliException(
                f"Bookmark '{name}' already exists in the document",
                code="invalid_value",
                suggestion="Use a unique bookmark name or remove the existing one first.",
            )

        para = self._find_paragraph_by_path(paragraph_path)
        bm_id = str(self._next_bookmark_id())

        if text is not None:
            # Insert a new run with the text, wrapped by bookmark markers
            bm_start = etree.Element(qn("w:bookmarkStart"))
            bm_start.set(qn("w:id"), bm_id)
            bm_start.set(qn("w:name"), name)

            run_el = etree.Element(qn("w:r"))
            t_el = etree.SubElement(run_el, qn("w:t"))
            t_el.text = text
            t_el.set(qn("xml:space"), "preserve")

            bm_end = etree.Element(qn("w:bookmarkEnd"))
            bm_end.set(qn("w:id"), bm_id)

            # Append to paragraph: start, run, end
            para.append(bm_start)
            para.append(run_el)
            para.append(bm_end)
        else:
            # Wrap the entire paragraph content with bookmark markers
            bm_start = etree.Element(qn("w:bookmarkStart"))
            bm_start.set(qn("w:id"), bm_id)
            bm_start.set(qn("w:name"), name)

            bm_end = etree.Element(qn("w:bookmarkEnd"))
            bm_end.set(qn("w:id"), bm_id)

            # Insert bookmarkStart at the beginning of the paragraph
            para.insert(0, bm_start)
            # Append bookmarkEnd at the end
            para.append(bm_end)

        return name

    def remove_bookmark(self, name: str) -> None:
        """Remove a bookmark by name.

        Removes both the ``w:bookmarkStart`` and ``w:bookmarkEnd``
        elements.  The content between them is preserved.

        Parameters
        ----------
        name :
            Name of the bookmark to remove.
        """
        if not self._bookmark_exists(name):
            raise NotFoundException(
                name, message=f"Bookmark '{name}' not found in the document"
            )

        # Collect all bookmarkStart and bookmarkEnd elements with this name/id
        ids_to_remove: set[str] = set()
        for bms in list(self._doc.element.body.iter(qn("w:bookmarkStart"))):
            if bms.get(qn("w:name")) == name:
                bid = bms.get(qn("w:id"))
                if bid:
                    ids_to_remove.add(bid)

        # Remove all matching bookmarkStart elements
        for bms in list(self._doc.element.body.iter(qn("w:bookmarkStart"))):
            if bms.get(qn("w:name")) == name:
                parent = bms.getparent()
                if parent is not None:
                    parent.remove(bms)

        # Remove all matching bookmarkEnd elements
        for bme in list(self._doc.element.body.iter(qn("w:bookmarkEnd"))):
            bid = bme.get(qn("w:id"))
            if bid in ids_to_remove:
                parent = bme.getparent()
                if parent is not None:
                    parent.remove(bme)

    def list_bookmarks(self) -> list[dict]:
        """List all bookmarks in the document.

        Returns
        -------
        list[dict]
            Each dict contains ``name``, ``id``, ``paragraph_path``, and
            ``text``.
        """
        bookmarks: list[dict] = []
        seen_ids: set[str] = set()

        # Build a quick lookup from bookmark ID to paragraph path
        para_idx = 0
        para_map: dict[etree._Element, int] = {}
        for element in self._doc.element.body:
            if element.tag == qn("w:p"):
                para_idx += 1
                para_map[element] = para_idx

        for bms in self._doc.element.body.iter(qn("w:bookmarkStart")):
            bid = bms.get(qn("w:id"), "")
            if bid in seen_ids:
                continue
            seen_ids.add(bid)

            name = bms.get(qn("w:name"))
            text = ""

            # Find the corresponding bookmarkEnd to extract text between them
            bme = None
            parent = bms.getparent()
            if parent is not None:
                # Walk forward from bookmarkStart to find matching bookmarkEnd
                _found_start = False
                for sibling in parent:
                    if sibling is bms:
                        _found_start = True
                        continue
                    if _found_start:
                        local = (
                            sibling.tag.split("}")[-1]
                            if "}" in sibling.tag
                            else sibling.tag
                        )
                        if local == "bookmarkEnd" and sibling.get(qn("w:id")) == bid:
                            bme = sibling
                            break
                        if local == "bookmarkStart":
                            # Nested bookmark – skip
                            continue
                        text += self._get_element_text(sibling) or ""

            # Determine paragraph path
            p_path = ""
            # Walk up the tree to find the containing paragraph
            ancestor = bms.getparent()
            while ancestor is not None:
                if ancestor.tag == qn("w:p"):
                    p_idx = para_map.get(ancestor, 0)
                    if p_idx:
                        p_path = f"/body/p[{p_idx}]"
                    break
                ancestor = ancestor.getparent()

            bookmarks.append({
                "name": name,
                "id": bid,
                "paragraph_path": p_path,
                "text": text,
            })

        return bookmarks

    def get_bookmark(self, name: str) -> dict | None:
        """Get information about a specific bookmark.

        Parameters
        ----------
        name :
            Name of the bookmark to look up.

        Returns
        -------
        dict | None
            Bookmark information dict, or ``None`` if not found.
        """
        for bm in self.list_bookmarks():
            if bm["name"] == name:
                return bm
        return None
