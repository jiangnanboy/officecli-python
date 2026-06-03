"""Word document comment operations.

Provides :class:`WordCommentHelper` for adding, removing, replying to,
resolving, and listing comments in a Word (.docx) document.

Word comments use a separate ``comments.xml`` part::

    <w:comment w:id="0" w:author="Author" w:date="2024-01-01T00:00:00Z">
      <w:p><w:r><w:t>Comment text</w:t></w:r></w:p>
    </w:comment>

And ``commentRangeStart`` / ``commentRangeEnd`` markers in the document
body::

    <w:commentRangeStart w:id="0"/>
    ...content...
    <w:commentRangeEnd w:id="0"/>
    <w:r><w:commentReference w:id="0"/></w:r>
"""

from __future__ import annotations

import re
from datetime import datetime, timezone
from typing import TYPE_CHECKING

from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml.ns import qn
from lxml import etree

from ...core.exceptions import CliException, NotFoundException

if TYPE_CHECKING:
    from docx.document import Document


class WordCommentHelper:
    """Handles comment operations in Word documents.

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

    def _get_or_create_comments_part(self) -> etree._Element:
        """Return the ``w:comments`` XML element, creating it if needed."""
        # Try to find existing comments part via relationships
        comments_part = None
        try:
            # Check for the comments part in the package
            for rel_id, rel in self._doc.part.rels.items():
                if "comments" in str(rel.reltype):
                    comments_part = rel.target_part
                    break
        except Exception:
            pass

        if comments_part is not None:
            return etree.fromstring(comments_part.blob)

        # Create a new comments part
        return self._create_comments_part()

    def _create_comments_part(self) -> etree._Element:
        """Create a new ``comments.xml`` part and return its root element."""
        from docx.opc.part import Part
        from docx.opc.packuri import PackURI

        # Build the comments XML element
        comments_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<w:comments '
            'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            '</w:comments>'
        )
        comments_element = etree.fromstring(comments_xml.encode("utf-8"))

        # Create the part in the package
        comments_uri = PackURI("/word/comments.xml")
        comments_content_type = (
            "application/vnd.openxmlformats-officedocument"
            ".wordprocessingml.comments+xml"
        )

        # Serialize the XML for the part blob
        from io import BytesIO
        bio = BytesIO()
        comments_element.getroottree().write(
            bio, xml_declaration=True, encoding="UTF-8", standalone=True,
        )
        comments_blob = bio.getvalue()

        # Create the part
        part = Part(
            comments_uri,
            comments_content_type,
            comments_blob,
            self._doc.part.package,
        )
        # Register the part and create relationships via relate_to
        rel = self._doc.part.relate_to(part, RT.COMMENTS)

        return comments_element

    def _next_comment_id(self) -> int:
        """Determine the next available comment ID."""
        comments_el = self._get_or_create_comments_part()
        max_id = -1
        for comment in comments_el.findall(qn("w:comment")):
            cid = comment.get(qn("w:id"))
            if cid is not None:
                try:
                    max_id = max(max_id, int(cid))
                except ValueError:
                    pass
        return max_id + 1

    def _format_date(self, date: str | None) -> str:
        """Format a date string for the OOXML ``w:date`` attribute.

        If *date* is ``None``, the current UTC time is used.
        Accepts ISO 8601 strings or ``YYYY-MM-DD`` dates.
        """
        if date is None:
            return datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")

        # If already ISO format, pass through
        if "T" in date:
            return date

        # Assume YYYY-MM-DD format
        try:
            dt = datetime.strptime(date, "%Y-%m-%d").replace(tzinfo=timezone.utc)
            return dt.strftime("%Y-%m-%dT%H:%M:%SZ")
        except ValueError:
            return date

    # ------------------------------------------------------------------
    # Public API
    # ------------------------------------------------------------------

    def add_comment(
        self,
        paragraph_path: str,
        text: str,
        author: str = "OfficeCLI",
        date: str | None = None,
    ) -> str:
        """Add a comment anchored to a paragraph.

        Parameters
        ----------
        paragraph_path :
            Path of the paragraph to comment on, e.g. ``/body/p[3]``.
        text :
            The comment text.
        author :
            Author name (default ``"OfficeCLI"``).
        date :
            Date string in ISO 8601 format, or ``None`` for *now*.

        Returns
        -------
        str
            The comment ID as a string.
        """
        if not text:
            raise CliException(
                "Comment text cannot be empty",
                code="invalid_value",
            )

        para = self._find_paragraph_by_path(paragraph_path)
        comment_id = str(self._next_comment_id())
        formatted_date = self._format_date(date)

        # --- Add the comment to comments.xml ---
        comments_el = self._get_or_create_comments_part()

        comment_xml = (
            f'<w:comment '
            f'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
            f'w:id="{comment_id}" '
            f'w:author="{author}" '
            f'w:date="{formatted_date}">'
            f'<w:p><w:r><w:t>{self._xml_escape(text)}</w:t></w:r></w:p>'
            f'</w:comment>'
        )
        comment_el = etree.fromstring(comment_xml.encode("utf-8"))
        comments_el.append(comment_el)

        # --- Add commentRangeStart, commentRangeEnd, commentReference ---
        # Insert at the beginning of the paragraph
        range_start = etree.Element(qn("w:commentRangeStart"))
        range_start.set(qn("w:id"), comment_id)

        # Insert commentRangeStart as first child
        para.insert(0, range_start)

        # Append commentRangeEnd and reference run at the end
        range_end = etree.Element(qn("w:commentRangeEnd"))
        range_end.set(qn("w:id"), comment_id)
        para.append(range_end)

        # Add the comment reference run
        ref_run = etree.SubElement(para, qn("w:r"))
        ref_run_pr = etree.SubElement(ref_run, qn("w:rPr"))
        ref_style = etree.SubElement(ref_run_pr, qn("w:rStyle"))
        ref_style.set(qn("w:val"), "CommentReference")
        ref_run.append(etree.Element(qn("w:commentReference")))
        ref_run.find(qn("w:commentReference")).set(qn("w:id"), comment_id)

        return comment_id

    @staticmethod
    def _xml_escape(text: str) -> str:
        """Escape special XML characters in *text*."""
        return (
            text.replace("&", "&amp;")
            .replace("<", "&lt;")
            .replace(">", "&gt;")
            .replace('"', "&quot;")
            .replace("'", "&apos;")
        )

    def remove_comment(self, comment_id: int) -> None:
        """Remove a comment by its ID.

        Removes both the comment definition from ``comments.xml`` and the
        range markers from the document body.

        Parameters
        ----------
        comment_id :
            The numeric comment ID.
        """
        cid_str = str(comment_id)

        # Remove from comments.xml
        comments_el = None
        try:
            for rel_id, rel in self._doc.part.rels.items():
                if "comments" in str(rel.reltype):
                    comments_el = rel.target_part.element
                    break
        except Exception:
            pass

        if comments_el is not None:
            for comment in list(comments_el.findall(qn("w:comment"))):
                if comment.get(qn("w:id")) == cid_str:
                    comments_el.remove(comment)
                    break

        # Remove range markers from body
        for element in list(self._doc.element.body.iter()):
            local = element.tag.split("}")[-1] if "}" in element.tag else element.tag
            if local == "commentRangeStart" and element.get(qn("w:id")) == cid_str:
                parent = element.getparent()
                if parent is not None:
                    parent.remove(element)
            elif local == "commentRangeEnd" and element.get(qn("w:id")) == cid_str:
                parent = element.getparent()
                if parent is not None:
                    parent.remove(element)

        # Remove commentReference runs
        for element in list(self._doc.element.body.iter(qn("w:commentReference"))):
            if element.get(qn("w:id")) == cid_str:
                parent = element.getparent()  # the w:r
                if parent is not None:
                    grandparent = parent.getparent()  # the w:p
                    if grandparent is not None:
                        grandparent.remove(parent)

    def list_comments(self) -> list[dict]:
        """List all comments in the document.

        Returns
        -------
        list[dict]
            Each dict contains ``id``, ``author``, ``date``, ``text``,
            ``resolved``, and ``replies``.
        """
        comments: list[dict] = []
        comments_el = None

        try:
            for rel_id, rel in self._doc.part.rels.items():
                if "comments" in str(rel.reltype):
                    comments_el = rel.target_part.element
                    break
        except Exception:
            return comments

        if comments_el is None:
            return comments

        for comment in comments_el.findall(qn("w:comment")):
            cid = comment.get(qn("w:id"), "")
            author = comment.get(qn("w:author"), "")
            date = comment.get(qn("w:date"), "")
            text = self._get_element_text(comment)

            # Check for resolved attribute
            resolved = comment.get(qn("w:done")) == "1"

            # Collect replies (nested comments)
            replies: list[dict] = []
            for reply in comment.findall(qn("w:comment")):
                reply_text = self._get_element_text(reply)
                replies.append({
                    "id": reply.get(qn("w:id"), ""),
                    "author": reply.get(qn("w:author"), ""),
                    "date": reply.get(qn("w:date"), ""),
                    "text": reply_text,
                })

            comments.append({
                "id": int(cid) if cid.isdigit() else cid,
                "author": author,
                "date": date,
                "text": text,
                "resolved": resolved,
                "replies": replies,
            })

        return comments

    def get_comment(self, comment_id: int) -> dict:
        """Get information about a specific comment.

        Parameters
        ----------
        comment_id :
            The numeric comment ID.

        Returns
        -------
        dict
            Comment information dictionary.

        Raises
        ------
        NotFoundException
            If no comment with the given ID exists.
        """
        for comment in self.list_comments():
            if comment["id"] == comment_id:
                return comment
        raise NotFoundException(
            str(comment_id),
            message=f"Comment with ID {comment_id} not found",
        )

    def reply_to_comment(
        self,
        comment_id: int,
        text: str,
        author: str = "OfficeCLI",
    ) -> str:
        """Reply to an existing comment.

        Parameters
        ----------
        comment_id :
            ID of the parent comment to reply to.
        text :
            Reply text.
        author :
            Author name for the reply.

        Returns
        -------
        str
            The reply comment ID as a string.
        """
        if not text:
            raise CliException(
                "Reply text cannot be empty",
                code="invalid_value",
            )

        # Find the parent comment in comments.xml
        comments_el = None
        try:
            for rel_id, rel in self._doc.part.rels.items():
                if "comments" in str(rel.reltype):
                    comments_el = rel.target_part.element
                    break
        except Exception:
            raise NotFoundException(
                str(comment_id),
                message=f"Cannot access comments part – no comments in document",
            )

        if comments_el is None:
            raise NotFoundException(
                str(comment_id),
                message=f"No comments part found in the document",
            )

        parent_comment = None
        for comment in comments_el.findall(qn("w:comment")):
            if comment.get(qn("w:id")) == str(comment_id):
                parent_comment = comment
                break

        if parent_comment is None:
            raise NotFoundException(
                str(comment_id),
                message=f"Comment with ID {comment_id} not found",
            )

        reply_id = str(self._next_comment_id())
        formatted_date = self._format_date(None)

        reply_xml = (
            f'<w:comment '
            f'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
            f'w:id="{reply_id}" '
            f'w:author="{author}" '
            f'w:date="{formatted_date}">'
            f'<w:p><w:r><w:t>{self._xml_escape(text)}</w:t></w:r></w:p>'
            f'</w:comment>'
        )
        reply_el = etree.fromstring(reply_xml.encode("utf-8"))
        parent_comment.append(reply_el)

        return reply_id

    def resolve_comment(self, comment_id: int) -> None:
        """Mark a comment as resolved.

        Parameters
        ----------
        comment_id :
            ID of the comment to resolve.
        """
        comments_el = None
        try:
            for rel_id, rel in self._doc.part.rels.items():
                if "comments" in str(rel.reltype):
                    comments_el = rel.target_part.element
                    break
        except Exception:
            raise NotFoundException(
                str(comment_id),
                message="Cannot access comments part",
            )

        if comments_el is None:
            raise NotFoundException(
                str(comment_id),
                message="No comments part found in the document",
            )

        for comment in comments_el.findall(qn("w:comment")):
            if comment.get(qn("w:id")) == str(comment_id):
                comment.set(qn("w:done"), "1")
                return

        raise NotFoundException(
            str(comment_id),
            message=f"Comment with ID {comment_id} not found",
        )
