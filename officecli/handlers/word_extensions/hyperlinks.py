"""Word document hyperlink operations.

Provides :class:`WordHyperlinkHelper` for adding, removing, querying, and
listing hyperlinks (both external URLs and internal bookmark links) in a
Word (.docx) document.

OOXML hyperlink XML structure::

    <w:hyperlink r:id="rIdN">
      <w:r>
        <w:rPr>...</w:rPr>
        <w:t>Link text</w:t>
      </w:r>
    </w:hyperlink>
"""

from __future__ import annotations

import re
from typing import TYPE_CHECKING

from docx.oxml.ns import qn
from docx.oxml import parse_xml, register_element_cls
from lxml import etree

from ...core.exceptions import CliException, NotFoundException

if TYPE_CHECKING:
    from docx.document import Document

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------

_RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_WNS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


class WordHyperlinkHelper:
    """Handles hyperlink operations in Word documents.

    Parameters
    ----------
    doc :
        The python-docx ``Document`` object to operate on.
    file_path :
        Path of the .docx file on disk (used for context).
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

    def _make_hyperlink_id(self, url_or_anchor: str, is_internal: bool = False) -> str:
        """Create a relationship for the hyperlink and return its rId.

        Parameters
        ----------
        url_or_anchor :
            Either an external URL or an internal bookmark name.
        is_internal :
            If ``True``, create an internal ``hyperlink`` relationship that
            targets ``#bookmark_name``; otherwise create an external one.
        """
        rels = self._doc.part.rels
        # Use python-docx's relationship API
        if is_internal:
            target = f"#{url_or_anchor}"
        else:
            target = url_or_anchor
        # Find existing or create new relationship
        r_id = None
        from docx.opc.constants import RELATIONSHIP_TYPE as RT
        for rid, rel in rels.items():
            if "hyperlink" in str(rel.reltype).lower() and rel.target_ref == target:
                r_id = rid
                break
        if r_id is None:
            # Generate a unique rId (python-docx requires rId but does not
            # auto-generate one when an empty string is passed)
            max_num = 0
            import re
            for existing_rid in rels.keys():
                m = re.search(r"rId(\d+)$", existing_rid)
                if m:
                    max_num = max(max_num, int(m.group(1)))
            new_rid = f"rId{max_num + 1}"
            rel = rels.add_relationship(
                RT.HYPERLINK, target, rId=new_rid, is_external=True
            )
            r_id = rel.rId
        return r_id

    def _collect_all_hyperlinks(self) -> list[tuple[str, etree._Element]]:
        """Walk the body and collect ``(path, w:hyperlink element)`` tuples."""
        results: list[tuple[str, etree._Element]] = []
        para_idx = 0
        for element in self._doc.element.body:
            if element.tag != qn("w:p"):
                continue
            para_idx += 1
            path = f"/body/p[{para_idx}]"
            for child in element:
                local = child.tag.split("}")[-1] if "}" in child.tag else child.tag
                if local == "hyperlink" and child.tag.startswith("{"):
                    results.append((path, child))
        return results

    # ------------------------------------------------------------------
    # Public API
    # ------------------------------------------------------------------

    def add_hyperlink(
        self,
        paragraph_path: str,
        text: str,
        url: str,
        tooltip: str | None = None,
    ) -> str:
        """Add an external hyperlink to a paragraph.

        Parameters
        ----------
        paragraph_path :
            Path of the target paragraph, e.g. ``/body/p[2]``.
        text :
            Display text of the link.
        url :
            Target URL.
        tooltip :
            Optional tooltip (``w:tooltip``) shown on hover.

        Returns
        -------
        str
            Path of the paragraph containing the new hyperlink.
        """
        para = self._find_paragraph_by_path(paragraph_path)
        r_id = self._make_hyperlink_id(url, is_internal=False)

        # Build <w:hyperlink r:id="..."> element
        hyperlink_attrs: dict[str, str] = {
            qn("r:id"): r_id,
        }
        if tooltip:
            hyperlink_attrs[qn("w:tooltip")] = tooltip

        hyperlink_el = etree.SubElement(para, qn("w:hyperlink"), hyperlink_attrs)

        # Add a run with formatted text
        run_el = etree.SubElement(hyperlink_el, qn("w:r"))

        # Add run properties with hyperlink style
        rPr = etree.SubElement(run_el, qn("w:rPr"))
        rStyle = etree.SubElement(rPr, qn("w:rStyle"))
        rStyle.set(qn("w:val"), "Hyperlink")

        # Text element
        t_el = etree.SubElement(run_el, qn("w:t"))
        t_el.text = text
        t_el.set(qn("xml:space"), "preserve")

        return paragraph_path

    def remove_hyperlink(self, path: str) -> None:
        """Remove a hyperlink element identified by its paragraph path.

        If the paragraph contains multiple hyperlinks, only the first one
        is removed.

        Parameters
        ----------
        path :
            Path of the paragraph containing the hyperlink.
        """
        para = self._find_paragraph_by_path(path)

        for child in list(para):
            local = child.tag.split("}")[-1] if "}" in child.tag else child.tag
            if local == "hyperlink":
                para.remove(child)
                return

        raise NotFoundException(
            path, message=f"No hyperlink found in paragraph at {path}"
        )

    def get_hyperlink(self, path: str) -> dict:
        """Get information about the first hyperlink in a paragraph.

        Parameters
        ----------
        path :
            Path of the paragraph containing the hyperlink.

        Returns
        -------
        dict
            Dictionary with keys ``path``, ``url``, ``text``, ``tooltip``,
            and ``r_id``.
        """
        para = self._find_paragraph_by_path(path)

        for child in para:
            local = child.tag.split("}")[-1] if "}" in child.tag else child.tag
            if local != "hyperlink":
                continue

            r_id = child.get(qn("r:id"))
            tooltip = child.get(qn("w:tooltip"))
            text = self._get_element_text(child)

            url: str | None = None
            if r_id:
                try:
                    rel = self._doc.part.rels[r_id]
                    url = rel.target_ref
                except (KeyError, AttributeError):
                    pass

            return {
                "path": path,
                "r_id": r_id,
                "url": url,
                "text": text,
                "tooltip": tooltip,
            }

        raise NotFoundException(
            path, message=f"No hyperlink found in paragraph at {path}"
        )

    def list_hyperlinks(self) -> list[dict]:
        """List all hyperlinks in the document.

        Returns
        -------
        list[dict]
            Each dict contains ``path``, ``r_id``, ``url``, ``text``, and
            ``tooltip``.
        """
        results: list[dict] = []
        for path, hyperlink_el in self._collect_all_hyperlinks():
            r_id = hyperlink_el.get(qn("r:id"))
            tooltip = hyperlink_el.get(qn("w:tooltip"))
            text = self._get_element_text(hyperlink_el)

            url: str | None = None
            if r_id:
                try:
                    rel = self._doc.part.rels[r_id]
                    url = rel.target_ref
                except (KeyError, AttributeError):
                    pass

            results.append({
                "path": path,
                "r_id": r_id,
                "url": url,
                "text": text,
                "tooltip": tooltip,
            })

        return results

    def add_internal_link(
        self,
        paragraph_path: str,
        text: str,
        bookmark_name: str,
    ) -> str:
        """Add an internal link to a bookmark within the document.

        Parameters
        ----------
        paragraph_path :
            Path of the paragraph to add the link to.
        text :
            Display text for the link.
        bookmark_name :
            Name of the target bookmark.

        Returns
        -------
        str
            Path of the paragraph containing the new internal link.
        """
        para = self._find_paragraph_by_path(paragraph_path)

        # Create an internal hyperlink relationship targeting the bookmark
        r_id = self._make_hyperlink_id(bookmark_name, is_internal=True)

        # Build <w:hyperlink r:id="..." anchor="bookmarkName"> element
        hyperlink_el = etree.SubElement(
            para,
            qn("w:hyperlink"),
            {
                qn("r:id"): r_id,
                qn("w:anchor"): bookmark_name,
            },
        )

        # Add a run with text
        run_el = etree.SubElement(hyperlink_el, qn("w:r"))
        rPr = etree.SubElement(run_el, qn("w:rPr"))
        rStyle = etree.SubElement(rPr, qn("w:rStyle"))
        rStyle.set(qn("w:val"), "Hyperlink")

        t_el = etree.SubElement(run_el, qn("w:t"))
        t_el.text = text
        t_el.set(qn("xml:space"), "preserve")

        return paragraph_path
