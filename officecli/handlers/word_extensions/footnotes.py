"""Word document footnote and endnote operations.

Provides :class:`WordFootnoteHelper` for adding, removing, and listing
footnotes and endnotes in a Word (.docx) document.

Footnotes use ``footnotes.xml``::

    <w:footnote w:id="1" w:type="normal">
      <w:p>
        <w:r>
          <w:rPr><w:vertAlign w:val="superscript"/></w:rPr>
          <w:t>1</w:t>
        </w:r>
      </w:p>
      <w:p>
        <w:r><w:t>Footnote text</w:t></w:r>
      </w:p>
    </w:footnote>

Reference in body::

    <w:r><w:footnoteReference w:id="1"/></w:r>
"""

from __future__ import annotations

import re
from typing import TYPE_CHECKING

from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml.ns import qn
from lxml import etree

from ...core.exceptions import CliException, NotFoundException

if TYPE_CHECKING:
    from docx.document import Document

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------

_WNS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

# Built-in footnote/endnote types that cannot be modified
_RESERVED_FOOTNOTE_IDS = {"-1", "0"}
_RESERVED_ENDNOTE_IDS = {"-1", "0"}


class WordFootnoteHelper:
    """Handles footnote and endnote operations in Word documents.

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

    def _get_notes_part(self, rel_type_filter: str) -> etree._Element | None:
        """Get a footnotes/endnotes part by relationship type filter."""
        try:
            for rel_id, rel in self._doc.part.rels.items():
                if rel_type_filter in str(rel.reltype):
                    return rel.target_part.element
        except Exception:
            pass
        return None

    def _get_footnotes_part(self) -> etree._Element | None:
        """Return the ``w:footnotes`` XML element, or ``None``."""
        return self._get_notes_part("footnotes")

    def _get_endnotes_part(self) -> etree._Element | None:
        """Return the ``w:endnotes`` XML element, or ``None``."""
        return self._get_notes_part("endnotes")

    def _create_footnotes_part(self) -> etree._Element:
        """Create a ``footnotes.xml`` part with the required separator and
        continuation-separator entries."""
        footnotes_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<w:footnotes '
            'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            # Separator footnote (id=-1)
            '<w:footnote w:type="separator" w:id="-1">'
            '  <w:p><w:r><w:separator/></w:r></w:p>'
            '</w:footnote>'
            # Continuation separator footnote (id=0)
            '<w:footnote w:type="continuationSeparator" w:id="0">'
            '  <w:p><w:r><w:continuationSeparator/></w:r></w:p>'
            '</w:footnote>'
            '</w:footnotes>'
        )
        element = etree.fromstring(footnotes_xml.encode("utf-8"))
        self._attach_part(element, "/word/footnotes.xml",
                          "application/vnd.openxmlformats-officedocument"
                          ".wordprocessingml.footnotes+xml")
        return element

    def _create_endnotes_part(self) -> etree._Element:
        """Create an ``endnotes.xml`` part with the required entries."""
        endnotes_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<w:endnotes '
            'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            '<w:endnote w:type="separator" w:id="-1">'
            '  <w:p><w:r><w:separator/></w:r></w:p>'
            '</w:endnote>'
            '<w:endnote w:type="continuationSeparator" w:id="0">'
            '  <w:p><w:r><w:continuationSeparator/></w:r></w:p>'
            '</w:endnote>'
            '</w:endnotes>'
        )
        element = etree.fromstring(endnotes_xml.encode("utf-8"))
        self._attach_part(element, "/word/endnotes.xml",
                          "application/vnd.openxmlformats-officedocument"
                          ".wordprocessingml.endnotes+xml")
        return element

    def _attach_part(self, element, uri: str, content_type: str) -> None:
        """Attach an XML element as a new part in the package."""
        from docx.opc.part import Part
        from docx.opc.packuri import PackURI
        from io import BytesIO

        bio = BytesIO()
        element.getroottree().write(
            bio, xml_declaration=True, encoding="UTF-8", standalone=True,
        )
        blob = bio.getvalue()

        part = Part(PackURI(uri), content_type, blob, self._doc.part.package)

        # Use the appropriate relationship type
        if "footnotes" in uri:
            rel = self._doc.part.relate_to(part, RT.FOOTNOTES)
        else:
            rel = self._doc.part.relate_to(part, RT.ENDNOTES)

    def _next_note_id(
        self,
        notes_el: etree._Element,
        note_tag: str,
    ) -> int:
        """Return the next available footnote/endnote ID."""
        max_id = 0
        for note in notes_el.findall(qn(note_tag)):
            nid = note.get(qn("w:id"), "")
            try:
                max_id = max(max_id, int(nid))
            except ValueError:
                pass
        return max_id + 1

    @staticmethod
    def _xml_escape(text: str) -> str:
        """Escape special XML characters."""
        return (
            text.replace("&", "&amp;")
            .replace("<", "&lt;")
            .replace(">", "&gt;")
            .replace('"', "&quot;")
            .replace("'", "&apos;")
        )

    def _extract_note_texts(self, note_element) -> list[str]:
        """Extract text from all paragraphs within a footnote/endnote element."""
        texts: list[str] = []
        for p in note_element.findall(qn("w:p")):
            t = self._get_element_text(p)
            if t:
                texts.append(t)
        return texts

    # ------------------------------------------------------------------
    # Public API
    # ------------------------------------------------------------------

    def add_footnote(self, paragraph_path: str, text: str) -> str:
        """Add a footnote to a paragraph.

        Parameters
        ----------
        paragraph_path :
            Path of the paragraph to add the footnote to, e.g. ``/body/p[3]``.
        text :
            The footnote text.

        Returns
        -------
        str
            The footnote ID as a string.
        """
        if not text:
            raise CliException(
                "Footnote text cannot be empty",
                code="invalid_value",
            )

        # Get or create the footnotes part
        fn_el = self._get_footnotes_part()
        if fn_el is None:
            fn_el = self._create_footnotes_part()

        fn_id = str(self._next_note_id(fn_el, "w:footnote"))

        # Create the footnote element
        footnote_xml = (
            f'<w:footnote '
            f'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
            f'w:type="normal" w:id="{fn_id}">'
            f'<w:p>'
            f'<w:r>'
            f'<w:rPr><w:vertAlign w:val="superscript"/></w:rPr>'
            f'<w:t>{fn_id}</w:t>'
            f'</w:r>'
            f'</w:p>'
            f'<w:p>'
            f'<w:r><w:t>{self._xml_escape(text)}</w:t></w:r>'
            f'</w:p>'
            f'</w:footnote>'
        )
        footnote_el = etree.fromstring(footnote_xml.encode("utf-8"))
        fn_el.append(footnote_el)

        # Insert the footnote reference in the paragraph
        para = self._find_paragraph_by_path(paragraph_path)
        ref_run = etree.SubElement(para, qn("w:r"))
        ref_run.append(etree.Element(qn("w:footnoteReference")))
        ref_run.find(qn("w:footnoteReference")).set(qn("w:id"), fn_id)

        return fn_id

    def add_endnote(self, paragraph_path: str, text: str) -> str:
        """Add an endnote to a paragraph.

        Parameters
        ----------
        paragraph_path :
            Path of the paragraph to add the endnote to.
        text :
            The endnote text.

        Returns
        -------
        str
            The endnote ID as a string.
        """
        if not text:
            raise CliException(
                "Endnote text cannot be empty",
                code="invalid_value",
            )

        en_el = self._get_endnotes_part()
        if en_el is None:
            en_el = self._create_endnotes_part()

        en_id = str(self._next_note_id(en_el, "w:endnote"))

        endnote_xml = (
            f'<w:endnote '
            f'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
            f'w:type="normal" w:id="{en_id}">'
            f'<w:p>'
            f'<w:r>'
            f'<w:rPr><w:vertAlign w:val="superscript"/></w:rPr>'
            f'<w:t>{en_id}</w:t>'
            f'</w:r>'
            f'</w:p>'
            f'<w:p>'
            f'<w:r><w:t>{self._xml_escape(text)}</w:t></w:r>'
            f'</w:p>'
            f'</w:endnote>'
        )
        endnote_el = etree.fromstring(endnote_xml.encode("utf-8"))
        en_el.append(endnote_el)

        # Insert the endnote reference in the paragraph
        para = self._find_paragraph_by_path(paragraph_path)
        ref_run = etree.SubElement(para, qn("w:r"))
        ref_run.append(etree.Element(qn("w:endnoteReference")))
        ref_run.find(qn("w:endnoteReference")).set(qn("w:id"), en_id)

        return en_id

    def remove_footnote(self, index: int) -> None:
        """Remove a footnote by its ID.

        Removes the footnote definition from ``footnotes.xml`` and any
        corresponding ``footnoteReference`` runs in the document body.

        Parameters
        ----------
        index :
            The numeric footnote ID.
        """
        fid_str = str(index)
        fn_el = self._get_footnotes_part()

        if fn_el is not None:
            for footnote in list(fn_el.findall(qn("w:footnote"))):
                if footnote.get(qn("w:id")) == fid_str:
                    fn_el.remove(footnote)
                    break

        # Remove footnoteReference runs from body
        self._remove_note_references("w:footnoteReference", fid_str)

    def remove_endnote(self, index: int) -> None:
        """Remove an endnote by its ID.

        Parameters
        ----------
        index :
            The numeric endnote ID.
        """
        eid_str = str(index)
        en_el = self._get_endnotes_part()

        if en_el is not None:
            for endnote in list(en_el.findall(qn("w:endnote"))):
                if endnote.get(qn("w:id")) == eid_str:
                    en_el.remove(endnote)
                    break

        self._remove_note_references("w:endnoteReference", eid_str)

    def _remove_note_references(self, ref_tag: str, note_id: str) -> None:
        """Remove all ``w:footnoteReference`` or ``w:endnoteReference``
        elements with the given ID from the document body."""
        for ref_el in list(self._doc.element.body.iter(qn(ref_tag))):
            if ref_el.get(qn("w:id")) == note_id:
                parent = ref_el.getparent()  # w:r
                if parent is not None:
                    grandparent = parent.getparent()  # w:p
                    if grandparent is not None:
                        grandparent.remove(parent)

    def list_footnotes(self) -> list[dict]:
        """List all user-defined footnotes in the document.

        Returns
        -------
        list[dict]
            Each dict contains ``id``, ``type``, and ``text``.
        """
        results: list[dict] = []
        fn_el = self._get_footnotes_part()

        if fn_el is None:
            return results

        for footnote in fn_el.findall(qn("w:footnote")):
            fid = footnote.get(qn("w:id"), "")
            if fid in _RESERVED_FOOTNOTE_IDS:
                continue

            fn_type = footnote.get(qn("w:type"), "normal")
            texts = self._extract_note_texts(footnote)
            # The first paragraph is the auto-number paragraph; real content
            # starts from the second paragraph if there are multiple.
            content = texts[1] if len(texts) > 1 else (texts[0] if texts else "")

            results.append({
                "id": int(fid) if fid.isdigit() else fid,
                "type": fn_type,
                "text": content,
            })

        return results

    def list_endnotes(self) -> list[dict]:
        """List all user-defined endnotes in the document.

        Returns
        -------
        list[dict]
            Each dict contains ``id``, ``type``, and ``text``.
        """
        results: list[dict] = []
        en_el = self._get_endnotes_part()

        if en_el is None:
            return results

        for endnote in en_el.findall(qn("w:endnote")):
            eid = endnote.get(qn("w:id"), "")
            if eid in _RESERVED_ENDNOTE_IDS:
                continue

            en_type = endnote.get(qn("w:type"), "normal")
            texts = self._extract_note_texts(endnote)
            content = texts[1] if len(texts) > 1 else (texts[0] if texts else "")

            results.append({
                "id": int(eid) if eid.isdigit() else eid,
                "type": en_type,
                "text": content,
            })

        return results
