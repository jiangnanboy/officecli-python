"""Word document header and footer operations.

Provides :class:`WordHeaderFooterHelper` for getting, setting, and managing
headers, footers, and page numbers across document sections.
"""

from __future__ import annotations

import copy
from typing import TYPE_CHECKING

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import parse_xml
from docx.shared import Pt
from lxml import etree

from ...core.exceptions import (
    CliException,
    NotFoundException,
    InvalidValueException,
)

if TYPE_CHECKING:
    from docx.document import Document


class WordHeaderFooterHelper:
    """Handles header/footer operations across sections.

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

    def _get_section(self, section_index: int):
        """Return the python-docx Section at *section_index* (0-based)."""
        sections = self._doc.sections
        if section_index < 0 or section_index >= len(sections):
            raise NotFoundException(
                f"/sections/section[{section_index + 1}]",
                message=(
                    f"Section index {section_index} out of range "
                    f"(0-{len(sections) - 1})"
                ),
            )
        return sections[section_index]

    def _get_header_by_type(self, section, header_type: str):
        """Return the header object for a given type.

        Parameters
        ----------
        section :
            A python-docx ``Section`` object.
        header_type :
            One of ``"default"``, ``"first"``, or ``"even"``.
        """
        if header_type == "default":
            return section.header
        elif header_type == "first":
            return section.first_page_header
        elif header_type == "even":
            return section.even_page_header
        else:
            raise InvalidValueException(
                header_type,
                reason="header_type must be 'default', 'first', or 'even'",
            )

    def _get_footer_by_type(self, section, footer_type: str):
        """Return the footer object for a given type."""
        if footer_type == "default":
            return section.footer
        elif footer_type == "first":
            return section.first_page_footer
        elif footer_type == "even":
            return section.even_page_footer
        else:
            raise InvalidValueException(
                footer_type,
                reason="footer_type must be 'default', 'first', or 'even'",
            )

    def _header_element_to_dict(self, header, section_index: int, header_type: str) -> dict:
        """Convert a header object to a dict."""
        paragraphs: list[dict] = []
        for i, para in enumerate(header.paragraphs, 1):
            paragraphs.append({
                "index": i,
                "text": para.text,
                "style": para.style.name if para.style else None,
            })
        return {
            "section_index": section_index,
            "type": header_type,
            "paragraphs": paragraphs,
            "text": "\n".join(p["text"] for p in paragraphs),
        }

    def _footer_element_to_dict(self, footer, section_index: int, footer_type: str) -> dict:
        """Convert a footer object to a dict."""
        paragraphs: list[dict] = []
        for i, para in enumerate(footer.paragraphs, 1):
            paragraphs.append({
                "index": i,
                "text": para.text,
                "style": para.style.name if para.style else None,
            })
        return {
            "section_index": section_index,
            "type": footer_type,
            "paragraphs": paragraphs,
            "text": "\n".join(p["text"] for p in paragraphs),
        }

    # ------------------------------------------------------------------
    # Public API
    # ------------------------------------------------------------------

    def get_header(
        self,
        section_index: int = 0,
        header_type: str = "default",
    ) -> dict:
        """Get header content.

        Parameters
        ----------
        section_index :
            0-based section index.
        header_type :
            ``"default"``, ``"first"``, or ``"even"``.

        Returns
        -------
        dict
            Dictionary with ``section_index``, ``type``, ``paragraphs``,
            and ``text``.
        """
        section = self._get_section(section_index)
        header = self._get_header_by_type(section, header_type)
        return self._header_element_to_dict(header, section_index, header_type)

    def set_header(
        self,
        section_index: int = 0,
        header_type: str = "default",
        text: str | None = None,
        paragraphs: list[dict] | None = None,
    ) -> None:
        """Set header content.

        Parameters
        ----------
        section_index :
            0-based section index.
        header_type :
            ``"default"``, ``"first"``, or ``"even"``.
        text :
            Simple text to set as the header (single paragraph).
            Mutually exclusive with *paragraphs*.
        paragraphs :
            A list of dicts, each with a ``text`` key (and optional
            ``style`` key).  Mutually exclusive with *text*.
        """
        if text is None and paragraphs is None:
            raise CliException(
                "Either 'text' or 'paragraphs' must be provided",
                code="missing_property",
            )
        if text is not None and paragraphs is not None:
            raise CliException(
                "Provide either 'text' or 'paragraphs', not both",
                code="invalid_value",
            )

        section = self._get_section(section_index)
        header = self._get_header_by_type(section, header_type)

        # Clear existing content
        for para in list(header.paragraphs):
            p_el = para._element
            parent = p_el.getparent()
            if parent is not None:
                parent.remove(p_el)

        if text is not None:
            para = header.add_paragraph(text)
        elif paragraphs is not None:
            for p_info in paragraphs:
                p_text = p_info.get("text", "")
                p_style = p_info.get("style")
                para = header.add_paragraph(p_text)
                if p_style:
                    try:
                        para.style = p_style
                    except KeyError:
                        pass  # Ignore unknown styles

    def get_footer(
        self,
        section_index: int = 0,
        footer_type: str = "default",
    ) -> dict:
        """Get footer content.

        Parameters
        ----------
        section_index :
            0-based section index.
        footer_type :
            ``"default"``, ``"first"``, or ``"even"``.

        Returns
        -------
        dict
            Dictionary with ``section_index``, ``type``, ``paragraphs``,
            and ``text``.
        """
        section = self._get_section(section_index)
        footer = self._get_footer_by_type(section, footer_type)
        return self._footer_element_to_dict(footer, section_index, footer_type)

    def set_footer(
        self,
        section_index: int = 0,
        footer_type: str = "default",
        text: str | None = None,
    ) -> None:
        """Set footer content.

        Parameters
        ----------
        section_index :
            0-based section index.
        footer_type :
            ``"default"``, ``"first"``, or ``"even"``.
        text :
            Text to set as the footer (single paragraph).
        """
        if text is None:
            raise CliException(
                "'text' must be provided",
                code="missing_property",
            )

        section = self._get_section(section_index)
        footer = self._get_footer_by_type(section, footer_type)

        # Clear existing content
        for para in list(footer.paragraphs):
            p_el = para._element
            parent = p_el.getparent()
            if parent is not None:
                parent.remove(p_el)

        footer.add_paragraph(text)

    def add_page_number(
        self,
        section_index: int = 0,
        position: str = "footer",
        format: str = "decimal",
        start_at: int | None = None,
    ) -> None:
        """Add a page number field to a header or footer.

        Parameters
        ----------
        section_index :
            0-based section index.
        position :
            ``"header"`` or ``"footer"``.
        format :
            Number format: ``"decimal"``, ``"romanLower"``,
            ``"romanUpper"``, ``"letterLower"``, ``"letterUpper"``.
        start_at :
            Page number to start counting from.  ``None`` means continue
            from the previous section.
        """
        if position not in ("header", "footer"):
            raise InvalidValueException(
                position,
                reason="position must be 'header' or 'footer'",
            )

        valid_formats = {
            "decimal": "decimal",
            "romanLower": "upperRoman",
            "romanUpper": "lowerRoman",
            "letterLower": "upperLetter",
            "letterUpper": "lowerLetter",
        }
        # Map our format names to OOXML fmt values
        fmt_map = {
            "decimal": "decimal",
            "romanLower": "lowerRoman",
            "romanUpper": "upperRoman",
            "letterLower": "lowerLetter",
            "letterUpper": "upperLetter",
        }
        fmt_val = fmt_map.get(format, "decimal")

        section = self._get_section(section_index)

        # Set the page number format in the section properties
        sect_pr = section._sectPr
        pg_num_type = sect_pr.find(qn("w:pgNumType"))
        if pg_num_type is None:
            pg_num_type = etree.SubElement(sect_pr, qn("w:pgNumType"))
        pg_num_type.set(qn("w:fmt"), fmt_val)
        if start_at is not None:
            pg_num_type.set(qn("w:start"), str(start_at))

        # Add the PAGE field to the header or footer
        if position == "footer":
            target = section.footer
        else:
            target = section.header

        # Ensure the header/footer is linked (has at least one paragraph)
        if not target.paragraphs:
            target.add_paragraph()

        # Clear existing paragraphs and add a new one with the page field
        for para in list(target.paragraphs):
            p_el = para._element
            parent = p_el.getparent()
            if parent is not None:
                parent.remove(p_el)

        # Build a paragraph with a PAGE field using OOXML XML
        # <w:p>
        #   <w:r>
        #     <w:fldChar w:fldCharType="begin"/>
        #   </w:r>
        #   <w:r>
        #     <w:instrText> PAGE </w:instrText>
        #   </w:r>
        #   <w:r>
        #     <w:fldChar w:fldCharType="separate"/>
        #   </w:r>
        #   <w:r>
        #     <w:t>1</w:t>
        #   </w:r>
        #   <w:r>
        #     <w:fldChar w:fldCharType="end"/>
        #   </w:r>
        # </w:p>
        para_xml = (
            '<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:pPr>'
            '<w:jc w:val="center"/>'
            '</w:pPr>'
            '<w:r>'
            '<w:fldChar w:fldCharType="begin"/>'
            '</w:r>'
            '<w:r>'
            '<w:instrText xml:space="preserve"> PAGE </w:instrText>'
            '</w:r>'
            '<w:r>'
            '<w:fldChar w:fldCharType="separate"/>'
            '</w:r>'
            '<w:r>'
            '<w:t>1</w:t>'
            '</w:r>'
            '<w:r>'
            '<w:fldChar w:fldCharType="end"/>'
            '</w:r>'
            '</w:p>'
        )
        para_el = etree.fromstring(para_xml.encode("utf-8"))
        target._element.append(para_el)

    def list_headers_footers(self) -> list[dict]:
        """List all headers and footers in the document.

        Returns
        -------
        list[dict]
            Each dict contains ``section_index``, ``kind`` (``"header"`` or
            ``"footer"``), ``type`` (``"default"``, ``"first"``, ``"even"``),
            ``paragraph_count``, and ``text`` (joined text of all paragraphs).
        """
        results: list[dict] = []

        for sec_idx, section in enumerate(self._doc.sections):
            for htype in ("default", "first", "even"):
                try:
                    header = self._get_header_by_type(section, htype)
                    paras = header.paragraphs
                    text = "\n".join(p.text for p in paras if p.text)
                    if text:  # Only include non-empty headers
                        results.append({
                            "section_index": sec_idx,
                            "kind": "header",
                            "type": htype,
                            "paragraph_count": len(paras),
                            "text": text,
                        })
                except Exception:
                    pass

                try:
                    footer = self._get_footer_by_type(section, htype)
                    paras = footer.paragraphs
                    text = "\n".join(p.text for p in paras if p.text)
                    if text:  # Only include non-empty footers
                        results.append({
                            "section_index": sec_idx,
                            "kind": "footer",
                            "type": htype,
                            "paragraph_count": len(paras),
                            "text": text,
                        })
                except Exception:
                    pass

        return results
