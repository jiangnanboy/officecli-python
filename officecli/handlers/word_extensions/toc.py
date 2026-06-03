"""
Word table of contents (TOC) extension.

Creates, updates, and manages TOC fields using OOXML ``<w:sdt>`` structured
document tags wrapping a TOC field code instruction.
"""

from __future__ import annotations

import re
from typing import TYPE_CHECKING, Any

from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml
from lxml import etree

from ...core.exceptions import (
    CliException,
    InvalidValueException,
    NotFoundException,
)

if TYPE_CHECKING:
    from docx.document import Document

# Tab leader map
_TAB_LEADER_MAP: dict[str, str] = {
    "dot": "dot",
    "dots": "dot",
    "none": "none",
    "hyphen": "hyphen",
    "dash": "hyphen",
    "underscore": "underscore",
    "line": "underscore",
    "heavy": "heavy",
}


class WordTocHelper:
    """Manage Word document table of contents.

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

    @staticmethod
    def _build_toc_instruction(
        heading_range: str = "1-3",
        styles: list[str] | None = None,
        include_page_numbers: bool = True,
        tab_leader: str = "dot",
    ) -> str:
        """Build the TOC field instruction string."""
        switches: list[str] = []

        if styles:
            style_list = ",".join(styles)
            switches.append(f'\\t "{style_list},1"')
        else:
            switches.append(f'\\o "{heading_range}"')

        switches.append("\\h")

        leader = _TAB_LEADER_MAP.get(tab_leader.lower(), "dot")
        switches.append(f"\\d {leader}")

        if not include_page_numbers:
            switches.append("\\n")

        switches.append("\\z")
        switches.append("\\u")

        return " TOC " + " ".join(switches) + " "

    # ------------------------------------------------------------------
    # Public API
    # ------------------------------------------------------------------

    def add_toc(
        self,
        paragraph_path: str,
        heading_range: str = "1-3",
        styles: list[str] | None = None,
        include_page_numbers: bool = True,
        tab_leader: str = "dot",
        title: str = "Table of Contents",
    ) -> str:
        """Add a Table of Contents at the specified paragraph location.

        The TOC is wrapped in a structured document tag (``<w:sdt>``)
        and inserted *before* the target paragraph.

        Returns the path identifying the new TOC element.
        """
        instruction = self._build_toc_instruction(
            heading_range=heading_range,
            styles=styles,
            include_page_numbers=include_page_numbers,
            tab_leader=tab_leader,
        )

        toc_xml = (
            f'<w:sdt {nsdecls("w")}>'
            f'<w:sdtPr>'
            f'<w:docPartObj>'
            f'<w:docPartGallery w:val="Table of Contents"/>'
            f'</w:docPartObj>'
            f'</w:sdtPr>'
            f'<w:sdtContent>'
            f'<w:p>'
            f'<w:pPr><w:pStyle w:val="TOCHeading"/></w:pPr>'
            f'<w:r><w:t>{title}</w:t></w:r>'
            f'</w:p>'
            f'<w:p>'
            f'<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
            f'<w:r><w:instrText xml:space="preserve">{instruction}</w:instrText></w:r>'
            f'<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
            f'<w:r>'
            f'<w:rPr><w:noProof/></w:rPr>'
            f'<w:t>[Update this Table of Contents]</w:t>'
            f'</w:r>'
            f'<w:r><w:fldChar w:fldCharType="end"/></w:r>'
            f'</w:p>'
            f'</w:sdtContent>'
            f'</w:sdt>'
        )

        toc_element = parse_xml(toc_xml)

        para = self._navigate_paragraph(paragraph_path)
        parent = para.getparent()
        if parent is None:
            raise NotFoundException(paragraph_path)

        idx = list(parent).index(para)
        parent.insert(idx, toc_element)

        # Determine the SDT index
        sdt_idx = 0
        for child in parent:
            if child.tag == qn("w:sdt"):
                sdt_idx += 1
            if child is toc_element:
                break

        return f"/body/sdt[{sdt_idx}]"

    def update_toc(self) -> None:
        """Mark all TOC fields as dirty so Word updates them on open."""
        for instr_text in self._doc.element.body.iter(qn("w:instrText")):
            text = (instr_text.text or "").strip().upper()
            if text.startswith("TOC"):
                parent_run = instr_text.getparent()
                if parent_run is None:
                    continue
                parent_para = parent_run.getparent()
                if parent_para is None:
                    continue

                for child in parent_para:
                    if child.tag == qn("w:r"):
                        fld_char = child.find(qn("w:fldChar"))
                        if (fld_char is not None and
                                fld_char.get(qn("w:fldCharType")) == "begin"):
                            fld_char.set(qn("w:dirty"), "true")
                            break

    def remove_toc(self) -> None:
        """Remove all TOC structured document tags from the document."""
        body = self._doc.element.body
        to_remove: list[etree._Element] = []

        for sdt in body.findall(qn("w:sdt")):
            if self._is_toc_sdt(sdt):
                to_remove.append(sdt)

        for sdt in to_remove:
            body.remove(sdt)

    def list_toc_entries(self) -> list[dict]:
        """Parse existing TOC entries from TOC fields in the document.

        Returns a list of dicts with *level*, *text*, *page_number*, *path*.
        """
        result: list[dict] = []

        for sdt in self._doc.element.body.findall(qn("w:sdt")):
            if not self._is_toc_sdt(sdt):
                continue

            sdt_content = sdt.find(qn("w:sdtContent"))
            if sdt_content is None:
                continue

            para_idx = 0
            for para in sdt_content.findall(qn("w:p")):
                para_idx += 1

                pPr = para.find(qn("w:pPr"))
                if pPr is not None:
                    pStyle = pPr.find(qn("w:pStyle"))
                    if pStyle is not None:
                        style_val = pStyle.get(qn("w:val"), "")
                        if style_val.upper() in ("TOCHEADING", "TOC HEADING"):
                            continue

                text = self._get_element_text(para)
                if not text or text.startswith("["):
                    continue

                level = self._detect_toc_level(para)
                page_number = self._extract_toc_page_number(para)

                result.append({
                    "level": level,
                    "text": text,
                    "page_number": page_number,
                    "path": f"/body/sdt/p[{para_idx}]",
                })

        return result

    # ------------------------------------------------------------------
    # Internal helpers
    # ------------------------------------------------------------------

    @staticmethod
    def _is_toc_sdt(sdt: etree._Element) -> bool:
        """Check if an SDT is a Table of Contents."""
        sdt_pr = sdt.find(qn("w:sdtPr"))
        if sdt_pr is None:
            return False

        doc_part_obj = sdt_pr.find(qn("w:docPartObj"))
        if doc_part_obj is not None:
            gallery = doc_part_obj.find(qn("w:docPartGallery"))
            if gallery is not None:
                val = gallery.get(qn("w:val"), "")
                if "table of contents" in val.lower():
                    return True

        alias = sdt_pr.find(qn("w:alias"))
        if alias is not None:
            val = alias.get(qn("w:val"), "")
            if "toc" in val.lower() or "table of contents" in val.lower():
                return True

        for instr_text in sdt.iter(qn("w:instrText")):
            text = (instr_text.text or "").strip().upper()
            if text.startswith("TOC"):
                return True

        return False

    @staticmethod
    def _detect_toc_level(para: etree._Element) -> int:
        """Detect the TOC level from paragraph style (1-9)."""
        pPr = para.find(qn("w:pPr"))
        if pPr is None:
            return 1
        pStyle = pPr.find(qn("w:pStyle"))
        if pStyle is None:
            return 1
        val = pStyle.get(qn("w:val"), "")
        m = re.match(r"TOC\s*(\d)", val, re.IGNORECASE)
        if m:
            return int(m.group(1))
        outlineLvl = pPr.find(qn("w:outlineLvl"))
        if outlineLvl is not None:
            try:
                return int(outlineLvl.get(qn("w:val"), "0")) + 1
            except ValueError:
                pass
        return 1

    @staticmethod
    def _extract_toc_page_number(para: etree._Element) -> int | None:
        """Try to extract a page number from a TOC entry paragraph."""
        runs = para.findall(qn("w:r"))
        if not runs:
            return None

        last_text = ""
        for run in runs:
            t = run.find(qn("w:t"))
            if t is not None and t.text:
                last_text = t.text.strip()

        m = re.search(r"(\d+)\s*$", last_text)
        if m:
            try:
                return int(m.group(1))
            except ValueError:
                pass
        return None

    @staticmethod
    def _get_element_text(element: etree._Element) -> str:
        """Extract all text from an element."""
        parts: list[str] = []
        stack = [element]
        while stack:
            el = stack.pop()
            tag = el.tag
            local = tag.split("}")[-1] if "}" in tag else tag
            if local == "t" and tag.startswith("{"):
                if el.text:
                    parts.append(el.text)
            elif local in ("instrText", "delText"):
                if el.text:
                    parts.append(el.text)
            for child in reversed(list(el)):
                stack.append(child)
        return "".join(parts).strip()

    def _navigate_paragraph(self, path: str) -> etree._Element:
        """Navigate to a paragraph element by path string."""
        parts = [p for p in path.split("/") if p]
        if not parts:
            raise InvalidValueException(path, "empty path")

        current: etree._Element | None = None

        if parts[0] == "body":
            current = self._doc.element.body
            parts = parts[1:]
        else:
            current = self._doc.element.body

        for seg in parts:
            if current is None:
                raise NotFoundException(path)

            m = re.match(r"tbl\[(\d+)\]", seg)
            if m:
                idx = int(m.group(1))
                children = [c for c in current if c.tag == qn("w:tbl")]
                if not children or idx < 1 or idx > len(children):
                    raise NotFoundException(path)
                current = children[idx - 1]
                continue

            m = re.match(r"tr\[(\d+)\]", seg)
            if m:
                idx = int(m.group(1))
                children = [c for c in current if c.tag == qn("w:tr")]
                if not children or idx < 1 or idx > len(children):
                    raise NotFoundException(path)
                current = children[idx - 1]
                continue

            m = re.match(r"tc\[(\d+)\]", seg)
            if m:
                idx = int(m.group(1))
                children = [c for c in current if c.tag == qn("w:tc")]
                if not children or idx < 1 or idx > len(children):
                    raise NotFoundException(path)
                current = children[idx - 1]
                continue

            m = re.match(r"p\[(\d+)\]", seg)
            if m:
                idx = int(m.group(1))
                children = [c for c in current if c.tag == qn("w:p")]
                if not children or idx < 1 or idx > len(children):
                    raise NotFoundException(path)
                return children[idx - 1]

            raise InvalidValueException(path, f"bad segment: {seg}")

        raise NotFoundException(path)
