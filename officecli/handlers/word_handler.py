"""
WordHandler - Full CRUD handler for .docx files.

Wraps python-docx to provide complete read/write access to Word documents.
Implements the IDocumentHandler protocol from officecli.core.

DocumentNode path structure for Word:
    /body              - root body
    /body/p[N]         - Nth paragraph (1-based)
    /body/p[N]/r[M]    - Mth run in paragraph N
    /body/tbl[N]       - Nth table
    /body/tbl[N]/tr[M]/tc[K]  - cell at row M, column K
    /headers/header[N] - Nth header
    /footers/footer[N] - Nth footer
    /styles            - style definitions
    /sections/section[N] - Nth section
    /document          - document properties
"""

from __future__ import annotations

import copy
import datetime
import os
import re
from io import BytesIO
from typing import Any

from docx import Document
from docx.enum.section import WD_SECTION_START
from docx.enum.text import WD_COLOR_INDEX
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml
from docx.shared import Cm, Emu, Inches, Pt, RGBColor
from lxml import etree

from ..core.document_handler import IDocumentHandler
from ..core.document_node import DocumentNode
from ..core.exceptions import (
    CliException,
    CorruptFileException,
    FileNotFoundException,
    InvalidPathException,
    NotFoundException,
)

# Type aliases for internal use
PathNotFoundError = NotFoundException
InvalidPathError = InvalidPathException

# ---------------------------------------------------------------------------
# Internal helpers
# ---------------------------------------------------------------------------

_WNS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

# Common Office namespace declarations for XML fragment parsing.
_OFFICE_NS_DECLS = (
    'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
)


def _parse_xml_fragment(xml_str: str) -> etree._Element:
    """Parse an XML fragment, auto-injecting Office namespaces if needed.

    If the XML uses prefixes like ``w:`` or ``r:`` without namespace
    declarations, wraps it in a root element that declares the standard
    Word / Office namespaces and returns the first child.
    """
    if not xml_str:
        raise ValueError("Empty XML string")
    # If XML already has namespace declarations, parse directly.
    if "xmlns" in xml_str:
        return etree.fromstring(xml_str)
    # Detect Office namespace prefixes.
    if any(p in xml_str for p in ("w:", "r:")):
        wrapped = f"<_root {_OFFICE_NS_DECLS}>{xml_str}</_root>"
        root = etree.fromstring(wrapped)
        children = list(root)
        if len(children) == 1:
            return children[0]
        return root
    return etree.fromstring(xml_str)


def _heading_level(style_name: str | None) -> int | None:
    """Return the heading level (1-9) from a style name, or None."""
    if style_name is None:
        return None
    m = re.match(r"[Tt]itle|Heading\s*(\d)", style_name)
    if m and m.group(1):
        return int(m.group(1))
    m = re.match(r"[Tt]itle", style_name, re.IGNORECASE)
    if m:
        return 1
    m = re.match(r"Heading\s*(\d)", style_name, re.IGNORECASE)
    if m:
        return int(m.group(1))
    return None


def _truncate(text: str, max_len: int = 120) -> str:
    """Truncate text with ellipsis."""
    if len(text) <= max_len:
        return text
    return text[: max_len - 3] + "..."


def _parse_path(path: str) -> list[str]:
    """Split a document path into segments."""
    if not path.startswith("/"):
        raise InvalidPathError(path, "path must start with /")
    parts = [p for p in path.split("/") if p]
    return parts


def _safe_xml_to_string(element: etree._Element, pretty: bool = True) -> str:
    """Serialize an lxml element to a formatted XML string."""
    try:
        return etree.tostring(
            element, pretty_print=pretty, encoding="unicode"
        )
    except Exception:
        return "<error serializing XML>"


# ---------------------------------------------------------------------------
# WordHandler
# ---------------------------------------------------------------------------


class WordHandler(IDocumentHandler):
    """
    Comprehensive Word (.docx) document handler.

    Wraps python-docx to provide full CRUD operations on .docx files.
    Implements the three-layer architecture: semantic, query, and raw.
    """

    def __init__(self, file_path: str, editable: bool = True) -> None:
        """
        Open a .docx file.

        Args:
            file_path: Absolute or relative path to the .docx file.
            editable: If True, allow modifications. If False, read-only.
        """
        if not os.path.isfile(file_path):
            raise FileNotFoundException(file_path)

        if not file_path.lower().endswith(".docx"):
            raise CorruptFileException(
                file_path,
                reason="expected .docx extension",
            )

        self._file_path = file_path
        self._editable = editable
        self._doc = Document(file_path)
        self._modified = False

    # ------------------------------------------------------------------
    # Internal helpers
    # ------------------------------------------------------------------

    class ReadOnlyError(CliException):
        """Raised when a write operation is attempted on a read-only document."""
        def __init__(self, operation: str = "modify") -> None:
            super().__init__(
                f"Cannot {operation}: document is opened in read-only mode",
                code="read_only",
            )

    def _require_editable(self) -> None:
        if not self._editable:
            raise WordHandler.ReadOnlyError()

    def _mark_modified(self) -> None:
        self._modified = True

    # -- path navigation helpers ----------------------------------------

    def _body_elements(self) -> list:
        """Return the list of body elements (paragraphs + tables in order)."""
        return list(self._doc.element.body)

    def _resolve_paragraph_path(self, parent_path: str) -> str:
        """Resolve a parent path to a specific paragraph path.

        If parent_path is '/' or '/body', return the path of the last
        paragraph (creating one if needed). Otherwise, return parent_path
        as-is if it already points to a paragraph.
        """
        lower = parent_path.strip().lower()
        if lower in ("/body", "/", ""):
            # Find the last paragraph in the body
            para_count = 0
            for child in self._doc.element.body:
                local = child.tag.split("}")[-1] if "}" in child.tag else child.tag
                if local == "p":
                    para_count += 1
            if para_count == 0:
                # Create a paragraph
                p_xml = f'<w:p {nsdecls("w")}></w:p>'
                new_p = parse_xml(p_xml)
                self._doc.element.body.append(new_p)
                para_count = 1
            return f"/body/p[{para_count}]"
        return parent_path

    def _count_body_elements_of_type(self, tag: str) -> int:
        """Count elements of a given tag in the body."""
        count = 0
        for child in self._doc.element.body:
            if child.tag == qn(tag):
                count += 1
        return count

    def _get_nth_body_element(self, tag: str, n: int):
        """Get the nth (1-based) element of given tag type in the body."""
        count = 0
        for child in self._doc.element.body:
            if child.tag == qn(tag):
                count += 1
                if count == n:
                    return child
        return None

    def _index_of_element(self, element) -> int:
        """Get 0-based index of element in the body."""
        body = self._doc.element.body
        for i, child in enumerate(body):
            if child is element:
                return i
        return -1

    def _navigate_to_element(self, segments: list[str]):
        """
        Navigate the document DOM using path segments.
        Returns the lxml element, or raises PathNotFoundError.
        """
        if not segments:
            return self._doc.element.body

        current = None
        seg0 = segments[0]

        if seg0 == "body":
            current = self._doc.element.body
            segments = segments[1:]
        elif seg0 == "document":
            return self._doc.element
        elif seg0 == "headers":
            if len(segments) >= 2 and segments[1].startswith("header"):
                m = re.match(r"header\[(\d+)\]", segments[1])
                if m:
                    idx = int(m.group(1))
                    headers = list(
                        self._doc.sections[idx - 1].header._element.getchildren()
                    )
                    # Return the header element container
                    try:
                        return self._doc.sections[idx - 1].header._element
                    except (IndexError, AttributeError):
                        raise PathNotFoundError(
                            f"/headers/{segments[1]}"
                        )
            return None
        elif seg0 == "footers":
            if len(segments) >= 2 and segments[1].startswith("footer"):
                m = re.match(r"footer\[(\d+)\]", segments[1])
                if m:
                    idx = int(m.group(1))
                    try:
                        return self._doc.sections[idx - 1].footer._element
                    except (IndexError, AttributeError):
                        raise PathNotFoundError(
                            f"/footers/{segments[1]}"
                        )
            return None
        elif seg0 == "styles":
            styles_el = self._doc.styles.element
            if styles_el is not None:
                return styles_el
            raise PathNotFoundError("/styles")
        elif seg0 == "sections":
            if len(segments) >= 2:
                m = re.match(r"section\[(\d+)\]", segments[1])
                if m:
                    idx = int(m.group(1))
                    try:
                        return self._doc.sections[idx - 1]._sectPr
                    except (IndexError, AttributeError):
                        raise PathNotFoundError(
                            f"/sections/{segments[1]}"
                        )
            raise PathNotFoundError("/sections")
        else:
            # Treat as body element type
            current = self._doc.element.body

        if current is None:
            raise PathNotFoundError("/" + "/".join(segments))

        for seg in segments:
            # Parse segment patterns: p[N], tbl[N], tr[M], tc[K], r[M]
            m = re.match(r"p(\[(\d+)\])?$", seg)
            if m:
                n = int(m.group(2)) if m.group(2) else None
                current = self._navigate_paragraph(current, n)
                continue

            m = re.match(r"tbl\[(\d+)\]", seg)
            if m:
                n = int(m.group(1))
                current = self._navigate_table(current, n)
                continue

            m = re.match(r"tr\[(\d+)\]", seg)
            if m:
                n = int(m.group(1))
                current = self._navigate_row(current, n)
                continue

            m = re.match(r"tc\[(\d+)\]", seg)
            if m:
                n = int(m.group(1))
                current = self._navigate_cell(current, n)
                continue

            m = re.match(r"r\[(\d+)\]", seg)
            if m:
                n = int(m.group(1))
                current = self._navigate_run(current, n)
                continue

            raise PathNotFoundError(
                f"Unrecognized segment '{seg}' in path"
            )

        if current is None:
            raise PathNotFoundError("/" + "/".join(segments))
        return current

    def _navigate_paragraph(self, parent, n: int | None):
        """Navigate to a paragraph within parent. If n is None, get first."""
        if parent.tag == qn("w:body"):
            children = [
                c for c in parent if c.tag == qn("w:p")
            ]
        elif parent.tag == qn("w:tc"):
            children = [
                c for c in parent if c.tag == qn("w:p")
            ]
        else:
            children = [
                c for c in parent if c.tag == qn("w:p")
            ]
        if not children:
            raise PathNotFoundError("no paragraphs found")
        if n is not None:
            if n < 1 or n > len(children):
                raise PathNotFoundError(
                    f"paragraph index {n} out of range (1-{len(children)})"
                )
            return children[n - 1]
        return children[0]

    def _navigate_table(self, parent, n: int):
        """Navigate to the nth table within parent."""
        children = [c for c in parent if c.tag == qn("w:tbl")]
        if not children:
            raise PathNotFoundError("no tables found")
        if n < 1 or n > len(children):
            raise PathNotFoundError(
                f"table index {n} out of range (1-{len(children)})"
            )
        return children[n - 1]

    def _navigate_row(self, parent, n: int):
        """Navigate to the nth row within a table."""
        children = [c for c in parent if c.tag == qn("w:tr")]
        if not children:
            raise PathNotFoundError("no rows found in table")
        if n < 1 or n > len(children):
            raise PathNotFoundError(
                f"row index {n} out of range (1-{len(children)})"
            )
        return children[n - 1]

    def _navigate_cell(self, parent, n: int):
        """Navigate to the nth cell within a row."""
        children = [c for c in parent if c.tag == qn("w:tc")]
        if not children:
            raise PathNotFoundError("no cells found in row")
        if n < 1 or n > len(children):
            raise PathNotFoundError(
                f"cell index {n} out of range (1-{len(children)})"
            )
        return children[n - 1]

    def _navigate_run(self, parent, n: int):
        """Navigate to the nth run within a paragraph."""
        children = [c for c in parent if c.tag == qn("w:r")]
        if not children:
            raise PathNotFoundError("no runs found in paragraph")
        if n < 1 or n > len(children):
            raise PathNotFoundError(
                f"run index {n} out of range (1-{len(children)})"
            )
        return children[n - 1]

    # -- Element text extraction helpers ----------------------------------

    def _get_element_text(self, element) -> str:
        """Extract all text from an lxml element.

        Walks the tree manually collecting w:t text content to avoid
        itertext() duplication issues in python-docx XML trees.
        """
        parts: list[str] = []
        stack = [element]
        while stack:
            el = stack.pop()
            tag = el.tag
            local = tag.split("}")[-1] if "}" in tag else tag
            # Collect text from w:t elements directly
            if local == "t" and tag.startswith("{"):
                if el.text:
                    parts.append(el.text)
            # Also handle generic text nodes from instrText, delText, etc.
            elif local in ("instrText", "delText", "noBreakHyphen", "tab", "br"):
                if el.text:
                    parts.append(el.text)
            # Push children (reverse order to maintain document order)
            for child in reversed(list(el)):
                stack.append(child)
        return "".join(parts).strip()

    def _clear_element_text(self, element) -> None:
        """Remove all w:r (run) children from a paragraph-like element."""
        for r in list(element.findall(qn("w:r"))):
            element.remove(r)

    def _set_element_text(self, element, text: str) -> None:
        """Set text content on a paragraph-like element by adding a run."""
        from docx.oxml import parse_xml
        from docx.oxml.ns import nsdecls
        r_xml = (
            f'<w:r {nsdecls("w")}>'
            f'<w:t xml:space="preserve">{text}</w:t>'
            f"</w:r>"
        )
        run_elem = parse_xml(r_xml)
        element.append(run_elem)

    def _get_paragraph_style(self, para_element) -> str | None:
        """Get the style name of a paragraph element."""
        pPr = para_element.find(qn("w:pPr"))
        if pPr is None:
            return None
        pStyle = pPr.find(qn("w:pStyle"))
        if pStyle is None:
            return None
        val = pStyle.get(qn("w:val"))
        if val is None:
            return None
        return val

    # ==================================================================
    # Semantic Layer: view_* methods
    # ==================================================================

    def view_as_text(
        self,
        start_line: int | None = None,
        end_line: int | None = None,
        max_lines: int | None = None,
        cols: set[str] | None = None,
    ) -> str:
        """
        Render document as plain text.

        Paragraphs are separated by blank lines. Tables are rendered as
        tab-separated text. Supports line pagination and column filtering.
        """
        lines: list[str] = []
        para_idx = 0

        for element in self._doc.element.body:
            if element.tag == qn("w:p"):
                para_idx += 1
                text = self._get_element_text(element)
                if text:
                    lines.append(text)
                    lines.append("")  # blank line between paragraphs

            elif element.tag == qn("w:tbl"):
                table_lines = self._render_table_text(
                    element, cols=cols
                )
                lines.extend(table_lines)
                lines.append("")  # blank line after table

        # Remove trailing blank lines
        while lines and lines[-1] == "":
            lines.pop()

        # Apply pagination
        total_lines = len(lines)
        s = (start_line or 1) - 1  # convert to 0-based
        e = end_line if end_line else total_lines
        s = max(0, s)
        e = min(total_lines, e)
        lines = lines[s:e]

        if max_lines and len(lines) > max_lines:
            lines = lines[:max_lines]
            lines.append(
                f"... ({total_lines - s - max_lines} more lines truncated)"
            )

        return "\n".join(lines)

    def _render_table_text(
        self, table_element, cols: set[str] | None = None
    ) -> list[str]:
        """Render a table as tab-separated text lines."""
        rows = table_element.findall(qn("w:tr"))
        if not rows:
            return []

        lines: list[str] = []

        # Build header column names for filtering
        header_row = rows[0]
        header_cells = header_row.findall(qn("w:tc"))
        header_names: list[str] = []
        for cell in header_cells:
            text = self._get_element_text(cell)
            header_names.append(text.strip() if text.strip() else "")

        col_indices: list[int] | None = None
        if cols and header_names:
            col_indices = []
            for col_name in cols:
                # Case-insensitive search
                for i, h in enumerate(header_names):
                    if h.lower() == col_name.lower():
                        col_indices.append(i)
                        break
            # If no header match, try by index number
            if not col_indices:
                for col_name in cols:
                    try:
                        idx = int(col_name) - 1
                        if 0 <= idx < len(header_names):
                            col_indices.append(idx)
                    except ValueError:
                        pass

        for row in rows:
            cells = row.findall(qn("w:tc"))
            cell_texts: list[str] = []
            for i, cell in enumerate(cells):
                if col_indices is not None and i not in col_indices:
                    continue
                text = self._get_element_text(cell)
                cell_texts.append(text.strip() if text.strip() else "")
            lines.append("\t".join(cell_texts))

        return lines

    def view_as_annotated(
        self,
        start_line: int | None = None,
        end_line: int | None = None,
        max_lines: int | None = None,
        cols: set[str] | None = None,
    ) -> str:
        """
        Render document as annotated text.

        Shows style names in brackets before each paragraph and
        run formatting annotations inline.
        """
        lines: list[str] = []
        para_idx = 0

        for element in self._doc.element.body:
            if element.tag == qn("w:p"):
                para_idx += 1
                style = self._get_paragraph_style(element) or "Normal"
                parts = self._render_paragraph_annotated(element)
                text = "\n".join(f"  {p}" for p in parts) if parts else ""
                if text:
                    lines.append(f"[{style}]")
                    lines.append(text)
                    lines.append("")

            elif element.tag == qn("w:tbl"):
                table_lines = self._render_table_text(
                    element, cols=cols
                )
                if table_lines:
                    lines.append("[Table]")
                    for tl in table_lines:
                        lines.append(f"  {tl}")
                    lines.append("")

        # Clean trailing blanks
        while lines and lines[-1] == "":
            lines.pop()

        # Pagination
        total_lines = len(lines)
        s = (start_line or 1) - 1
        e = end_line if end_line else total_lines
        s = max(0, s)
        e = min(total_lines, e)
        lines = lines[s:e]

        if max_lines and len(lines) > max_lines:
            lines = lines[:max_lines]
            lines.append(
                f"... ({total_lines - s - max_lines} more lines truncated)"
            )

        return "\n".join(lines)

    def _render_paragraph_annotated(self, para_element) -> list[str]:
        """Render a paragraph's runs with formatting annotations."""
        parts: list[str] = []
        current_text = ""
        current_fmt: list[str] = []

        for child in para_element:
            if child.tag == qn("w:r"):
                run_text = self._get_element_text(child)
                if not run_text:
                    continue

                fmt = self._get_run_format(child)
                fmt_str = ",".join(fmt) if fmt else ""

                if fmt_str != ",".join(current_fmt):
                    if current_text:
                        if current_fmt:
                            parts.append(
                                f"[{','.join(current_fmt)}] {current_text}"
                            )
                        else:
                            parts.append(current_text)
                    current_text = run_text
                    current_fmt = fmt
                else:
                    current_text += run_text

            elif child.tag == qn("w:hyperlink"):
                link_text = self._get_element_text(child)
                if link_text:
                    parts.append(f"[hyperlink] {link_text}")

        if current_text:
            if current_fmt:
                parts.append(f"[{','.join(current_fmt)}] {current_text}")
            else:
                parts.append(current_text)

        return parts

    def _get_run_format(self, run_element) -> list[str]:
        """Get formatting annotations for a run."""
        fmt: list[str] = []
        rPr = run_element.find(qn("w:rPr"))
        if rPr is not None:
            if rPr.find(qn("w:b")) is not None:
                fmt.append("bold")
            if rPr.find(qn("w:i")) is not None:
                fmt.append("italic")
            if rPr.find(qn("w:u")) is not None:
                fmt.append("underline")
            if rPr.find(qn("w:strike")) is not None:
                fmt.append("strike")
            if rPr.find(qn("w:smallCaps")) is not None:
                fmt.append("smallCaps")
            if rPr.find(qn("w:caps")) is not None:
                fmt.append("caps")

            rFonts = rPr.find(qn("w:rFonts"))
            if rFonts is not None:
                ascii_font = rFonts.get(qn("w:ascii"))
                if ascii_font:
                    fmt.append(f"font={ascii_font}")

            sz = rPr.find(qn("w:sz"))
            if sz is not None:
                val = sz.get(qn("w:val"))
                if val:
                    try:
                        pt = int(val) / 2
                        fmt.append(f"size={pt}pt")
                    except ValueError:
                        pass

            color = rPr.find(qn("w:color"))
            if color is not None:
                val = color.get(qn("w:val"))
                if val:
                    fmt.append(f"color={val}")

        return fmt

    def view_as_outline(self) -> str:
        """
        Render document outline showing only heading paragraphs.

        Headings are indented based on level (H1=0, H2=1, etc.).
        """
        lines: list[str] = []
        for element in self._doc.element.body:
            if element.tag == qn("w:p"):
                style = self._get_paragraph_style(element)
                level = _heading_level(style)
                if level is not None:
                    indent = "  " * (level - 1)
                    text = self._get_element_text(element)
                    if text:
                        lines.append(f"{indent}{text}")
        return "\n".join(lines)

    def view_as_stats(self) -> dict:
        """
        Return document statistics.

        Includes paragraph/table/section counts, word/character counts,
        page estimation, and feature detection.
        """
        para_count = 0
        table_count = 0
        word_count = 0
        char_count = 0
        styles_used: set[str] = set()
        empty_paras = 0
        has_toc = False

        for element in self._doc.element.body:
            if element.tag == qn("w:p"):
                para_count += 1
                text = self._get_element_text(element)
                if not text:
                    empty_paras += 1
                else:
                    words = text.split()
                    word_count += len(words)
                    char_count += len(text)

                style = self._get_paragraph_style(element)
                if style:
                    styles_used.add(style)

                # Check for TOC field
                if self._element_has_toc_field(element):
                    has_toc = True

            elif element.tag == qn("w:tbl"):
                table_count += 1

        # Count sections
        section_count = len(self._doc.sections)

        # Check headers/footers
        has_headers = any(
            s.header is not None and s.header.paragraphs
            for s in self._doc.sections
        )
        has_footers = any(
            s.footer is not None and s.footer.paragraphs
            for s in self._doc.sections
        )

        # Estimate page count (~500 words per page or ~3000 chars)
        page_count = max(1, word_count // 500) if word_count > 0 else 1

        return {
            "paragraph_count": para_count,
            "table_count": table_count,
            "section_count": section_count,
            "word_count": word_count,
            "character_count": char_count,
            "page_count": page_count,
            "has_headers": has_headers,
            "has_footers": has_footers,
            "has_toc": has_toc,
            "styles_used": sorted(styles_used),
            "empty_paragraph_count": empty_paras,
        }

    def _element_has_toc_field(self, element) -> bool:
        """Check if a paragraph contains a TOC field."""
        # Look for fldChar begin with instrText containing TOC
        for child in element.iter():
            if child.tag == qn("w:instrText"):
                text = (child.text or "").upper()
                if "TOC" in text:
                    return True
            if child.tag == qn("w:fldChar"):
                fld_char_type = child.get(qn("w:fldCharType"))
                if fld_char_type == "begin":
                    # Check sibling instrText
                    sibling = child.getnext()
                    while sibling is not None:
                        if sibling.tag == qn("w:instrText"):
                            text = (sibling.text or "").upper()
                            if "TOC" in text:
                                return True
                        sibling = sibling.getnext()
        return False

    def view_as_issues(
        self,
        issue_type: str | None = None,
        limit: int | None = None,
    ) -> list[dict]:
        """
        Check document for common issues.

        Detects empty paragraphs, missing alt text, long paragraphs,
        inconsistent table column counts, and missing headings.
        """
        issues: list[dict] = []
        has_heading = False
        para_idx = 0
        table_idx = 0

        for element in self._doc.element.body:
            if element.tag == qn("w:p"):
                para_idx += 1
                text = self._get_element_text(element)
                style = self._get_paragraph_style(element)

                level = _heading_level(style)
                if level is not None and level == 1:
                    has_heading = True

                # Empty paragraphs
                if issue_type is None or issue_type == "empty_paragraph":
                    if not text.strip():
                        # Skip if it's a heading or a spacing paragraph
                        # (tolerate a few empty paragraphs at end)
                        issues.append({
                            "type": "empty_paragraph",
                            "path": f"/body/p[{para_idx}]",
                            "severity": "info",
                            "message": f"Empty paragraph at p[{para_idx}]",
                        })

                # Very long paragraphs
                if issue_type is None or issue_type == "long_paragraph":
                    words = text.split()
                    if len(words) > 500:
                        issues.append({
                            "type": "long_paragraph",
                            "path": f"/body/p[{para_idx}]",
                            "severity": "warning",
                            "message": (
                                f"Paragraph p[{para_idx}] has "
                                f"{len(words)} words (>500)"
                            ),
                        })

                # Missing alt text on images
                if issue_type is None or issue_type == "missing_alt_text":
                    drawings = element.findall(
                        ".//" + qn("w:drawing")
                    )
                    for drawing in drawings:
                        docPr = drawing.find(
                            ".//" + qn("wp:docPr")
                        )
                        if docPr is not None:
                            descr = docPr.get("descr", "")
                            name = docPr.get("name", "")
                            if not descr and not name:
                                issues.append({
                                    "type": "missing_alt_text",
                                    "path": f"/body/p[{para_idx}]",
                                    "severity": "warning",
                                    "message": (
                                        f"Image in p[{para_idx}] "
                                        f"has no alt text"
                                    ),
                                })

            elif element.tag == qn("w:tbl"):
                table_idx += 1

                # Inconsistent column counts
                if issue_type is None or issue_type == "inconsistent_columns":
                    rows = element.findall(qn("w:tr"))
                    if rows:
                        col_counts = [
                            len(row.findall(qn("w:tc")))
                            for row in rows
                        ]
                        if len(set(col_counts)) > 1:
                            issues.append({
                                "type": "inconsistent_columns",
                                "path": f"/body/tbl[{table_idx}]",
                                "severity": "error",
                                "message": (
                                    f"Table tbl[{table_idx}] has "
                                    f"inconsistent column counts: "
                                    f"{col_counts}"
                                ),
                            })

        # Missing headings check
        if not has_heading:
            if issue_type is None or issue_type == "missing_heading":
                issues.append({
                    "type": "missing_heading",
                    "path": "/body",
                    "severity": "info",
                    "message": (
                        "Document has no Heading1 paragraph"
                    ),
                })

        if limit and len(issues) > limit:
            issues = issues[:limit]

        return issues

    # ==================================================================
    # Query Layer: get, query, set_props, add, remove, move
    # ==================================================================

    def get(self, path: str, depth: int = 1) -> DocumentNode:
        """
        Navigate the document using path syntax and return a DocumentNode.

        Args:
            path: Document path (e.g., /body/p[1], /body/tbl[1]/tr[2]/tc[3])
            depth: How many levels of children to populate.

        Returns:
            DocumentNode representing the element at the given path.
        """
        segments = _parse_path(path)

        # --- /picture[N] or /image[N]: extract embedded image ----------
        if len(segments) == 1:
            m_img = re.match(r"^(?:picture|image)\[(\d+)\]$", segments[0], re.IGNORECASE)
            if m_img:
                idx = int(m_img.group(1))
                from .word_extensions.images import WordImageHelper
                helper = WordImageHelper(self._doc, self._file_path)
                image_bytes, image_type, para_path = helper.extract_image(idx)
                node = DocumentNode(
                    path=path,
                    type="image",
                    format={
                        "image_type": image_type,
                        "para_path": para_path,
                        "size": len(image_bytes),
                    },
                )
                node.binary = image_bytes
                return node

        element = self._navigate_to_element(segments)

        return self._element_to_node(element, path, depth)

    def _element_to_node(
        self, element, path: str, depth: int
    ) -> DocumentNode:
        """Convert an lxml element to a DocumentNode."""
        node = DocumentNode(path=path)

        tag = element.tag
        # Strip namespace prefix
        local_tag = tag.split("}")[-1] if "}" in tag else tag

        text = self._get_element_text(element)
        node.text = text if text else None
        node.preview = _truncate(text) if text else None

        if local_tag == "body":
            node.type = "body"
        elif local_tag == "p":
            node.type = "paragraph"
            node.style = self._get_paragraph_style(element)
        elif local_tag == "tbl":
            node.type = "table"
            # Count rows
            rows = element.findall(qn("w:tr"))
            node.child_count = len(rows)
        elif local_tag == "tr":
            node.type = "row"
            cells = element.findall(qn("w:tc"))
            node.child_count = len(cells)
        elif local_tag == "tc":
            node.type = "cell"
        elif local_tag == "r":
            node.type = "run"
            node.format = self._get_run_format_dict(element)
        elif local_tag in ("document", "w:document"):
            node.type = "document"
        else:
            node.type = local_tag

        # Populate children based on depth
        if depth > 0:
            node.children = self._get_children(element, path, depth - 1)
            node.child_count = len(node.children)

        return node

    def _get_children(
        self, element, parent_path: str, depth: int
    ) -> list[DocumentNode]:
        """Get child nodes of an element."""
        children: list[DocumentNode] = []
        tag = element.tag
        local_tag = tag.split("}")[-1] if "}" in tag else tag

        if local_tag == "body":
            idx_p = 0
            idx_t = 0
            for child in element:
                child_local = child.tag.split("}")[-1] if "}" in child.tag else child.tag
                if child_local == "p":
                    idx_p += 1
                    child_path = f"{parent_path}/p[{idx_p}]"
                elif child_local == "tbl":
                    idx_t += 1
                    child_path = f"{parent_path}/tbl[{idx_t}]"
                else:
                    continue
                children.append(
                    self._element_to_node(child, child_path, depth)
                )

        elif local_tag == "p":
            idx_r = 0
            for child in element:
                child_local = child.tag.split("}")[-1] if "}" in child.tag else child.tag
                if child_local == "r":
                    idx_r += 1
                    child_path = f"{parent_path}/r[{idx_r}]"
                    children.append(
                        self._element_to_node(child, child_path, depth)
                    )

        elif local_tag == "tbl":
            for i, row in enumerate(element.findall(qn("w:tr")), 1):
                row_path = f"{parent_path}/tr[{i}]"
                children.append(
                    self._element_to_node(row, row_path, depth)
                )

        elif local_tag == "tr":
            for i, cell in enumerate(element.findall(qn("w:tc")), 1):
                cell_path = f"{parent_path}/tc[{i}]"
                children.append(
                    self._element_to_node(cell, cell_path, depth)
                )

        return children

    def _get_run_format_dict(self, run_element) -> dict[str, Any]:
        """Get formatting properties of a run as a dictionary."""
        fmt: dict[str, Any] = {}
        rPr = run_element.find(qn("w:rPr"))
        if rPr is None:
            return fmt

        # Boolean formatting
        for prop, key in [
            ("bold", "w:b"),
            ("italic", "w:i"),
            ("underline", "w:u"),
            ("strike", "w:strike"),
            ("smallCaps", "w:smallCaps"),
            ("caps", "w:caps"),
        ]:
            el = rPr.find(qn(key))
            if el is not None:
                val = el.get(qn("w:val"))
                fmt[prop] = val != "0" if val is not None else True

        # Font
        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is not None:
            ascii_font = rFonts.get(qn("w:ascii"))
            if ascii_font:
                fmt["font"] = ascii_font
            hAnsi = rFonts.get(qn("w:hAnsi"))
            if hAnsi:
                fmt["font_hAnsi"] = hAnsi

        # Size
        sz = rPr.find(qn("w:sz"))
        if sz is not None:
            val = sz.get(qn("w:val"))
            if val:
                try:
                    fmt["size"] = int(val) / 2  # half-points to points
                except ValueError:
                    pass

        # Color
        color = rPr.find(qn("w:color"))
        if color is not None:
            val = color.get(qn("w:val"))
            if val:
                fmt["color"] = val

        # Highlight
        highlight = rPr.find(qn("w:highlight"))
        if highlight is not None:
            val = highlight.get(qn("w:val"))
            if val:
                fmt["highlight"] = val

        return fmt

    # -- query -----------------------------------------------------------

    def _iterate_all_paragraphs(self):
        """
        Yield (paragraph_element, path_string) for every paragraph in
        the document, including those nested inside tables.

        Paths follow the convention:
            /body/p[N]          – body-level paragraph
            /body/tbl[T]/tr[R]/tc[C]/p[N] – table cell paragraph
        """
        body = self._doc.element.body
        para_idx = 0

        # --- body-level paragraphs (non-table children) ---
        for element in body:
            if element.tag != qn("w:p"):
                continue
            para_idx += 1
            yield element, f"/body/p[{para_idx}]"

        # --- paragraphs inside tables ---
        tbl_idx = 0
        for element in body:
            if element.tag != qn("w:tbl"):
                continue
            tbl_idx += 1
            tr_idx = 0
            for tr in element.findall(qn("w:tr")):
                tr_idx += 1
                tc_idx = 0
                for tc in tr.findall(qn("w:tc")):
                    tc_idx += 1
                    cell_para_idx = 0
                    for p in tc.findall(qn("w:p")):
                        cell_para_idx += 1
                        para_idx += 1
                        path = (f"/body/tbl[{tbl_idx}]/tr[{tr_idx}]"
                                f"/tc[{tc_idx}]/p[{cell_para_idx}]")
                        yield p, path

    def _element_path_in_body(self, element) -> str | None:
        """Return a human-readable path for *element* within the body.

        Handles body-level paragraphs, table cell paragraphs, and falls
        back to a generic ``/body/...`` path for unusual structures.
        Returns ``None`` if *element* is ``None``.
        """
        if element is None:
            return None
        body = self._doc.element.body

        # Direct child of body → /body/p[N] or /body/tbl[N] ...
        if element.getparent() is body:
            idx = 0
            local = element.tag.split("}")[-1] if "}" in element.tag else element.tag
            for child in body:
                if child is element:
                    return f"/body/{local}[{idx + 1}]"
                if child.tag == element.tag:
                    idx += 1
            return f"/body/{local}[?]"

        # Walk up to find context
        chain: list[etree._Element] = []
        cur = element
        while cur is not None and cur is not body:
            chain.append(cur)
            cur = cur.getparent()
        chain.reverse()  # body → ... → element

        if not chain:
            return None

        # Try to build a path like /body/tbl[1]/tr[1]/tc[1]/p[1]
        if chain[0].tag == qn("w:p"):
            # Count body-level paragraphs
            idx = 0
            for child in body:
                if child.tag == qn("w:p"):
                    idx += 1
                if child is chain[0]:
                    return f"/body/p[{idx}]"

        # Table context
        if chain[0].tag == qn("w:tbl"):
            tbl_idx = 0
            for child in body:
                if child.tag == qn("w:tbl"):
                    tbl_idx += 1
                if child is chain[0]:
                    parts = [f"/body/tbl[{tbl_idx}]"]
                    tag_map = {qn("w:tr"): "tr", qn("w:tc"): "tc", qn("w:p"): "p"}
                    for seg in chain[1:]:
                        local = tag_map.get(seg.tag, seg.tag.split("}")[-1])
                        idx = 0
                        for sib in seg.getparent():
                            if sib.tag == seg.tag:
                                idx += 1
                            if sib is seg:
                                break
                        parts.append(f"/{local}[{idx}]")
                    return "".join(parts)

        # Fallback: generic path
        return "/body"

    def query(self, selector: str) -> list[DocumentNode]:
        """
        CSS-like selector query against document elements.

        Supported selectors:
            "paragraph" - all paragraphs
            "paragraph[style=Heading1]" - by style
            "paragraph:contains(text)" - by text content
            "table" - all tables
            "run:contains(text)" - runs containing text
            "picture" / "image" - all pictures (including in tables)
            "hyperlink" / "link" - all hyperlinks (including in tables)
        """
        results: list[DocumentNode] = []

        # Parse selector
        selector_type, attr_filter, contains_text = self._parse_selector(
            selector
        )

        if selector_type in ("paragraph", "p"):
            for element, path in self._iterate_all_paragraphs():
                if not self._matches_filter(
                    element, attr_filter, contains_text
                ):
                    continue
                results.append(
                    self._element_to_node(element, path, depth=0)
                )

        elif selector_type in ("table", "tbl"):
            idx = 0
            for element in self._doc.element.body:
                if element.tag != qn("w:tbl"):
                    continue
                idx += 1
                path = f"/body/tbl[{idx}]"

                if contains_text:
                    table_text = self._get_element_text(element)
                    if contains_text.lower() not in table_text.lower():
                        continue

                results.append(
                    self._element_to_node(element, path, depth=0)
                )

        elif selector_type in ("run", "r"):
            run_idx = 0
            for element, path in self._iterate_all_paragraphs():
                for child in element:
                    if child.tag == qn("w:r"):
                        run_idx += 1
                        run_path = f"{path}/r[{run_idx}]"
                        if contains_text:
                            run_text = self._get_element_text(child)
                            if (
                                contains_text.lower()
                                not in run_text.lower()
                            ):
                                continue
                        results.append(
                            self._element_to_node(
                                child, run_path, depth=0
                            )
                        )

        elif selector_type in ("section", "sections"):
            for i, section in enumerate(self._doc.sections, 1):
                path = f"/sections/section[{i}]"
                node = DocumentNode(
                    path=path,
                    type="section",
                    child_count=0,
                )
                results.append(node)

        elif selector_type in ("picture", "image", "img"):
            # Find all paragraphs containing inline images (body + tables)
            img_idx = 0
            for element, path in self._iterate_all_paragraphs():
                # Check for w:drawing elements (inline or anchor images)
                drawings = element.findall(".//" + qn("w:drawing"))
                if not drawings:
                    continue
                for _d_idx, drawing in enumerate(drawings, 1):
                    img_idx += 1
                    img_path = f"{path}/image[{img_idx}]"
                    # Try to extract image description
                    doc_pr = drawing.find(".//" + qn("wp:docPr"))
                    name = ""
                    if doc_pr is not None:
                        name = doc_pr.get("name", "")
                    node = DocumentNode(
                        path=img_path,
                        type="image",
                        text=name or None,
                        attributes={
                            "path": path,
                            "name": name,
                        },
                    )
                    results.append(node)

        elif selector_type in ("hyperlink", "hlink", "link"):
            # Deep-search the entire body for all hyperlink elements.
            # This catches hyperlinks in body paragraphs, table cells,
            # structured document tags (w:sdt), and any other container.
            hl_idx = 0
            for hl in self._doc.element.body.iter(qn("w:hyperlink")):
                hl_idx += 1
                # Locate the parent paragraph to build a meaningful path
                parent = hl.getparent()
                para_path = self._element_path_in_body(parent) or "/body"
                r_id = hl.get(qn("r:id"), "")
                text = self._get_element_text(hl)
                node = DocumentNode(
                    path=f"{para_path}/hyperlink[{hl_idx}]",
                    type="hyperlink",
                    text=text or None,
                    attributes={
                        "path": para_path,
                        "r_id": r_id,
                    },
                )
                results.append(node)
            # Also check for w:hlinkClick / a:hlinkClick in run rPr
            for hlink in self._doc.element.body.iter(qn("w:hlinkClick")):
                hl_idx += 1
                r = hlink.getparent()  # rPr
                if r is not None:
                    r_parent = r.getparent()  # w:r
                    para = r_parent.getparent() if r_parent is not None else None
                    para_path = self._element_path_in_body(para) if para is not None else "/body"
                    text = self._get_element_text(r_parent) if r_parent is not None else ""
                    r_id = hlink.get(qn("r:id"), "")
                else:
                    para_path = "/body"
                    text = ""
                    r_id = hlink.get(qn("r:id"), "")
                node = DocumentNode(
                    path=f"{para_path}/hyperlink[{hl_idx}]",
                    type="hyperlink",
                    text=text or None,
                    attributes={
                        "path": para_path,
                        "r_id": r_id,
                    },
                )
                results.append(node)
            A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
            for hlink in self._doc.element.body.iter(f"{{{A_NS}}}hlinkClick"):
                hl_idx += 1
                r = hlink.getparent()
                if r is not None:
                    r_parent = r.getparent()
                    para = r_parent.getparent() if r_parent is not None else None
                    para_path = self._element_path_in_body(para) if para is not None else "/body"
                    text = self._get_element_text(r_parent) if r_parent is not None else ""
                    r_id = hlink.get(qn("r:id"), "")
                else:
                    para_path = "/body"
                    text = ""
                    r_id = ""
                node = DocumentNode(
                    path=f"{para_path}/hyperlink[{hl_idx}]",
                    type="hyperlink",
                    text=text or None,
                    attributes={
                        "path": para_path,
                        "r_id": r_id,
                    },
                )
                results.append(node)

        return results

    def _parse_selector(self, selector: str):
        """
        Parse a CSS-like selector string.

        Returns:
            Tuple of (type, attr_filter, contains_text)
        """
        attr_filter: dict[str, str] | None = None
        contains_text: str | None = None

        # Extract :contains(text)
        contains_match = re.search(
            r":contains\(([^)]+)\)", selector
        )
        if contains_match:
            contains_text = contains_match.group(1)
            selector = selector[: contains_match.start()] + selector[
                contains_match.end():
            ]

        # Extract [attr=value]
        attr_match = re.search(r"\[([^\]=]+)=([^\]]+)\]", selector)
        if attr_match:
            attr_filter = {
                attr_match.group(1): attr_match.group(2)
            }
            selector = selector[: attr_match.start()] + selector[
                attr_match.end():
            ]

        selector_type = selector.strip().lower()
        return selector_type, attr_filter, contains_text

    def _matches_filter(
        self,
        element,
        attr_filter: dict[str, str] | None,
        contains_text: str | None,
    ) -> bool:
        """Check if element matches attribute filter and contains text."""
        if attr_filter:
            for attr, value in attr_filter.items():
                if attr == "style":
                    style = self._get_paragraph_style(element)
                    if not style or style.lower() != value.lower():
                        return False
                elif attr in ("bold", "italic", "underline", "strike"):
                    # Check formatting in any run of the paragraph
                    tag_map = {
                        "bold": "w:b", "italic": "w:i",
                        "underline": "w:u", "strike": "w:strike",
                    }
                    expected = value.lower() in ("true", "1", "yes")
                    has_fmt = self._element_has_format(element, tag_map[attr])
                    if has_fmt != expected:
                        return False
                else:
                    return False

        if contains_text:
            text = self._get_element_text(element)
            if contains_text.lower() not in text.lower():
                return False

        return True

    @staticmethod
    def _element_has_format(element, w_tag: str) -> bool:
        """Check if any run in a paragraph has the given formatting tag."""
        for r in element.findall(qn("w:r")):
            rPr = r.find(qn("w:rPr"))
            if rPr is not None and rPr.find(qn(w_tag)) is not None:
                return True
        return False

    # -- find_replace ----------------------------------------------------

    def find_replace(self, path: str, find_text: str, replace_text: str) -> int:
        """Find and replace text in the document (or subtree).

        When *path* is ``/``, ``/body``, or ``/document``, replaces in all
        paragraphs throughout the entire document.  For a specific paragraph
        path (``/p[N]`` or ``/body/p[N]``), replaces only within that
        paragraph.  For a run path, replaces only within that run.

        Returns the number of text nodes modified.
        """
        self._require_editable()
        count = 0
        lower_path = path.lower().strip().rstrip("/")

        if lower_path in ("", "/", "/body", "/document"):
            # Document-wide: iterate all paragraphs
            for para in self._doc.element.body.findall(qn("w:p")):
                count += self._find_replace_in_paragraph(para, find_text, replace_text)
            # Also search inside tables
            for tbl in self._doc.element.body.findall(qn("w:tbl")):
                for tr in tbl.findall(qn("w:tr")):
                    for tc in tr.findall(qn("w:tc")):
                        for para in tc.findall(qn("w:p")):
                            count += self._find_replace_in_paragraph(para, find_text, replace_text)
        elif re.match(r"^(?:body/)?p\[\d+\]$", lower_path):
            # Specific paragraph
            element = self._navigate_to_element(_parse_path(path))
            count = self._find_replace_in_paragraph(element, find_text, replace_text)
        elif re.match(r"^(?:body/)?p\[\d+\]/r\[\d+\]$", lower_path):
            # Specific run
            element = self._navigate_to_element(_parse_path(path))
            count = self._find_replace_in_run(element, find_text, replace_text)
        else:
            # Try generic navigation
            try:
                element = self._navigate_to_element(_parse_path(path))
                local_tag = element.tag.split("}")[-1] if "}" in element.tag else element.tag
                if local_tag == "p":
                    count = self._find_replace_in_paragraph(element, find_text, replace_text)
                elif local_tag == "r":
                    count = self._find_replace_in_run(element, find_text, replace_text)
            except Exception:
                pass

        if count > 0:
            self._mark_modified()
        return count

    def _find_replace_in_paragraph(self, para_element, find_text: str, replace_text: str) -> int:
        """Replace *find_text* with *replace_text* in all ``w:t`` elements of
        a paragraph.  Returns the number of text nodes modified."""
        count = 0
        for t in para_element.iter(qn("w:t")):
            if t.text and find_text in t.text:
                t.text = t.text.replace(find_text, replace_text)
                count += 1
        return count

    def _find_replace_in_run(self, run_element, find_text: str, replace_text: str) -> int:
        """Replace text in a single run's ``w:t`` elements."""
        count = 0
        for t in run_element.findall(qn("w:t")):
            if t.text and find_text in t.text:
                t.text = t.text.replace(find_text, replace_text)
                count += 1
        return count

    # -- set_props -------------------------------------------------------

    def set_props(
        self, path: str, properties: dict[str, str]
    ) -> list[str]:
        """
        Set properties at a document path.

        Supported properties:
            text, bold, italic, underline, strike, font, size,
            color, style, shading (cells only)

        Special path dispatching:
            /document - core properties (title, author, subject, etc.)
            /sections/section[N] - section properties
            /headers/header[N] - header text
            /footers/footer[N] - footer text
            /watermark - watermark properties
            /toc[N] - TOC properties
            /footnote[N] - footnote text
            /endnote[N] - endnote text
            /styles/style[N] - style properties
            /comments/comment[N] - comment text/author
            /fields/field[N] - field lock/unlock/update
            /sdt[N] - SDT value
            /i18n - internationalization settings
        """
        self._require_editable()
        unsupported: list[str] = []
        lower_path = path.lower()

        # ----------------------------------------------------------------
        # Special path dispatches via extension helpers
        # ----------------------------------------------------------------

        # -- /document: set core document properties -----------------------
        if lower_path == "/document":
            core_props = self._doc.core_properties
            for key, value in properties.items():
                if key in ("title", "name"):
                    core_props.title = value
                elif key in ("author", "creator", "last_modified_by"):
                    core_props.author = value
                elif key in ("subject", "description"):
                    core_props.subject = value
                elif key in ("keywords", "tags", "category"):
                    core_props.keywords = value
                elif key == "comments":
                    core_props.comments = value
                elif key in ("created", "creation_date"):
                    try:
                        from datetime import datetime
                        core_props.created = datetime.fromisoformat(value)
                    except (ValueError, ImportError):
                        unsupported.append(key)
                elif key in ("modified", "modification_date"):
                    try:
                        from datetime import datetime
                        core_props.modified = datetime.fromisoformat(value)
                    except (ValueError, ImportError):
                        unsupported.append(key)
                elif key == "revision":
                    try:
                        core_props.revision = int(value)
                    except ValueError:
                        unsupported.append(key)
                elif key == "category":
                    core_props.category = value
                elif key == "content_status":
                    core_props.content_status = value
                elif key == "identifier":
                    core_props.identifier = value
                elif key == "language":
                    core_props.language = value
                elif key == "version":
                    core_props.version = value
                elif key == "last_printed":
                    try:
                        from datetime import datetime
                        core_props.last_printed = datetime.fromisoformat(value)
                    except (ValueError, ImportError):
                        unsupported.append(key)
                else:
                    unsupported.append(key)
            self._mark_modified()
            return unsupported

        # -- /sections/section[N]: set section properties -----------------
        if lower_path.startswith("/sections/section["):
            from .word_extensions.sections import WordSectionHelper
            helper = WordSectionHelper(self._doc, self._file_path)
            m = re.search(r"section\[(\d+)\]", lower_path)
            if m:
                idx = int(m.group(1))
                kw = dict(properties)
                helper.set_section_properties(idx, **kw)
                self._mark_modified()
                return unsupported

        # -- /headers/header[N]: set header text --------------------------
        if lower_path.startswith("/headers/header["):
            from .word_extensions.headers_footers import WordHeaderFooterHelper
            helper = WordHeaderFooterHelper(self._doc, self._file_path)
            m = re.search(r"header\[(\d+)\]", lower_path)
            if m:
                idx = int(m.group(1)) - 1
                header_type = properties.get("header_type", "default")
                text = properties.get("text", None)
                helper.set_header(idx, header_type, text)
                self._mark_modified()
                return unsupported

        # -- /footers/footer[N]: set footer text --------------------------
        if lower_path.startswith("/footers/footer["):
            from .word_extensions.headers_footers import WordHeaderFooterHelper
            helper = WordHeaderFooterHelper(self._doc, self._file_path)
            m = re.search(r"footer\[(\d+)\]", lower_path)
            if m:
                idx = int(m.group(1)) - 1
                footer_type = properties.get("footer_type", "default")
                text = properties.get("text", None)
                helper.set_footer(idx, footer_type, text)
                self._mark_modified()
                return unsupported

        # -- /watermark: set watermark properties --------------------------
        if lower_path == "/watermark":
            from .word_extensions.watermark import WordWatermarkHelper
            helper = WordWatermarkHelper(self._doc, self._file_path)
            # Remove existing and re-add with new properties
            text = properties.get("text", "")
            font = properties.get("font", "Arial")
            size = int(properties.get("size", "48"))
            color = properties.get("color", "D0D0D0")
            opacity = float(properties.get("opacity", "0.5"))
            rotation = int(properties.get("rotation", "-45"))
            semitransparent = properties.get("semitransparent", "true").lower() in ("true", "1", "yes")
            helper.remove_watermark()
            helper.add_text_watermark(text, font, size, color, opacity, rotation, semitransparent)
            self._mark_modified()
            return unsupported

        # -- /toc[N]: update TOC ------------------------------------------
        if lower_path.startswith("/toc"):
            from .word_extensions.toc import WordTocHelper
            helper = WordTocHelper(self._doc, self._file_path)
            if properties.get("action") == "update" or properties.get("update") == "true":
                helper.update_toc()
            elif properties.get("action") == "remove" or properties.get("remove") == "true":
                helper.remove_toc()
            else:
                helper.update_toc()
            self._mark_modified()
            return unsupported

        # -- /footnote[N]: set footnote text ------------------------------
        if lower_path.startswith("/footnote["):
            m = re.search(r"footnote\[(\d+)\]", lower_path)
            if m:
                idx = int(m.group(1))
                text = properties.get("text", "")
                try:
                    footnotes_part = self._doc.part.package.part_related_by(
                        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes"
                    )
                    fn_list = footnotes_part._element.findall(qn("w:footnote"))
                    if idx < len(fn_list):
                        fn_el = fn_list[idx]
                        # Clear existing text and set new text
                        for child in list(fn_el):
                            if child.tag != qn("w:pPr"):
                                fn_el.remove(child)
                        p = parse_xml(
                            f'<w:p {nsdecls("w")}><w:r>'
                            f'<w:t xml:space="preserve">{text}</w:t>'
                            f'</w:r></w:p>'
                        )
                        fn_el.append(p)
                        self._mark_modified()
                    else:
                        unsupported.append("index")
                except Exception as exc:
                    raise CliException(
                        f"Failed to set footnote text: {exc}"
                    ) from exc
                return unsupported

        # -- /endnote[N]: set endnote text --------------------------------
        if lower_path.startswith("/endnote["):
            m = re.search(r"endnote\[(\d+)\]", lower_path)
            if m:
                idx = int(m.group(1))
                text = properties.get("text", "")
                try:
                    endnotes_part = self._doc.part.package.part_related_by(
                        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes"
                    )
                    en_list = endnotes_part._element.findall(qn("w:endnote"))
                    if idx < len(en_list):
                        en_el = en_list[idx]
                        for child in list(en_el):
                            if child.tag != qn("w:pPr"):
                                en_el.remove(child)
                        p = parse_xml(
                            f'<w:p {nsdecls("w")}><w:r>'
                            f'<w:t xml:space="preserve">{text}</w:t>'
                            f'</w:r></w:p>'
                        )
                        en_el.append(p)
                        self._mark_modified()
                    else:
                        unsupported.append("index")
                except Exception as exc:
                    raise CliException(
                        f"Failed to set endnote text: {exc}"
                    ) from exc
                return unsupported

        # -- /styles/style[N]: modify style properties -------------------
        if lower_path.startswith("/styles/style["):
            from .word_extensions.styles import WordStyleHelper
            helper = WordStyleHelper(self._doc, self._file_path)
            m = re.search(r"style\[(\d+)\]", lower_path)
            if m:
                idx = int(m.group(1))
                styles = helper.list_styles()
                if idx <= len(styles):
                    style_name = styles[idx - 1].get("name", "")
                    if style_name:
                        kw = dict(properties)
                        helper.modify_style(style_name, **kw)
                        self._mark_modified()
                else:
                    unsupported.append("index")
            return unsupported
        if lower_path == "/styles" and "name" in properties:
            from .word_extensions.styles import WordStyleHelper
            helper = WordStyleHelper(self._doc, self._file_path)
            style_name = properties.pop("name", "")
            if style_name:
                helper.modify_style(style_name, **properties)
                self._mark_modified()
            return unsupported

        # -- /comments/comment[N]: set comment text/author ----------------
        if lower_path.startswith("/comments/comment["):
            m = re.search(r"comment\[(\d+)\]", lower_path)
            if m:
                comment_id = int(m.group(1))
                from .word_extensions.comments import WordCommentHelper
                helper = WordCommentHelper(self._doc, self._file_path)
                if "text" in properties:
                    try:
                        comments_part = self._doc.part.package.part_related_by(
                            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
                        )
                        comment_list = comments_part._element.findall(qn("w:comment"))
                        for c in comment_list:
                            c_id = int(c.get(qn("w:id"), -1))
                            if c_id == comment_id:
                                # Set text on the last paragraph
                                paras = c.findall(qn("w:p"))
                                if paras:
                                    last_p = paras[-1]
                                    for child in list(last_p):
                                        if child.tag != qn("w:pPr"):
                                            last_p.remove(child)
                                    run = parse_xml(
                                        f'<w:r {nsdecls("w")}>'
                                        f'<w:t xml:space="preserve">{properties["text"]}</w:t>'
                                        f'</w:r>'
                                    )
                                    last_p.append(run)
                                break
                        self._mark_modified()
                    except Exception as exc:
                        raise CliException(
                            f"Failed to set comment: {exc}"
                        ) from exc
                if "author" in properties:
                    try:
                        comments_part = self._doc.part.package.part_related_by(
                            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
                        )
                        comment_list = comments_part._element.findall(qn("w:comment"))
                        for c in comment_list:
                            c_id = int(c.get(qn("w:id"), -1))
                            if c_id == comment_id:
                                c.set(qn("w:author"), properties["author"])
                                break
                        self._mark_modified()
                    except Exception:
                        unsupported.append("author")
                return unsupported

        # -- /fields/field[N]: field lock/unlock/update --------------------
        if lower_path.startswith("/fields/field["):
            from .word_extensions.fields import WordFieldHelper
            helper = WordFieldHelper(self._doc, self._file_path)
            m = re.search(r"field\[(\d+)\]", lower_path)
            if m:
                field_idx = m.group(1)
                field_path = f"/fields/field[{field_idx}]"
                action = properties.get("action", "")
                if action == "lock" or properties.get("lock") == "true":
                    helper.lock_field(field_path)
                elif action == "unlock" or properties.get("unlock") == "true":
                    helper.unlock_field(field_path)
                elif action == "update" or properties.get("update") == "true":
                    helper.update_fields()
                self._mark_modified()
            return unsupported

        # -- /sdt[N]: set SDT value --------------------------------------
        if lower_path.startswith("/sdt["):
            from .word_extensions.sdt import WordSdtHelper
            helper = WordSdtHelper(self._doc, self._file_path)
            value = properties.get("value", "")
            helper.set_sdt_value(path, value)
            self._mark_modified()
            return unsupported

        # -- /i18n: set internationalization properties -------------------
        if lower_path == "/i18n":
            from .word_extensions.i18n import WordI18nHelper
            helper = WordI18nHelper(self._doc, self._file_path)
            if "latin_font" in properties or "east_asian_font" in properties or "complex_script_font" in properties:
                helper.set_doc_defaults(
                    latin_font=properties.get("latin_font"),
                    east_asian_font=properties.get("east_asian_font"),
                    complex_script_font=properties.get("complex_script_font"),
                    latin_lang=properties.get("latin_lang"),
                    east_asian_lang=properties.get("east_asian_lang"),
                    complex_script_lang=properties.get("complex_script_lang"),
                )
            elif "paragraph_path" in properties and "direction" in properties:
                helper.set_paragraph_direction(
                    properties["paragraph_path"],
                    properties["direction"],
                )
            elif "run_path" in properties:
                helper.set_run_language(
                    path=properties["run_path"],
                    latin_lang=properties.get("latin_lang"),
                    east_asian_lang=properties.get("east_asian_lang"),
                    complex_script_lang=properties.get("complex_script_lang"),
                )
            else:
                unsupported = list(properties.keys())
            self._mark_modified()
            return unsupported

        # -- /bookmark[name]: set bookmark text ---------------------------
        if lower_path.startswith("/bookmark["):
            from .word_extensions.bookmarks import WordBookmarkHelper
            helper = WordBookmarkHelper(self._doc, self._file_path)
            m = re.search(r"bookmark\[([^\]]+)\]", path)
            if m:
                name = m.group(1)
                text = properties.get("text", None)
                # Bookmark text is embedded in the paragraph; re-add to update
                if text is not None:
                    existing = helper.get_bookmark(name)
                    if existing and existing.get("paragraph_path"):
                        helper.remove_bookmark(name)
                        helper.add_bookmark(
                            existing["paragraph_path"], name, text
                        )
                        self._mark_modified()
            return unsupported

        # ----------------------------------------------------------------
        # Default: navigate to element and set properties on it
        # ----------------------------------------------------------------
        segments = _parse_path(path)
        element = self._navigate_to_element(segments)

        tag = element.tag
        local_tag = tag.split("}")[-1] if "}" in tag else tag

        if local_tag == "r":
            unsupported = self._set_run_props(element, properties)
        elif local_tag == "p":
            unsupported = self._set_paragraph_props(
                element, properties
            )
        elif local_tag == "tc":
            unsupported = self._set_cell_props(element, properties)
        else:
            unsupported = list(properties.keys())

        self._mark_modified()
        return unsupported

    def _set_run_props(
        self, run_element, properties: dict[str, str]
    ) -> list[str]:
        """Set formatting properties on a run."""
        unsupported: list[str] = []

        rPr = run_element.find(qn("w:rPr"))
        if rPr is None:
            rPr = parse_xml(f"<w:rPr {nsdecls('w')}></w:rPr>")
            run_element.insert(0, rPr)

        for key, value in properties.items():
            if key == "bold":
                self._set_boolean_prop(rPr, "w:b", value)
            elif key == "italic":
                self._set_boolean_prop(rPr, "w:i", value)
            elif key == "underline":
                self._set_underline_prop(rPr, value)
            elif key == "strike":
                self._set_boolean_prop(rPr, "w:strike", value)
            elif key == "font" or key == "font-name" or key == "font-family":
                self._set_font_prop(rPr, value)
            elif key == "size" or key == "font-size":
                self._set_size_prop(rPr, value)
            elif key == "color" or key == "font-color":
                self._set_color_prop(rPr, value)
            elif key == "text":
                self._set_run_text(run_element, value)
            else:
                unsupported.append(key)

        return unsupported

    def _set_boolean_prop(
        self, rPr, qname: str, value: str
    ) -> None:
        """Set a boolean formatting property on run properties."""
        el = rPr.find(qn(qname))
        if value.lower() in ("true", "1", "yes"):
            if el is None:
                el = parse_xml(f"<w:{qname.split(':')[-1]} {nsdecls('w')}/>")
                rPr.append(el)
            else:
                # Remove w:val attribute to indicate True (default)
                if el.get(qn("w:val")) is not None:
                    del el.attrib[qn("w:val")]
        else:
            if el is not None:
                el.set(qn("w:val"), "0")

    def _set_underline_prop(self, rPr, value: str) -> None:
        """Set underline property."""
        el = rPr.find(qn("w:u"))
        if value.lower() in ("false", "0", "no", "none"):
            if el is not None:
                el.set(qn("w:val"), "none")
        else:
            if el is None:
                el = parse_xml(
                    f'<w:u {nsdecls("w")} w:val="single"/>'
                )
                rPr.append(el)
            else:
                el.set(qn("w:val"), value.lower())

    def _set_font_prop(self, rPr, value: str) -> None:
        """Set font family."""
        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is None:
            rFonts = parse_xml(
                f'<w:rFonts {nsdecls("w")} w:ascii="{value}" '
                f'w:hAnsi="{value}"/>'
            )
            rPr.append(rFonts)
        else:
            rFonts.set(qn("w:ascii"), value)
            rFonts.set(qn("w:hAnsi"), value)

    def _set_size_prop(self, rPr, value: str) -> None:
        """Set font size (value in points, stored in half-points)."""
        try:
            pt = float(value)
            half_pt = str(int(pt * 2))
        except ValueError:
            return

        sz = rPr.find(qn("w:sz"))
        if sz is None:
            sz = parse_xml(
                f'<w:sz {nsdecls("w")} w:val="{half_pt}"/>'
            )
            rPr.append(sz)
        else:
            sz.set(qn("w:val"), half_pt)

        # Also set szCs for consistency
        szCs = rPr.find(qn("w:szCs"))
        if szCs is None:
            szCs = parse_xml(
                f'<w:szCs {nsdecls("w")} w:val="{half_pt}"/>'
            )
            rPr.append(szCs)
        else:
            szCs.set(qn("w:val"), half_pt)

    def _set_color_prop(self, rPr, value: str) -> None:
        """Set font color (hex value, e.g. 'FF0000')."""
        color = value.lstrip("#")
        el = rPr.find(qn("w:color"))
        if el is None:
            el = parse_xml(
                f'<w:color {nsdecls("w")} w:val="{color}"/>'
            )
            rPr.append(el)
        else:
            el.set(qn("w:val"), color)

    def _set_run_text(self, run_element, text: str) -> None:
        """Replace text content of a run."""
        # Remove all existing text elements
        for t in run_element.findall(qn("w:t")):
            run_element.remove(t)

        # Add new text element
        t = parse_xml(
            f'<w:t {nsdecls("w")} xml:space="preserve">{text}</w:t>'
        )
        run_element.append(t)

    def _set_paragraph_props(
        self, para_element, properties: dict[str, str]
    ) -> list[str]:
        """Set properties on a paragraph element."""
        unsupported: list[str] = []

        pPr = para_element.find(qn("w:pPr"))
        if pPr is None:
            pPr = parse_xml(f"<w:pPr {nsdecls('w')}></w:pPr>")
            para_element.insert(0, pPr)

        # Separate run-level formatting props from paragraph-level props
        _RUN_PROPS = {
            "bold", "italic", "underline", "strike", "font",
            "font-name", "font-family", "size", "font-size",
            "color", "font-color",
        }
        run_props: dict[str, str] = {}
        for key, value in properties.items():
            if key == "style":
                self._set_paragraph_style(para_element, value)
            elif key == "text":
                self._set_paragraph_text(para_element, value)
            elif key in ("alignment", "align"):
                self._set_alignment(pPr, value)
            elif key in ("spacing_before", "spaceBefore"):
                self._set_spacing(pPr, "before", value)
            elif key in ("spacing_after", "spaceAfter"):
                self._set_spacing(pPr, "after", value)
            elif key in _RUN_PROPS:
                run_props[key] = value
            else:
                unsupported.append(key)

        # Apply run-level formatting to all runs in the paragraph
        if run_props:
            runs = para_element.findall(qn("w:r"))
            if not runs:
                # Create a default run if paragraph has no runs
                run = parse_xml(f"<w:r {nsdecls('w')}><w:t {nsdecls('w')}/></w:r>")
                para_element.append(run)
                runs = [run]
            for run_el in runs:
                self._set_run_props(run_el, run_props)

        return unsupported

    def _set_paragraph_style(self, para_element, style_name: str) -> None:
        """Set paragraph style."""
        pPr = para_element.find(qn("w:pPr"))
        if pPr is None:
            pPr = parse_xml(f"<w:pPr {nsdecls('w')}></w:pPr>")
            para_element.insert(0, pPr)

        pStyle = pPr.find(qn("w:pStyle"))
        if pStyle is None:
            pStyle = parse_xml(
                f'<w:pStyle {nsdecls("w")} w:val="{style_name}"/>'
            )
            pPr.append(pStyle)
        else:
            pStyle.set(qn("w:val"), style_name)

    def _set_paragraph_text(self, para_element, text: str) -> None:
        """Replace all runs in a paragraph with a single run containing text."""
        # Remove all existing children
        for child in list(para_element):
            if child.tag != qn("w:pPr"):
                para_element.remove(child)

        # Add a new run with the text
        run = parse_xml(f"<w:r {nsdecls('w')}><w:t xml:space=\"preserve\">{text}</w:t></w:r>")
        para_element.append(run)

    def _set_alignment(self, pPr, value: str) -> None:
        """Set paragraph alignment."""
        jc = pPr.find(qn("w:jc"))
        align_map = {
            "left": "left",
            "center": "center",
            "right": "right",
            "justify": "both",
            "both": "both",
        }
        val = align_map.get(value.lower())
        if not val:
            return

        if jc is None:
            jc = parse_xml(
                f'<w:jc {nsdecls("w")} w:val="{val}"/>'
            )
            pPr.append(jc)
        else:
            jc.set(qn("w:val"), val)

    def _set_spacing(self, pPr, position: str, value: str) -> None:
        """Set paragraph spacing (value in twips)."""
        spacing = pPr.find(qn("w:spacing"))
        try:
            twips = int(float(value) * 20)  # points to twips
        except (ValueError, TypeError):
            return

        attr = "w:before" if position == "before" else "w:after"
        if spacing is None:
            spacing_xml = f'<w:spacing {nsdecls("w")} {attr}="{twips}"/>'
            spacing = parse_xml(spacing_xml)
            pPr.append(spacing)
        else:
            spacing.set(qn(attr), str(twips))

    def _set_cell_props(
        self, cell_element, properties: dict[str, str]
    ) -> list[str]:
        """Set properties on a table cell."""
        unsupported: list[str] = []

        for key, value in properties.items():
            if key in ("shading", "background", "bgcolor"):
                self._set_cell_shading(cell_element, value)
            elif key == "text":
                self._set_cell_text(cell_element, value)
            else:
                unsupported.append(key)

        return unsupported

    def _set_cell_shading(self, cell_element, color: str) -> None:
        """Set cell background/shading color."""
        tcPr = cell_element.find(qn("w:tcPr"))
        if tcPr is None:
            tcPr = parse_xml(f"<w:tcPr {nsdecls('w')}></w:tcPr>")
            cell_element.insert(0, tcPr)

        shd = tcPr.find(qn("w:shd"))
        color = color.lstrip("#")
        if shd is None:
            shd = parse_xml(
                f'<w:shd {nsdecls("w")} w:fill="{color}" '
                f'w:val="clear"/>'
            )
            tcPr.append(shd)
        else:
            shd.set(qn("w:fill"), color)
            shd.set(qn("w:val"), "clear")

    def _set_cell_text(self, cell_element, text: str) -> None:
        """Set cell text content."""
        # Remove all existing paragraphs
        for child in list(cell_element):
            if child.tag == qn("w:p"):
                cell_element.remove(child)

        # Add a new paragraph with text
        p = parse_xml(
            f'<w:p {nsdecls("w")}><w:r><w:t xml:space="preserve">'
            f"{text}</w:t></w:r></w:p>"
        )
        cell_element.append(p)

    # -- add -------------------------------------------------------------

    def add(
        self,
        parent_path: str,
        type: str,  # noqa: A002
        position: dict | None = None,
        properties: dict[str, str] | None = None,
    ) -> str:
        """
        Add an element to the document.

        Supported types: paragraph, run, table, row, column, cell, image,
        section, equation, chart, ole, comment, bookmark, hyperlink,
        footnote, endnote, toc, style, num, header, footer,
        pagebreak, columnbreak, break, sdt, watermark, textbox,
        shape, formfield, tab.

        Args:
            parent_path: Path of the parent element.
            type: Type of element to add.
            position: Position specification (index, after, before).
            properties: Initial properties for the new element.

        Returns:
            Path of the newly created element.
        """
        self._require_editable()
        properties = properties or {}
        type_lower = type.lower()

        # ----------------------------------------------------------------
        # Extension helper dispatches (no parent element navigation needed)
        # ----------------------------------------------------------------

        # Resolve paragraph path for helpers that need a specific paragraph
        para_path = self._resolve_paragraph_path(parent_path)

        # -- equation / formula / math ------------------------------------
        if type_lower in ("equation", "formula", "math"):
            from .word_extensions.equations import WordEquationHelper
            helper = WordEquationHelper(self._doc, self._file_path)
            eq_text = properties.get("text", properties.get("equation", "E=mc^2"))
            display_mode = properties.get("display_mode", "false").lower() in ("true", "1", "yes")
            result = helper.add_equation(para_path, eq_text, display_mode)
            self._mark_modified()
            return result

        # -- comment ----------------------------------------------------
        if type_lower == "comment":
            from .word_extensions.comments import WordCommentHelper
            helper = WordCommentHelper(self._doc, self._file_path)
            text = properties.get("text", "")
            author = properties.get("author", "OfficeCLI")
            date = properties.get("date", None)
            result = helper.add_comment(para_path, text, author, date)
            self._mark_modified()
            return result

        # -- bookmark ---------------------------------------------------
        if type_lower == "bookmark":
            from .word_extensions.bookmarks import WordBookmarkHelper
            helper = WordBookmarkHelper(self._doc, self._file_path)
            name = properties.get("name", properties.get("bookmark_name", ""))
            text = properties.get("text", None)
            if not name:
                raise CliException("Bookmark 'name' property is required")
            result = helper.add_bookmark(para_path, name, text)
            self._mark_modified()
            return result

        # -- hyperlink / link ---------------------------------------------
        if type_lower in ("hyperlink", "link"):
            from .word_extensions.hyperlinks import WordHyperlinkHelper
            helper = WordHyperlinkHelper(self._doc, self._file_path)
            text = properties.get("text", "")
            url = properties.get("url", properties.get("href", ""))
            tooltip = properties.get("tooltip", None)
            result = helper.add_hyperlink(para_path, text, url, tooltip)
            self._mark_modified()
            return result

        # -- footnote ---------------------------------------------------
        if type_lower == "footnote":
            from .word_extensions.footnotes import WordFootnoteHelper
            helper = WordFootnoteHelper(self._doc, self._file_path)
            text = properties.get("text", "")
            result = helper.add_footnote(para_path, text)
            self._mark_modified()
            return result

        # -- endnote ----------------------------------------------------
        if type_lower == "endnote":
            from .word_extensions.footnotes import WordFootnoteHelper
            helper = WordFootnoteHelper(self._doc, self._file_path)
            text = properties.get("text", "")
            result = helper.add_endnote(para_path, text)
            self._mark_modified()
            return result

        # -- toc / tableofcontents ---------------------------------------
        if type_lower in ("toc", "tableofcontents"):
            from .word_extensions.toc import WordTocHelper
            helper = WordTocHelper(self._doc, self._file_path)
            heading_range = properties.get("heading_range", "1-3")
            styles_str = properties.get("styles", None)
            styles = styles_str.split(",") if styles_str else None
            include_page_numbers = properties.get("include_page_numbers", "true").lower() in ("true", "1", "yes")
            tab_leader = properties.get("tab_leader", "dot")
            title = properties.get("title", "Table of Contents")
            result = helper.add_toc(para_path, heading_range, styles, include_page_numbers, tab_leader, title)
            self._mark_modified()
            return result

        # -- style ------------------------------------------------------
        if type_lower == "style":
            from .word_extensions.styles import WordStyleHelper
            helper = WordStyleHelper(self._doc, self._file_path)
            name = properties.get("name", properties.get("style_name", ""))
            base_style = properties.get("base_style", "Normal")
            style_type = properties.get("style_type", properties.get("type", "paragraph"))
            # Collect extra keyword properties
            kw = {k: v for k, v in properties.items()
                   if k not in ("name", "style_name", "base_style", "style_type", "type")}
            if not name:
                raise CliException("Style 'name' property is required")
            result = helper.create_style(name, base_style, style_type, **kw)
            self._mark_modified()
            return result

        # -- header -----------------------------------------------------
        if type_lower == "header":
            from .word_extensions.headers_footers import WordHeaderFooterHelper
            helper = WordHeaderFooterHelper(self._doc, self._file_path)
            section_index = int(properties.get("section_index", properties.get("section", "1"))) - 1
            header_type = properties.get("header_type", "default")
            text = properties.get("text", None)
            helper.set_header(section_index, header_type, text)
            self._mark_modified()
            return f"/headers/header[{section_index + 1}]"

        # -- footer -----------------------------------------------------
        if type_lower == "footer":
            from .word_extensions.headers_footers import WordHeaderFooterHelper
            helper = WordHeaderFooterHelper(self._doc, self._file_path)
            section_index = int(properties.get("section_index", properties.get("section", "1"))) - 1
            footer_type = properties.get("footer_type", "default")
            text = properties.get("text", None)
            helper.set_footer(section_index, footer_type, text)
            self._mark_modified()
            return f"/footers/footer[{section_index + 1}]"

        # -- watermark --------------------------------------------------
        if type_lower == "watermark":
            from .word_extensions.watermark import WordWatermarkHelper
            helper = WordWatermarkHelper(self._doc, self._file_path)
            text = properties.get("text", "")
            font = properties.get("font", "Arial")
            size = int(properties.get("size", "48"))
            color = properties.get("color", "D0D0D0")
            opacity = float(properties.get("opacity", "0.5"))
            rotation = int(properties.get("rotation", "-45"))
            semitransparent = properties.get("semitransparent", "true").lower() in ("true", "1", "yes")
            helper.add_text_watermark(text, font, size, color, opacity, rotation, semitransparent)
            self._mark_modified()
            return "/watermark"

        # -- formfield --------------------------------------------------
        if type_lower == "formfield":
            from .word_extensions.form_fields import WordFormFieldHelper
            helper = WordFormFieldHelper(self._doc, self._file_path)
            field_type = properties.get("field_type", properties.get("type", "text"))
            name = properties.get("name", "")
            if field_type == "checkbox":
                default_checked = properties.get("default_checked", "false").lower() in ("true", "1", "yes")
                size = int(properties.get("size", "12"))
                checked = properties.get("checked", None)
                if checked is not None:
                    checked = checked.lower() in ("true", "1", "yes")
                result = helper.add_checkbox(para_path, name, default_checked, size, checked)
            elif field_type == "dropdown":
                options_str = properties.get("options", "")
                options = [o.strip() for o in options_str.split(",") if o.strip()]
                default = properties.get("default", None)
                result = helper.add_dropdown(para_path, name, options, default)
            else:
                # text field
                default_value = properties.get("default_value", "")
                max_length = properties.get("max_length", None)
                max_length = int(max_length) if max_length else None
                fmt = properties.get("format", None)
                text_type = properties.get("text_type", "regular")
                result = helper.add_text_field(para_path, name, default_value, max_length, fmt, text_type)
            self._mark_modified()
            return result

        # -- field (merge field, page number, etc.) ----------------------
        if type_lower == "field":
            from .word_extensions.fields import WordFieldHelper
            helper = WordFieldHelper(self._doc, self._file_path)
            field_type = properties.get("field_type", properties.get("type", ""))
            field_props = None
            fmt = properties.get("format", None)
            result = helper.add_field(para_path, field_type, field_props, fmt)
            self._mark_modified()
            return result

        # -- sdt / contentcontrol ----------------------------------------
        if type_lower in ("sdt", "contentcontrol"):
            from .word_extensions.sdt import WordSdtHelper
            helper = WordSdtHelper(self._doc, self._file_path)
            sdt_type = properties.get("sdt_type", properties.get("type", "text"))
            tag = properties.get("tag", None)
            title = properties.get("title", None)
            placeholder_text = properties.get("placeholder_text", None)
            lock = properties.get("lock", None)
            color = properties.get("color", None)
            result = helper.add_sdt(parent_path, sdt_type, tag, title, placeholder_text, None, lock, color)
            self._mark_modified()
            return result

        # ----------------------------------------------------------------
        # Section helper dispatch
        # ----------------------------------------------------------------

        # -- section (via WordSectionHelper for rich properties) ----------
        if type_lower in ("section", "sectionbreak"):
            from .word_extensions.sections import WordSectionHelper
            helper = WordSectionHelper(self._doc, self._file_path)
            section_type = properties.get("section_type", properties.get("break", "nextPage"))
            orientation = properties.get("orientation", "portrait")
            columns = int(properties.get("columns", "1"))
            column_spacing = properties.get("column_spacing", None)
            column_spacing = int(column_spacing) if column_spacing else None
            gutter = properties.get("gutter", None)
            gutter = int(gutter) if gutter else None
            page_size = None
            if "page_width" in properties or "page_height" in properties:
                page_size = {}
                if "page_width" in properties:
                    page_size["width"] = properties["page_width"]
                if "page_height" in properties:
                    page_size["height"] = properties["page_height"]
            margins = None
            margin_keys = ["margin_top", "margin_bottom", "margin_left", "margin_right"]
            if any(k in properties for k in margin_keys):
                margins = {k.replace("margin_", ""): properties[k] for k in margin_keys if k in properties}
            result = helper.add_section(section_type, page_size, margins, orientation, columns, column_spacing, gutter)
            self._mark_modified()
            return result

        # ----------------------------------------------------------------
        # Built-in structural types (require parent element navigation)
        # ----------------------------------------------------------------

        segments = _parse_path(parent_path)
        parent_element = self._navigate_to_element(segments)

        resolved_index = self._resolve_position(
            parent_element, position
        )

        if type_lower in ("paragraph", "p"):
            return self._add_paragraph(
                parent_element, parent_path, resolved_index, properties
            )
        elif type_lower in ("run", "r"):
            return self._add_run(
                parent_element, parent_path, resolved_index, properties
            )
        elif type_lower in ("table", "tbl"):
            return self._add_table(
                parent_element, parent_path, resolved_index, properties
            )
        elif type_lower in ("row", "tr"):
            return self._add_row(
                parent_element, parent_path, resolved_index, properties
            )
        elif type_lower in ("image", "picture", "img"):
            return self._add_image(
                parent_element, parent_path, resolved_index, properties
            )

        # -- col / column: add column to existing table -------------------
        elif type_lower in ("col", "column"):
            return self._add_column(
                parent_element, parent_path, resolved_index, properties
            )

        # -- cell / tc: add cell to existing row --------------------------
        elif type_lower in ("cell", "tc"):
            return self._add_cell(
                parent_element, parent_path, resolved_index, properties
            )

        # -- tab / tabstop: add tab stop to paragraph --------------------
        elif type_lower in ("tab", "tabstop"):
            return self._add_tab_stop(
                parent_element, parent_path, resolved_index, properties
            )

        # -- pagebreak / columnbreak / break -----------------------------
        elif type_lower in ("pagebreak", "columnbreak", "break"):
            return self._add_break(
                parent_element, parent_path, resolved_index, properties
            )

        # -- chart ------------------------------------------------------
        elif type_lower == "chart":
            return self._add_chart(
                parent_element, parent_path, resolved_index, properties
            )

        # -- ole / oleobject / object / embed ---------------------------
        elif type_lower in ("ole", "oleobject", "object", "embed"):
            return self._add_ole(
                parent_element, parent_path, resolved_index, properties
            )

        # -- textbox / txbx ---------------------------------------------
        elif type_lower in ("textbox", "txbx"):
            return self._add_textbox(
                parent_element, parent_path, resolved_index, properties
            )

        # -- shape / sp -------------------------------------------------
        elif type_lower in ("shape", "sp"):
            return self._add_shape(
                parent_element, parent_path, resolved_index, properties
            )

        # -- num: add numbering definition ------------------------------
        elif type_lower == "num":
            return self._add_numbering(properties)

        # -- ptab / positionaltab: add positional tab to paragraph --
        elif type_lower in ("ptab", "positionaltab"):
            p = self._navigate_to_element(segments)
            r_xml = f'<w:r {nsdecls("w")}><w:ptab w:alignment="left" w:relativeTo="margin"/></w:r>'
            r = parse_xml(r_xml)
            p.append(r)
            self._mark_modified()
            return self._compute_new_path(parent_element, parent_path, "ptab")

        # -- abstractnum: create a numbering definition via XML -----
        elif type_lower == "abstractnum":
            abstract_num_id = properties.get("id", str(len(list(self._doc.element.iter(qn('w:abstractNum')))) + 1))
            xml = (f'<w:abstractNum w:abstractNumId="{abstract_num_id}" {nsdecls("w")}>'
                   f'<w:lvl w:ilvl="0"><w:start w:val="1"/>'
                   f'<w:numFmt w:val="decimal"/>'
                   f'<w:pStyle w:val="ListParagraph"/>'
                   f'</w:lvl></w:abstractNum>')
            elem = etree.fromstring(xml)
            numbering = self._doc.element.find(qn('w:numbering'))
            if numbering is None:
                numbering = etree.SubElement(self._doc.element, qn('w:numbering'))
            numbering.append(elem)
            self._mark_modified()
            return f"/numbering/abstractnum[{abstract_num_id}]"

        # -- lvl / level: add a level to an existing abstractNum -----
        elif type_lower in ("lvl", "level"):
            from lxml import etree as _et
            parent_num_id = properties.get("abstractnum_id", "")
            level = properties.get("level", "0")
            fmt = properties.get("format", "decimal")
            text = properties.get("text", "%1.")
            start = properties.get("start", "1")
            lvl_xml = (f'<w:lvl {nsdecls("w")} w:ilvl="{level}">'
                        f'<w:start w:val="{start}"/>'
                        f'<w:numFmt w:val="{fmt}"/>'
                        f'<w:lvlText w:val="{text}"/>'
                        f'</w:lvl>')
            lvl_elem = _et.fromstring(lvl_xml)
            numbering = self._doc.element.find(qn('w:numbering'))
            if numbering is not None:
                for anum in numbering.findall(qn('w:abstractNum')):
                    an_id = anum.get(qn('w:abstractNumId'), '')
                    if an_id == str(parent_num_id):
                        anum.append(lvl_elem)
                        break
            self._mark_modified()
            return f"/numbering/abstractnum[{parent_num_id}]/lvl[{level}]"

        # -- ins / del / moveto / movefrom: revision markers ----------
        elif type_lower in ("ins", "del", "moveto", "movefrom"):
            from lxml import etree as _et
            tag_map = {"ins": "w:ins", "del": "w:del", "moveto": "w:moveTo", "movefrom": "w:moveFrom"}
            ns = tag_map[type_lower]
            author = properties.get("author", "OfficeCLI")
            date = properties.get("date", datetime.datetime.now().isoformat())
            rev_count = len(list(self._doc.element.iter(qn(ns)))) + 1
            xml = (f'<{ns} w:id="{rev_count}" w:author="{author}" w:date="{date}" {nsdecls("w")}>'
                   f'<w:r><w:t>{properties.get("text", "")}</w:t></w:r>'
                   f'</{ns}>')
            elem = _et.fromstring(xml)
            parent_element.append(elem)
            self._mark_modified()
            return self._compute_new_path(parent_element, parent_path, type_lower)

        # -- commentrangestart / commentrangeend / commentreference -
        elif type_lower in ("commentrangestart", "commentrangeend", "commentreference"):
            from lxml import etree as _et
            comment_id = properties.get("id", "0")
            tag_map = {
                "commentrangestart": "w:commentRangeStart",
                "commentrangeend": "w:commentRangeEnd",
                "commentreference": "w:commentReference",
            }
            tag = tag_map[type_lower]
            xml = f'<{tag} w:id="{comment_id}" {nsdecls("w")}/>'
            elem = _et.fromstring(xml)
            parent_element.append(elem)
            self._mark_modified()
            return self._compute_new_path(parent_element, parent_path, type_lower)

        else:
            raise CliException(f"Unknown element type: {type}")

    def _resolve_position(
        self, parent_element, position: dict | None
    ) -> int | None:
        """
        Resolve position specification to an insertion index.

        Returns None to append at end, or a 0-based index.
        """
        if position is None:
            return None

        if position.get("index") is not None:
            return int(position["index"])

        if position.get("after") is not None:
            after_path = position["after"]
            segs = _parse_path(after_path)
            after_element = self._navigate_to_element(segs)
            # Find index of the element among parent's children
            for i, child in enumerate(parent_element):
                if child is after_element:
                    return i + 1
            return None

        if position.get("before") is not None:
            before_path = position["before"]
            segs = _parse_path(before_path)
            before_element = self._navigate_to_element(segs)
            for i, child in enumerate(parent_element):
                if child is before_element:
                    return i
            return None

        return None

    def _add_paragraph(
        self,
        parent_element,
        parent_path: str,
        index: int | None,
        properties: dict[str, str],
    ) -> str:
        """Add a paragraph to a parent element."""
        text = properties.get("text", "")
        style = properties.get("style", "")

        # Create paragraph XML
        if style:
            p_xml = (
                f'<w:p {nsdecls("w")}>'
                f'<w:pPr><w:pStyle w:val="{style}"/></w:pPr>'
                f'<w:r><w:t xml:space="preserve">{text}</w:t></w:r>'
                f"</w:p>"
            )
        else:
            p_xml = (
                f'<w:p {nsdecls("w")}>'
                f'<w:r><w:t xml:space="preserve">{text}</w:t></w:r>'
                f"</w:p>"
            )

        new_para = parse_xml(p_xml)

        if index is not None:
            parent_element.insert(index, new_para)
        else:
            parent_element.append(new_para)

        self._mark_modified()

        # Calculate the new path
        return self._compute_new_path(parent_element, parent_path, "p")

    def _add_run(
        self,
        parent_element,
        parent_path: str,
        index: int | None,
        properties: dict[str, str],
    ) -> str:
        """Add a run to a paragraph."""
        text = properties.get("text", "")

        run_xml = (
            f'<w:r {nsdecls("w")}>'
            f'<w:t xml:space="preserve">{text}</w:t>'
            f"</w:r>"
        )
        new_run = parse_xml(run_xml)

        # Apply formatting if specified
        for key in ("bold", "italic", "underline", "strike", "font", "size", "color"):
            if key in properties:
                pass  # Will be applied after insertion

        if index is not None:
            parent_element.insert(index, new_run)
        else:
            parent_element.append(new_run)

        # Apply formatting
        if properties:
            self._set_run_props(new_run, properties)

        self._mark_modified()

        # Calculate path
        run_count = len(
            [c for c in parent_element if c.tag == qn("w:r")]
        )
        return f"{parent_path}/r[{run_count}]"

    def _add_table(
        self,
        parent_element,
        parent_path: str,
        index: int | None,
        properties: dict[str, str],
    ) -> str:
        """Add a table to a parent element."""
        rows = int(properties.get("rows", "3"))
        cols = int(properties.get("cols", "3"))

        # Build table XML
        table_parts = [f'<w:tbl {nsdecls("w")}>']

        # Table properties
        table_parts.append(
            '<w:tblPr><w:tblStyle w:val="TableGrid"/>'
            '<w:tblW w:w="0" w:type="auto"/>'
            "</w:tblPr>"
        )

        # Table grid
        table_parts.append("<w:tblGrid>")
        for _ in range(cols):
            table_parts.append(f'<w:gridCol w:w="2400"/>')
        table_parts.append("</w:tblGrid>")

        # Rows
        for _ in range(rows):
            table_parts.append("<w:tr>")
            for _ in range(cols):
                table_parts.append(
                    "<w:tc><w:p><w:r><w:t></w:t></w:r></w:p></w:tc>"
                )
            table_parts.append("</w:tr>")

        table_parts.append("</w:tbl>")
        table_xml = "".join(table_parts)

        new_table = parse_xml(table_xml)

        if index is not None:
            parent_element.insert(index, new_table)
        else:
            parent_element.append(new_table)

        self._mark_modified()

        return self._compute_new_path(parent_element, parent_path, "tbl")

    def _add_row(
        self,
        parent_element,
        parent_path: str,
        index: int | None,
        properties: dict[str, str],
    ) -> str:
        """Add a row to a table."""
        # Determine column count from existing rows
        existing_rows = parent_element.findall(qn("w:tr"))
        if existing_rows:
            first_row = existing_rows[0]
            col_count = len(first_row.findall(qn("w:tc")))
        else:
            col_count = int(properties.get("cols", "3"))

        # Build row XML
        row_parts = [f'<w:tr {nsdecls("w")}>']
        for _ in range(col_count):
            row_parts.append(
                "<w:tc><w:p><w:r><w:t></w:t></w:r></w:p></w:tc>"
            )
        row_parts.append("</w:tr>")

        new_row = parse_xml("".join(row_parts))

        if index is not None:
            parent_element.insert(index, new_row)
        else:
            parent_element.append(new_row)

        self._mark_modified()

        row_count = len(parent_element.findall(qn("w:tr")))
        return f"{parent_path}/tr[{row_count}]"

    def _add_image(
        self,
        parent_element,
        parent_path: str,
        index: int | None,
        properties: dict[str, str],
    ) -> str:
        """Add an image to a paragraph."""
        image_path = properties.get("path", properties.get("src", properties.get("file", "")))
        width = properties.get("width", "")
        height = properties.get("height", "")

        if not image_path or not os.path.isfile(image_path):
            raise CliException(
                f"Image file not found or 'path'/'src' property missing: "
                f"{image_path}"
            )

        # Parse width/height with unit support
        def _parse_dim(val: str):
            if not val:
                return None
            w_val = re.sub(r'[a-zA-Z]+$', '', val.strip())
            w_unit = re.search(r'[a-zA-Z]+$', val.strip())
            try:
                w_num = float(w_val)
            except ValueError:
                return None
            if w_num is not None and w_unit:
                unit = w_unit.group().lower()
                if unit == "px":
                    return Emu(int(w_num * 9525))
                elif unit in ("in", "inch"):
                    return Inches(w_num)
                elif unit == "cm":
                    return Cm(w_num)
                elif unit in ("pt", "point"):
                    return Pt(w_num)
                elif unit == "mm":
                    return Emu(int(w_num * 360000))
                else:
                    return Inches(w_num)
            elif w_num is not None:
                return Inches(w_num)
            return None

        w_kwarg = _parse_dim(width)
        h_kwarg = _parse_dim(height)

        # Use doc.add_picture() — this is the only reliable way in python-docx
        # It creates a new paragraph with the inline image at the end of the body.
        try:
            kwargs = {}
            if w_kwarg is not None:
                kwargs["width"] = w_kwarg
            if h_kwarg is not None:
                kwargs["height"] = h_kwarg
            inline_shape = self._doc.add_picture(image_path, **kwargs)
        except Exception as exc:
            raise CliException(
                f"Failed to add image: {exc}"
            ) from exc

        # doc.add_picture() appended a new <w:p> at the end of the body.
        # The inline shape's XML hierarchy is: CT_Inline -> w:drawing -> w:r -> w:p
        # Navigate up to find the paragraph element.
        new_para_elem = None
        try:
            drawing_el = inline_shape._inline.getparent()
            if drawing_el is not None:
                run_el = drawing_el.getparent()
                if run_el is not None:
                    new_para_elem = run_el.getparent()
        except Exception:
            pass
        if new_para_elem is None:
            self._mark_modified()
            return self._compute_new_path(parent_element, parent_path, "p")

        body = self._doc.element.body
        parent_tag = parent_element.tag.split("}")[-1] if "}" in parent_element.tag else parent_element.tag

        if parent_tag == "body":
            # parent is the document body — insert at index or after last child
            if index is not None:
                body.remove(new_para_elem)
                body.insert(index, new_para_elem)
            # else: leave at end (doc.add_picture default)
        else:
            # parent is a specific element (e.g. table cell) — move the para
            body.remove(new_para_elem)
            if index is not None:
                parent_element.insert(index, new_para_elem)
            else:
                parent_element.append(new_para_elem)

        self._mark_modified()
        return self._compute_new_path(parent_element, parent_path, "p")

    def _find_paragraph_for_element(self, element):
        """Find the python-docx Paragraph wrapping an lxml element."""
        for para in self._doc.paragraphs:
            if para._element is element:
                return para
        return None

    def _add_section(self, properties: dict[str, str]) -> str:
        """Add a section break."""
        section_count = len(self._doc.sections)

        # Add a section break to the last paragraph
        paragraphs = self._doc.paragraphs
        if paragraphs:
            last_para = paragraphs[-1]
            # Add a continuous or new page section break
            break_type = properties.get("break", "next_page")
            if break_type in ("continuous", "continuous"):
                last_para._element.addnext(
                    parse_xml(
                        f'<w:p {nsdecls("w")}>'
                        f'<w:pPr><w:sectPr>'
                        f'<w:type w:val="continuous"/>'
                        f"</w:sectPr></w:pPr></w:p>"
                    )
                )
            else:
                last_para._element.addnext(
                    parse_xml(
                        f'<w:p {nsdecls("w")}>'
                        f'<w:pPr><w:sectPr>'
                        f"</w:sectPr></w:pPr></w:p>"
                    )
                )

        self._mark_modified()
        return f"/sections/section[{section_count + 1}]"

    def _add_column(
        self,
        table_element,
        parent_path: str,
        index: int | None,
        properties: dict[str, str],
    ) -> str:
        """Add a column to an existing table."""
        rows = table_element.findall(qn("w:tr"))
        if not rows:
            raise CliException("Cannot add column: table has no rows")

        new_cell_xml = (
            f'<w:tc {nsdecls("w")}>'
            f'<w:p><w:r><w:t></w:t></w:r></w:p>'
            f'</w:tc>'
        )
        new_cell = parse_xml(new_cell_xml)

        for row in rows:
            cell_copy = copy.deepcopy(new_cell)
            if index is not None:
                row.insert(index, cell_copy)
            else:
                row.append(cell_copy)

        # Add gridCol
        tblPr = table_element.find(qn("w:tblPr"))
        if tblPr is not None:
            tblGrid = tblPr.find(qn("w:tblGrid"))
        else:
            tblGrid = table_element.find(qn("w:tblGrid"))
        if tblGrid is not None:
            new_col = parse_xml(f'<w:gridCol {nsdecls("w")} w:w="2400"/>')
            if index is not None:
                tblGrid.insert(index, new_col)
            else:
                tblGrid.append(new_col)

        self._mark_modified()
        col_count = len(rows[0].findall(qn("w:tc"))) if rows else 1
        return f"{parent_path}/col[{col_count}]"

    def _add_cell(
        self,
        row_element,
        parent_path: str,
        index: int | None,
        properties: dict[str, str],
    ) -> str:
        """Add a cell to an existing row."""
        text = properties.get("text", "")
        new_cell_xml = (
            f'<w:tc {nsdecls("w")}>'
            f'<w:p><w:r><w:t xml:space="preserve">{text}</w:t></w:r></w:p>'
            f'</w:tc>'
        )
        new_cell = parse_xml(new_cell_xml)

        if index is not None:
            row_element.insert(index, new_cell)
        else:
            row_element.append(new_cell)

        self._mark_modified()
        cell_count = len(row_element.findall(qn("w:tc")))
        return f"{parent_path}/tc[{cell_count}]"

    def _add_tab_stop(
        self,
        para_element,
        parent_path: str,
        index: int | None,
        properties: dict[str, str],
    ) -> str:
        """Add a tab stop to a paragraph."""
        pPr = para_element.find(qn("w:pPr"))
        if pPr is None:
            pPr = parse_xml(f"<w:pPr {nsdecls('w')}></w:pPr>")
            para_element.insert(0, pPr)

        tabs = pPr.find(qn("w:tabs"))
        if tabs is None:
            tabs = parse_xml(f"<w:tabs {nsdecls('w')}></w:tabs>")
            pPr.append(tabs)

        tab_pos = properties.get("position", properties.get("pos", "3600"))
        tab_val = properties.get("val", properties.get("type", "left"))
        tab_leader = properties.get("leader", "none")

        tab_xml = (
            f'<w:tab {nsdecls("w")} w:val="{tab_val}" '
            f'w:pos="{tab_pos}" w:leader="{tab_leader}"/>'
        )
        new_tab = parse_xml(tab_xml)
        tabs.append(new_tab)

        self._mark_modified()
        return f"{parent_path}/tab"

    def _add_break(
        self,
        parent_element,
        parent_path: str,
        index: int | None,
        properties: dict[str, str],
    ) -> str:
        """Add a page break, column break, or section break to a paragraph."""
        break_type = properties.get("break_type", properties.get("type", "page"))

        # Map common names
        type_map = {
            "page": "page",
            "pagebreak": "page",
            "column": "column",
            "columnbreak": "column",
            "section": "nextPage",
            "nextpage": "nextPage",
            "continuous": "continuous",
            "evenodd": "evenPage",
            "evenpage": "evenPage",
        }
        w_type = type_map.get(break_type.lower(), break_type.lower())

        # Add as a run with a break element inside the paragraph
        break_xml = (
            f'<w:r {nsdecls("w")}>'
            f'<w:br w:type="{w_type}"/>'
            f'</w:r>'
        )
        new_break = parse_xml(break_xml)

        if index is not None:
            parent_element.insert(index, new_break)
        else:
            parent_element.append(new_break)

        self._mark_modified()
        return f"{parent_path}/break"

    def _add_chart(
        self,
        parent_element,
        parent_path: str,
        index: int | None,
        properties: dict[str, str],
    ) -> str:
        """Add an inline chart to the document.

        Creates a proper chart part with sample data, linked to the
        document via relationships, so the chart renders in Word.
        """
        chart_type = properties.get("chart_type", properties.get("type", "bar")).lower()
        title = properties.get("title", "Chart")
        width_emu = int(properties.get("width", "4800000"))
        height_emu = int(properties.get("height", "3000000"))
        categories = properties.get("categories", "")
        values = properties.get("values", "")
        series_names = properties.get("series", "")

        # Map chart type to OOXML c:chart type
        _CHART_TYPE_MAP = {
            "bar": "bar", "column": "col", "col": "col",
            "line": "line", "pie": "pie", "area": "area",
            "doughnut": "doughnut", "scatter": "scatter", "radar": "radar",
            "bar3d": "bar3D", "column3d": "col3D", "col3d": "col3D",
            "line3d": "line3D", "pie3d": "pie3D",
        }
        ooxml_type = _CHART_TYPE_MAP.get(chart_type, "bar")

        # Build chart data
        if categories:
            cat_list = [c.strip() for c in categories.split(",") if c.strip()]
        else:
            cat_list = ["Q1", "Q2", "Q3", "Q4"]

        if values:
            val_list = [float(v.strip()) for v in values.split(",") if v.strip()]
        else:
            val_list = [10, 20, 30, 40]

        if series_names:
            ser_names = [s.strip() for s in series_names.split(",") if s.strip()]
        else:
            ser_names = ["Series 1"]

        # Pad categories/values to match
        while len(val_list) < len(cat_list):
            val_list.append(0)
        while len(cat_list) < len(val_list):
            cat_list.append(f"Cat{len(cat_list)+1}")

        chart_xml = self._build_chart_xml(ooxml_type, title, cat_list, val_list, ser_names)

        # Create a chart part and add it to the package
        from docx.opc.part import Part as OpcPart
        from docx.opc.packuri import PackURI

        chart_partname = f"/word/charts/chart_{abs(hash(title)) % 100000}.xml"
        chart_content_type = (
            "application/vnd.openxmlformats-officedocument."
            "drawingml.chart+xml"
        )
        chart_part = OpcPart(
            PackURI(chart_partname),
            chart_content_type,
            blob=chart_xml,
            package=self._doc.part.package,
        )

        # Register the part in the package
        pkg = self._doc.part.package
        pkg.parts.append(chart_part)

        doc_part = self._doc.part
        rId = doc_part.relate_to(
            chart_part,
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart",
        )

        # Build inline drawing XML with the real rId
        doc_pr_id = str(abs(hash(rId)) % 100000)
        drawing_xml = (
            f'<w:r {nsdecls("w")}>'
            f'<w:rPr/>'
            f'<w:drawing>'
            f'<wp:inline distT="0" distB="0" distL="0" distR="0"'
            f' xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">'
            f'<wp:extent cx="{width_emu}" cy="{height_emu}"/>'
            f'<wp:effectExtent l="0" t="0" r="0" b="0"/>'
            f'<wp:docPr id="{doc_pr_id}" name="{title}"/>'
            f'<wp:cNvGraphicFramePr>'
            f'<a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
            f' noChangeAspect="1"/>'
            f'</wp:cNvGraphicFramePr>'
            f'<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            f'<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">'
            f'<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"'
            f' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
            f' r:id="{rId}"/>'
            f'</a:graphicData></a:graphic>'
            f'</wp:inline>'
            f'</w:drawing>'
            f'</w:r>'
        )

        new_run = parse_xml(drawing_xml)

        # Ensure we have a paragraph to contain the run
        # If parent is body, create a new paragraph
        local_tag = parent_element.tag.split("}")[-1] if "}" in parent_element.tag else parent_element.tag
        if local_tag == "body":
            p_xml = f'<w:p {nsdecls("w")}></w:p>'
            new_para = parse_xml(p_xml)
            new_para.append(new_run)
            if index is not None:
                parent_element.insert(index, new_para)
            else:
                parent_element.append(new_para)
        else:
            if index is not None:
                parent_element.insert(index, new_run)
            else:
                parent_element.append(new_run)

        self._mark_modified()
        return f"{parent_path}/chart"

    def _build_chart_xml(
        self, chart_type: str, title: str,
        categories: list[str], values: list[float],
        series_names: list[str],
    ) -> bytes:
        """Build a complete chart XML package (chart.xml) as bytes.

        Returns the raw XML bytes for use with ``part.relate_to()``.
        """
        cat_refs = "".join(
            f'<c:pt idx="{i}"><c:v>{c}</c:v></c:pt>'
            for i, c in enumerate(categories)
        )
        val_refs = "".join(
            f'<c:pt idx="{i}"><c:v>{v}</c:v></c:pt>'
            for i, v in enumerate(values)
        )

        # Choose element based on chart type
        if chart_type in ("bar", "col", "bar3d", "col3d", "column3d"):
            plot_elem = (
                f'<c:barChart>'
                f'<c:barDir val="col"/>'
                f'<c:grouping val="clustered"/>'
                f'<c:varyColors val="0"/>'
                f'<c:ser><c:idx val="0"/><c:order val="0"/>'
                f'<c:tx><c:strRef><c:f>Sheet1!$B$1</c:f>'
                f'<c:strCache><c:ptCount val="1"/>'
                f'<c:pt idx="0"><c:v>{series_names[0]}</c:v></c:pt>'
                f'</c:strCache></c:strRef></c:tx>'
                f'<c:cat><c:strRef><c:f>Sheet1!$A$2:$A${len(categories)+1}</c:f>'
                f'<c:strCache><c:ptCount val="{len(categories)}"/>{cat_refs}</c:strCache></c:strRef></c:cat>'
                f'<c:val><c:numRef><c:f>Sheet1!$B$2:$B${len(values)+1}</c:f>'
                f'<c:numCache><c:ptCount val="{len(values)}"/>{val_refs}</c:numCache></c:numRef></c:val>'
                f'</c:ser>'
                f'<c:axId val="111111111"/><c:axId val="222222222"/>'
                f'</c:barChart>'
            )
        elif chart_type == "line":
            plot_elem = (
                f'<c:lineChart>'
                f'<c:grouping val="standard"/>'
                f'<c:varyColors val="0"/>'
                f'<c:ser><c:idx val="0"/><c:order val="0"/>'
                f'<c:tx><c:strRef><c:f>Sheet1!$B$1</c:f>'
                f'<c:strCache><c:ptCount val="1"/>'
                f'<c:pt idx="0"><c:v>{series_names[0]}</c:v></c:pt>'
                f'</c:strCache></c:strRef></c:tx>'
                f'<c:cat><c:strRef><c:f>Sheet1!$A$2:$A${len(categories)+1}</c:f>'
                f'<c:strCache><c:ptCount val="{len(categories)}"/>{cat_refs}</c:strCache></c:strRef></c:cat>'
                f'<c:val><c:numRef><c:f>Sheet1!$B$2:$B${len(values)+1}</c:f>'
                f'<c:numCache><c:ptCount val="{len(values)}"/>{val_refs}</c:numCache></c:numRef></c:val>'
                f'<c:smooth val="0"/>'
                f'</c:ser>'
                f'<c:axId val="111111111"/><c:axId val="222222222"/>'
                f'</c:lineChart>'
            )
        elif chart_type == "pie":
            plot_elem = (
                f'<c:pieChart>'
                f'<c:varyColors val="1"/>'
                f'<c:ser><c:idx val="0"/><c:order val="0"/>'
                f'<c:tx><c:strRef><c:f>Sheet1!$B$1</c:f>'
                f'<c:strCache><c:ptCount val="1"/>'
                f'<c:pt idx="0"><c:v>{series_names[0]}</c:v></c:pt>'
                f'</c:strCache></c:strRef></c:tx>'
                f'<c:cat><c:strRef><c:f>Sheet1!$A$2:$A${len(categories)+1}</c:f>'
                f'<c:strCache><c:ptCount val="{len(categories)}"/>{cat_refs}</c:strCache></c:strRef></c:cat>'
                f'<c:val><c:numRef><c:f>Sheet1!$B$2:$B${len(values)+1}</c:f>'
                f'<c:numCache><c:ptCount val="{len(values)}"/>{val_refs}</c:numCache></c:numRef></c:val>'
                f'</c:ser>'
                f'</c:pieChart>'
            )
        elif chart_type == "area":
            plot_elem = (
                f'<c:areaChart>'
                f'<c:grouping val="standard"/>'
                f'<c:varyColors val="0"/>'
                f'<c:ser><c:idx val="0"/><c:order val="0"/>'
                f'<c:tx><c:strRef><c:f>Sheet1!$B$1</c:f>'
                f'<c:strCache><c:ptCount val="1"/>'
                f'<c:pt idx="0"><c:v>{series_names[0]}</c:v></c:pt>'
                f'</c:strCache></c:strRef></c:tx>'
                f'<c:cat><c:strRef><c:f>Sheet1!$A$2:$A${len(categories)+1}</c:f>'
                f'<c:strCache><c:ptCount val="{len(categories)}"/>{cat_refs}</c:strCache></c:strRef></c:cat>'
                f'<c:val><c:numRef><c:f>Sheet1!$B$2:$B${len(values)+1}</c:f>'
                f'<c:numCache><c:ptCount val="{len(values)}"/>{val_refs}</c:numCache></c:numRef></c:val>'
                f'</c:ser>'
                f'<c:axId val="111111111"/><c:axId val="222222222"/>'
                f'</c:areaChart>'
            )
        elif chart_type == "doughnut":
            plot_elem = (
                f'<c:doughnutChart>'
                f'<c:varyColors val="1"/>'
                f'<c:ser><c:idx val="0"/><c:order val="0"/>'
                f'<c:tx><c:strRef><c:f>Sheet1!$B$1</c:f>'
                f'<c:strCache><c:ptCount val="1"/>'
                f'<c:pt idx="0"><c:v>{series_names[0]}</c:v></c:pt>'
                f'</c:strCache></c:strRef></c:tx>'
                f'<c:cat><c:strRef><c:f>Sheet1!$A$2:$A${len(categories)+1}</c:f>'
                f'<c:strCache><c:ptCount val="{len(categories)}"/>{cat_refs}</c:strCache></c:strRef></c:cat>'
                f'<c:val><c:numRef><c:f>Sheet1!$B$2:$B${len(values)+1}</c:f>'
                f'<c:numCache><c:ptCount val="{len(values)}"/>{val_refs}</c:numCache></c:numRef></c:val>'
                f'<c:holeSize val="50"/>'
                f'</c:ser>'
                f'</c:doughnutChart>'
            )
        else:
            plot_elem = (
                f'<c:barChart>'
                f'<c:barDir val="col"/>'
                f'<c:grouping val="clustered"/>'
                f'<c:varyColors val="0"/>'
                f'<c:ser><c:idx val="0"/><c:order val="0"/>'
                f'<c:tx><c:strRef><c:f>Sheet1!$B$1</c:f>'
                f'<c:strCache><c:ptCount val="1"/>'
                f'<c:pt idx="0"><c:v>{series_names[0]}</c:v></c:pt>'
                f'</c:strCache></c:strRef></c:tx>'
                f'<c:cat><c:strRef><c:f>Sheet1!$A$2:$A${len(categories)+1}</c:f>'
                f'<c:strCache><c:ptCount val="{len(categories)}"/>{cat_refs}</c:strCache></c:strRef></c:cat>'
                f'<c:val><c:numRef><c:f>Sheet1!$B$2:$B${len(values)+1}</c:f>'
                f'<c:numCache><c:ptCount val="{len(values)}"/>{val_refs}</c:numCache></c:numRef></c:val>'
                f'</c:ser>'
                f'<c:axId val="111111111"/><c:axId val="222222222"/>'
                f'</c:barChart>'
            )

        # Axis elements (used by bar/line/area)
        axis_xml = ""
        if chart_type not in ("pie", "doughnut"):
            axis_xml = (
                f'<c:catAx>'
                f'<c:axId val="111111111"/>'
                f'<c:scaling><c:orientation val="minMax"/></c:scaling>'
                f'<c:delete val="0"/>'
                f'<c:axPos val="b"/>'
                f'<c:crossAx val="222222222"/>'
                f'</c:catAx>'
                f'<c:valAx>'
                f'<c:axId val="222222222"/>'
                f'<c:scaling><c:orientation val="minMax"/></c:scaling>'
                f'<c:delete val="0"/>'
                f'<c:axPos val="l"/>'
                f'<c:crossAx val="111111111"/>'
                f'</c:valAx>'
            )

        full_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"'
            ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
            ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            f'<c:chart>'
            f'<c:title><c:tx><c:rich><c:bodyPr/><c:lstStyle/>'
            f'<c:p><c:r><c:t>{title}</c:t></c:r></c:p>'
            f'</c:rich></c:tx></c:title>'
            f'<c:autoTitleDeleted val="0"/>'
            f'<c:plotArea>'
            f'{plot_elem}'
            f'{axis_xml}'
            f'</c:plotArea>'
            f'<c:legend><c:legendPos val="b"/></c:legend>'
            f'<c:plotVisOnly val="1"/>'
            f'</c:chart>'
            '</c:chartSpace>'
        )
        return full_xml.encode("utf-8")

    def _add_ole(
        self,
        parent_element,
        parent_path: str,
        index: int | None,
        properties: dict[str, str],
    ) -> str:
        """Add an OLE/embedded object to a paragraph."""
        prog_id = properties.get("prog_id", "Package")
        ole_path = properties.get("path", "")
        width = properties.get("width", "4800000")
        height = properties.get("height", "3600000")

        if not ole_path:
            raise CliException("OLE 'path' property is required")

        # Create OLE object XML structure
        ole_xml = (
            f'<w:r {nsdecls("w")}>'
            f'<w:object '
            f'drawAspect="content" dxaOrig="{width}" dyaOrig="{height}" '
            f'oleDrawAspect="content" '
            f'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            f'<o:OLEObject '
            f'Type="Embed" ProgID="{prog_id}" ShapeID="_x0000_s1026" '
            f'DrawAspect="Content" ObjectID="_1234567890" '
            f'xmlns:o="urn:schemas-microsoft-com:office:office"/>'
            f'</w:object>'
            f'</w:r>'
        )

        try:
            new_ole = parse_xml(ole_xml)
        except Exception as exc:
            raise CliException(
                f"Failed to create OLE element: {exc}"
            ) from exc

        if index is not None:
            parent_element.insert(index, new_ole)
        else:
            parent_element.append(new_ole)

        self._mark_modified()
        return f"{parent_path}/ole"

    def _add_textbox(
        self,
        parent_element,
        parent_path: str,
        index: int | None,
        properties: dict[str, str],
    ) -> str:
        """Add a textbox via VML shape to a paragraph."""
        text = properties.get("text", "")
        width = properties.get("width", "4800000")
        height = properties.get("height", "3600000")

        txbx_xml = (
            f'<w:r {nsdecls("w")}>'
            f'<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
            f'<mc:Choice Requires="wps">'
            f'<w:drawing>'
            f'<wp:inline distT="0" distB="0" distL="0" distR="0"'
            f' xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">'
            f'<wp:extent cx="{width}" cy="{height}"/>'
            f'<wp:effectExtent l="0" t="0" r="0" b="0"/>'
            f'<wp:docPr id="1" name="TextBox 1"/>'
            f'<wp:cNvGraphicFramePr/>'
            f'<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            f'<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
            f'<wps:txbx xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
            f'<wps:bodyPr/><wps:lstStyle/>'
            f'<w:p><w:r><w:t xml:space="preserve">{text}</w:t></w:r></w:p>'
            f'</wps:txbx>'
            f'</a:graphicData></a:graphic>'
            f'</wp:inline>'
            f'</w:drawing>'
            f'</mc:Choice>'
            f'<mc:Fallback>'
            f'<w:p/>'
            f'</mc:Fallback>'
            f'</mc:AlternateContent>'
            f'</w:r>'
        )

        try:
            new_txbx = parse_xml(txbx_xml)
        except Exception as exc:
            raise CliException(
                f"Failed to create textbox element: {exc}"
            ) from exc

        if index is not None:
            parent_element.insert(index, new_txbx)
        else:
            parent_element.append(new_txbx)

        self._mark_modified()
        return f"{parent_path}/textbox"

    def _add_shape(
        self,
        parent_element,
        parent_path: str,
        index: int | None,
        properties: dict[str, str],
    ) -> str:
        """Add a VML shape to a paragraph."""
        shape_type = properties.get("shape_type", properties.get("type", "rectangle"))
        width = properties.get("width", "4800000")
        height = properties.get("height", "3600000")

        # Create an inline shape drawing element
        sp_xml = (
            f'<w:r {nsdecls("w")}>'
            f'<w:drawing>'
            f'<wp:inline distT="0" distB="0" distL="0" distR="0"'
            f' xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">'
            f'<wp:extent cx="{width}" cy="{height}"/>'
            f'<wp:effectExtent l="0" t="0" r="0" b="0"/>'
            f'<wp:docPr id="1" name="Shape 1"/>'
            f'<wp:cNvGraphicFramePr><a:graphicFrameLocks'
            f' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
            f' noChangeAspect="1"/></wp:cNvGraphicFramePr>'
            f'<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            f'<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">'
            f'<wsp:wsp xmlns:wsp="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
            f'<wsp:cNvSpPr txBox="0"/>'
            f'<wsp:spPr>'
            f'<a:prstGeom prst="{shape_type}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            f'<a:avLst/>'
            f'</a:prstGeom>'
            f'<a:solidFill xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            f'<a:srgbClr val="4472C4"/>'
            f'</a:solidFill>'
            f'</wsp:spPr>'
            f'</wsp:wsp>'
            f'</a:graphicData></a:graphic>'
            f'</wp:inline>'
            f'</w:drawing>'
            f'</w:r>'
        )

        try:
            new_shape = parse_xml(sp_xml)
        except Exception as exc:
            raise CliException(
                f"Failed to create shape element: {exc}"
            ) from exc

        if index is not None:
            parent_element.insert(index, new_shape)
        else:
            parent_element.append(new_shape)

        self._mark_modified()
        return f"{parent_path}/shape"

    def _add_numbering(self, properties: dict[str, str]) -> str:
        """Add a numbering definition to the document."""
        num_id = properties.get("id", properties.get("num_id", ""))
        abstract_num_id = properties.get("abstract_num_id", "0")

        # Access the numbering part
        try:
            numbering_part = self._doc.part.numbering_part
            numbering_el = numbering_part._element
        except AttributeError:
            # numbering part may not exist yet; create it
            raise CliException(
                "Cannot add numbering: document has no numbering part. "
                "Add a numbered paragraph first to initialize numbering."
            )

        abstract_num_xml = (
            f'<w:abstractNum {nsdecls("w")} w:abstractNumId="{abstract_num_id}">'
            f'<w:multiLevelType w:val="multilevel"/>'
            f'<w:lvl w:ilvl="0"><w:start w:val="1"/>'
            f'<w:numFmt w:val="decimal"/>'
            f'<w:pStyle w:val="ListParagraph"/>'
            f'<w:lvlText w:val="%1."/>'
            f'<w:lvlJc w:val="left"/>'
            f'</w:lvl>'
            f'</w:abstractNum>'
        )
        new_abstract_num = parse_xml(abstract_num_xml)
        numbering_el.append(new_abstract_num)

        num_xml = (
            f'<w:num {nsdecls("w")} w:numId="{num_id}">'
            f'<w:abstractNumId w:val="{abstract_num_id}"/>'
            f'</w:num>'
        )
        new_num = parse_xml(num_xml)
        numbering_el.append(new_num)

        self._mark_modified()
        return f"/numbering/num[{num_id}]"

    def _compute_new_path(
        self, parent_element, parent_path: str, element_tag: str
    ) -> str:
        """Compute the path of a newly inserted element."""
        if element_tag == "p":
            count = 0
            for child in parent_element:
                local = child.tag.split("}")[-1] if "}" in child.tag else child.tag
                if local == "p":
                    count += 1
            return f"{parent_path}/p[{count}]"
        elif element_tag == "tbl":
            count = 0
            for child in parent_element:
                local = child.tag.split("}")[-1] if "}" in child.tag else child.tag
                if local == "tbl":
                    count += 1
            return f"{parent_path}/tbl[{count}]"
        return f"{parent_path}/new"

    # -- remove ----------------------------------------------------------

    def remove(
        self,
        path: str,
        properties: dict[str, str] | None = None,
    ) -> str | None:
        """
        Remove an element at the given path.

        Supports removal of:
          - Standard body elements (paragraphs, tables, rows, cells, runs)
          - /bookmark[name] - remove a bookmark
          - /comment[id] - remove a comment
          - /footnote[N] - remove a footnote
          - /endnote[N] - remove an endnote
          - /watermark - remove watermark
          - /toc - remove table of contents
          - /hyperlink[N] - remove a hyperlink
          - /field[N] - remove a field
          - /equation[N] - remove an equation
          - /image[N] - remove an image
          - /sdt[N] - remove a structured document tag

        Returns a warning message if applicable, or None.
        """
        self._require_editable()
        lower_path = path.lower()

        # ----------------------------------------------------------------
        # Special path dispatches via extension helpers
        # ----------------------------------------------------------------

        # -- /bookmark[name]: remove bookmark -----------------------------
        if lower_path.startswith("/bookmark["):
            from .word_extensions.bookmarks import WordBookmarkHelper
            helper = WordBookmarkHelper(self._doc, self._file_path)
            m = re.search(r"bookmark\[([^\]]+)\]", path)
            if m:
                name = m.group(1)
                helper.remove_bookmark(name)
                self._mark_modified()
                return None
            raise CliException(f"Invalid bookmark path: {path}")

        # -- /comment[id]: remove comment ----------------------------------
        if lower_path.startswith("/comment[") or lower_path.startswith("/comments/comment["):
            from .word_extensions.comments import WordCommentHelper
            helper = WordCommentHelper(self._doc, self._file_path)
            m = re.search(r"comment\[(\d+)\]", lower_path)
            if m:
                comment_id = int(m.group(1))
                helper.remove_comment(comment_id)
                self._mark_modified()
                return None
            raise CliException(f"Invalid comment path: {path}")

        # -- /footnote[N]: remove footnote ---------------------------------
        if lower_path.startswith("/footnote["):
            from .word_extensions.footnotes import WordFootnoteHelper
            helper = WordFootnoteHelper(self._doc, self._file_path)
            m = re.search(r"footnote\[(\d+)\]", lower_path)
            if m:
                idx = int(m.group(1))
                helper.remove_footnote(idx)
                self._mark_modified()
                return None
            raise CliException(f"Invalid footnote path: {path}")

        # -- /endnote[N]: remove endnote -----------------------------------
        if lower_path.startswith("/endnote["):
            from .word_extensions.footnotes import WordFootnoteHelper
            helper = WordFootnoteHelper(self._doc, self._file_path)
            m = re.search(r"endnote\[(\d+)\]", lower_path)
            if m:
                idx = int(m.group(1))
                helper.remove_endnote(idx)
                self._mark_modified()
                return None
            raise CliException(f"Invalid endnote path: {path}")

        # -- /watermark: remove watermark ----------------------------------
        if lower_path == "/watermark":
            from .word_extensions.watermark import WordWatermarkHelper
            helper = WordWatermarkHelper(self._doc, self._file_path)
            helper.remove_watermark()
            self._mark_modified()
            return None

        # -- /toc: remove table of contents -------------------------------
        if lower_path == "/toc" or lower_path.startswith("/toc["):
            from .word_extensions.toc import WordTocHelper
            helper = WordTocHelper(self._doc, self._file_path)
            helper.remove_toc()
            self._mark_modified()
            return None

        # -- /hyperlink[N]: remove hyperlink -------------------------------
        if lower_path.startswith("/hyperlink["):
            from .word_extensions.hyperlinks import WordHyperlinkHelper
            helper = WordHyperlinkHelper(self._doc, self._file_path)
            helper.remove_hyperlink(path)
            self._mark_modified()
            return None

        # -- /field[N]: remove field --------------------------------------
        if lower_path.startswith("/field[") or lower_path.startswith("/fields/field["):
            from .word_extensions.fields import WordFieldHelper
            helper = WordFieldHelper(self._doc, self._file_path)
            helper.remove_field(path)
            self._mark_modified()
            return None

        # -- /equation[N]: remove equation ---------------------------------
        if lower_path.startswith("/equation["):
            from .word_extensions.equations import WordEquationHelper
            helper = WordEquationHelper(self._doc, self._file_path)
            helper.remove_equation(path)
            self._mark_modified()
            return None

        # -- /image[N]: remove image ---------------------------------------
        if lower_path.startswith("/image["):
            from .word_extensions.images import WordImageHelper
            helper = WordImageHelper(self._doc, self._file_path)
            helper.remove_image(path)
            self._mark_modified()
            return None

        # -- /sdt[N]: remove structured document tag ----------------------
        if lower_path.startswith("/sdt["):
            from .word_extensions.sdt import WordSdtHelper
            helper = WordSdtHelper(self._doc, self._file_path)
            helper.remove_sdt(path)
            self._mark_modified()
            return None

        # ----------------------------------------------------------------
        # Default: navigate to element and remove it from parent
        # ----------------------------------------------------------------
        segments = _parse_path(path)
        element = self._navigate_to_element(segments)

        parent = element.getparent()
        if parent is not None:
            parent.remove(element)
        else:
            raise CliException(
                f"Cannot remove root element at {path}"
            )

        self._mark_modified()
        return None

    # -- move ------------------------------------------------------------

    def move(
        self,
        source_path: str,
        target_parent_path: str | None,
        position: dict | None = None,
        properties: dict[str, str] | None = None,
    ) -> str:
        """
        Move an element from source to target position.

        Returns the new path of the moved element.
        """
        self._require_editable()

        # Navigate to source
        src_segments = _parse_path(source_path)
        src_element = self._navigate_to_element(src_segments)

        # Navigate to target parent
        tgt_parent_path = target_parent_path or "/body"
        tgt_segments = _parse_path(tgt_parent_path)
        tgt_parent = self._navigate_to_element(tgt_segments)

        # Resolve position BEFORE removing source to avoid index shift
        resolved_index = self._resolve_position(
            tgt_parent, position
        )

        # Adjust resolved index if source and target share the same parent
        # and the source element comes before the insertion point
        src_parent = src_element.getparent()
        if src_parent is tgt_parent and resolved_index is not None:
            src_idx = None
            for i, child in enumerate(src_parent):
                if child is src_element:
                    src_idx = i
                    break
            if src_idx is not None and src_idx < resolved_index:
                resolved_index -= 1  # account for removed element

        # Remove from source parent
        if src_parent is not None:
            src_parent.remove(src_element)

        # Insert at target
        if resolved_index is not None:
            tgt_parent.insert(resolved_index, src_element)
        else:
            tgt_parent.append(src_element)

        self._mark_modified()

        # Compute new path
        local = src_element.tag.split("}")[-1] if "}" in src_element.tag else src_element.tag
        return self._compute_new_path(
            tgt_parent, tgt_parent_path, local
        )

    # -- swap ------------------------------------------------------------

    def swap(self, path1: str, path2: str) -> dict:
        """
        Swap two elements in the document.

        Both elements must have the same parent.
        If they have different parents, attempt a content-level swap
        (swap text and properties between the two elements).
        """
        self._require_editable()

        segs1 = _parse_path(path1)
        segs2 = _parse_path(path2)
        el1 = self._navigate_to_element(segs1)
        el2 = self._navigate_to_element(segs2)

        parent1 = el1.getparent()
        parent2 = el2.getparent()

        if parent1 is None or parent2 is None:
            raise CliException("Cannot swap root elements")

        if parent1 is parent2:
            # Same parent: classic in-place swap
            idx1 = list(parent1).index(el1)
            idx2 = list(parent2).index(el2)

            # Remove both and re-insert in swapped positions
            parent1.remove(el1)
            parent1.remove(el2)

            # Insert at the position of the other, accounting for shift
            if idx1 < idx2:
                parent1.insert(idx1, el2)
                parent1.insert(idx2, el1)
            else:
                parent1.insert(idx2, el1)
                parent1.insert(idx1, el2)
        else:
            # Different parents: swap text content between the elements
            text1 = self._get_element_text(el1)
            text2 = self._get_element_text(el2)
            self._clear_element_text(el1)
            self._clear_element_text(el2)
            if text2:
                self._set_element_text(el1, text2)
            if text1:
                self._set_element_text(el2, text1)

        self._mark_modified()
        return {"swapped": [path1, path2]}

    # ==================================================================
    # Raw Layer
    # ==================================================================

    def raw(
        self,
        xpath: str,
        start_row: int | None = None,
        end_row: int | None = None,
        cols: set[str] | None = None,
    ) -> str:
        """
        Query raw XML of a document part using XPath.

        Args:
            xpath: The document part path or XPath expression.
            start_row: Start row for table data.
            end_row: End row for table data.
            cols: Column filter set.

        Returns:
            Formatted XML string of the matching content.
        """
        part_path = xpath

        # If it looks like an XPath (starts with // or / but has ::), 
        # treat the whole thing as an xpath on the document
        if part_path.startswith("//") or "::" in part_path:
            return self._raw_xpath_query(part_path)

        lower_path = part_path.lower()

        if lower_path == "/document" or lower_path == "/":
            return _safe_xml_to_string(self._doc.element)
        elif lower_path == "/styles":
            styles_el = self._doc.styles.element
            if styles_el is not None:
                return _safe_xml_to_string(styles_el)
            return "(no styles element)"
        elif lower_path == "/settings":
            settings = self._doc.settings.element
            if settings is not None:
                return _safe_xml_to_string(settings)
            return "(no settings element)"
        elif lower_path == "/numbering":
            # python-docx doesn't expose numbering directly
            return "(numbering not directly accessible)"
        elif lower_path == "/comments":
            return "(comments not directly accessible)"
        elif lower_path.startswith("/header"):
            m = re.match(r"/header\[(\d+)\]", lower_path)
            if m:
                idx = int(m.group(1))
                try:
                    header_el = self._doc.sections[idx - 1].header._element
                    return _safe_xml_to_string(header_el)
                except (IndexError, AttributeError):
                    raise PathNotFoundError(part_path)
        elif lower_path.startswith("/footer"):
            m = re.match(r"/footer\[(\d+)\]", lower_path)
            if m:
                idx = int(m.group(1))
                try:
                    footer_el = self._doc.sections[idx - 1].footer._element
                    return _safe_xml_to_string(footer_el)
                except (IndexError, AttributeError):
                    raise PathNotFoundError(part_path)
        else:
            # Try to navigate using path syntax and return XML
            try:
                segments = _parse_path(part_path)
                element = self._navigate_to_element(segments)
                return _safe_xml_to_string(element)
            except PathNotFoundError:
                raise

        raise CliException(
            f"Unknown part: {part_path}. "
            f"Available: /document, /styles, /settings, "
            f"/header[n], /footer[n]"
        )

    def _raw_xpath_query(self, xpath_expr: str) -> str:
        """Execute an XPath query against the document XML."""
        try:
            results = self._doc.element.xpath(
                xpath_expr, namespaces={"w": _WNS}
            )
            if isinstance(results, list):
                parts = []
                for r in results:
                    if isinstance(r, str):
                        parts.append(r)
                    else:
                        try:
                            parts.append(
                                _safe_xml_to_string(r)
                            )
                        except Exception:
                            parts.append(str(r))
                return "\n".join(parts)
            return str(results)
        except Exception as exc:
            raise CliException(
                f"XPath query failed: {exc}"
            ) from exc

    def raw_set(
        self,
        part: str,
        xpath: str,
        action: str,
        xml: str | None = None,
    ) -> None:
        """
        Modify raw XML using lxml.

        Actions: append, replace, remove, before, after.

        Args:
            part: Document part path (e.g., /document, /styles).
            xpath: XPath expression to locate target element(s).
            action: One of: append, replace, remove, before, after.
            xml: XML string to use for the operation.
        """
        self._require_editable()

        # Get the target element
        if not part or part.strip() == "":
            part = "/document"
        lower_part = part.lower()
        if lower_part == "/document" or lower_part == "/":
            target = self._doc.element
        elif lower_part == "/body":
            target = self._doc.element.body
        elif lower_part == "/styles":
            target = self._doc.styles.element
            if target is None:
                raise CliException("No styles element found")
        elif lower_part == "/settings":
            target = self._doc.settings.element
            if target is None:
                raise CliException("No settings element found")
        elif lower_part.startswith("/header"):
            m = re.match(r"/header\[(\d+)\]", lower_part)
            if m:
                idx = int(m.group(1))
                try:
                    target = self._doc.sections[idx - 1].header._element
                except (IndexError, AttributeError):
                    raise PathNotFoundError(part)
            else:
                raise CliException(f"Invalid header path: {part}")
        elif lower_part.startswith("/footer"):
            m = re.match(r"/footer\[(\d+)\]", lower_part)
            if m:
                idx = int(m.group(1))
                try:
                    target = self._doc.sections[idx - 1].footer._element
                except (IndexError, AttributeError):
                    raise PathNotFoundError(part)
            else:
                raise CliException(f"Invalid footer path: {part}")
        else:
            try:
                segments = _parse_path(part)
                target = self._navigate_to_element(segments)
            except (PathNotFoundError, InvalidPathError):
                raise CliException(f"Unknown part: {part}")

        # Execute the action
        try:
            # Find elements using XPath (use lxml directly, not python-docx wrapper)
            ns = {"w": _WNS}
            found = etree._Element.xpath(target, xpath, namespaces=ns)

            if not found:
                raise CliException(
                    f"No elements found matching xpath: {xpath}"
                )

            new_element = None
            if xml and action != "remove":
                new_element = _parse_xml_fragment(xml)

            for element in found:
                parent = element.getparent()

                if action == "remove":
                    if parent is not None:
                        parent.remove(element)

                elif action == "replace" and new_element is not None:
                    if parent is not None:
                        parent.replace(element, new_element)

                elif action == "append" and new_element is not None:
                    element.append(copy.deepcopy(new_element))

                elif action == "before" and new_element is not None:
                    if parent is not None:
                        idx = list(parent).index(element)
                        parent.insert(idx, copy.deepcopy(new_element))

                elif action == "after" and new_element is not None:
                    if parent is not None:
                        idx = list(parent).index(element) + 1
                        parent.insert(idx, copy.deepcopy(new_element))

                else:
                    raise CliException(
                        f"Invalid action '{action}' or missing xml "
                        f"parameter for non-remove operations"
                    )

        except etree.XMLSyntaxError as exc:
            raise CliException(
                f"Invalid XML provided: {exc}"
            ) from exc
        except CliException:
            raise
        except Exception as exc:
            raise CliException(
                f"raw_set failed: {exc}"
            ) from exc

        self._mark_modified()

    # ==================================================================
    # Validation
    # ==================================================================

    def validate(self) -> list[dict]:
        """
        Validate the document against common issues.

        Returns a list of validation error dictionaries.
        """
        errors: list[dict] = []

        # Check for structural issues
        try:
            _ = self._doc.element.body
        except Exception as exc:
            errors.append({
                "error_type": "structure",
                "description": f"Document body is missing or corrupt: {exc}",
                "path": "/document",
            })

        # Check styles integrity
        try:
            self._doc.styles
        except Exception as exc:
            errors.append({
                "error_type": "styles",
                "description": f"Styles definitions corrupt: {exc}",
                "path": "/styles",
            })

        # Check sections
        try:
            for i, section in enumerate(self._doc.sections, 1):
                _ = section.page_width
                _ = section.page_height
        except Exception as exc:
            errors.append({
                "error_type": "sections",
                "description": f"Section configuration error: {exc}",
                "path": "/sections",
            })

        return errors

    # ==================================================================
    # Persistence
    # ==================================================================

    def save(self) -> None:
        """Save the document back to the original file path."""
        if not self._editable:
            raise WordHandler.ReadOnlyError("save")

        self._doc.save(self._file_path)

    def close(self) -> None:
        """Close the document and release resources."""
        # python-docx doesn't have an explicit close,
        # but we can clear references
        try:
            if self._modified and self._editable:
                self._doc.save(self._file_path)
        except Exception:
            pass  # Best-effort save on close
        self._doc = None  # type: ignore[assignment]

    # ==================================================================
    # Serialization: dump / batch
    # ==================================================================

    def dump(self, path: str | None = None) -> list[dict]:
        """
        Serialize the document (or subtree at path) to batch operations.

        Args:
            path: Optional sub-path to dump. None = entire document.

        Returns:
            List of batch operation dictionaries.
        """
        operations: list[dict] = []

        if path:
            # Dump a specific subtree
            node = self.get(path, depth=10)
            operations.extend(self._node_to_operations(node))
        else:
            # Dump the entire document
            # Dump sections
            for i, section in enumerate(self._doc.sections, 1):
                ops = self._section_to_operations(section, i)
                operations.extend(ops)

            # Dump body content
            body = self._doc.element.body
            para_idx = 0
            tbl_idx = 0

            for element in body:
                local = element.tag.split("}")[-1] if "}" in element.tag else element.tag
                if local == "p":
                    para_idx += 1
                    ops = self._paragraph_to_operations(
                        element, para_idx
                    )
                    operations.extend(ops)
                elif local == "tbl":
                    tbl_idx += 1
                    ops = self._table_to_operations(
                        element, tbl_idx
                    )
                    operations.extend(ops)

        return operations

    def _node_to_operations(self, node: DocumentNode) -> list[dict]:
        """Convert a DocumentNode tree to batch operations."""
        operations: list[dict] = []

        op: dict = {
            "action": "add",
            "path": node.path,
            "type": node.type,
        }

        if node.text:
            op["properties"] = {"text": node.text}
        if node.style:
            op["properties"] = op.get("properties", {})
            op["properties"]["style"] = node.style
        if node.format:
            op["properties"] = op.get("properties", {})
            op["properties"].update(
                {k: str(v) for k, v in node.format.items()}
            )

        operations.append(op)

        for child in node.children:
            operations.extend(self._node_to_operations(child))

        return operations

    def _paragraph_to_operations(
        self, para_element, para_idx: int
    ) -> list[dict]:
        """Convert a paragraph to batch operations."""
        ops: list[dict] = []
        path = f"/body/p[{para_idx}]"
        text = self._get_element_text(para_element)
        style = self._get_paragraph_style(para_element)

        props: dict[str, str] = {}
        if text:
            props["text"] = text
        if style:
            props["style"] = style

        ops.append({
            "action": "add",
            "path": path,
            "type": "paragraph",
            "properties": props,
        })

        # Dump runs with formatting
        run_idx = 0
        for child in para_element:
            local = child.tag.split("}")[-1] if "}" in child.tag else child.tag
            if local == "r":
                run_idx += 1
                run_text = self._get_element_text(child)
                run_fmt = self._get_run_format_dict(child)
                run_props: dict[str, str] = {}
                if run_text:
                    run_props["text"] = run_text
                for fk, fv in run_fmt.items():
                    if isinstance(fv, bool):
                        run_props[fk] = "true" if fv else "false"
                    elif isinstance(fv, (int, float)):
                        run_props[fk] = str(fv)
                    else:
                        run_props[fk] = str(fv)

                if run_props:
                    ops.append({
                        "action": "set",
                        "path": f"{path}/r[{run_idx}]",
                        "properties": run_props,
                    })

        return ops

    def _table_to_operations(
        self, table_element, table_idx: int
    ) -> list[dict]:
        """Convert a table to batch operations."""
        ops: list[dict] = []
        path = f"/body/tbl[{table_idx}]"

        rows = table_element.findall(qn("w:tr"))
        cols = len(rows[0].findall(qn("w:tc"))) if rows else 0

        ops.append({
            "action": "add",
            "path": path,
            "type": "table",
            "properties": {
                "rows": str(len(rows)),
                "cols": str(cols),
            },
        })

        for r_idx, row in enumerate(rows, 1):
            cells = row.findall(qn("w:tc"))
            for c_idx, cell in enumerate(cells, 1):
                cell_text = self._get_element_text(cell)
                if cell_text:
                    ops.append({
                        "action": "set",
                        "path": (
                            f"{path}/tr[{r_idx}]/tc[{c_idx}]"
                        ),
                        "properties": {"text": cell_text},
                    })

        return ops

    def _section_to_operations(
        self, section, section_idx: int
    ) -> list[dict]:
        """Convert a section to batch operations."""
        ops: list[dict] = []
        path = f"/sections/section[{section_idx}]"

        props: dict[str, str] = {}

        # Page dimensions
        try:
            pw = section.page_width
            ph = section.page_height
            if pw:
                props["page_width"] = str(pw)
            if ph:
                props["page_height"] = str(ph)
        except Exception:
            pass

        # Margins
        try:
            props["margin_top"] = str(section.top_margin)
            props["margin_bottom"] = str(section.bottom_margin)
            props["margin_left"] = str(section.left_margin)
            props["margin_right"] = str(section.right_margin)
        except Exception:
            pass

        # Header/footer
        try:
            if section.header and section.header.paragraphs:
                header_text = "\n".join(
                    p.text for p in section.header.paragraphs
                )
                if header_text.strip():
                    props["header"] = header_text
        except Exception:
            pass

        try:
            if section.footer and section.footer.paragraphs:
                footer_text = "\n".join(
                    p.text for p in section.footer.paragraphs
                )
                if footer_text.strip():
                    props["footer"] = footer_text
        except Exception:
            pass

        ops.append({
            "action": "set",
            "path": path,
            "type": "section",
            "properties": props,
        })

        return ops

    def batch(self, operations: list[dict]) -> None:
        """
        Execute a list of batch operations.

        Each operation is a dict with 'action' key and relevant parameters.
        Supported actions: add, set, remove, move.
        """
        self._require_editable()

        for i, op in enumerate(operations):
            action = op.get("action", "")
            try:
                if action == "add":
                    self.add(
                        parent_path=op.get("parent_path", "/body"),
                        type=op.get("type", "paragraph"),
                        position=op.get("position"),
                        properties=op.get("properties", {}),
                    )
                elif action == "set":
                    self.set_props(
                        path=op.get("path", ""),
                        properties=op.get("properties", {}),
                    )
                elif action == "remove":
                    self.remove(
                        path=op.get("path", ""),
                        properties=op.get("properties"),
                    )
                elif action == "move":
                    self.move(
                        source_path=op.get("source_path", ""),
                        target_parent_path=op.get(
                            "target_parent_path"
                        ),
                        position=op.get("position"),
                        properties=op.get("properties"),
                    )
                else:
                    raise CliException(
                        f"Unknown batch action: {action} "
                        f"(operation {i})"
                    )
            except CliException:
                raise
            except Exception as exc:
                raise CliException(
                    f"Batch operation {i} failed: {exc}"
                ) from exc

        self._mark_modified()
