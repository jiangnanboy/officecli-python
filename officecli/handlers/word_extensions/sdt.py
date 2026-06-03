"""
Word structured document tags (SDT / content controls) extension.

Manages content controls including text, date, dropdown, combo box,
picture, rich text, group, and repeating section SDTs.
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

# Map user-facing SDT type names -> OOXML w:val values
_SDT_TYPE_MAP: dict[str, str] = {
    "text": "text",
    "date": "date",
    "dropdown": "dropDownList",
    "combobox": "comboBox",
    "documentpart": "docPartObj",
    "picture": "picture",
    "richtext": "richText",
    "rich_text": "richText",
    "group": "group",
    "repeating": "repeatingSection",
    "repeatingsection": "repeatingSection",
    "repeating_section": "repeatingSection",
}


class WordSdtHelper:
    """Manage Word structured document tags (content controls).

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
    def _resolve_sdt_type(sdt_type: str) -> str:
        """Normalise an SDT type string to its OOXML value."""
        val = _SDT_TYPE_MAP.get(sdt_type.lower())
        if val is None:
            raise InvalidValueException(
                sdt_type,
                reason=f"must be one of {list(_SDT_TYPE_MAP.keys())}",
            )
        return val

    # ------------------------------------------------------------------
    # Public API
    # ------------------------------------------------------------------

    def add_sdt(
        self,
        parent_path: str,
        sdt_type: str = "text",
        tag: str | None = None,
        title: str | None = None,
        placeholder_text: str | None = None,
        data_bindings: dict | None = None,
        lock: str | None = None,
        color: str | None = None,
    ) -> str:
        """Add a structured document tag (content control).

        Parameters
        ----------
        parent_path :
            Path to the parent element (paragraph, table cell, body).
        sdt_type :
            ``"text"``, ``"date"``, ``"dropdown"``, ``"comboBox"``,
            ``"picture"``, ``"richText"``, ``"group"``, ``"repeatingSection"``.
        tag, title :
            XML tag / user-visible alias.
        placeholder_text :
            Placeholder text when empty.
        data_bindings :
            Dict with ``"xpath"`` and optionally ``"prefix_mappings"``.
        lock :
            ``"content_locked"``, ``"sdt_locked"``, ``"unlocked"``.
        color :
            Control border colour as hex.

        Returns the path of the new SDT.
        """
        ooxml_type = self._resolve_sdt_type(sdt_type)
        parent = self._navigate_to_parent(parent_path)

        sdt_pr_parts = [f'<w:sdtPr {nsdecls("w")}>']

        if tag:
            sdt_pr_parts.append(f'<w:tag w:val="{tag}"/>')
        if title:
            sdt_pr_parts.append(f'<w:alias w:val="{title}"/>')

        if lock:
            lock_map = {
                "content_locked": "contentLocked",
                "sdt_locked": "sdtLocked",
                "unlocked": "unlocked",
            }
            lock_val = lock_map.get(lock.lower(), lock)
            sdt_pr_parts.append(f'<w:lock w:val="{lock_val}"/>')

        if color:
            c = color.lstrip("#")
            sdt_pr_parts.append(
                f'<w:appearance><w:color w:val="{c}"/></w:appearance>'
            )

        if data_bindings:
            xpath = data_bindings.get("xpath", "")
            prefix = data_bindings.get("prefix_mappings", "")
            binding_attrs = f'w:xpath="{xpath}"'
            if prefix:
                binding_attrs += f' w:prefixMappings="{prefix}"'
            sdt_pr_parts.append(f'<w:binding {binding_attrs}/>')

        if ooxml_type == "date":
            sdt_pr_parts.append(
                f'<w:date>'
                f'<w:dateFormat w:val="yyyy-MM-dd"/>'
                f'<w:lid w:val="en-US"/>'
                f'<w:storeMappedDataAs w:val="dateTime"/>'
                f'</w:date>'
            )
        elif ooxml_type == "dropDownList":
            sdt_pr_parts.append(f'<w:dropDownList w:lastValue=""/>')
        elif ooxml_type == "comboBox":
            sdt_pr_parts.append(f'<w:comboBox w:lastValue=""/>')
        elif ooxml_type == "repeatingSection":
            sdt_pr_parts.append(f'<w:repeatingSection/>')

        sdt_pr_parts.append('</w:sdtPr>')

        placeholder = placeholder_text or ""
        escaped = placeholder.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")

        sdt_content = (
            f'<w:sdtContent {nsdecls("w")}>'
            f'<w:p><w:r>'
            f'<w:rPr><w:color w:val="808080"/></w:rPr>'
            f'<w:t xml:space="preserve">{escaped}</w:t>'
            f'</w:r></w:p>'
            f'</w:sdtContent>'
        )

        full_xml = (
            f'<w:sdt {nsdecls("w")}>'
            f'{"".join(sdt_pr_parts)}'
            f'{sdt_content}'
            f'</w:sdt>'
        )

        sdt_element = parse_xml(full_xml)
        parent.append(sdt_element)

        sdt_idx = 0
        for child in parent:
            if child.tag == qn("w:sdt"):
                sdt_idx += 1
            if child is sdt_element:
                break

        return f"{parent_path}/sdt[{sdt_idx}]"

    def set_sdt_value(self, path: str, value: str) -> None:
        """Set the text content of an SDT content control."""
        sdt = self._navigate_sdt(path)

        sdt_content = sdt.find(qn("w:sdtContent"))
        if sdt_content is None:
            raise NotFoundException(path, "SDT has no content")

        para = sdt_content.find(qn("w:p"))
        if para is None:
            raise NotFoundException(path, "SDT content has no paragraph")

        for child in list(para):
            if child.tag != qn("w:pPr"):
                para.remove(child)

        escaped = value.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
        run = parse_xml(
            f'<w:r {nsdecls("w")}>'
            f'<w:t xml:space="preserve">{escaped}</w:t>'
            f'</w:r>'
        )
        para.append(run)

    def get_sdt(self, path: str) -> dict:
        """Get detailed information about an SDT."""
        sdt = self._navigate_sdt(path)
        return self._extract_sdt_info(sdt, path)

    def list_sdts(self) -> list[dict]:
        """List all structured document tags in the document."""
        result: list[dict] = []
        self._collect_sdts(self._doc.element.body, "/body", result)
        return result

    def remove_sdt(self, path: str) -> None:
        """Remove an SDT from the document."""
        sdt = self._navigate_sdt(path)
        parent = sdt.getparent()
        if parent is not None:
            parent.remove(sdt)

    def add_dropdown_option(self, path: str, display_text: str,
                            value: str | None = None) -> None:
        """Add an option to a dropdown SDT."""
        sdt = self._navigate_sdt(path)
        sdt_pr = sdt.find(qn("w:sdtPr"))
        if sdt_pr is None:
            raise NotFoundException(path, "SDT has no properties")

        dd = sdt_pr.find(qn("w:dropDownList"))
        if dd is None:
            raise InvalidValueException(path, reason="SDT is not a dropdown type")

        val = value or display_text
        entry = parse_xml(
            f'<w:listEntry {nsdecls("w")} w:val="{val}" '
            f'w:displayText="{display_text}"/>'
        )
        dd.append(entry)

    def add_repeating_section(
        self,
        parent_path: str,
        tag: str,
        items: list[dict],
    ) -> str:
        """Add a repeating section content control with data.

        *items* is a list of dicts where keys become column headers
        and values become cell content.

        Returns the path of the new repeating section SDT.
        """
        if not items:
            raise InvalidValueException(items, reason="items list cannot be empty")

        columns = list(items[0].keys())
        rows_xml: list[str] = []

        header_cells = "".join(
            f'<w:tc><w:p><w:pPr><w:pStyle w:val="TableHeader"/>'
            f'</w:pPr><w:r><w:rPr><w:b/></w:rPr>'
            f'<w:t>{col}</w:t></w:r></w:p></w:tc>'
            for col in columns
        )
        rows_xml.append(f'<w:tr>{header_cells}</w:tr>')

        for item in items:
            cells_xml = ""
            for col in columns:
                val = str(item.get(col, ""))
                escaped = val.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
                cells_xml += (
                    f'<w:tc><w:p><w:r>'
                    f'<w:t xml:space="preserve">{escaped}</w:t>'
                    f'</w:r></w:p></w:tc>'
                )

            row_sdt = (
                f'<w:sdt {nsdecls("w")}>'
                f'<w:sdtPr><w:tag w:val="{tag}_item"/>'
                f'<w:repeatingSectionItem/>'
                f'</w:sdtPr>'
                f'<w:sdtContent>'
                f'<w:tr>{cells_xml}</w:tr>'
                f'</w:sdtContent>'
                f'</w:sdt>'
            )
            rows_xml.append(row_sdt)

        table_xml = (
            f'<w:tbl {nsdecls("w")}>'
            f'<w:tblPr><w:tblStyle w:val="TableGrid"/></w:tblPr>'
            f'<w:tblGrid>'
            + "".join(f'<w:gridCol w:w="2400"/>' for _ in columns)
            + f'</w:tblGrid>'
            + "".join(rows_xml)
            + f'</w:tbl>'
        )

        sdt_xml = (
            f'<w:sdt {nsdecls("w")}>'
            f'<w:sdtPr>'
            f'<w:tag w:val="{tag}"/>'
            f'<w:repeatingSection/>'
            f'</w:sdtPr>'
            f'<w:sdtContent>'
            f'{table_xml}'
            f'</w:sdtContent>'
            f'</w:sdt>'
        )

        parent = self._navigate_to_parent(parent_path)
        sdt_element = parse_xml(sdt_xml)
        parent.append(sdt_element)

        sdt_idx = 0
        for child in parent:
            if child.tag == qn("w:sdt"):
                sdt_idx += 1
            if child is sdt_element:
                break

        return f"{parent_path}/sdt[{sdt_idx}]"

    # ------------------------------------------------------------------
    # Internal helpers
    # ------------------------------------------------------------------

    def _collect_sdts(
        self,
        element: etree._Element,
        parent_path: str,
        result: list[dict],
    ) -> None:
        """Recursively collect all SDTs in an element."""
        sdt_idx = 0
        for child in element:
            if child.tag == qn("w:sdt"):
                sdt_idx += 1
                path = f"{parent_path}/sdt[{sdt_idx}]"
                info = self._extract_sdt_info(child, path)
                result.append(info)
                sdt_content = child.find(qn("w:sdtContent"))
                if sdt_content is not None:
                    self._collect_sdts(sdt_content, path, result)
            elif child.tag == qn("w:tbl"):
                tbl_count = sum(
                    1 for c in element[: list(element).index(child)]
                    if c.tag == qn("w:tbl")
                )
                tbl_path = f"{parent_path}/tbl[{tbl_count + 1}]"
                self._collect_sdts(child, tbl_path, result)

    def _extract_sdt_info(
        self, sdt: etree._Element, path: str
    ) -> dict:
        """Extract information from an SDT element."""
        info: dict[str, Any] = {"path": path}

        sdt_pr = sdt.find(qn("w:sdtPr"))
        if sdt_pr is None:
            info["type"] = "unknown"
            return info

        tag_el = sdt_pr.find(qn("w:tag"))
        info["tag"] = tag_el.get(qn("w:val"), "") if tag_el is not None else ""

        alias_el = sdt_pr.find(qn("w:alias"))
        info["title"] = alias_el.get(qn("w:val"), "") if alias_el is not None else ""

        lock_el = sdt_pr.find(qn("w:lock"))
        info["lock"] = lock_el.get(qn("w:val"), "") if lock_el is not None else ""

        sdt_type = "text"
        if sdt_pr.find(qn("w:date")) is not None:
            sdt_type = "date"
        elif sdt_pr.find(qn("w:dropDownList")) is not None:
            sdt_type = "dropdown"
        elif sdt_pr.find(qn("w:comboBox")) is not None:
            sdt_type = "comboBox"
        elif sdt_pr.find(qn("w:picture")) is not None:
            sdt_type = "picture"
        elif sdt_pr.find(qn("w:docPartObj")) is not None:
            sdt_type = "documentPart"
        elif sdt_pr.find(qn("w:richText")) is not None:
            sdt_type = "richText"
        elif sdt_pr.find(qn("w:group")) is not None:
            sdt_type = "group"
        elif sdt_pr.find(qn("w:repeatingSection")) is not None:
            sdt_type = "repeatingSection"
        info["type"] = sdt_type

        sdt_content = sdt.find(qn("w:sdtContent"))
        info["value"] = ""
        if sdt_content is not None:
            info["value"] = self._get_element_text(sdt_content)

        if sdt_type == "dropdown":
            dd = sdt_pr.find(qn("w:dropDownList"))
            options = []
            if dd is not None:
                for entry in dd.findall(qn("w:listEntry")):
                    opt = {
                        "value": entry.get(qn("w:val"), ""),
                        "display": entry.get(qn("w:displayText"), ""),
                    }
                    options.append(opt)
            info["options"] = options

        binding = sdt_pr.find(qn("w:binding"))
        if binding is not None:
            info["data_binding"] = {
                "xpath": binding.get(qn("w:xpath"), ""),
                "prefix_mappings": binding.get(qn("w:prefixMappings"), ""),
            }

        return info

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
            for child in reversed(list(el)):
                stack.append(child)
        return "".join(parts).strip()

    def _navigate_to_parent(self, path: str) -> etree._Element:
        """Navigate to a parent element that can contain an SDT."""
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
                current = children[idx - 1]
                continue

            m = re.match(r"sdt\[(\d+)\]", seg)
            if m:
                idx = int(m.group(1))
                children = [c for c in current if c.tag == qn("w:sdt")]
                if not children or idx < 1 or idx > len(children):
                    raise NotFoundException(path)
                sdt = children[idx - 1]
                sdt_content = sdt.find(qn("w:sdtContent"))
                if sdt_content is not None:
                    current = sdt_content
                else:
                    current = sdt
                continue

            raise InvalidValueException(path, f"bad segment: {seg}")

        if current is None:
            raise NotFoundException(path)
        return current

    def _navigate_sdt(self, path: str) -> etree._Element:
        """Navigate to an SDT element by path."""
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

            m = re.match(r"sdt\[(\d+)\]", seg)
            if m:
                idx = int(m.group(1))
                children = [c for c in current if c.tag == qn("w:sdt")]
                if not children or idx < 1 or idx > len(children):
                    raise NotFoundException(path)
                current = children[idx - 1]
                continue

            m = re.match(r"p\[(\d+)\]", seg)
            if m:
                sdt_content = None
                if current.tag == qn("w:sdt"):
                    sdt_content = current.find(qn("w:sdtContent"))
                search_in = sdt_content if sdt_content is not None else current
                idx = int(m.group(1))
                children = [c for c in search_in if c.tag == qn("w:p")]
                if not children or idx < 1 or idx > len(children):
                    raise NotFoundException(path)
                current = children[idx - 1]
                continue

            raise InvalidValueException(path, f"bad segment: {seg}")

        if current is None:
            raise NotFoundException(path)
        return current
