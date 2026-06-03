"""
Word form fields extension.

Manages legacy Word form fields (text inputs, checkboxes, dropdowns)
implemented via ``<w:fldChar>`` and ``<w:ffData>`` OOXML elements.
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


class WordFormFieldHelper:
    """Manage Word legacy form fields.

    Form fields use the ``<w:fldChar>`` mechanism with ``<w:ffData>``
    child elements.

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
    # Public API
    # ------------------------------------------------------------------

    def add_text_field(
        self,
        paragraph_path: str,
        name: str,
        default_value: str = "",
        max_length: int | None = None,
        format: str | None = None,
        text_type: str = "regular",
    ) -> str:
        """Add a text form field to a paragraph.

        Parameters
        ----------
        paragraph_path :
            Target paragraph path.
        name :
            Unique bookmark name for the field.
        default_value :
            Default text value.
        max_length :
            Maximum text length (0 = unlimited).
        format :
            Text format (``"Uppercase"``, ``"Lowercase"``, ``"Title case"``).
        text_type :
            ``"regular"``, ``"number"``, ``"date"``, ``"current_date"``,
            ``"current_time"``, ``"calculation"``.

        Returns the path of the new form field.
        """
        para = self._navigate_paragraph(paragraph_path)

        ff_xml_parts = [
            f'<w:ffData {nsdecls("w")}>',
            f'<w:name w:val="{name}"/>',
            f'<w:enabled/>',
            f'<w:textInput>',
        ]

        if default_value:
            ff_xml_parts.append(f'<w:default w:val="{default_value}"/>')

        type_map = {
            "regular": "regular",
            "number": "number",
            "date": "date",
            "current_date": "currentDate",
            "current_time": "currentTime",
            "calculation": "calculated",
        }
        type_val = type_map.get(text_type.lower(), "regular")
        ff_xml_parts.append(f'<w:type w:val="{type_val}"/>')

        if max_length is not None:
            ff_xml_parts.append(f'<w:maxLength w:val="{max_length}"/>')

        if format:
            ff_xml_parts.append(f'<w:format w:val="{format}"/>')

        ff_xml_parts.extend(['</w:textInput>', '</w:ffData>'])
        ff_data_xml = "".join(ff_xml_parts)

        begin_xml = (
            f'<w:r {nsdecls("w")}>'
            f'<w:fldChar w:fldCharType="begin">'
            f'{ff_data_xml}'
            f'</w:fldChar>'
            f'</w:r>'
        )
        instr_xml = (
            f'<w:r {nsdecls("w")}>'
            f'<w:instrText xml:space="preserve"> FORMTEXT </w:instrText>'
            f'</w:r>'
        )
        sep_xml = (
            f'<w:r {nsdecls("w")}>'
            f'<w:fldChar w:fldCharType="separate"/>'
            f'</w:r>'
        )
        result_xml = (
            f'<w:r {nsdecls("w")}>'
            f'<w:t xml:space="preserve">{default_value}</w:t>'
            f'</w:r>'
        )
        end_xml = (
            f'<w:r {nsdecls("w")}>'
            f'<w:fldChar w:fldCharType="end"/>'
            f'</w:r>'
        )

        for xml_str in [begin_xml, instr_xml, sep_xml, result_xml, end_xml]:
            el = parse_xml(xml_str)
            para.append(el)

        fields = self._find_form_fields_in_paragraph(para)
        field_idx = len(fields)
        return f"{paragraph_path}/formfield[{field_idx}]"

    def add_checkbox(
        self,
        paragraph_path: str,
        name: str,
        default_checked: bool = False,
        size: int = 12,
        checked: bool | None = None,
    ) -> str:
        """Add a checkbox form field.

        Returns the path of the new form field.
        """
        para = self._navigate_paragraph(paragraph_path)
        is_checked = checked if checked is not None else default_checked
        size_auto = "auto" if size <= 0 else str(size)

        ff_xml = (
            f'<w:ffData {nsdecls("w")}>'
            f'<w:name w:val="{name}"/>'
            f'<w:enabled/>'
            f'<w:checkBox>'
            f'<w:size w:val="{size_auto}"/>'
            f'<w:autoSize/>'
            f'</w:checkBox>'
            f'</w:ffData>'
        )

        symbol = "☑" if is_checked else "☐"

        for xml_str in [
            f'<w:r {nsdecls("w")}><w:fldChar w:fldCharType="begin">{ff_xml}</w:fldChar></w:r>',
            f'<w:r {nsdecls("w")}><w:instrText xml:space="preserve"> FORMCHECKBOX </w:instrText></w:r>',
            f'<w:r {nsdecls("w")}><w:fldChar w:fldCharType="separate"/></w:r>',
            f'<w:r {nsdecls("w")}><w:t>{symbol}</w:t></w:r>',
            f'<w:r {nsdecls("w")}><w:fldChar w:fldCharType="end"/></w:r>',
        ]:
            para.append(parse_xml(xml_str))

        fields = self._find_form_fields_in_paragraph(para)
        return f"{paragraph_path}/formfield[{len(fields)}]"

    def add_dropdown(
        self,
        paragraph_path: str,
        name: str,
        options: list[str],
        default: str | None = None,
    ) -> str:
        """Add a dropdown form field.

        Returns the path of the new form field.
        """
        para = self._navigate_paragraph(paragraph_path)

        if not options:
            raise InvalidValueException(options, reason="dropdown must have at least one option")

        default_val = default if default is not None else options[0]

        entries_xml = "".join(
            f'<w:listEntry w:val="{opt}"/>' for opt in options
        )

        ff_xml = (
            f'<w:ffData {nsdecls("w")}>'
            f'<w:name w:val="{name}"/>'
            f'<w:enabled/>'
            f'<w:ddList>'
            f'<w:result w:val="{default_val}"/>'
            f'{entries_xml}'
            f'</w:ddList>'
            f'</w:ffData>'
        )

        for xml_str in [
            f'<w:r {nsdecls("w")}><w:fldChar w:fldCharType="begin">{ff_xml}</w:fldChar></w:r>',
            f'<w:r {nsdecls("w")}><w:instrText xml:space="preserve"> FORMDROPDOWN </w:instrText></w:r>',
            f'<w:r {nsdecls("w")}><w:fldChar w:fldCharType="separate"/></w:r>',
            f'<w:r {nsdecls("w")}><w:t xml:space="preserve">{default_val}</w:t></w:r>',
            f'<w:r {nsdecls("w")}><w:fldChar w:fldCharType="end"/></w:r>',
        ]:
            para.append(parse_xml(xml_str))

        fields = self._find_form_fields_in_paragraph(para)
        return f"{paragraph_path}/formfield[{len(fields)}]"

    def list_form_fields(self) -> list[dict]:
        """List all form fields in the document.

        Returns a list of dicts with *path*, *name*, *type* (``"text"``,
        ``"checkbox"``, ``"dropdown"``), *value*, *enabled*.
        """
        result: list[dict] = []
        para_idx = 0

        for element in self._doc.element.body:
            if element.tag != qn("w:p"):
                continue
            para_idx += 1
            fields = self._find_form_fields_in_paragraph(element)

            for fi, (ff_data, instr_text, result_text) in enumerate(fields, 1):
                info = self._extract_form_field_info(ff_data, instr_text, result_text)
                info["path"] = f"/body/p[{para_idx}]/formfield[{fi}]"
                info["paragraph_path"] = f"/body/p[{para_idx}]"
                result.append(info)

        return result

    def get_form_field(self, name: str) -> dict:
        """Get a form field by its bookmark name.

        Raises :class:`NotFoundException` if not found.
        """
        all_fields = self.list_form_fields()
        for field in all_fields:
            if field.get("name") == name:
                return field
        raise NotFoundException(name, f"Form field not found: {name}")

    def set_form_field_value(self, name: str, value: str) -> None:
        """Set the value of a form field by bookmark name.

        For checkboxes, ``"true"``/``"1"``/``"yes"`` marks as checked.
        """
        all_fields = self.list_form_fields()
        target_field = None
        for field in all_fields:
            if field.get("name") == name:
                target_field = field
                break

        if target_field is None:
            raise NotFoundException(name, f"Form field not found: {name}")

        path = target_field["path"]
        para_path = target_field["paragraph_path"]
        m = re.search(r"/formfield\[(\d+)\]$", path)
        field_idx = int(m.group(1)) if m else 1

        para = self._navigate_paragraph(para_path)
        field_runs = self._find_field_runs_in_paragraph(para)

        if field_idx < 1 or field_idx > len(field_runs):
            raise NotFoundException(path)

        _, sep_idx, end_idx = field_runs[field_idx - 1]

        field_type = target_field.get("type", "text")
        if field_type == "checkbox":
            display = "☑" if value.lower() in ("true", "1", "yes") else "☐"
        else:
            display = value

        for ri in range(sep_idx + 1, end_idx):
            run = para[ri] if ri < len(para) else None
            if run is not None and run.tag == qn("w:r"):
                t = run.find(qn("w:t"))
                if t is not None:
                    t.text = display
                    return

        raise NotFoundException(path, "Could not locate result text in field")

    # ------------------------------------------------------------------
    # Internal helpers
    # ------------------------------------------------------------------

    def _find_form_fields_in_paragraph(
        self, para: etree._Element
    ) -> list[tuple[etree._Element, str, str]]:
        """Find all form fields in a paragraph.

        Returns list of tuples ``(ff_data_element, instruction_text, result_text)``.
        """
        results: list[tuple[etree._Element, str, str]] = []
        current_ff: etree._Element | None = None
        current_instr = ""
        current_result = ""
        in_field = False
        past_separate = False

        for child in para:
            if child.tag == qn("w:r"):
                fld_char = child.find(qn("w:fldChar"))
                if fld_char is not None:
                    char_type = fld_char.get(qn("w:fldCharType"), "")
                    if char_type == "begin":
                        in_field = True
                        past_separate = False
                        current_instr = ""
                        current_result = ""
                        current_ff = fld_char.find(qn("w:ffData"))
                    elif char_type == "separate" and in_field:
                        past_separate = True
                    elif char_type == "end" and in_field:
                        if current_ff is not None:
                            results.append(
                                (current_ff, current_instr, current_result)
                            )
                        in_field = False
                        current_ff = None
                    continue

                if not in_field:
                    continue

                instr = child.find(qn("w:instrText"))
                if instr is not None and instr.text:
                    current_instr += instr.text.strip()

                if past_separate:
                    t = child.find(qn("w:t"))
                    if t is not None and t.text:
                        current_result += t.text

        return results

    def _find_field_runs_in_paragraph(
        self, para: etree._Element
    ) -> list[tuple[int, int, int]]:
        """Find field run indices: (begin_idx, separate_idx, end_idx)."""
        results: list[tuple[int, int, int]] = []
        begin_idx = -1
        sep_idx = -1

        for i, child in enumerate(para):
            if child.tag != qn("w:r"):
                continue
            fld_char = child.find(qn("w:fldChar"))
            if fld_char is not None:
                char_type = fld_char.get(qn("w:fldCharType"), "")
                if char_type == "begin":
                    begin_idx = i
                elif char_type == "separate":
                    sep_idx = i
                elif char_type == "end" and begin_idx >= 0:
                    results.append((begin_idx, sep_idx, i))
                    begin_idx = -1
                    sep_idx = -1

        return results

    @staticmethod
    def _extract_form_field_info(
        ff_data: etree._Element, instr_text: str, result_text: str
    ) -> dict:
        """Extract form field info from ffData element."""
        info: dict[str, Any] = {"instruction": instr_text, "value": result_text}

        name_el = ff_data.find(qn("w:name"))
        info["name"] = name_el.get(qn("w:val"), "") if name_el is not None else ""

        enabled = ff_data.find(qn("w:enabled"))
        info["enabled"] = enabled is not None

        if ff_data.find(qn("w:textInput")) is not None:
            info["type"] = "text"
            ti = ff_data.find(qn("w:textInput"))
            if ti is not None:
                type_el = ti.find(qn("w:type"))
                if type_el is not None:
                    info["text_type"] = type_el.get(qn("w:val"), "regular")
                max_len_el = ti.find(qn("w:maxLength"))
                if max_len_el is not None:
                    info["max_length"] = int(max_len_el.get(qn("w:val"), "0"))
                fmt_el = ti.find(qn("w:format"))
                if fmt_el is not None:
                    info["format"] = fmt_el.get(qn("w:val"), "")

        elif ff_data.find(qn("w:checkBox")) is not None:
            info["type"] = "checkbox"
            info["value"] = "☑" in result_text or bool(result_text.strip())
            cb = ff_data.find(qn("w:checkBox"))
            if cb is not None:
                size_el = cb.find(qn("w:size"))
                if size_el is not None:
                    info["size"] = size_el.get(qn("w:val"), "auto")

        elif ff_data.find(qn("w:ddList")) is not None:
            info["type"] = "dropdown"
            dd = ff_data.find(qn("w:ddList"))
            options = []
            if dd is not None:
                for entry in dd.findall(qn("w:listEntry")):
                    options.append(entry.get(qn("w:val"), ""))
            info["options"] = options
        else:
            info["type"] = "unknown"

        return info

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
