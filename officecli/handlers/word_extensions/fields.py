"""
Word field codes extension.

Handles Word field codes including document fields (PAGE, DATE, etc.),
merge fields (MERGEFIELD), conditional fields (IF), sequence fields (SEQ),
and other parameterised field types.  Supports 22+ field types.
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

# ---------------------------------------------------------------------------
# Field type catalogue (22+ types)
# ---------------------------------------------------------------------------

# Zero-parameter field types (just the field name, no extra params)
_ZERO_PARAM_FIELDS: frozenset[str] = frozenset({
    "PAGE", "PAGES", "NUMPAGES", "DATE", "TIME", "AUTHOR", "TITLE",
    "SUBJECT", "KEYWORDS", "CREATOR", "LASTSAVEDBY", "PRINTDATE",
    "REVNUM", "EDITTIME", "FILESIZE", "FILENAME", "NUMCHARS", "NUMWORDS",
    "NUMPAGEFIELDS", "TODD", "YOMD",
})

# Parameterised field types (require additional syntax)
_PARAMETERISED_FIELDS: frozenset[str] = frozenset({
    "MERGEFIELD", "REF", "PAGEREF", "SEQ", "STYLEREF", "DOCPROPERTY",
    "IF", "ASK", "FILLIN", "SET", "FORMULA", "GOTOBUTTON", "MACROBUTTON",
    "COMPARE", "COUNT", "NEXTIF", "SKIPIF", "INCLUDEPICTURE",
    "INCLUDETEXT", "LINK", "AUTOTEXT", "HYPERLINK", "EQ",
    "ADVANCE", "BARCODE", "COMMENTS", "CREATEDATE", "DOCVARIABLE",
    "NEXT", "SAVEDATE", "TA", "TC",
    "FORMTEXT", "FORMCHECKBOX", "FORMDROPDOWN",
})

# Date/time format switches
_DATE_FORMAT_SWITCHES: dict[str, str] = {
    "short": r'\@"MM/dd/yyyy"',
    "long": r'\@"MMMM d, yyyy"',
    "iso": r'\@"yyyy-MM-dd"',
    "time_24": r'\@"HH:mm:ss"',
    "time_12": r'\@"h:mm am/pm"',
    "datetime": r'\@"MM/dd/yyyy h:mm am/pm"',
}


class WordFieldHelper:
    """Manage Word field codes (22+ field types).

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
    def _validate_field_type(field_type: str) -> None:
        upper = field_type.upper()
        if upper in _ZERO_PARAM_FIELDS or upper in _PARAMETERISED_FIELDS:
            return
        raise InvalidValueException(
            field_type,
            reason=(
                f"unknown field type. Zero-param: "
                f"{sorted(_ZERO_PARAM_FIELDS)}. "
                f"Parameterised: {sorted(_PARAMETERISED_FIELDS)}."
            ),
        )

    @staticmethod
    def _build_instruction(field_type: str, properties: dict | None,
                           format: str | None) -> str:
        """Build the field instruction string."""
        upper = field_type.upper()

        if upper == "MERGEFIELD":
            fname = (properties or {}).get("fieldname", "Field")
            switches = []
            if properties and "format_switch" in properties:
                switches.append(properties["format_switch"])
            if format:
                switches.append(format)
            switch_str = " ".join(switches)
            if switch_str:
                return f' MERGEFIELD  {fname}  {switch_str} '
            return f' MERGEFIELD  {fname} '

        elif upper == "IF":
            props = properties or {}
            expr = props.get("expression", "")
            true_text = props.get("true_text", "")
            false_text = props.get("false_text", "")
            return f' IF  {expr}  "{true_text}"  "{false_text}" '

        elif upper == "SEQ":
            props = properties or {}
            identifier = props.get("identifier", "seq")
            number = props.get("number", "")
            if number:
                return f' SEQ  {identifier}  \\r {number} '
            return f' SEQ  {identifier} '

        elif upper == "REF":
            props = properties or {}
            bookmark = props.get("bookmark", "")
            return f' REF  {bookmark} '

        elif upper == "PAGEREF":
            props = properties or {}
            bookmark = props.get("bookmark", "")
            return f' PAGEREF  {bookmark} '

        elif upper == "STYLEREF":
            props = properties or {}
            style_name = props.get("style", "")
            switch = props.get("switch", "")
            if switch:
                return f' STYLEREF  "{style_name}"  {switch} '
            return f' STYLEREF  "{style_name}" '

        elif upper == "DOCPROPERTY":
            props = properties or {}
            prop_name = props.get("property", "")
            return f' DOCPROPERTY  {prop_name} '

        elif upper == "FORMULA":
            props = properties or {}
            formula = props.get("formula", "")
            fmt = props.get("number_format", "")
            if fmt:
                return f' = {formula} \\# "{fmt}" '
            return f' = {formula} '

        elif upper == "ASK":
            props = properties or {}
            bookmark = props.get("bookmark", "")
            prompt = props.get("prompt", "")
            default = props.get("default", "")
            return f' ASK  {bookmark}  "{prompt}" \\d "{default}" '

        elif upper == "FILLIN":
            props = properties or {}
            prompt = props.get("prompt", "")
            default = props.get("default", "")
            if default:
                return f' FILLIN  "{prompt}" \\d "{default}" '
            return f' FILLIN  "{prompt}" '

        elif upper == "SET":
            props = properties or {}
            bookmark = props.get("bookmark", "")
            value = props.get("value", "")
            return f' SET  {bookmark}  "{value}" '

        elif upper == "GOTOBUTTON":
            props = properties or {}
            bookmark = props.get("bookmark", "")
            display = props.get("display", "")
            return f' GOTOBUTTON  {bookmark}  "{display}" '

        elif upper == "MACROBUTTON":
            props = properties or {}
            macro = props.get("macro", "")
            display = props.get("display", "")
            return f' MACROBUTTON  {macro}  "{display}" '

        elif upper == "COMPARE":
            props = properties or {}
            expr1 = props.get("expression1", "")
            operator = props.get("operator", "=")
            expr2 = props.get("expression2", "")
            opt1 = props.get("option1", "")
            opt2 = props.get("option2", "")
            parts = [expr1, operator, expr2]
            if opt1:
                parts.append(opt1)
            if opt2:
                parts.append(opt2)
            return f' COMPARE  {"  ".join(str(p) for p in parts)} '

        elif upper == "COUNT":
            return " COUNT "

        elif upper == "NEXTIF":
            props = properties or {}
            expr = props.get("expression", "")
            return f' NEXTIF  {expr} '

        elif upper == "SKIPIF":
            props = properties or {}
            expr = props.get("expression", "")
            return f' SKIPIF  {expr} '

        elif upper == "INCLUDEPICTURE":
            props = properties or {}
            path = props.get("path", "")
            return f' INCLUDEPICTURE  "{path}" '

        elif upper == "INCLUDETEXT":
            props = properties or {}
            path = props.get("path", "")
            bookmark = props.get("bookmark", "")
            if bookmark:
                return f' INCLUDETEXT  "{path}"  {bookmark} '
            return f' INCLUDETEXT  "{path}" '

        elif upper == "HYPERLINK":
            props = properties or {}
            url = props.get("url", "")
            anchor = props.get("anchor", "")
            target = anchor or url
            return f' HYPERLINK  "{target}" '

        elif upper == "AUTOTEXT":
            props = properties or {}
            name = props.get("name", "")
            return f' AUTOTEXT  {name} '

        elif upper == "EQ":
            props = properties or {}
            equation = props.get("equation", "")
            return f' EQ  {equation} '

        elif upper == "DOCVARIABLE":
            props = properties or {}
            varname = props.get("name", "")
            return f' DOCVARIABLE  {varname} '

        elif upper == "ADVANCE":
            props = properties or {}
            dx = props.get("dx", "")
            dy = props.get("dy", "")
            parts = []
            if dx:
                parts.append(f'\\d {dx}')
            if dy:
                parts.append(f'\\u {dy}')
            return f' ADVANCE  {" ".join(parts)} '

        elif upper == "BARCODE":
            props = properties or {}
            literal = props.get("literal", "")
            return f' BARCODE  "{literal}" '

        elif upper == "COMMENTS":
            return " COMMENTS "

        elif upper == "CREATEDATE":
            if format:
                return f' CREATEDATE {format} '
            return " CREATEDATE "

        elif upper == "SAVEDATE":
            if format:
                return f' SAVEDATE {format} '
            return " SAVEDATE "

        elif upper == "PRINTDATE":
            if format:
                return f' PRINTDATE {format} '
            return " PRINTDATE "

        elif upper == "NEXT":
            return " NEXT "

        elif upper == "TA":
            props = properties or {}
            switch = props.get("switch", "")
            if switch:
                return f' TA  {switch} '
            return " TA "

        elif upper == "TC":
            props = properties or {}
            entry = props.get("entry", "")
            level = props.get("level", "1")
            return f' TC  "{entry}" \\l {level} '

        elif upper == "LINK":
            props = properties or {}
            link_type = props.get("link_type", "")
            return f' LINK  {link_type} '

        elif upper == "FORMTEXT":
            return " FORMTEXT "

        elif upper == "FORMCHECKBOX":
            return " FORMCHECKBOX "

        elif upper == "FORMDROPDOWN":
            return " FORMDROPDOWN "

        # Zero-param fields with optional format switches
        else:
            instr = f" {upper} "
            if format:
                instr += f"{format} "
            elif properties and "format" in properties:
                fmt_val = properties["format"]
                if isinstance(fmt_val, str) and fmt_val in _DATE_FORMAT_SWITCHES:
                    instr += f'{_DATE_FORMAT_SWITCHES[fmt_val]} '
                else:
                    instr += f'{fmt_val} '
            return instr

    # ------------------------------------------------------------------
    # Public API
    # ------------------------------------------------------------------

    def add_field(
        self,
        paragraph_path: str,
        field_type: str,
        properties: dict | None = None,
        format: str | None = None,
    ) -> str:
        """Add a field code to a paragraph.

        Parameters
        ----------
        paragraph_path :
            Document path, e.g. ``"/body/p[3]"`` or ``"/body/tbl[1]/tr[1]/tc[1]/p[1]"``.
        field_type :
            Field type, e.g. ``"PAGE"``, ``"MERGEFIELD"``, ``"IF"``.
        properties :
            Field-specific properties dict.
        format :
            Format switch string, e.g. ``'\\@"MM/dd/yyyy"'``.

        Returns the path of the paragraph containing the field.
        """
        self._validate_field_type(field_type)

        para = self._navigate_paragraph(paragraph_path)
        instruction = self._build_instruction(field_type.upper(),
                                                properties, format)

        # Build field XML structure
        field_xml = (
            f'<w:r {nsdecls("w")}>'
            f'<w:fldChar w:fldCharType="begin"/>'
            f'</w:r>'
            f'<w:r {nsdecls("w")}>'
            f'<w:instrText xml:space="preserve">{instruction}</w:instrText>'
            f'</w:r>'
            f'<w:r {nsdecls("w")}>'
            f'<w:fldChar w:fldCharType="separate"/>'
            f'</w:r>'
        )

        upper = field_type.upper()
        if upper == "MERGEFIELD":
            fname = (properties or {}).get("fieldname", "Field")
            display = f"\u00ab{fname}\u00bb"
        elif upper in ("PAGE", "PAGES", "NUMPAGES"):
            display = "1"
        elif upper == "DATE":
            display = "1/1/2000"
        elif upper == "TIME":
            display = "12:00:00"
        elif upper == "IF":
            props = properties or {}
            display = props.get("true_text", "")
        else:
            display = ""

        if display:
            field_xml += (
                f'<w:r {nsdecls("w")}>'
                f'<w:t xml:space="preserve">{display}</w:t>'
                f'</w:r>'
            )

        field_xml += (
            f'<w:r {nsdecls("w")}>'
            f'<w:fldChar w:fldCharType="end"/>'
            f'</w:r>'
        )

        container_xml = f'<w:p {nsdecls("w")}>{field_xml}</w:p>'
        container = parse_xml(container_xml)
        for child in list(container):
            para.append(child)

        return paragraph_path

    def remove_field(self, path: str) -> None:
        """Remove a field at the given path.

        If the path is ``"/body/p[N]/field[M]"``, removes the M-th field.
        Otherwise removes the first field in the paragraph.
        """
        field_idx: int | None = None
        m = re.search(r"/field\[(\d+)\]$", path)
        if m:
            field_idx = int(m.group(1))
            para_path = path[: m.start()]
        else:
            para_path = path

        para = self._navigate_paragraph(para_path)
        fields = self._find_fields_in_paragraph(para)

        if field_idx is not None:
            if field_idx < 1 or field_idx > len(fields):
                raise NotFoundException(
                    path,
                    f"Field index {field_idx} out of range "
                    f"(1-{len(fields)})",
                )
            target = fields[field_idx - 1]
        elif fields:
            target = fields[0]
        else:
            raise NotFoundException(path, "No fields found in paragraph")

        for run in target:
            if run.getparent() is not None:
                run.getparent().remove(run)

    def list_fields(self) -> list[dict]:
        """List all fields in the document.

        Returns a list of dicts with *path*, *field_type*, *instruction*, *locked*.
        """
        result: list[dict] = []
        para_idx = 0

        for element in self._doc.element.body:
            if element.tag != qn("w:p"):
                continue
            para_idx += 1
            fields = self._find_fields_in_paragraph(element)

            for fi, field_runs in enumerate(fields, 1):
                instr = self._extract_instruction(field_runs)
                locked = self._is_field_locked(field_runs)
                result.append({
                    "path": f"/body/p[{para_idx}]/field[{fi}]",
                    "paragraph_path": f"/body/p[{para_idx}]",
                    "field_type": self._parse_field_type(instr),
                    "instruction": instr.strip(),
                    "locked": locked,
                })

        return result

    def update_fields(self) -> int:
        """Mark all fields as dirty so Word recalculates on open.

        Returns the number of fields toggled.
        """
        count = 0
        for fld_char in self._doc.element.body.iter(qn("w:fldChar")):
            if fld_char.get(qn("w:fldCharType")) == "begin":
                fld_char.set(qn("w:dirty"), "true")
                count += 1
        return count

    def lock_field(self, path: str) -> None:
        """Lock a field so it cannot be updated."""
        para, field_idx = self._parse_field_path(path)
        fields = self._find_fields_in_paragraph(para)
        if field_idx < 1 or field_idx > len(fields):
            raise NotFoundException(path, "Field not found")
        field_runs = fields[field_idx - 1]
        for run in field_runs:
            fld_char = run.find(qn("w:fldChar"))
            if fld_char is not None:
                fld_char.set(qn("w:fldLock"), "locked")

    def unlock_field(self, path: str) -> None:
        """Unlock a previously locked field."""
        para, field_idx = self._parse_field_path(path)
        fields = self._find_fields_in_paragraph(para)
        if field_idx < 1 or field_idx > len(fields):
            raise NotFoundException(path, "Field not found")
        field_runs = fields[field_idx - 1]
        for run in field_runs:
            fld_char = run.find(qn("w:fldChar"))
            if fld_char is not None:
                if qn("w:fldLock") in fld_char.attrib:
                    del fld_char.attrib[qn("w:fldLock")]

    # ------------------------------------------------------------------
    # Internal field parsing
    # ------------------------------------------------------------------

    def _find_fields_in_paragraph(
        self, para: etree._Element
    ) -> list[list[etree._Element]]:
        """Find all field code sequences in a paragraph.

        Returns a list of lists of ``<w:r>`` elements representing
        complete fields (begin -> instrText -> separate -> content -> end).
        """
        fields: list[list[etree._Element]] = []
        current: list[etree._Element] = []
        in_field = False

        for child in para:
            if child.tag == qn("w:r"):
                fld_char = child.find(qn("w:fldChar"))
                if fld_char is not None:
                    char_type = fld_char.get(qn("w:fldCharType"), "")
                    if char_type == "begin":
                        in_field = True
                        current = [child]
                    elif char_type == "separate" and in_field:
                        current.append(child)
                    elif char_type == "end" and in_field:
                        current.append(child)
                        if len(current) >= 3:
                            fields.append(current)
                        current = []
                        in_field = False
                elif in_field:
                    current.append(child)

        return fields

    @staticmethod
    def _extract_instruction(field_runs: list[etree._Element]) -> str:
        """Extract the instruction text from a field's runs."""
        parts: list[str] = []
        for run in field_runs:
            instr = run.find(qn("w:instrText"))
            if instr is not None and instr.text:
                parts.append(instr.text)
        return "".join(parts)

    @staticmethod
    def _parse_field_type(instruction: str) -> str:
        """Extract the field type from an instruction string."""
        m = re.match(r"\s*(\S+)", instruction)
        if m:
            return m.group(1).upper()
        return "UNKNOWN"

    @staticmethod
    def _is_field_locked(field_runs: list[etree._Element]) -> bool:
        """Check if a field is locked."""
        for run in field_runs:
            fld_char = run.find(qn("w:fldChar"))
            if fld_char is not None:
                lock = fld_char.get(qn("w:fldLock"))
                if lock == "locked":
                    return True
        return False

    # ------------------------------------------------------------------
    # Path navigation helpers
    # ------------------------------------------------------------------

    def _parse_field_path(self, path: str) -> tuple[etree._Element, int]:
        """Parse a field path and return (paragraph_element, field_index)."""
        m = re.search(r"/field\[(\d+)\]$", path)
        if m:
            field_idx = int(m.group(1))
            para_path = path[: m.start()]
        else:
            field_idx = 1
            para_path = path

        para = self._navigate_paragraph(para_path)
        return para, field_idx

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
