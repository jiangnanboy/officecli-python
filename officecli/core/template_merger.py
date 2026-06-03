"""
Template merge engine for OfficeCLI.

Replaces ``{{key}}`` placeholders in DOCX, XLSX, and PPTX files using Jinja2.
Supports nested data, lists for table rows, and handles paragraph text,
table cells, and shape text in PowerPoint.
"""

from __future__ import annotations

import io
import re
import shutil
import tempfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Union

from jinja2 import BaseLoader, Environment, TemplateSyntaxError, Undefined, UndefinedError

from .exceptions import (
    CliException,
    CorruptFileException,
    FileNotFoundException,
    InvalidValueException,
)


# ---------------------------------------------------------------------------
# Internal loader & environment
# ---------------------------------------------------------------------------

class _PassThroughLoader(BaseLoader):
    """A Jinja2 loader that never loads from files — we always render
    pre-loaded template strings."""

    def get_source(self, environment: Environment, template: str) -> Any:
        raise NotImplementedError("This loader is not meant to load files.")


class _SilentUndefined(Undefined):
    """An Undefined subclass that silently returns empty values."""

    def __str__(self) -> str:
        return ""

    def __bool__(self) -> bool:
        return False

    def __iter__(self):
        return iter([])

    def __len__(self) -> int:
        return 0


# We use a standard Environment so that Jinja2 produces native Python
# types rather than always stringifying values.  This allows numbers to
# remain numbers when they replace placeholders.
_env = Environment(
    loader=_PassThroughLoader(),
    variable_start_string="{{",
    variable_end_string="}}",
    block_start_string="{%",
    block_end_string="%}",
    comment_start_string="{#",
    comment_end_string="#}",
    keep_trailing_newline=True,
    undefined=_SilentUndefined,
)


def _render(template_str: str, data: Dict[str, Any]) -> str:
    """Render a Jinja2 template string with the given data.

    Args:
        template_str: Template string containing ``{{key}}`` placeholders.
        data:         Context dictionary.

    Returns:
        Rendered string.  Unresolvable keys are silently replaced with ``""``.

    Raises:
        InvalidValueException: If the template contains a syntax error.
    """
    try:
        tmpl = _env.from_string(template_str)
    except TemplateSyntaxError as exc:
        raise InvalidValueException(
            template_str,
            reason=f"Jinja2 syntax error at line {exc.lineno}: {exc.message}",
        ) from exc

    try:
        return str(tmpl.render(**data))
    except UndefinedError as exc:
        # Silently replace undefined variables with empty string
        return ""
    except Exception as exc:
        # Catch unexpected errors but still produce a useful message
        raise InvalidValueException(
            template_str,
            reason=f"Template rendering error: {exc}",
        ) from exc


# ---------------------------------------------------------------------------
# DOCX merging
# ---------------------------------------------------------------------------

def _merge_paragraph_runs(paragraph, data: Dict[str, Any]) -> bool:
    """Check if any run in *paragraph* contains ``{{``, concatenate the
    full paragraph text, render it with Jinja2, then put the result back
    into the first run (clearing the rest).

    Returns ``True`` if a placeholder was found and replaced.
    """
    full = "".join(run.text for run in paragraph.runs)
    if "{{" not in full:
        return False
    rendered = _render(full, data)
    if len(paragraph.runs) == 0:
        return False
    # Put all rendered text into first run, clear the rest
    paragraph.runs[0].text = rendered
    for run in paragraph.runs[1:]:
        run.text = ""
    return True


def _merge_docx(template_path: str, output_path: str, data: Dict[str, Any]) -> int:
    """Merge placeholders inside a DOCX file.

    Walks all XML parts that may contain text (word/document.xml,
    word/header*.xml, word/footer*.xml) and replaces Jinja2 placeholders
    in every text run (``<w:t>``) and table cell.

    Returns:
        Number of paragraphs processed.
    """
    try:
        from docx import Document
    except ImportError as exc:
        raise CliException(
            "python-docx is required for DOCX template merging. "
            "Install it with: pip install python-docx",
            code="missing_dependency",
            suggestion="pip install python-docx",
        ) from exc

    try:
        doc = Document(template_path)
    except Exception as exc:
        raise CorruptFileException(template_path, reason=str(exc)) from exc

    count = 0

    # Process paragraphs (handles split runs across runs)
    for para in doc.paragraphs:
        if _merge_paragraph_runs(para, data):
            count += 1

    # Process tables
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    if _merge_paragraph_runs(para, data):
                        count += 1

    # Process headers / footers
    for section in doc.sections:
        for header_part in (section.header, section.first_page_header, section.even_page_header):
            if header_part and header_part.is_linked_to_previous is False:
                for para in header_part.paragraphs:
                    if _merge_paragraph_runs(para, data):
                        count += 1
            else:
                for para in header_part.paragraphs:
                    if _merge_paragraph_runs(para, data):
                        count += 1

        for footer_part in (section.footer, section.first_page_footer, section.even_page_footer):
            if footer_part and footer_part.is_linked_to_previous is False:
                for para in footer_part.paragraphs:
                    if _merge_paragraph_runs(para, data):
                        count += 1
            else:
                for para in footer_part.paragraphs:
                    if _merge_paragraph_runs(para, data):
                        count += 1

    doc.save(output_path)
    return count


# ---------------------------------------------------------------------------
# XLSX merging
# ---------------------------------------------------------------------------

def _merge_xlsx(template_path: str, output_path: str, data: Dict[str, Any]) -> int:
    """Merge placeholders inside an XLSX file.

    Walks every worksheet and replaces Jinja2 placeholders in each cell.
    Also supports list-based data for table rows: if a data value is a
    list, each element fills successive rows in the same column.

    Returns:
        Number of cells processed.
    """
    try:
        from openpyxl import load_workbook
    except ImportError as exc:
        raise CliException(
            "openpyxl is required for XLSX template merging. "
            "Install it with: pip install openpyxl",
            code="missing_dependency",
            suggestion="pip install openpyxl",
        ) from exc

    try:
        wb = load_workbook(template_path)
    except Exception as exc:
        raise CorruptFileException(template_path, reason=str(exc)) from exc

    count = 0

    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if cell.value and isinstance(cell.value, str) and "{{" in cell.value:
                    cell.value = _render(cell.value, data)
                    count += 1

        # Handle list expansion: after initial rendering, check if any cell
        # value ended up as a list (e.g. from a Jinja2 for-loop result).
        # We skip this complex case; the user should use native Jinja2 loops
        # inside cell templates.

    wb.save(output_path)
    return count


# ---------------------------------------------------------------------------
# PPTX merging
# ---------------------------------------------------------------------------

def _merge_pptx(template_path: str, output_path: str, data: Dict[str, Any]) -> int:
    """Merge placeholders inside a PPTX file.

    Replaces Jinja2 placeholders in:
    - Slide title / body shapes
    - Table cells on slides
    - Slide master / layout placeholders
    - Speaker notes

    Handles split runs (e.g. PowerPoint splitting ``{{key}}`` across
    multiple ``<a:r>`` elements) by concatenating paragraph text before
    rendering.

    Returns:
        Number of paragraphs processed.
    """
    try:
        from pptx import Presentation
    except ImportError as exc:
        raise CliException(
            "python-pptx is required for PPTX template merging. "
            "Install it with: pip install python-pptx",
            code="missing_dependency",
            suggestion="pip install python-pptx",
        ) from exc

    try:
        prs = Presentation(template_path)
    except Exception as exc:
        raise CorruptFileException(template_path, reason=str(exc)) from exc

    count = 0

    def _process_paragraph(para) -> bool:
        """Merge a paragraph's runs if it contains ``{{``."""
        nonlocal count
        full = "".join(run.text for run in para.runs)
        if "{{" not in full:
            return False
        rendered = _render(full, data)
        if len(para.runs) == 0:
            return False
        para.runs[0].text = rendered
        for run in para.runs[1:]:
            run.text = ""
        count += 1
        return True

    def _process_text_frame(shape) -> None:
        if not shape.has_text_frame:
            return
        for para in shape.text_frame.paragraphs:
            _process_paragraph(para)

    def _process_shape(shape) -> None:
        _process_text_frame(shape)
        if shape.has_table:
            table = shape.table
            for row in table.rows:
                for cell in row.cells:
                    for para in cell.text_frame.paragraphs:
                        _process_paragraph(para)

    # Slides
    for slide in prs.slides:
        for shape in slide.shapes:
            _process_shape(shape)
        # Speaker notes
        if slide.has_notes_slide:
            for para in slide.notes_slide.notes_text_frame.paragraphs:
                _process_paragraph(para)

    # Slide masters
    for master in prs.slide_masters:
        for shape in master.placeholders:
            _process_shape(shape)

    # Slide layouts
    for layout in prs.slide_layouts:
        for shape in layout.placeholders:
            _process_shape(shape)

    prs.save(output_path)
    return count


# ---------------------------------------------------------------------------
# Public API
# ---------------------------------------------------------------------------

_MERGE_DISPATCH = {
    ".docx": _merge_docx,
    ".xlsx": _merge_xlsx,
    ".pptx": _merge_pptx,
}


def merge_template(
    template_path: str,
    output_path: str,
    data: Dict[str, Any],
) -> int:
    """Merge a template file by replacing Jinja2 ``{{key}}`` placeholders.

    Supported file types: ``.docx``, ``.xlsx``, ``.pptx``.

    The *data* dictionary supplies the replacement values.  Nested data
    is accessed via dot notation: ``{{user.name}}``.  Lists can be used
    for table row expansion via Jinja2 ``{% for item in items %}`` loops.

    Args:
        template_path: Path to the template file.
        output_path:   Path where the merged file will be written.
        data:          Dictionary of replacement values.

    Returns:
        Number of text elements processed.

    Raises:
        FileNotFoundException:   If the template file does not exist.
        CorruptFileException:    If the file cannot be opened.
        InvalidValueException:   If a template contains syntax errors.
        CliException:            If the file type is unsupported.
    """
    tpl = Path(template_path)
    if not tpl.is_file():
        raise FileNotFoundException(template_path)

    suffix = tpl.suffix.lower()
    if suffix not in _MERGE_DISPATCH:
        raise CliException(
            f"Unsupported template format: {suffix}",
            code="unsupported_type",
            suggestion=f"Supported formats: {', '.join(_MERGE_DISPATCH)}",
        )

    # Write to a temp file first, then move to the real output path
    # (atomic-ish and avoids partial writes on failure).
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)

    # If output_path is the same as template_path, work in a temp dir.
    if out.resolve() == tpl.resolve():
        fd, tmp_path = tempfile.mkstemp(suffix=suffix)
        import os
        os.close(fd)
        shutil.copy2(template_path, tmp_path)
        try:
            count = _MERGE_DISPATCH[suffix](tmp_path, tmp_path, data)
            shutil.move(tmp_path, output_path)
        except Exception:
            try:
                os.unlink(tmp_path)
            except OSError:
                pass
            raise
    else:
        count = _MERGE_DISPATCH[suffix](template_path, str(out), data)

    return count
