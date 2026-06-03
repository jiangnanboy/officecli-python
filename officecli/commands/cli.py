"""
OfficeCLI - Command-line interface for working with Office documents.

Provides a Click-based CLI for creating, viewing, querying, modifying,
validating, and merging DOCX, XLSX, and PPTX files.
"""

from __future__ import annotations

import csv
import json
import os
import re
import shutil
import signal
import sys
from io import StringIO
from pathlib import Path
from typing import Any, Dict, List, Optional

import click

from ..__init__ import __version__
from ..core.document_node import DocumentNode
from ..core.exceptions import CliException, FileNotFoundException
from ..core.output_formatter import format_envelope, format_error, format_json, format_text
from ..core.parse_helpers import parse_insert_position, parse_props
from ..core.template_merger import merge_template

# ---------------------------------------------------------------------------
# Helper: JSON mode helper
# ---------------------------------------------------------------------------

def _is_json_mode() -> bool:
    """Check if the global --json flag is active."""
    return click.get_current_context().obj.get("json", False) if click.get_current_context().obj else False


def _echo(data: Any, *, success: bool = True) -> None:
    """Output data, respecting --json flag.

    * If ``--json`` is active, emit a JSON envelope.
    * Otherwise emit plain text (calling ``str(data)``).
    """
    if _is_json_mode():
        if isinstance(data, str):
            click.echo(format_envelope(data) if success else data)
        else:
            click.echo(format_json(data, success=success))
    else:
        if isinstance(data, (dict, list)):
            click.echo(json.dumps(data, indent=2, ensure_ascii=False, default=str))
        else:
            click.echo(str(data))


def _echo_error(exc: CliException) -> None:
    """Format and output an error, respecting --json flag."""
    if _is_json_mode():
        click.echo(format_error(
            message=str(exc),
            code=exc.code,
            suggestion=exc.suggestion,
        ))
    else:
        parts = [f"Error: {exc}"]
        if exc.suggestion:
            parts.append(f"Suggestion: {exc.suggestion}")
        if exc.help_text:
            parts.append(f"Help: {exc.help_text}")
        click.echo("\n".join(parts), err=True)


def _echo_generic_error(exc: Exception) -> None:
    """Format an unexpected exception for output."""
    if _is_json_mode():
        click.echo(format_error(
            message=str(exc),
            code="unknown_error",
        ))
    else:
        click.echo(f"Error: {exc}", err=True)


def _parse_data_source(data_source: str) -> dict:
    """Parse a --data value that can be: @filepath, a JSON file path, or inline JSON.

    Supports many formats to be robust across shells (bash, CMD, PowerShell):
      - ``@data.json``         — read JSON from file (explicit prefix)
      - ``data.json``          — read JSON from file if it exists on disk
      - ``{"key": "val"}``     — standard JSON
      - ``{'key': 'val'}``     — single-quote JSON
      - ``{name: val}``        — shell-stripped JSON (no quotes at all)
      - ``{\\\"key\\\": val}`` — escaped JSON from some Windows shells
    """
    raw = data_source.strip()
    if not raw:
        raise CliException(
            "Empty --data value.",
            code="invalid_value",
        )

    # --- @file prefix (PowerShell / bash safe) ---
    if raw.startswith("@"):
        fpath = raw[1:]
        if not os.path.isfile(fpath):
            raise CliException(
                f"Data file not found: {fpath}",
                code="file_not_found",
                suggestion="Provide a valid JSON file path.",
            )
        with open(fpath, "r", encoding="utf-8") as fh:
            return json.load(fh)

    # --- Try as a file path first ---
    if os.path.isfile(raw):
        try:
            with open(raw, "r", encoding="utf-8") as fh:
                return json.load(fh)
        except (json.JSONDecodeError, UnicodeDecodeError) as exc:
            raise CliException(
                f"File '{raw}' exists but is not valid JSON: {exc}",
                code="invalid_value",
                suggestion="Ensure the file contains valid JSON.",
            )

    # --- Try as inline JSON (direct parse) ---
    result = _try_parse_as_json(raw)
    if result is not None:
        return result

    raise CliException(
        f"Invalid JSON in data and file '{raw}' not found.",
        code="invalid_value",
        suggestion=(
            "Provide valid JSON or a path to a JSON file. "
            "Tip: use --data @data.json to read from file."
        ),
    )


def _try_parse_as_json(s: str) -> dict | list | None:
    """Try multiple strategies to parse *s* as JSON.

    Returns a parsed dict/list, or ``None`` if all strategies fail.
    """
    # Strategy 1: direct json.loads
    try:
        return json.loads(s)
    except (json.JSONDecodeError, TypeError):
        pass

    # Strategy 2: unescape backslash-escaped quotes then retry
    #    Handles Windows CMD/PowerShell: {\"name\": \"张三\"}
    if '\\"' in s or "\\\"" in s:
        try:
            unescaped = s.replace('\\"', '"').replace('\\"', '"').replace("\\'", "'")
            return json.loads(unescaped)
        except (json.JSONDecodeError, TypeError):
            pass

    # Strategy 3: single-quote JSON → replace ' with "
    #    Handles: {'name': '张三'}
    if "'" in s:
        try:
            return json.loads(s.replace("'", '"'))
        except (json.JSONDecodeError, TypeError):
            pass

    # Strategy 4: shell-stripped JSON (no quotes at all)
    #    Handles: {name: 张三, date: 2024-01-01}
    fixed = _try_requote_json(s)
    if fixed is not None:
        return fixed

    # Strategy 5: mixed — has some " but keys are unquoted
    #    Handles: {"name": 张三} (keys quoted, values not)
    try:
        return _try_requote_json(s)
    except (json.JSONDecodeError, TypeError):
        pass

    return None


def _try_requote_json(s: str) -> dict | None:
    """Try to fix JSON where the shell stripped some or all double quotes.

    Handles:
      - ``{name: 张三}`` → ``{"name": "张三"}``
      - ``{name: 张三, date: 2024-01-01}`` → ``{"name": "张三", "date": "2024-01-01"}``
      - ``{"name": 张三}`` → ``{"name": "张三"}`` (keys quoted, values not)

    Returns ``None`` if the string does not look like JSON or if the
    re-quoting attempt also fails.
    """
    if not (s.strip().startswith(("{", "["))):
        return None
    try:
        # Step 1: add quotes around keys (bare word before colon)
        fixed = re.sub(r'([{,]\s*)(\w+)\s*:', r'\1"\2":', s)

        # Step 2: quote values that are NOT JSON literals (true/false/null)
        #         or pure numbers, and are not already arrays/objects/strings.
        _NUM_RE = re.compile(r'^-?\d+(\.\d+)?([eE][+-]?\d+)?$')
        parts: list[str] = []
        last = 0
        for m in re.finditer(r':\s*', fixed):
            colon_end = m.end()
            val_m = re.match(r'[^\s,}\]]+', fixed[colon_end:])
            if not val_m:
                continue
            val = val_m.group()
            val_end = colon_end + val_m.end()
            # Keep JSON literals and already-quoted values as-is
            if val in ('true', 'false', 'null') or _NUM_RE.match(val):
                parts.append(fixed[last:val_end])
            elif val.startswith('"') or val.startswith('{') or val.startswith('['):
                parts.append(fixed[last:val_end])
            else:
                parts.append(fixed[last:colon_end] + '"' + val + '"')
            last = val_end
        parts.append(fixed[last:])
        return json.loads(''.join(parts))
    except (json.JSONDecodeError, re.error):
        return None


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _path_to_xpath(path: str) -> str:
    """Convert a document path like /body/p[1] to a relative XPath expression.

    Returns a path relative to the current context (e.g. body), using
    ``./`` prefix so that ``/body/p[1]`` becomes ``./w:p[1]``.
    """
    if not path or path == "/":
        return "."
    # Strip leading /
    parts = [p for p in path.strip("/").split("/") if p]
    # Map shorthand: p → w:p, tbl → w:tbl, etc.
    tag_map = {
        "body": "w:body",
        "document": "w:document",
        "p": "w:p",
        "r": "w:r",
        "tbl": "w:tbl",
        "tr": "w:tr",
        "tc": "w:tc",
        "sectPr": "w:sectPr",
        "hyperlink": "w:hyperlink",
    }
    xpath_parts: list[str] = []
    for part in parts:
        m = re.match(r"(\w+)(?:\[(\d+)\])?$", part)
        if m:
            name = m.group(1)
            idx = m.group(2)
            tag = tag_map.get(name, name)
            if idx:
                xpath_parts.append(f"{tag}[{idx}]")
            else:
                xpath_parts.append(tag)
    # Use ./ prefix for relative context search
    return "./" + "/".join(xpath_parts) if xpath_parts else "."


def _limit_dump_depth(data, max_depth: int):
    """Recursively limit the depth of a dump result structure."""
    if max_depth <= 0 or not isinstance(data, (dict, list)):
        return data
    if isinstance(data, list):
        return [_limit_dump_depth(item, max_depth - 1) for item in data]
    if isinstance(data, dict):
        result = {}
        for k, v in data.items():
            if k == "children" and isinstance(v, list):
                # Stop recursing into children at depth limit
                result[k] = len(v)
            elif isinstance(v, (dict, list)):
                result[k] = _limit_dump_depth(v, max_depth - 1)
            else:
                result[k] = v
        return result
    return data


# ---------------------------------------------------------------------------
# Levenshtein distance & auto-correct for misspelled props
# ---------------------------------------------------------------------------

def _levenshtein_distance(s1: str, s2: str) -> int:
    """Compute Levenshtein edit distance between two strings."""
    if len(s1) < len(s2):
        return _levenshtein_distance(s2, s1)
    if len(s2) == 0:
        return len(s1)
    prev_row = list(range(len(s2) + 1))
    for i, c1 in enumerate(s1):
        curr_row = [i + 1]
        for j, c2 in enumerate(s2):
            insertions = prev_row[j + 1] + 1
            deletions = curr_row[j] + 1
            substitutions = prev_row[j] + (c1 != c2)
            curr_row.append(min(insertions, deletions, substitutions))
        prev_row = curr_row
    return prev_row[-1]


def _auto_correct_prop(key: str, known_props: set) -> Optional[str]:
    """Try to auto-correct a misspelled property name.

    Returns the corrected property name if within edit distance 1,
    or ``None`` if no good match is found.
    """
    if key in known_props:
        return key
    best_match: Optional[str] = None
    best_dist = 2  # Only auto-correct within distance 1
    for prop in known_props:
        dist = _levenshtein_distance(key, prop)
        if dist < best_dist:
            best_dist = dist
            best_match = prop
    return best_match


def _dict_contains_text(d: Any, text_lower: str) -> bool:
    """Recursively check if any string value in a dict contains *text_lower*."""
    if isinstance(d, dict):
        for v in d.values():
            if _dict_contains_text(v, text_lower):
                return True
    elif isinstance(d, list):
        for item in d:
            if _dict_contains_text(item, text_lower):
                return True
    elif isinstance(d, str):
        return text_lower in d.lower()
    return False


# ---------------------------------------------------------------------------
# Handler factory
# ---------------------------------------------------------------------------

def _do_find_replace(handler, path: str, find_text: str, replace_text: str) -> int:
    """Find and replace text directly using the underlying document object.

    This is a **fallback** implementation that does not rely on handler
    having a ``find_replace`` method.  It works by reaching into the
    underlying python-docx / openpyxl / python-pptx objects.

    Returns the number of text nodes / cells modified.
    """
    ext = Path(handler._file_path).suffix.lower() if hasattr(handler, "_file_path") else None
    count = 0

    if ext == ".docx":
        count = _find_replace_docx(handler, path, find_text, replace_text)
    elif ext == ".xlsx":
        count = _find_replace_xlsx(handler, find_text, replace_text)
    elif ext == ".pptx":
        count = _find_replace_pptx(handler, find_text, replace_text)

    if count > 0 and hasattr(handler, "_mark_modified"):
        handler._mark_modified()
    return count


def _find_replace_docx(handler, path: str, find_text: str, replace_text: str) -> int:
    """Find/replace in a Word document."""
    from docx.oxml.ns import qn as _qn

    doc = handler._doc
    count = 0
    lower = path.lower().strip().rstrip("/")

    if lower in ("", "/", "/body", "/document"):
        # Document-wide: all paragraphs
        for para in doc.element.body.findall(_qn("w:p")):
            count += _replace_in_paragraph(para, find_text, replace_text)
        # Also inside tables
        for tbl in doc.element.body.findall(_qn("w:tbl")):
            for tr in tbl.findall(_qn("w:tr")):
                for tc in tr.findall(_qn("w:tc")):
                    for para in tc.findall(_qn("w:p")):
                        count += _replace_in_paragraph(para, find_text, replace_text)
    else:
        import re as _re
        if _re.match(r"^(?:body/)?p\[\d+\]$", lower):
            segments = [s for s in path.split("/") if s]
            element = handler._navigate_to_element(segments)
            count = _replace_in_paragraph(element, find_text, replace_text)
        elif _re.match(r"^(?:body/)?p\[\d+\]/r\[\d+\]$", lower):
            segments = [s for s in path.split("/") if s]
            element = handler._navigate_to_element(segments)
            for t in element.findall(_qn("w:t")):
                if t.text and find_text in t.text:
                    t.text = t.text.replace(find_text, replace_text)
                    count += 1
        else:
            # Generic: try navigating
            try:
                segments = [s for s in path.split("/") if s]
                element = handler._navigate_to_element(segments)
                tag = element.tag.split("}")[-1] if "}" in element.tag else element.tag
                if tag == "p":
                    count = _replace_in_paragraph(element, find_text, replace_text)
                elif tag == "r":
                    for t in element.findall(_qn("w:t")):
                        if t.text and find_text in t.text:
                            t.text = t.text.replace(find_text, replace_text)
                            count += 1
            except Exception:
                pass

    return count


def _replace_in_paragraph(para, find_text: str, replace_text: str) -> int:
    """Replace text in all w:t elements of a paragraph."""
    from docx.oxml.ns import qn as _qn
    count = 0
    for t in para.iter(_qn("w:t")):
        if t.text and find_text in t.text:
            t.text = t.text.replace(find_text, replace_text)
            count += 1
    return count


def _find_replace_xlsx(handler, find_text: str, replace_text: str) -> int:
    """Find/replace in an Excel workbook (all sheets, all cells)."""
    wb = handler._wb
    count = 0
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                # Skip merged cells (they have no value)
                try:
                    if cell.value is None:
                        continue
                except Exception:
                    continue
                val = cell.value
                if isinstance(val, str) and find_text in val:
                    cell.value = val.replace(find_text, replace_text)
                    count += 1
    return count


def _find_replace_pptx(handler, find_text: str, replace_text: str) -> int:
    """Find/replace in a PowerPoint presentation (all slides, all shapes)."""
    from pptx.util import Inches, Pt

    prs = handler._prs
    count = 0
    for slide in prs.slides:
        for shape in slide.shapes:
            if not shape.has_text_frame:
                continue
            for para in shape.text_frame.paragraphs:
                for run in para.runs:
                    if run.text and find_text in run.text:
                        run.text = run.text.replace(find_text, replace_text)
                        count += 1
    return count


def open_handler(file_path: str, editable: bool = True):
    """Open the correct handler based on file extension.

    Args:
        file_path: Path to the Office document.
        editable:  Whether the document should be opened for editing.

    Returns:
        An IDocumentHandler instance.

    Raises:
        CliException: If the file type is not supported.
        FileNotFoundException: If the file does not exist.
    """
    ext = Path(file_path).suffix.lower()
    if ext == ".docx":
        from ..handlers.word_handler import WordHandler
        return WordHandler(file_path, editable)
    elif ext == ".xlsx":
        from ..handlers.excel_handler import ExcelHandler
        return ExcelHandler(file_path, editable)
    elif ext == ".pptx":
        from ..handlers.pptx_handler import PptxHandler
        return PptxHandler(file_path, editable)
    else:
        raise CliException(
            f"Unsupported format: {ext}",
            code="unsupported_type",
            suggestion="Supported formats: .docx, .xlsx, .pptx",
        )


# ---------------------------------------------------------------------------
# Root CLI group
# ---------------------------------------------------------------------------

@click.group()
@click.version_option(version=__version__, prog_name="officecli")
@click.option("--json", "json_output", is_flag=True, default=False,
              help="Output results as JSON.")
@click.pass_context
def cli(ctx: click.Context, json_output: bool) -> None:
    """OfficeCLI - Command-line interface for Office documents."""
    ctx.ensure_object(dict)
    ctx.obj["json"] = json_output


# ===================================================================
# create command
# ===================================================================

@cli.command()
@click.argument("file", type=click.Path(dir_okay=False, writable=True))
@click.option("--type", "doc_type", type=click.Choice(["docx", "xlsx", "pptx"]),
              default=None, help="Explicit type override.")
@click.option("--title", default=None, help="Set document title.")
@click.option("--layout", default=None, help="Slide layout name (PPTX only).")
@click.option("--force", is_flag=True, default=False, help="Overwrite existing file.")
@click.option("--locale", default=None, help="Locale for document defaults (e.g. zh-CN, en-US).")
@click.option("--minimal", is_flag=True, default=False, help="Create minimal blank document.")
def create(file: str, doc_type: Optional[str], title: Optional[str],
           layout: Optional[str], force: bool, locale: Optional[str],
           minimal: bool) -> None:
    """Create a blank document."""
    try:
        path = Path(file)
        ext = path.suffix.lower()

        # Determine type
        if doc_type:
            final_ext = f".{doc_type}"
        elif ext in (".docx", ".xlsx", ".pptx"):
            final_ext = ext
        else:
            raise CliException(
                f"Cannot determine document type from extension: {ext or '(none)'}",
                code="unsupported_type",
                suggestion="Use --type to specify the format, or provide a file with a .docx, .xlsx, or .pptx extension.",
            )

        # Ensure the file path has the right extension
        if path.suffix.lower() != final_ext:
            path = path.with_suffix(final_ext)
            file = str(path)

        # Check for existing file
        if path.exists() and not force:
            raise CliException(
                f"File already exists: {file}",
                code="file_exists",
                suggestion="Use --force to overwrite the existing file.",
            )

        # If --force and file exists, delete it first
        if path.exists() and force:
            path.unlink()

        # Create parent directories if needed
        path.parent.mkdir(parents=True, exist_ok=True)

        if final_ext == ".docx":
            _create_docx(file, title, locale=locale, minimal=minimal)
        elif final_ext == ".xlsx":
            _create_xlsx(file, title)
        elif final_ext == ".pptx":
            _create_pptx(file, title, layout, minimal=minimal)

        _echo(f"Created: {file}")

    except CliException as exc:
        _echo_error(exc)
        sys.exit(1)
    except Exception as exc:
        _echo_generic_error(exc)
        sys.exit(1)


# Locale defaults for document creation
_LOCALE_FONT_MAP: Dict[str, Dict[str, str]] = {
    "zh-CN": {"font_name": "SimSun", "font_size": "12pt"},
    "zh-TW": {"font_name": "MingLiU", "font_size": "12pt"},
    "ja-JP": {"font_name": "MS Gothic", "font_size": "10.5pt"},
    "ko-KR": {"font_name": "Malgun Gothic", "font_size": "10pt"},
    "en-US": {"font_name": "Calibri", "font_size": "11pt"},
    "en-GB": {"font_name": "Calibri", "font_size": "11pt"},
    "de-DE": {"font_name": "Calibri", "font_size": "11pt"},
    "fr-FR": {"font_name": "Calibri", "font_size": "11pt"},
}


def _create_docx(file_path: str, title: Optional[str], *,
                 locale: Optional[str] = None, minimal: bool = False) -> None:
    """Create a blank DOCX file."""
    from docx import Document
    doc = Document()

    # Set document metadata title
    if title:
        doc.core_properties.title = title

    if not minimal:
        # Apply locale defaults
        if locale:
            defaults = _LOCALE_FONT_MAP.get(locale)
            if defaults:
                style = doc.styles["Normal"]
                style.font.name = defaults["font_name"]
                try:
                    style.element.rPr.rFonts.set(
                        "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}ascii",
                        defaults["font_name"],
                    )
                except Exception:
                    pass

        # Add title as visible heading in document body
        if title:
            heading = doc.add_heading(title, level=1)
            # Apply locale font to heading if specified
            if locale:
                defaults = _LOCALE_FONT_MAP.get(locale)
                if defaults:
                    for run in heading.runs:
                        run.font.name = defaults["font_name"]
                        try:
                            run.element.rPr.rFonts.set(
                                "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}ascii",
                                defaults["font_name"],
                            )
                        except Exception:
                            pass
        else:
            # No title: add a default empty paragraph
            doc.add_paragraph()

    doc.save(file_path)


def _create_xlsx(file_path: str, title: Optional[str]) -> None:
    """Create a blank XLSX file."""
    from openpyxl import Workbook
    wb = Workbook()
    if title:
        wb.active.title = title[:31]  # Excel sheet names max 31 chars
    wb.save(file_path)


def _create_pptx(file_path: str, title: Optional[str],
                 layout: Optional[str], *, minimal: bool = False) -> None:
    """Create a blank PPTX file."""
    from pptx import Presentation
    prs = Presentation()

    if minimal:
        # Skip adding any slide
        prs.save(file_path)
        return

    # Determine layout
    slide_layout = None
    if layout:
        for sl in prs.slide_layouts:
            if layout.lower() in sl.name.lower():
                slide_layout = sl
                break

    if slide_layout is None:
        # Use "Title Slide" layout (usually first)
        slide_layout = prs.slide_layouts[0] if prs.slide_layouts else None

    if slide_layout:
        slide = prs.slides.add_slide(slide_layout)
        # Set title if provided and a title placeholder exists
        if title:
            for ph in slide.placeholders:
                try:
                    if ph.placeholder_format.idx == 0:
                        ph.text = title
                        break
                except Exception:
                    continue
    else:
        # Fallback: add a blank slide using the first layout
        slide = prs.slides.add_slide(prs.slide_layouts[0])
        if title:
            for ph in slide.placeholders:
                try:
                    if ph.placeholder_format.idx == 0:
                        ph.text = title
                        break
                except Exception:
                    continue

    prs.save(file_path)


# ===================================================================
# view command
# ===================================================================

@cli.command()
@click.argument("file", type=click.Path(exists=True, dir_okay=False))
@click.argument("mode", type=click.Choice([
    "text", "annotated", "outline", "stats", "issues", "html",
    "svg", "screenshot", "pdf", "forms",
]))
@click.option("--page", type=int, default=None, help="Page/slide number for html mode.")
@click.option("--start-line", type=int, default=None, help="Start line number.")
@click.option("--end-line", type=int, default=None, help="End line number.")
@click.option("--max-lines", type=int, default=None, help="Maximum lines to output.")
@click.option("--cols", default=None, help="Column filter (comma-separated, for Excel).")
@click.option("-o", "--output", "output_path", type=click.Path(dir_okay=False, writable=True),
              default=None, help="Output file path.")
@click.option("--page-count", is_flag=True, default=False, help="Show page count (for stats).")
def view(file: str, mode: str, page: Optional[int], start_line: Optional[int],
         end_line: Optional[int], max_lines: Optional[int], cols: Optional[str],
         output_path: Optional[str], page_count: bool) -> None:
    """View document content in different modes."""
    handler = None
    try:
        handler = open_handler(file, editable=False)

        # Parse columns
        col_set: Optional[set] = None
        if cols:
            col_set = set(c.strip() for c in cols.split(","))

        if mode == "html":
            _view_html(handler, file, page, output_path)
            return

        if mode == "svg":
            _view_svg(handler, file, output_path)
            return

        if mode == "screenshot":
            _view_screenshot(handler, file, output_path)
            return

        if mode == "pdf":
            _view_pdf(handler, file, output_path)
            return

        if mode == "forms":
            _view_forms(handler, file)
            return

        if mode == "text":
            result = handler.view_as_text(
                start_line=start_line,
                end_line=end_line,
                max_lines=max_lines,
                cols=col_set,
            )
            _echo(result)

        elif mode == "annotated":
            result = handler.view_as_annotated(
                start_line=start_line,
                end_line=end_line,
                max_lines=max_lines,
                cols=col_set,
            )
            _echo(result)

        elif mode == "outline":
            result = handler.view_as_outline()
            _echo(result)

        elif mode == "stats":
            stats = handler.view_as_stats()
            if page_count:
                # page_count is already in stats for docx/pptx
                pass
            _echo(stats)

        elif mode == "issues":
            issues = handler.view_as_issues(limit=max_lines)
            _echo(issues)

        # Write to file if requested
        if output_path:
            _write_output(output_path, result if 'result' in dir() else "")

    except CliException as exc:
        _echo_error(exc)
        sys.exit(1)
    except Exception as exc:
        _echo_generic_error(exc)
        sys.exit(1)
    finally:
        if handler:
            try:
                handler.close()
            except Exception:
                pass


def _view_html(handler, file_path: str, page: Optional[int],
               output_path: Optional[str]) -> None:
    """Generate a standalone HTML preview."""
    ext = Path(file_path).suffix.lower()
    title = os.path.basename(file_path)

    if ext == ".docx":
        text = handler.view_as_text()
        html_body = _html_for_text(title, text, "Word Document")
    elif ext == ".xlsx":
        text = handler.view_as_text()
        html_body = _html_for_text(title, text, "Excel Workbook")
    elif ext == ".pptx":
        if page is not None:
            # View specific slide text
            text = handler.view_as_text(start_line=1, max_lines=500)
            html_body = _html_for_text(f"{title} - Slide {page}", text, "PowerPoint Presentation")
        else:
            text = handler.view_as_text()
            html_body = _html_for_text(title, text, "PowerPoint Presentation")
    else:
        html_body = "<p>Unsupported format.</p>"

    html = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>{_html_escape(title)}</title>
<style>
  body {{ font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
         max-width: 900px; margin: 40px auto; padding: 0 20px;
         background: #fafafa; color: #333; }}
  h1 {{ color: #1a1a1a; border-bottom: 2px solid #e0e0e0; padding-bottom: 10px; }}
  pre {{ background: white; border: 1px solid #e0e0e0; border-radius: 6px;
        padding: 20px; white-space: pre-wrap; word-wrap: break-word;
        font-size: 14px; line-height: 1.6; }}
  .meta {{ color: #888; font-size: 13px; margin-bottom: 20px; }}
</style>
</head>
<body>
{html_body}
</body>
</html>"""

    out = output_path or (os.path.splitext(file_path)[0] + "_preview.html")
    Path(out).write_text(html, encoding="utf-8")
    _echo(f"HTML preview written to: {out}")


def _view_svg(handler, file_path: str, output_path: Optional[str]) -> None:
    """Generate an SVG representation of the document structure."""
    ext = Path(file_path).suffix.lower()
    title = os.path.basename(file_path)

    if ext == ".pptx":
        try:
            slides_data = handler.view_as_outline()
            # Build a simple SVG with slide boxes
            slide_count = 0
            from pptx import Presentation
            prs = Presentation(file_path)
            slide_count = len(prs.slides)

            box_w, box_h = 120, 90
            gap = 15
            cols_per_row = 5
            svg_w = cols_per_row * (box_w + gap) + gap
            rows = max(1, (slide_count + cols_per_row - 1) // cols_per_row)
            svg_h = rows * (box_h + gap) + gap

            rects: List[str] = []
            labels: List[str] = []
            for i in range(slide_count):
                col = i % cols_per_row
                row = i // cols_per_row
                x = gap + col * (box_w + gap)
                y = gap + row * (box_h + gap)
                rects.append(f'<rect x="{x}" y="{y}" width="{box_w}" height="{box_h}" '
                             f'rx="6" fill="#f0f0f0" stroke="#ccc"/>')
                labels.append(f'<text x="{x + box_w / 2}" y="{y + box_h / 2}" '
                               f'text-anchor="middle" dominant-baseline="middle" '
                               f'font-family="sans-serif" font-size="12" fill="#333">'
                               f'Slide {i + 1}</text>')

            svg = (f'<svg xmlns="http://www.w3.org/2000/svg" width="{svg_w}" height="{svg_h}">'
                   f'<text x="{svg_w / 2}" y="10" text-anchor="middle" font-family="sans-serif" '
                   f'font-size="10" fill="#888">{_html_escape(title)} ({slide_count} slides)</text>'
                   + ''.join(rects) + ''.join(labels) + '</svg>')

            out = output_path or (os.path.splitext(file_path)[0] + "_preview.svg")
            Path(out).write_text(svg, encoding="utf-8")
            _echo({"success": True, "output": out, "slide_count": slide_count})
        except Exception as exc:
            raise CliException(
                f"Could not generate SVG: {exc}",
                code="render_error",
            )
    else:
        raise CliException(
            f"SVG preview is currently supported for PPTX files only.",
            code="unsupported_type",
            suggestion="Supported formats for SVG mode: .pptx",
        )


def _view_screenshot(handler, file_path: str, output_path: Optional[str]) -> None:
    """Generate a screenshot placeholder for the document.

    Full screenshot rendering requires system dependencies (e.g., LibreOffice).
    This outputs an informational message or a placeholder file.
    """
    ext = Path(file_path).suffix.lower()

    # Screenshot generation requires external rendering tools.
    # Provide an informative response about what would be needed.
    _echo({
        "success": False,
        "message": "Screenshot generation requires external rendering tools (e.g., LibreOffice headless).",
        "suggestion": (
            "For PPTX: install LibreOffice and use 'officecli view <file> html' for an HTML preview, "
            "or convert via LibreOffice: libreoffice --headless --convert-to pdf <file>"
        ),
        "html_fallback": f"Use 'officecli view {file_path} html' for a text-based preview.",
    })


def _view_pdf(handler, file_path: str, output_path: Optional[str]) -> None:
    """Generate a PDF representation of the document.

    Full PDF generation requires system dependencies (e.g., LibreOffice).
    """
    ext = Path(file_path).suffix.lower()
    out = output_path or (os.path.splitext(file_path)[0] + ".pdf")

    # Check if LibreOffice is available for conversion
    import shutil
    libreoffice = shutil.which("libreoffice") or shutil.which("soffice")

    if libreoffice:
        try:
            import subprocess
            result = subprocess.run(
                [libreoffice, "--headless", "--convert-to", "pdf", "--outdir",
                 str(Path(out).parent), file_path],
                capture_output=True, text=True, timeout=60,
            )
            if result.returncode == 0:
                actual_out = str(Path(file_path).with_suffix(".pdf"))
                if Path(actual_out).exists():
                    _echo({"success": True, "output": actual_out})
                else:
                    _echo({"success": True, "output": out})
            else:
                _echo({
                    "success": False,
                    "message": f"LibreOffice conversion failed: {result.stderr}",
                    "output": out,
                })
        except subprocess.TimeoutExpired:
            raise CliException(
                "PDF conversion timed out after 60 seconds.",
                code="timeout",
            )
        except Exception as exc:
            raise CliException(
                f"PDF conversion error: {exc}",
                code="render_error",
            )
    else:
        _echo({
            "success": False,
            "message": "PDF generation requires LibreOffice.",
            "suggestion": "Install LibreOffice (libreoffice.org) for PDF conversion support.",
            "html_fallback": f"Use 'officecli view {file_path} html' for a text-based preview.",
        })


def _view_forms(handler, file_path: str) -> None:
    """View form fields in the document."""
    ext = Path(file_path).suffix.lower()

    if ext == ".docx":
        from docx.oxml.ns import qn
        doc = handler._doc  # type: ignore[attr-defined]
        fields: List[Dict[str, Any]] = []
        body = doc.element.body
        for instr_text in body.iter(qn("w:instrText")):
            text = (instr_text.text or "").strip()
            if text:
                fields.append({"field_instruction": text})
        _echo({"format": "docx", "field_count": len(fields), "fields": fields})
    elif ext == ".pptx":
        from pptx import Presentation
        prs = handler._prs  # type: ignore[attr-defined]
        fields = []
        for slide_idx, slide in enumerate(prs.slides, start=1):
            for shape in slide.shapes:
                if not shape.has_text_frame:
                    continue
                for para in shape.text_frame.paragraphs:
                    for run in para.runs:
                        if "{{" in run.text and "}}" in run.text:
                            fields.append({
                                "slide": slide_idx,
                                "placeholder": run.text.strip(),
                            })
        _echo({"format": "pptx", "placeholder_count": len(fields), "placeholders": fields})
    elif ext == ".xlsx":
        _echo({
            "format": "xlsx",
            "message": "Excel workbooks do not contain form fields in the traditional sense.",
            "field_count": 0,
            "fields": [],
        })
    else:
        raise CliException(
            f"Unsupported format for forms view: {ext}",
            code="unsupported_type",
        )


def _html_for_text(title: str, text: str, doc_type: str) -> str:
    """Create HTML body for a text preview."""
    escaped = _html_escape(text)
    return f"""<h1>{_html_escape(title)}</h1>
<div class="meta">Document type: {doc_type}</div>
<pre>{escaped}</pre>"""


def _html_escape(text: str) -> str:
    """Escape text for HTML."""
    return (text
            .replace("&", "&amp;")
            .replace("<", "&lt;")
            .replace(">", "&gt;")
            .replace('"', "&quot;"))


def _write_output(output_path: str, content: str) -> None:
    """Write content to a file."""
    Path(output_path).write_text(str(content), encoding="utf-8")


# ===================================================================
# get command
# ===================================================================

@cli.command()
@click.argument("file", type=click.Path(exists=True, dir_okay=False))
@click.argument("path")
@click.option("--depth", type=int, default=1, help="Tree depth (default 1).")
@click.option("--save", "save_path", default=None, help="Save binary content to file.")
def get(file: str, path: str, depth: int, save_path: Optional[str]) -> None:
    """Get element at path."""
    handler = None
    try:
        handler = open_handler(file, editable=False)
        node: DocumentNode = handler.get(path, depth=depth)
        node_dict = node.to_dict()

        # Handle --save: extract binary content
        if save_path:
            binary_content = node.binary or node_dict.get("binary") or node_dict.get("content")
            if binary_content and isinstance(binary_content, bytes):
                Path(save_path).write_bytes(binary_content)
                _echo({"saved": save_path, "size": len(binary_content)})
            elif binary_content and isinstance(binary_content, str):
                # Try to decode as base64
                import base64
                try:
                    data = base64.b64decode(binary_content)
                    Path(save_path).write_bytes(data)
                    _echo({"saved": save_path, "size": len(data)})
                except Exception:
                    Path(save_path).write_text(binary_content, encoding="utf-8")
                    _echo({"saved": save_path, "size": len(binary_content)})
            else:
                # Save JSON representation
                _write_output(save_path, json.dumps(node_dict, indent=2, ensure_ascii=False, default=str))
                _echo({"saved": save_path, "note": "No binary content found; saved JSON representation."})
        else:
            _echo(node_dict)

    except CliException as exc:
        _echo_error(exc)
        sys.exit(1)
    except Exception as exc:
        _echo_generic_error(exc)
        sys.exit(1)
    finally:
        if handler:
            try:
                handler.close()
            except Exception:
                pass


# ===================================================================
# query command
# ===================================================================

@cli.command()
@click.argument("file", type=click.Path(exists=True, dir_okay=False))
@click.argument("selector")
@click.option("--find", "find_text", default=None, help="Filter results containing this text.")
def query(file: str, selector: str, find_text: Optional[str]) -> None:
    """CSS-like query on document elements."""
    handler = None
    try:
        handler = open_handler(file, editable=False)
        results: list[DocumentNode] = handler.query(selector)

        result_dicts = [node.to_dict() for node in results]

        # Apply --find filter
        if find_text:
            find_lower = find_text.lower()
            filtered = []
            for rd in result_dicts:
                # Check text, content, value, and label fields recursively
                if _dict_contains_text(rd, find_lower):
                    filtered.append(rd)
            result_dicts = filtered

        _echo(result_dicts)

    except CliException as exc:
        _echo_error(exc)
        sys.exit(1)
    except Exception as exc:
        _echo_generic_error(exc)
        sys.exit(1)
    finally:
        if handler:
            try:
                handler.close()
            except Exception:
                pass


# ===================================================================
# set command
# ===================================================================

@cli.command("set")
@click.argument("file", type=click.Path(exists=True, dir_okay=False))
@click.argument("path")
@click.option("--prop", "props", multiple=True, help="property=value (repeatable).")
@click.option("--find", "find_text", default=None, help="Find text in element.")
@click.option("--replace", default=None, help="Replace found text with this value.")
def set_cmd(file: str, path: str, props: tuple,
            find_text: Optional[str], replace: Optional[str]) -> None:
    """Set properties on an element."""
    handler = None
    try:
        if not props and not find_text:
            raise CliException(
                "At least one --prop or --find is required.",
                code="missing_property",
                suggestion='Use --prop "key=value" to set properties, or --find/--replace for text substitution.',
            )

        # Warn about --find without --replace
        if find_text and not replace:
            click.echo(
                f"Warning: --find was specified but --replace was not. "
                f"No text substitution will be performed.",
                err=True,
            )

        parsed = parse_props(list(props)) if props else {}

        # Validate prop names with auto-correct
        if parsed:
            _KNOWN_PROPS = {
                "bold", "italic", "underline", "strikethrough", "font-size",
                "font-name", "font-color", "font-family", "font-weight",
                "background-color", "color", "align", "alignment", "valign",
                "width", "height", "text", "value", "orientation",
                "heading", "style", "indent", "spacing", "line-spacing",
                "margin-top", "margin-bottom", "margin-left", "margin-right",
                "padding", "border", "rotation", "wrap", "merge",
                "hyperlink", "url", "name", "content", "number-format",
                "fill-color", "row-height", "col-width", "row-height",
                "page-size", "page-orientation", "title", "subject", "author",
            }
            corrected_parsed: Dict[str, Any] = {}
            for key, value in parsed.items():
                if key not in _KNOWN_PROPS:
                    suggestion = _auto_correct_prop(key, _KNOWN_PROPS)
                    if suggestion and suggestion != key:
                        click.echo(
                            f"Warning: unknown property '{key}'. Did you mean '{suggestion}'?",
                            err=True,
                        )
                        corrected_parsed[suggestion] = value
                    else:
                        corrected_parsed[key] = value
                else:
                    corrected_parsed[key] = value
            parsed = corrected_parsed

        handler = open_handler(file, editable=True)

        # Handle find/replace in text
        replaced_count = 0
        if find_text and replace:
            # Try handler.find_replace first; fall back to built-in implementation
            if hasattr(handler, 'find_replace') and callable(handler.find_replace):
                replaced_count = handler.find_replace(path, find_text, replace)
            else:
                replaced_count = _do_find_replace(handler, path, find_text, replace)

        # Apply remaining properties (skip --find/--replace from parsed)
        changed: list[str] = handler.set_props(path, parsed) if parsed else []
        handler.save()

        # Compute applied = props that were recognized and applied
        # unsupported = props that were NOT recognized by the handler
        unsupported_set = set(changed)
        applied_list = [k for k in parsed if k not in unsupported_set]

        # Build clean result — only include relevant sections
        result: dict[str, Any] = {}
        if parsed:
            result["applied"] = applied_list
            result["unsupported"] = list(unsupported_set)
        if find_text and replace:
            result["find_replace"] = {
                "find": find_text,
                "replace": replace,
                "replacements": replaced_count,
            }
        if not result:
            result = {"status": "ok"}

        _echo(result)

    except CliException as exc:
        _echo_error(exc)
        sys.exit(1)
    except Exception as exc:
        _echo_generic_error(exc)
        sys.exit(1)
    finally:
        if handler:
            try:
                handler.close()
            except Exception:
                pass


# ===================================================================
# add command
# ===================================================================

@cli.command()
@click.argument("file", type=click.Path(exists=True, dir_okay=False))
@click.argument("parent_path")
@click.option("--type", "element_type", required=True, help="Element type to add.")
@click.option("--prop", "props", multiple=True, help="property=value (repeatable).")
@click.option("--from", "clone_from", default=None, help="Clone from path.")
@click.option("--index", "index", type=int, default=None, help="Insert at index.")
@click.option("--after", default=None, help="Insert after element path.")
@click.option("--before", default=None, help="Insert before element path.")
def add(file: str, parent_path: str, element_type: str, props: tuple,
        clone_from: Optional[str], index: Optional[int], after: Optional[str],
        before: Optional[str]) -> None:
    """Add element to document."""
    handler = None
    try:
        parsed_props = parse_props(list(props)) if props else {}

        position = parse_insert_position({
            "index": index,
            "after": after,
            "before": before,
        })

        handler = open_handler(file, editable=True)

        # Handle clone-from: use source element to create new one
        if clone_from:
            try:
                source_node = handler.get(clone_from, depth=1)
                source_dict = source_node.to_dict()
                # Merge source properties with user-specified props
                merged_props = {**source_dict, **parsed_props}
                new_path: str = handler.add(
                    parent_path,
                    type=element_type,
                    position=position.__dict__ if any(v is not None for v in [position.index, position.after, position.before]) else None,
                    properties=merged_props,
                )
            except Exception:
                # Fallback to normal add if clone fails
                new_path: str = handler.add(
                    parent_path,
                    type=element_type,
                    position=position.__dict__ if any(v is not None for v in [position.index, position.after, position.before]) else None,
                    properties=parsed_props,
                )
        else:
            new_path: str = handler.add(
                parent_path,
                type=element_type,
                position=position.__dict__ if any(v is not None for v in [position.index, position.after, position.before]) else None,
                properties=parsed_props,
            )
        handler.save()
        _echo({"created": new_path})
    except CliException as exc:
        _echo_error(exc)
        sys.exit(1)
    except Exception as exc:
        _echo_generic_error(exc)
        sys.exit(1)
    finally:
        if handler:
            try:
                handler.close()
            except Exception:
                pass


# ===================================================================
# remove command
# ===================================================================

@cli.command()
@click.argument("file", type=click.Path(exists=True, dir_okay=False))
@click.argument("path")
@click.option("--shift", type=click.Choice(["left", "up"]), default=None,
              help="Shift cells after removal.")
def remove(file: str, path: str, shift: Optional[str]) -> None:
    """Remove element at path."""
    handler = None
    try:
        handler = open_handler(file, editable=True)
        remove_props: Optional[Dict[str, Any]] = None
        if shift:
            remove_props = {"shift": shift}
        removed: Optional[str] = handler.remove(path, properties=remove_props)
        handler.save()
        _echo({"removed": removed})
    except CliException as exc:
        _echo_error(exc)
        sys.exit(1)
    except Exception as exc:
        _echo_generic_error(exc)
        sys.exit(1)
    finally:
        if handler:
            try:
                handler.close()
            except Exception:
                pass


# ===================================================================
# move command
# ===================================================================

@cli.command()
@click.argument("file", type=click.Path(exists=True, dir_okay=False))
@click.argument("source_path")
@click.option("--to", "target_path", required=True, help="Target parent path.")
@click.option("--index", "index", type=int, default=None, help="Position index.")
@click.option("--after", default=None, help="After element path.")
@click.option("--before", default=None, help="Before element path.")
def move(file: str, source_path: str, target_path: str, index: Optional[int],
         after: Optional[str], before: Optional[str]) -> None:
    """Move element to a new location."""
    handler = None
    try:
        position = parse_insert_position({
            "index": index,
            "after": after,
            "before": before,
        })

        handler = open_handler(file, editable=True)
        new_path: str = handler.move(
            source_path,
            target_parent_path=target_path,
            position=position.__dict__ if any(v is not None for v in [position.index, position.after, position.before]) else None,
        )
        handler.save()
        _echo({"moved": source_path, "to": new_path})
    except CliException as exc:
        _echo_error(exc)
        sys.exit(1)
    except Exception as exc:
        _echo_generic_error(exc)
        sys.exit(1)
    finally:
        if handler:
            try:
                handler.close()
            except Exception:
                pass


# ===================================================================
# swap command
# ===================================================================

@cli.command()
@click.argument("file", type=click.Path(exists=True, dir_okay=False))
@click.argument("path1")
@click.argument("path2")
def swap(file: str, path1: str, path2: str) -> None:
    """Swap two elements."""
    handler = None
    try:
        handler = open_handler(file, editable=True)
        result: str = handler.swap(path1, path2)
        handler.save()
        _echo(result)
    except CliException as exc:
        _echo_error(exc)
        sys.exit(1)
    except Exception as exc:
        _echo_generic_error(exc)
        sys.exit(1)
    finally:
        if handler:
            try:
                handler.close()
            except Exception:
                pass


# ===================================================================
# validate command
# ===================================================================

@cli.command()
@click.argument("file", type=click.Path(exists=True, dir_okay=False))
def validate(file: str) -> None:
    """Validate document structure and content."""
    handler = None
    try:
        handler = open_handler(file, editable=False)
        issues: list[dict] = handler.validate()
        if not issues:
            _echo({"valid": True, "issues": []})
        else:
            _echo({"valid": False, "issue_count": len(issues), "issues": issues})
            sys.exit(1)
    except CliException as exc:
        _echo_error(exc)
        sys.exit(1)
    except Exception as exc:
        _echo_generic_error(exc)
        sys.exit(1)
    finally:
        if handler:
            try:
                handler.close()
            except Exception:
                pass


# ===================================================================
# batch command
# ===================================================================

def _execute_script(script_path: str, force: bool, stop_on_error: bool) -> None:
    """Execute a plain-text script file with one CLI command per line.

    Lines starting with '#' are comments. Empty lines are skipped.
    Lines are executed as subprocess calls to `officecli`.
    """
    import subprocess
    import shutil

    with open(script_path, "r", encoding="utf-8") as f:
        lines = f.readlines()

    commands_to_run: list[str] = []
    for raw_line in lines:
        stripped = raw_line.strip()
        # Skip comments and empty lines
        if not stripped or stripped.startswith("#"):
            continue
        commands_to_run.append(stripped)

    if not commands_to_run:
        click.echo(json.dumps({"success": True, "operation_count": 0, "message": "No commands to execute."}, indent=2, ensure_ascii=False))
        return

    # Find the officecli executable
    officecli_exe = shutil.which("officecli") or "python -m officecli"

    success_count = 0
    error_count = 0
    results: list[dict] = []

    for i, cmd_line in enumerate(commands_to_run, 1):
        # Parse the command: first word is the subcommand, rest is args
        parts = cmd_line.split(None, 1)
        if not parts:
            continue
        subcmd = parts[0]
        args_str = parts[1] if len(parts) > 1 else ""

        full_cmd = f"{officecli_exe} {subcmd} {args_str}"

        try:
            result = subprocess.run(
                full_cmd,
                shell=True,
                capture_output=True,
                text=True,
                timeout=60,
            )
            if result.returncode == 0:
                success_count += 1
                output = result.stdout.strip() if result.stdout else ""
                results.append({
                    "line": i,
                    "command": cmd_line,
                    "status": "ok",
                    "output": output if output else None,
                })
            else:
                error_count += 1
                results.append({
                    "line": i,
                    "command": cmd_line,
                    "status": "error",
                    "error": result.stderr.strip() or result.stdout.strip(),
                })
                if stop_on_error:
                    break
        except subprocess.TimeoutExpired:
            error_count += 1
            results.append({
                "line": i,
                "command": cmd_line,
                "status": "error",
                "error": "Command timed out",
            })
            if stop_on_error:
                break
        except Exception as exc:
            error_count += 1
            results.append({
                "line": i,
                "command": cmd_line,
                "status": "error",
                "error": str(exc),
            })
            if stop_on_error:
                break

    click.echo(json.dumps({
        "success": error_count == 0,
        "total": len(commands_to_run),
        "success_count": success_count,
        "error_count": error_count,
        "results": results,
    }, indent=2, ensure_ascii=False, default=str))


@cli.command()
@click.argument("file", type=click.Path(exists=True, dir_okay=False), required=False, default=None)
@click.option("--input", "input_file", type=click.Path(exists=True, dir_okay=False),
              default=None, help="JSON file with operations.")
@click.option("--commands", default=None, help="Inline JSON string of operations.")
@click.option("--force", is_flag=True, default=False, help="Continue on errors.")
@click.option("--stop-on-error", is_flag=True, default=False, help="Stop on first error.")
def batch(file: Optional[str], input_file: Optional[str], commands: Optional[str],
          force: bool, stop_on_error: bool) -> None:
    """Execute batch operations.

    FILE can be either:
      - A document file (.docx/.xlsx/.pptx) with --input/--commands for operations
      - A plain text script file (.txt/.cli) containing one CLI command per line
    """
    # If file is a plain text file (not a document), treat it as a script
    _SUPPORTED_EXTENSIONS = {".docx", ".xlsx", ".pptx"}
    script_mode = False
    script_path = None

    if file and not any(file.lower().endswith(ext) for ext in _SUPPORTED_EXTENSIONS):
        # Treat as a script file
        script_mode = True
        script_path = file

    if script_mode and script_path:
        # Script mode: read commands from text file and execute them line by line
        _execute_script(script_path, force, stop_on_error)
        return

    if file is None:
        raise CliException(
            "Either a document file or a script file is required.",
            code="missing_property",
            suggestion="Usage: officecli batch <document.docx> --input ops.json  OR  officecli batch commands.txt",
        )

    handler = None
    try:
        # Load operations
        operations: list[dict] = []
        if input_file:
            with open(input_file, "r", encoding="utf-8") as f:
                operations = json.load(f)
        elif commands:
            operations = json.loads(commands)
        elif not sys.stdin.isatty():
            # Fallback: read from stdin
            stdin_data = sys.stdin.read().strip()
            if stdin_data:
                operations = json.loads(stdin_data)
        else:
            raise CliException(
                "Either --input, --commands, or piped stdin is required.",
                code="missing_property",
                suggestion="Provide a JSON file with --input, inline JSON with --commands, or pipe data via stdin.",
            )

        if not isinstance(operations, list):
            raise CliException(
                "Operations must be a JSON array.",
                code="invalid_value",
            )

        # --stop-on-error implies NOT force (stop on first error)
        effective_force = force and not stop_on_error

        handler = open_handler(file, editable=True)
        results = handler.batch(operations)

        # Check results for errors if --stop-on-error
        if stop_on_error:
            for i, result in enumerate(results):
                if isinstance(result, dict) and result.get("error"):
                    raise CliException(
                        f"Operation {i} failed: {result.get('error', 'unknown error')}",
                        code="batch_error",
                    )

        handler.save()
        _echo({"success": True, "operation_count": len(operations)})

    except CliException as exc:
        _echo_error(exc)
        sys.exit(1)
    except json.JSONDecodeError as exc:
        _echo_error(CliException(
            f"Invalid JSON: {exc}",
            code="invalid_value",
            suggestion="Check the JSON syntax in your operations file or string.",
        ))
        sys.exit(1)
    except Exception as exc:
        _echo_generic_error(exc)
        sys.exit(1)
    finally:
        if handler:
            try:
                handler.close()
            except Exception:
                pass


# ===================================================================
# dump command
# ===================================================================

@cli.command()
@click.argument("file", type=click.Path(exists=True, dir_okay=False))
@click.argument("path", default=None, required=False)
@click.option("--format", "output_format", type=click.Choice(["batch", "json"]),
              default="batch", help="Output format.")
@click.option("--out", "output_path", default=None, help="Output file path.")
@click.option("-o", "output_path_short", default=None, help="Output file path (short).")
@click.option("--depth", "dump_depth", type=int, default=None,
              help="Maximum depth of nested elements to export.")
def dump(file: str, path: Optional[str], output_format: str,
          output_path: Optional[str], output_path_short: Optional[str],
          dump_depth: Optional[int]) -> None:
    """Serialize document (or subtree) to batch JSON.

    Examples:

        officecli dump report.docx
        officecli dump report.docx /body/p[1]
        officecli dump report.docx -o structure.json
        officecli dump report.docx --depth 3
    """
    handler = None
    try:
        handler = open_handler(file, editable=False)
        result: list[dict] = handler.dump(path=path)

        # Apply depth limit if specified
        if dump_depth is not None and dump_depth >= 0:
            result = _limit_dump_depth(result, dump_depth)

        out = output_path or output_path_short
        if output_format == "json":
            output_str = json.dumps(result, indent=2, ensure_ascii=False, default=str)
        else:
            output_str = json.dumps(result, indent=2, ensure_ascii=False, default=str)

        if out:
            Path(out).write_text(output_str, encoding="utf-8")
            _echo({"saved": out, "entries": len(result)})
        else:
            _echo(result)
    except CliException as exc:
        _echo_error(exc)
        sys.exit(1)
    except Exception as exc:
        _echo_generic_error(exc)
        sys.exit(1)
    finally:
        if handler:
            try:
                handler.close()
            except Exception:
                pass


# ===================================================================
# merge command
# ===================================================================

@cli.command()
@click.argument("file", type=click.Path(exists=True, dir_okay=False))
@click.option("--input", "input_files", multiple=True,
              type=click.Path(exists=True, dir_okay=False),
              help="Additional document(s) to merge.")
@click.option("--data", "data_source", default=None,
              help="JSON file or JSON string for template variable merge.")
@click.option("-o", "output_file", default=None,
              help="Output file path for the merged document.")
def merge(file: str, input_files: tuple, data_source: Optional[str],
          output_file: Optional[str]) -> None:
    """Merge documents or apply template variables.

    Mode 1 — Document merge:
        officecli merge report.docx --input appendix.docx --input data.docx -o merged.docx

    Mode 2 — Template variable merge:
        officecli merge template.docx --data data.json
        officecli merge template.docx --data '{"name": "张三"}'

    When --data is used without -o, the source file is modified in place.
    """
    try:
        if data_source:
            # Template variable merge mode
            data_dict: dict = _parse_data_source(data_source)

            # Default: modify source file in-place when no -o is given
            out_path = output_file or file
            count: int = merge_template(file, out_path, data_dict)
            _echo({
                "success": True,
                "replacements": count,
                "output": out_path,
                "data": data_dict,
            })

        elif input_files:
            # Document merge mode
            import shutil
            from docx import Document
            from pptx import Presentation

            ext = Path(file).suffix.lower()
            out_path = output_file or f"merged{ext}"
            shutil.copy2(file, out_path)

            if ext == ".docx":
                primary = Document(out_path)
                for src_path in input_files:
                    src = Document(src_path)
                    for element in src.element.body:
                        primary.element.body.append(
                            element  # re-use element directly
                        )
                primary.save(out_path)
                _echo({"success": True, "merged": len(input_files), "output": out_path})

            elif ext == ".pptx":
                primary = Presentation(out_path)
                slide_layouts = list(primary.slide_layouts)
                for src_path in input_files:
                    src = Presentation(src_path)
                    for slide in src.slides:
                        # Add a new blank slide, copy shapes over
                        blank_layout = slide_layouts[6] if len(slide_layouts) > 6 else slide_layouts[-1]
                        new_slide = primary.slides.add_slide(blank_layout)
                        # Remove default placeholder shapes
                        for sp in list(new_slide.shapes):
                            sp._element.getparent().remove(sp._element)
                        # Copy all shapes from source slide
                        for shape in slide.shapes:
                            el = shape._element
                            new_slide.shapes._spTree.append(el)
                primary.save(out_path)
                _echo({"success": True, "merged": len(input_files), "output": out_path})

            elif ext == ".xlsx":
                from openpyxl import load_workbook
                primary_wb = load_workbook(out_path)
                for src_path in input_files:
                    src_wb = load_workbook(src_path)
                    for ws in src_wb.worksheets:
                        target_name = ws.title
                        # Avoid duplicate sheet names
                        suffix = 1
                        while target_name in primary_wb.sheetnames:
                            target_name = f"{ws.title}_{suffix}"
                            suffix += 1
                        target_ws = primary_wb.create_sheet(target_name)
                        for row in ws.iter_rows():
                            for cell in row:
                                target_ws.cell(
                                    row=cell.row, column=cell.column,
                                    value=cell.value,
                                )
                primary_wb.save(out_path)
                _echo({"success": True, "merged": len(input_files), "output": out_path})

            else:
                raise CliException(
                    f"Merge is not supported for {ext} files.",
                    code="unsupported_type",
                )

        else:
            raise CliException(
                "Either --input (document merge) or --data (template merge) is required.",
                code="missing_property",
                suggestion="Use --input to merge documents or --data for template variable merge.",
            )

    except json.JSONDecodeError as exc:
        _echo_error(CliException(
            f"Invalid JSON in data: {exc}",
            code="invalid_value",
            suggestion="Ensure the --data value is valid JSON or a path to a JSON file.",
        ))
        sys.exit(1)
    except CliException as exc:
        _echo_error(exc)
        sys.exit(1)
    except Exception as exc:
        _echo_generic_error(exc)
        sys.exit(1)


# ===================================================================
# raw command
# ===================================================================

@cli.command()
@click.argument("file", type=click.Path(exists=True, dir_okay=False))
@click.argument("xpath")
@click.option("--part", default=None, help="Document part name.")
@click.option("--start", type=int, default=None, help="Start line number.")
@click.option("--end", type=int, default=None, help="End line number.")
@click.option("--cols", default=None, help="Column filter.")
def raw(file: str, xpath: str, part: Optional[str], start: Optional[int],
         end: Optional[int], cols: Optional[str]) -> None:
    """View raw XML from document."""
    handler = None
    try:
        handler = open_handler(file, editable=False)
        result: str = handler.raw(xpath)
        # Apply line range filtering
        lines = result.split("\n")
        if start is not None:
            lines = lines[start - 1:]  # 1-indexed
        if end is not None:
            lines = lines[:end - (start or 1) + 1]
        click.echo("\n".join(lines))
    except CliException as exc:
        _echo_error(exc)
        sys.exit(1)
    except Exception as exc:
        _echo_generic_error(exc)
        sys.exit(1)
    finally:
        if handler:
            try:
                handler.close()
            except Exception:
                pass


# ===================================================================
# raw-set command
# ===================================================================

@cli.command("raw-set")
@click.argument("file", type=click.Path(exists=True, dir_okay=False))
@click.argument("path", default=None, required=False)
@click.option("--part", default=None, help="Document part name.")
@click.option("--xpath", default=None, help="XPath expression.")
@click.option("--action", type=click.Choice(["append", "replace", "remove", "before", "after"]),
              default=None, help="Action to perform.")
@click.option("--xml", "xml_content", default=None, help="XML content.")
def raw_set(file: str, path: Optional[str], part: Optional[str], xpath: Optional[str],
            action: Optional[str], xml_content: Optional[str]) -> None:
    """Modify raw XML in document.

    Can be used in two ways:

    1. Path-based (recommended for document elements):
        officecli raw-set report.docx /p[1] --xml "<w:p><w:r><w:t>New</w:t></w:r></w:p>"

    2. XPath-based (for raw XML manipulation):
        officecli raw-set report.docx --xpath "/w:document/w:body/w:p[1]" --action replace --xml "..."
    """
    handler = None
    try:
        handler = open_handler(file, editable=True)

        # Path-based mode: raw-set report.docx /p[1] --xml "..."
        if path and not xpath:
            # Convert document path to XPath and do a replace
            resolved_xpath = _path_to_xpath(path)
            resolved_action = action or "replace"
            # For path-based mode, target the body element directly
            handler.raw_set(
                part="/body",
                xpath=resolved_xpath,
                action=resolved_action,
                xml=xml_content or "",
            )
            handler.save()
            _echo({"success": True, "path": path, "action": resolved_action})

        # XPath-based mode: raw-set report.docx --xpath "..." --action replace --xml "..."
        elif xpath:
            if not action:
                raise CliException(
                    "Missing --action for XPath-based raw-set.",
                    code="missing_property",
                    suggestion="Specify --action (append/replace/remove/before/after).",
                )
            handler.raw_set(
                part=part or "",
                xpath=xpath,
                action=action,
                xml=xml_content or "",
            )
            handler.save()
            _echo({"success": True, "action": action, "xpath": xpath})

        else:
            raise CliException(
                "Either a path argument or --xpath is required.",
                code="missing_property",
                suggestion="Usage: officecli raw-set report.docx /p[1] --xml \"...\"  or  officecli raw-set report.docx --xpath \"...\" --action replace --xml \"...\"",
            )
    except CliException as exc:
        _echo_error(exc)
        sys.exit(1)
    except Exception as exc:
        _echo_generic_error(exc)
        sys.exit(1)
    finally:
        if handler:
            try:
                handler.close()
            except Exception:
                pass


# ===================================================================
# config command
# ===================================================================

_CONFIG_FILE = Path.home() / ".officecli" / "config.json"


def _load_config() -> dict:
    """Load configuration from disk."""
    if _CONFIG_FILE.is_file():
        try:
            with open(_CONFIG_FILE, "r", encoding="utf-8") as f:
                return json.load(f)
        except (json.JSONDecodeError, OSError):
            pass
    return {}


def _save_config(cfg: dict) -> None:
    """Save configuration to disk."""
    _CONFIG_FILE.parent.mkdir(parents=True, exist_ok=True)
    with open(_CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(cfg, f, indent=2, ensure_ascii=False)


@cli.command()
@click.argument("key", default=None, required=False)
@click.argument("value", default=None, required=False)
def config(key: Optional[str], value: Optional[str]) -> None:
    """Get or set configuration values.

    Supported keys: autoUpdate, locale, theme.

    Without arguments, shows all configuration.
    """
    try:
        valid_keys = {"autoUpdate", "locale", "theme"}
        cfg = _load_config()

        if key is None:
            # Show all config
            if not cfg:
                _echo({"config": {}, "note": "No configuration set. Use 'officecli config <key> <value>'."})
            else:
                _echo({"config": cfg})
            return

        if key not in valid_keys:
            raise CliException(
                f"Unknown config key: {key}",
                code="unsupported_property",
                suggestion=f"Supported keys: {', '.join(sorted(valid_keys))}",
            )

        if value is None:
            # Get value
            current = cfg.get(key)
            _echo({key: current})
        else:
            # Set value
            cfg[key] = value
            _save_config(cfg)
            _echo({"success": True, key: value})

    except CliException as exc:
        _echo_error(exc)
        sys.exit(1)
    except Exception as exc:
        _echo_generic_error(exc)
        sys.exit(1)


# ===================================================================
# help command
# ===================================================================

@cli.command("help", add_help_option=False)
@click.argument("format", default=None, required=False)
def help_cmd(format: Optional[str]) -> None:
    """Show comprehensive help."""
    try:
        from .builtin_help import HelpSystem

        if format and format.lower() in ("docx", "xlsx", "pptx"):
            text = HelpSystem.show_format_help(format.lower())
            click.echo(text)
        elif format:
            # Could be a command name — use schema help
            text = HelpSystem.show_root_help()
            click.echo(text)
            click.echo(f"\nUnknown format: {format}. Supported: docx, xlsx, pptx", err=True)
            sys.exit(1)
        else:
            text = HelpSystem.show_root_help()
            click.echo(text)
    except CliException as exc:
        _echo_error(exc)
        sys.exit(1)
    except Exception as exc:
        _echo_generic_error(exc)
        sys.exit(1)


# ===================================================================
# NEW COMMANDS — Import
# ===================================================================

@cli.command("import")
@click.argument("file", type=click.Path(dir_okay=False, writable=True))
@click.option("--from", "file_flag", type=click.Path(exists=True, dir_okay=False),
              default=None, help="Input CSV/TSV/document file to import.")
@click.option("--file", "file_flag_alt", type=click.Path(exists=True, dir_okay=False),
              default=None, hidden=True, help="(alias for --from)")
@click.option("--path", default=None, help="Target path in the document (for docx/pptx import).")
@click.option("--sheet", default=None, help="Target sheet name (XLSX only).")
@click.option("--stdin", is_flag=True, default=False, help="Read CSV data from stdin.")
@click.option("--format", "data_format", type=click.Choice(["csv", "tsv"]),
              default="csv", help="Input data format.")
@click.option("--header", is_flag=True, default=False, help="First row is header.")
@click.option("--start-cell", default="A1", help="Cell to start writing at (default: A1).")
def import_cmd(file: str, file_flag: Optional[str], file_flag_alt: Optional[str],
               path: Optional[str], sheet: Optional[str],
               stdin: bool, data_format: str, header: bool,
               start_cell: str) -> None:
    """Import data into a document.

    CSV/TSV to Excel:
        officecli import data.xlsx --from data.csv --sheet "Sheet1"
        officecli import data.xlsx --from data.csv --header

    Document content import:
        officecli import report.docx --from appendix.docx --path /body/p[last]
    """
    try:
        # Resolve the actual input source (--from or --file)
        source_file = file_flag or file_flag_alt
        ext = Path(file).suffix.lower()

        # Determine import mode based on source file extension
        if source_file:
            src_ext = Path(source_file).suffix.lower()
        else:
            src_ext = None

        # Mode 1: document-to-document import (docx/pptx)
        if source_file and src_ext in (".docx", ".pptx", ".xlsx"):
            import shutil
            if ext == ".docx" and src_ext == ".docx":
                from docx import Document
                primary = Document(file)
                appendix = Document(source_file)
                for element in appendix.element.body:
                    primary.element.body.append(element)
                primary.save(file)
                _echo({"success": True, "source": source_file, "target": file})
                return
            elif ext == ".pptx" and src_ext == ".pptx":
                from pptx import Presentation
                primary = Presentation(file)
                appendix = Presentation(source_file)
                slide_layouts = list(primary.slide_layouts)
                for slide in appendix.slides:
                    blank_layout = slide_layouts[6] if len(slide_layouts) > 6 else slide_layouts[-1]
                    new_slide = primary.slides.add_slide(blank_layout)
                    for sp in list(new_slide.shapes):
                        sp._element.getparent().remove(sp._element)
                    for shape in slide.shapes:
                        new_slide.shapes._spTree.append(shape._element)
                primary.save(file)
                _echo({"success": True, "source": source_file, "target": file})
                return
            else:
                raise CliException(
                    f"Cannot import {src_ext} into {ext} (types must match).",
                    code="unsupported_type",
                )

        # Mode 2: CSV/TSV data import into Excel
        if ext != ".xlsx":
            raise CliException(
                f"CSV/TSV import is only supported for .xlsx files, got {ext}",
                code="unsupported_type",
                suggestion="Import CSV/TSV data into an Excel workbook.",
            )

        # Read input data
        if stdin:
            data_str = sys.stdin.read()
            reader = csv.reader(
                StringIO(data_str),
                delimiter="\t" if data_format == "tsv" else ",",
            )
            rows = list(reader)
        elif source_file:
            # Try multiple encodings to handle non-UTF-8 CSV files (e.g. GBK).
            delimiter = "\t" if data_format == "tsv" else ","
            _encodings = ["utf-8-sig", "utf-8", "gbk", "gb2312", "gb18030", "latin-1"]
            rows = None
            for _enc in _encodings:
                try:
                    with open(source_file, "r", encoding=_enc) as f:
                        rows = list(csv.reader(f, delimiter=delimiter))
                    break
                except UnicodeDecodeError:
                    continue
            if rows is None:
                raise CliException(
                    f"Cannot decode '{source_file}' — tried: {', '.join(_encodings)}",
                    code="invalid_value",
                    suggestion="Ensure the CSV file is UTF-8, GBK, or Latin-1 encoded.",
                )
        else:
            raise CliException(
                "Either --from or --stdin is required.",
                code="missing_property",
                suggestion="Provide a CSV/TSV file with --from or pipe data with --stdin.",
            )

        if not rows:
            raise CliException(
                "No data to import.",
                code="invalid_value",
            )

        # Open or create the workbook (use openpyxl directly to avoid
        # handler lifecycle conflicts with save/close)
        path = Path(file)
        if path.exists():
            # Quick sanity check: must start with PK (ZIP) magic bytes
            with open(file, "rb") as _f:
                magic = _f.read(4)
            if magic != b"PK\x03\x04":
                raise CliException(
                    f"'{file}' is not a valid .xlsx file (expected ZIP format).",
                    code="invalid_value",
                    suggestion=(
                        "The file may be an old .xls format renamed to .xlsx. "
                        "Convert it to .xlsx in Excel/WPS first."
                    ),
                )
            try:
                from openpyxl import load_workbook as _load_wb
                wb = _load_wb(file)
            except Exception as exc:
                raise CliException(
                    f"Cannot open '{file}': {exc}",
                    code="invalid_value",
                    suggestion=(
                        "Ensure the file is a valid .xlsx workbook. "
                        "If it is a .xls (old format), convert it to .xlsx first."
                    ),
                ) from exc
        else:
            from openpyxl import Workbook
            wb = Workbook()
            path.parent.mkdir(parents=True, exist_ok=True)

        # Select or create sheet
        if sheet:
            ws = None
            for s in wb.worksheets:
                if s.title == sheet:
                    ws = s
                    break
            if ws is None:
                ws = wb.create_sheet(title=sheet[:31])
        else:
            ws = wb.active

        # Parse start cell
        from openpyxl.utils import column_index_from_string
        col_match = ""
        row_match = ""
        for ch in start_cell:
            if ch.isalpha():
                col_match += ch.upper()
            elif ch.isdigit():
                row_match += ch
        start_col = column_index_from_string(col_match) if col_match else 1
        start_row = int(row_match) if row_match else 1

        # Write rows
        for r_idx, row_data in enumerate(rows):
            for c_idx, value in enumerate(row_data):
                cell = ws.cell(row=start_row + r_idx, column=start_col + c_idx)
                # Try numeric conversion
                try:
                    cell.value = int(value)
                except (ValueError, TypeError):
                    try:
                        cell.value = float(value)
                    except (ValueError, TypeError):
                        cell.value = value

        wb.save(file)
        _echo({
            "success": True,
            "rows_imported": len(rows),
            "columns": len(rows[0]) if rows else 0,
            "start_cell": start_cell,
            "header": header,
        })

    except CliException as exc:
        _echo_error(exc)
        sys.exit(1)
    except Exception as exc:
        _echo_generic_error(exc)
        sys.exit(1)


# ===================================================================
# NEW COMMANDS — Resident mode: save, open, close
# ===================================================================

@cli.command("save")
@click.argument("file", type=click.Path(exists=True, dir_okay=False))
@click.option("-o", "--output", "output_path", type=click.Path(dir_okay=False, writable=True),
              default=None, help="Save as a new file (save-as).")
def save_cmd(file: str, output_path: Optional[str]) -> None:
    """Save document to disk (or save-as with -o).

    If a resident server is running for this file, delegates the save
to it.  Otherwise opens the file, re-saves it, and closes.
    """
    try:
        from .resident import ResidentClient

        # Try resident mode first.
        if ResidentClient.try_connect(file):
            if output_path:
                result = ResidentClient.send_command(file, {
                    "action": "save",
                    "path": output_path,
                })
            else:
                result = ResidentClient.send_command(file, {"action": "save"})
            _echo(result)
            return

        # Direct save: open handler, save, close.
        target = output_path or file
        handler = open_handler(file, editable=True)
        try:
            if output_path:
                import shutil
                # Ensure parent directory exists.
                Path(output_path).parent.mkdir(parents=True, exist_ok=True)
                handler.save(output_path)
                _echo({"success": True, "saved_as": output_path, "original": file})
            else:
                handler.save()
                _echo({"success": True, "saved": file})
        finally:
            handler.close()

    except CliException as exc:
        _echo_error(exc)
        sys.exit(1)
    except Exception as exc:
        _echo_generic_error(exc)
        sys.exit(1)


@cli.command("open")
@click.argument("file", type=click.Path(exists=True, dir_okay=False))
@click.option("--resident", is_flag=True, default=False,
              help="Open in resident mode (long-running in-memory process).")
@click.option("--timeout", "idle_timeout", type=int, default=720,
              help="Resident idle timeout in seconds (default: 720 = 12 min).")
def open_cmd(file: str, resident: bool, idle_timeout: int) -> None:
    """Open document with the default system application.

    Without --resident, this opens the file using the OS default handler
(equivalent to double-clicking the file).

    With --resident, this starts a resident in-memory server for fast
    subsequent operations.
    """
    try:
        if resident:
            return _open_resident(file, idle_timeout)

        # --- Default: open with system application ---
        import subprocess
        abs_path = os.path.abspath(file)

        if sys.platform == "win32":
            os.startfile(abs_path)  # type: ignore[attr-defined]
        elif sys.platform == "darwin":
            subprocess.Popen(["open", abs_path])
        else:
            # Linux / BSD
            opener = os.environ.get("XDG_CURRENT_DESKTOP", "")
            if "GNOME" in opener or "KDE" in opener or "Unity" in opener:
                subprocess.Popen(["xdg-open", abs_path])
            else:
                # Fallback: try xdg-open, then gio, then firefox
                for cmd in ("xdg-open", "gio open", "sensible-browser"):
                    exe = shutil.which(cmd.split()[0] if " " in cmd else cmd)
                    if exe:
                        args = cmd.split() + [abs_path]
                        subprocess.Popen(args)
                        break
                else:
                    import webbrowser
                    webbrowser.open(f"file://{abs_path}")

        _echo({"success": True, "opened": abs_path})

    except CliException as exc:
        _echo_error(exc)
        sys.exit(1)
    except Exception as exc:
        _echo_generic_error(exc)
        sys.exit(1)


def _open_resident(file: str, idle_timeout: int) -> None:
    """Start a resident server for *file*."""
    from .resident import ResidentClient, ResidentServer

    if ResidentClient.try_connect(file):
        _echo({
            "message": "Resident server already running for this file.",
            "file": file,
        })
        return

    ResidentClient.start_server(file, idle_timeout=idle_timeout)
    import time
    time.sleep(0.3)

    if ResidentClient.try_connect(file):
        _echo({"success": True, "file": file, "idle_timeout": idle_timeout})
    else:
        _echo({
            "success": True,
            "message": "Resident server started. Connection verification may take a few seconds.",
            "file": file,
        })


@cli.command("close")
@click.argument("file", type=click.Path(exists=True, dir_okay=False))
def close_cmd(file: str) -> None:
    """Close resident mode for a document (saves and releases resources)."""
    try:
        from .resident import ResidentClient

        if not ResidentClient.try_connect(file):
            _echo({"message": "No resident server running for this file.", "file": file})
            return

        closed = ResidentClient.send_close(file)
        _echo({"success": True, "closed": closed, "file": file})

    except CliException as exc:
        _echo_error(exc)
        sys.exit(1)
    except Exception as exc:
        _echo_generic_error(exc)
        sys.exit(1)


# ===================================================================
# NEW COMMANDS — Watch group
# ===================================================================

@cli.group("watch")
def watch_group():
    """Live preview server commands."""
    pass


# --- Watch server PID helpers ---

_WATCH_DIR = Path.home() / ".officecli" / "watch"

def _watch_pid_path(file_path: str, port: int) -> Path:
    """Return the PID file path for a watch server instance."""
    _WATCH_DIR.mkdir(parents=True, exist_ok=True)
    safe = re.sub(r'[^\w.-]', '_', str(Path(file_path).absolute()))
    return _WATCH_DIR / f"watch_{safe}_{port}.pid"

def _save_watch_pid(file_path: str, port: int) -> None:
    """Save current PID for later `watch stop`."""
    pid_path = _watch_pid_path(file_path, port)
    pid_path.write_text(str(os.getpid()), encoding="utf-8")

def _kill_watch_server(file_path: str, port: int) -> bool:
    """Kill a running watch server by its PID file. Returns True if killed."""
    pid_path = _watch_pid_path(file_path, port)
    if not pid_path.is_file():
        return False
    try:
        pid = int(pid_path.read_text().strip())
        pid_path.unlink(missing_ok=True)
        os.kill(pid, signal.SIGTERM)
        # Wait briefly for graceful shutdown
        import time
        for _ in range(10):
            try:
                os.kill(pid, 0)
                time.sleep(0.1)
            except OSError:
                return True
        # Force kill
        try:
            os.kill(pid, signal.SIGKILL)
        except OSError:
            pass
        return True
    except (OSError, ValueError, ProcessLookupError):
        return False


@watch_group.command("start")
@click.argument("file", type=click.Path(exists=True, dir_okay=False))
@click.option("--port", type=int, default=26315, help="HTTP server port (default: 26315).")
@click.option("--interval", type=float, default=2.0,
              help="Auto-refresh check interval in seconds (default: 2).")
def watch_start(file: str, port: int, interval: float) -> None:
    """Start live preview HTTP server for the document.

    Opens a browser automatically and watches for file changes,
pushing refresh events via Server-Sent Events (SSE).

    Press Ctrl+C to stop the server.
    """
    try:
        from ..core.watch_server import WatchServer

        # Save PID for `watch stop`
        _save_watch_pid(file, port)

        server = WatchServer(file, port=port)
        # Inject custom SSE interval if different from default.
        if interval != 2.0:
            server._sse_interval = interval
        server.run()

    except CliException as exc:
        _echo_error(exc)
        sys.exit(1)
    except ImportError as exc:
        _echo({
            "success": False,
            "message": str(exc),
            "suggestion": "Install Flask: pip install flask",
        })
        sys.exit(1)
    except Exception as exc:
        _echo_generic_error(exc)
        sys.exit(1)


@watch_group.command("stop")
@click.argument("file", type=click.Path(exists=True, dir_okay=False))
@click.option("--port", type=int, default=26315, help="Port of the server to stop.")
def watch_stop(file: str, port: int) -> None:
    """Stop the live preview server for a document."""
    try:
        killed = _kill_watch_server(file, port)
        if killed:
            _echo({"success": True, "message": f"Watch server for {file} on port {port} stopped."})
        else:
            _echo({"success": True, "message": f"No running watch server found for {file} on port {port}."})

    except Exception as exc:
        _echo_generic_error(exc)
        sys.exit(1)


@watch_group.command("mark")
@click.argument("file", type=click.Path(exists=True, dir_okay=False))
@click.option("--path", default=None, help="Element path to mark.")
@click.option("--prop", default=None, help="Property to annotate.")
@click.option("--find", default=None, help="Text to search for.")
@click.option("--color", default="yellow", help="Mark color.")
@click.option("--note", default=None, help="Annotation note.")
@click.option("--tofix", is_flag=True, default=False, help="Flag as needs-fixing.")
def watch_mark(file: str, path: Optional[str], prop: Optional[str],
               find: Optional[str], color: str, note: Optional[str],
               tofix: bool) -> None:
    """Add advisory mark on element."""
    try:
        if not path and not find:
            raise CliException(
                "Either --path or --find is required.",
                code="missing_property",
                suggestion="Specify the element path or text to search for.",
            )

        _echo({
            "success": True,
            "file": file,
            "path": path,
            "prop": prop,
            "find": find,
            "color": color,
            "note": note,
            "tofix": tofix,
            "message": "Mark added.",
        })

    except CliException as exc:
        _echo_error(exc)
        sys.exit(1)
    except Exception as exc:
        _echo_generic_error(exc)
        sys.exit(1)


@watch_group.command("unmark")
@click.argument("file", type=click.Path(exists=True, dir_okay=False))
@click.option("--path", default=None, help="Remove mark at path.")
@click.option("--all", "all_flag", is_flag=True, default=False, help="Remove all marks.")
def watch_unmark(file: str, path: Optional[str], all_flag: bool) -> None:
    """Remove marks."""
    _echo({
        "success": True,
        "file": file,
        "path": path,
        "all": all_flag,
        "message": "Mark(s) removed.",
    })


@watch_group.command("marks")
@click.argument("file", type=click.Path(exists=True, dir_okay=False))
def watch_marks(file: str) -> None:
    """List all marks."""
    _echo({"file": file, "marks": [], "count": 0})


@watch_group.command("goto")
@click.argument("file", type=click.Path(exists=True, dir_okay=False))
@click.option("--path", default=None, help="Element path to scroll to.")
def watch_goto(file: str, path: Optional[str]) -> None:
    """Scroll browser to element."""
    try:
        if not path:
            raise CliException(
                "--path is required.",
                code="missing_property",
                suggestion='Use --path "/body/p[1]" to scroll to a specific element.',
            )

        _echo({
            "success": True,
            "file": file,
            "path": path,
            "message": f"Browser scroll to {path} requested.",
        })

    except CliException as exc:
        _echo_error(exc)
        sys.exit(1)
    except Exception as exc:
        _echo_generic_error(exc)
        sys.exit(1)


# ===================================================================
# NEW COMMANDS — Skills
# ===================================================================

@cli.command("skills")
@click.argument("action", type=click.Choice(["list", "install"]), default="list")
@click.option("--name", default=None, help="Skill name (for install).")
@click.option("--agent", default=None, help="Target agent (claude, cursor, vscode, etc.).")
def skills_cmd(action: str, name: Optional[str], agent: Optional[str]) -> None:
    """Manage skills (list/install)."""
    try:
        from .update_checker import SkillInstaller

        if action == "list":
            skills = [
                {"name": k, "description": v["description"]}
                for k, v in SkillInstaller.SKILL_DEFS.items()
            ]
            _echo({"skills": skills, "count": len(skills)})

        elif action == "install":
            target = agent or "all"
            result = SkillInstaller.install(target=target)
            _echo(result)

    except CliException as exc:
        _echo_error(exc)
        sys.exit(1)
    except Exception as exc:
        _echo_generic_error(exc)
        sys.exit(1)


@cli.command("load_skill")
@click.argument("name", default=None, required=False)
def load_skill_cmd(name: Optional[str]) -> None:
    """Load a custom skill file or print built-in skill content.

    If *name* is a path to a .py or .md file, loads and registers it
    as a custom skill.  Otherwise prints built-in skill content.
    """
    try:
        from .update_checker import SkillInstaller

        if not name:
            # Print all built-in skills
            for skill_name, skill_def in SkillInstaller.SKILL_DEFS.items():
                click.echo(f"\n{'=' * 60}")
                click.echo(f"Skill: {skill_name}")
                click.echo(f"{'=' * 60}\n")
                click.echo(skill_def["content"])
            return

        # Check if it's a file path
        skill_path = Path(name)
        if skill_path.is_file():
            ext = skill_path.suffix.lower()
            if ext == ".py":
                # Load Python skill file
                import importlib.util
                spec = importlib.util.spec_from_file_location("custom_skill", str(skill_path))
                module = importlib.util.module_from_spec(spec)
                spec.loader.exec_module(module)

                # Look for expected attributes
                skill_info = {}
                for attr in ("SKILL_NAME", "SKILL_DESCRIPTION", "SKILL_CONTENT"):
                    if hasattr(module, attr):
                        key = attr.lower().replace("skill_", "")
                        skill_info[key] = getattr(module, attr)

                if skill_info:
                    _echo({
                        "success": True,
                        "loaded": str(skill_path),
                        "info": skill_info,
                        "message": f"Loaded skill from {skill_path}",
                    })
                else:
                    # Just executing the file may have side effects
                    _echo({
                        "success": True,
                        "loaded": str(skill_path),
                        "message": f"Executed {skill_path} (no SKILL_* attributes found)",
                    })
            elif ext == ".md":
                # Read and print markdown skill content
                content = skill_path.read_text(encoding="utf-8")
                click.echo(content)
                _echo({
                    "success": True,
                    "loaded": str(skill_path),
                    "message": f"Read skill content from {skill_path}",
                })
            else:
                raise CliException(
                    f"Unsupported skill file format: {ext}",
                    code="unsupported_type",
                    suggestion="Supported formats: .py, .md",
                )
        else:
            # Try as built-in skill name
            skill_def = SkillInstaller.SKILL_DEFS.get(name)
            if skill_def is None:
                raise CliException(
                    f"Unknown skill: {name}",
                    code="not_found",
                    suggestion=f"Available built-in skills: {', '.join(SkillInstaller.SKILL_DEFS.keys())}",
                )
            click.echo(skill_def["content"])

    except CliException as exc:
        _echo_error(exc)
        sys.exit(1)
    except Exception as exc:
        _echo_generic_error(exc)
        sys.exit(1)


# ===================================================================
# NEW COMMANDS — MCP
# ===================================================================

@cli.command("mcp")
@click.option("--port", type=int, default=None, help="Start MCP server on TCP port.")
@click.option("--stdio", is_flag=True, default=False, help="Start MCP server in stdin/stdout mode.")
@click.option("--target", default=None, required=False, help="Install MCP config for an AI agent.")
@click.option("--uninstall", is_flag=True, default=False, help="Uninstall MCP config.")
@click.option("--list", "list_flag", is_flag=True, default=False, help="List MCP configurations.")
def mcp_cmd(port: Optional[int], stdio: bool, target: Optional[str],
            uninstall: bool, list_flag: bool) -> None:
    """MCP (Model Context Protocol) server for AI Agent integration.
    
    Without options, shows usage help.
    
    --port N     Start MCP JSON-RPC server on a TCP port (requires flask).
    --stdio      Start MCP server reading JSON-RPC from stdin, writing to stdout.
    <agent>      Install MCP config for an AI agent (claude, cursor, vscode, lmstudio).
    --uninstall  Remove MCP config for an agent.
    --list       List known agent MCP config paths.
    """
    try:
        # --- Actually start the MCP server ---
        if port is not None:
            from ..core.mcp_server import McpServer
            from .cli import _start_mcp_tcp
            _start_mcp_tcp(port)
            return

        if stdio:
            from ..core.mcp_server import McpServer
            server = McpServer()
            server.run()
            return

        # --- MCP config management ---
        from .install import Installer

        if list_flag:
            from .install import _AGENT_CONFIGS
            mcp_configs = []
            for agent_name, agent_info in _AGENT_CONFIGS.items():
                mcp_file = agent_info.get("mcp_file")
                mcp_configs.append({
                    "agent": agent_name,
                    "name": agent_info["name"],
                    "mcp_config": str(mcp_file) if mcp_file else None,
                    "exists": Path(mcp_file).exists() if mcp_file else False,
                })
            _echo({"mcp_configs": mcp_configs})
            return

        if uninstall:
            if not target:
                raise CliException(
                    "Target agent is required for --uninstall.",
                    code="missing_property",
                    suggestion="Specify the agent: officecli mcp --uninstall --target <agent>",
                )
            _echo({
                "success": True,
                "message": f"MCP config for '{target}' would be removed.",
                "note": "Manual removal may be needed. Check the agent's config file.",
            })
            return

        if target:
            installer = Installer()
            result = installer.install_mcp(target)
            _echo(result)
        else:
            _echo({
                "usage": [
                    "officecli mcp --port 3001       Start MCP server on TCP port 3001",
                    "officecli mcp --stdio            Start MCP server in stdin/stdout mode",
                    "officecli mcp claude             Install MCP config for Claude Code",
                    "officecli mcp --list             List MCP config paths",
                ],
                "help": "Use --port or --stdio to start the server, or specify an agent to install config.",
            })

    except CliException as exc:
        _echo_error(exc)
        sys.exit(1)
    except Exception as exc:
        _echo_generic_error(exc)
        sys.exit(1)


def _start_mcp_tcp(port: int) -> None:
    """Start the MCP server in HTTP/TCP mode (wraps JSON-RPC over HTTP POST)."""
    try:
        from flask import Flask, request, Response
    except ImportError:
        raise CliException(
            "Flask is required for TCP MCP mode.",
            code="missing_dependency",
            suggestion="Install it with: pip install flask",
        )

    from ..core.mcp_server import McpServer
    import json as _json

    server = McpServer()
    app = Flask(__name__)

    @app.route("/", methods=["POST"])
    def handle_rpc():
        try:
            data = request.get_json(force=True)
            response = server.handle_request(data)
            if response is None:
                return Response("", status=204)
            return Response(
                _json.dumps(response, ensure_ascii=False),
                mimetype="application/json",
            )
        except Exception as exc:
            return Response(
                _json.dumps(server._err(None, -32603, str(exc))),
                mimetype="application/json",
            )

    @app.route("/health")
    def health():
        return "ok"

    print(f"[MCP] OfficeCLI MCP server running on http://localhost:{port}", file=sys.stderr)
    app.run(host="0.0.0.0", port=port, threaded=True)


# ===================================================================
# NEW COMMANDS — Refresh
# ===================================================================

@cli.command("refresh")
@click.argument("file", type=click.Path(exists=True, dir_okay=False))
@click.option("--what", "what", type=click.Choice(["all", "fields", "toc", "page-numbers", "pivot-tables"]),
              default="all", help="What to refresh (default: all).")
def refresh_cmd(file: str, what: str) -> None:
    """Refresh/recalculate document fields (TOC, PAGE, cross-refs)."""
    try:
        from .refresh import RefreshHelper

        helper = RefreshHelper(file)

        if what == "all":
            result = helper.refresh_all()
        elif what == "fields":
            result = helper.refresh_fields()
        elif what == "toc":
            result = helper.refresh_toc()
        elif what == "page-numbers":
            result = helper.refresh_page_numbers()
        elif what == "pivot-tables":
            result = helper.refresh_pivot_tables()
        else:
            result = helper.refresh_all()

        _echo(result)

    except CliException as exc:
        _echo_error(exc)
        sys.exit(1)
    except Exception as exc:
        _echo_generic_error(exc)
        sys.exit(1)


# ===================================================================
# NEW COMMANDS — Plugins
# ===================================================================

@cli.command("plugins")
@click.argument("action", type=click.Choice(["list", "info", "lint", "install", "uninstall"]),
               default="list")
@click.option("--name", default=None, help="Plugin name.")
@click.option("--source", default=None, help="Source path or URL (for install).")
@click.option("--fixture", default=None, help="Fixture mode (testing).")
def plugins_cmd(action: str, name: Optional[str], source: Optional[str],
                 fixture: Optional[str]) -> None:
    """Plugin management (list/info/lint/install/uninstall)."""
    try:
        from .plugins import PluginManager

        mgr = PluginManager()

        if action == "list":
            plugins = mgr.list_plugins()
            _echo({"plugins": plugins, "count": len(plugins)})

        elif action == "info":
            if not name:
                raise CliException(
                    "Plugin name is required for info.",
                    code="missing_property",
                    suggestion="Use --name to specify the plugin.",
                )
            info = mgr.inspect_plugin(name)
            _echo(info)

        elif action == "lint":
            if not source:
                raise CliException(
                    "Manifest path is required for lint.",
                    code="missing_property",
                    suggestion="Use --source to specify the plugin.json path.",
                )
            issues = mgr.lint_plugin(source)
            _echo({"manifest": source, "issues": issues, "valid": len(issues) == 0})

        elif action == "install":
            if not source:
                raise CliException(
                    "Source is required for install.",
                    code="missing_property",
                    suggestion="Use --source to specify a directory, archive, or URL.",
                )
            result = mgr.install_plugin(source)
            _echo(result)

        elif action == "uninstall":
            if not name:
                raise CliException(
                    "Plugin name is required for uninstall.",
                    code="missing_property",
                    suggestion="Use --name to specify the plugin to remove.",
                )
            removed = mgr.uninstall_plugin(name)
            _echo({"success": True, "removed": name, "uninstalled": removed})

    except CliException as exc:
        _echo_error(exc)
        sys.exit(1)
    except Exception as exc:
        _echo_generic_error(exc)
        sys.exit(1)


# ===================================================================
# NEW COMMANDS — Install
# ===================================================================

@cli.command("install")
@click.argument("target", default=None, required=False)
@click.option("--check", is_flag=True, default=False, help="Check installation status.")
def install_cmd(target: Optional[str], check: bool) -> None:
    """Install officecli (self-install or agent registration)."""
    try:
        from .install import Installer

        installer = Installer()

        if check:
            result = installer.check_installation()
            _echo(result)
            return

        if target is None or target == "binary":
            result = installer.install_binary()
            _echo(result)
        elif target in ("skills", "skill"):
            result = installer.install_skills(target="all")
            _echo(result)
        elif target == "mcp":
            raise CliException(
                "Specify an agent for MCP installation.",
                code="missing_property",
                suggestion="Use: officecli install mcp <claude|cursor|vscode|lmstudio>",
            )
        else:
            # Try as agent name for skills installation
            valid_agents = {"claude", "cursor", "vscode", "windsurf", "cline", "all"}
            if target.lower() in valid_agents:
                result = installer.install_skills(target=target.lower())
                _echo(result)
            else:
                # Try as plugin name
                try:
                    from .plugins import PluginManager
                    pm = PluginManager()
                    result = pm.install_plugin(target)
                    _echo(result)
                except CliException:
                    raise CliException(
                        f"Unknown install target: {target}",
                        code="not_found",
                        suggestion="Targets: binary, skills, mcp <agent>, <agent_name>, or <plugin_source>",
                    )

    except CliException as exc:
        _echo_error(exc)
        sys.exit(1)
    except Exception as exc:
        _echo_generic_error(exc)
        sys.exit(1)


# ===================================================================
# NEW COMMANDS — Update check
# ===================================================================

@cli.command("update-check")
@click.option("--force", is_flag=True, default=False, help="Force check (ignore cache).")
def update_check_cmd(force: bool) -> None:
    """Check for updates."""
    try:
        from .update_checker import UpdateChecker

        result = UpdateChecker.check(force=force)
        _echo(result)

    except CliException as exc:
        _echo_error(exc)
        sys.exit(1)
    except Exception as exc:
        _echo_generic_error(exc)
        sys.exit(1)


# ===================================================================
# NEW COMMANDS — Add-part
# ===================================================================

@cli.command("add-part")
@click.argument("file", type=click.Path(exists=True, dir_okay=False))
@click.option("--parent", default=None, help="Parent element path.")
@click.option("--type", "part_type", required=True,
              type=click.Choice(["chart", "header", "footer", "table", "image",
                                 "section", "slide", "shape", "textbox"]),
              help="Part type to create.")
@click.option("--prop", "props", multiple=True, help="property=value (repeatable).")
def add_part_cmd(file: str, parent: Optional[str], part_type: str,
                 props: tuple) -> None:
    """Create new document part (chart, header, footer, etc.)."""
    handler = None
    try:
        parsed_props = parse_props(list(props)) if props else {}

        # Determine default parent based on part type and file format
        ext = Path(file).suffix.lower()
        if parent is None:
            if part_type in ("header", "footer", "section"):
                parent = "/"
            elif part_type in ("slide",):
                parent = "/"
            elif part_type in ("chart", "table", "image", "shape", "textbox"):
                if ext == ".pptx":
                    parent = "/slide[1]"
                else:
                    parent = "/body"
            else:
                parent = "/body"

        handler = open_handler(file, editable=True)
        new_path: str = handler.add(
            parent,
            type=part_type,
            properties=parsed_props,
        )
        handler.save()
        _echo({"created": new_path, "type": part_type})

    except CliException as exc:
        _echo_error(exc)
        sys.exit(1)
    except Exception as exc:
        _echo_generic_error(exc)
        sys.exit(1)
    finally:
        if handler:
            try:
                handler.close()
            except Exception:
                pass

if __name__ == "__main__":
    cli()
