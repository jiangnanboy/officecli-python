"""
Flask-based live preview server for OfficeCLI.

Provides a real-time HTML preview of DOCX, XLSX, and PPTX files in the
browser.  Watches the source file for changes and pushes refresh events
via Server-Sent Events (SSE).

Usage::

    from officecli.core.watch_server import WatchServer

    server = WatchServer("presentation.pptx", port=26315)
    server.run()
"""

from __future__ import annotations

import html as html_module
import json
import os
import re
import time
import traceback
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional

# Flask is an optional dependency; raise a clear error when missing.
try:
    from flask import Flask, Response, jsonify, request
except ImportError as exc:
    raise ImportError(
        "Flask is required for the watch server.  "
        "Install it with:  pip install flask"
    ) from exc


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

_FILE_TYPE_MAP: Dict[str, str] = {
    ".docx": "docx",
    ".xlsx": "xlsx",
    ".pptx": "pptx",
}


def _detect_file_type(path: str) -> str:
    """Return ``'docx'``, ``'xlsx'``, or ``'pptx'`` based on extension."""
    ext = Path(path).suffix.lower()
    ft = _FILE_TYPE_MAP.get(ext)
    if ft is None:
        raise ValueError(
            f"Unsupported file type '{ext}'.  "
            f"Supported: {', '.join(_FILE_TYPE_MAP)}"
        )
    return ft


def _open_handler(file_path: str, file_type: str):
    """Open the appropriate handler for *file_type* (read-only)."""
    if file_type == "docx":
        from ..handlers.word_handler import WordHandler
        return WordHandler(file_path, editable=False)
    elif file_type == "xlsx":
        from ..handlers.excel_handler import ExcelHandler
        # Open in editable mode so that view_as_stats() can access ws._charts
        return ExcelHandler(file_path, editable=True)
    elif file_type == "pptx":
        from ..handlers.pptx_handler import PptxHandler
        return PptxHandler(file_path, editable=False)
    raise ValueError(f"Unknown file type: {file_type}")


def _html_escape(text: Optional[str]) -> str:
    """Escape text for safe inclusion in HTML."""
    if text is None:
        return ""
    return html_module.escape(str(text))


# ---------------------------------------------------------------------------
# HTML preview generators
# ---------------------------------------------------------------------------

def _generate_docx_html(handler) -> str:
    """Return a full HTML page rendering a Word document."""
    from docx.oxml.ns import qn as _qn

    body = handler._doc.element.body

    # Gather paragraphs and tables in document order.
    blocks: List[str] = []

    for element in body:
        local = element.tag.split("}")[-1] if "}" in element.tag else element.tag

        if local == "p":
            blocks.append(_render_docx_paragraph(element, handler, _qn))
        elif local == "tbl":
            blocks.append(_render_docx_table(element, handler, _qn))

    content_html = "\n".join(blocks)

    # Stats
    stats = handler.view_as_stats()
    stats_items = [
        f"<span>Paragraphs: {stats.get('paragraph_count', 0)}</span>",
        f"<span>Tables: {stats.get('table_count', 0)}</span>",
        f"<span>Words: {stats.get('word_count', 0)}</span>",
        f"<span>Pages (est.): {stats.get('page_count', 1)}</span>",
    ]

    return _wrap_html_page(
        title=os.path.basename(handler._file_path),
        doc_type="DOCX",
        stats_items=stats_items,
        content=content_html,
        extra_css="",
        extra_js="",
    )


def _render_docx_paragraph(para_element, handler, qn) -> str:
    """Render a single paragraph element to HTML."""
    # Determine heading level
    style = handler._get_paragraph_style(para_element)
    heading_level = None
    if style:
        m = re.match(r"[Tt]itle|Heading\s*(\d)", style, re.IGNORECASE)
        if m:
            heading_level = int(m.group(1)) if m.group(1) else 1

    # Collect runs with formatting
    parts: List[str] = []
    for child in para_element:
        local = child.tag.split("}")[-1] if "}" in child.tag else child.tag
        if local == "r":
            run_html = _render_docx_run(child, handler, qn)
            if run_html:
                parts.append(run_html)
        elif local == "hyperlink":
            link_text = handler._get_element_text(child)
            if link_text:
                parts.append(f'<a href="#">{_html_escape(link_text)}</a>')

    text_html = "".join(parts).strip()
    if not text_html:
        return ""

    if heading_level:
        tag = f"h{min(heading_level, 6)}"
        return f"<{tag}>{text_html}</{tag}>"

    return f"<p>{text_html}</p>"


def _render_docx_run(run_element, handler, qn) -> str:
    """Render a single run to HTML with inline formatting."""
    text = handler._get_element_text(run_element)
    if not text:
        return ""

    rPr = run_element.find(qn("w:rPr"))
    styles: List[str] = []

    if rPr is not None:
        if rPr.find(qn("w:b")) is not None:
            styles.append("font-weight:bold")
        if rPr.find(qn("w:i")) is not None:
            styles.append("font-style:italic")
        if rPr.find(qn("w:u")) is not None:
            styles.append("text-decoration:underline")
        if rPr.find(qn("w:strike")) is not None:
            styles.append("text-decoration:line-through")

        color_el = rPr.find(qn("w:color"))
        if color_el is not None:
            val = color_el.get(qn("w:val"))
            if val and val != "auto":
                styles.append(f"color:#{val}")

        sz_el = rPr.find(qn("w:sz"))
        if sz_el is not None:
            val = sz_el.get(qn("w:val"))
            if val:
                try:
                    pt = int(val) / 2
                    styles.append(f"font-size:{pt}pt")
                except ValueError:
                    pass

        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is not None:
            ascii_font = rFonts.get(qn("w:ascii"))
            if ascii_font:
                styles.append(f"font-family:'{ascii_font}',sans-serif")

    escaped = _html_escape(text)
    if styles:
        style_str = ";".join(styles)
        return f'<span style="{style_str}">{escaped}</span>'
    return escaped


def _render_docx_table(tbl_element, handler, qn) -> str:
    """Render a table element to HTML."""

    rows = tbl_element.findall(qn("w:tr"))
    if not rows:
        return ""

    html_parts = ['<div class="table-container"><table>']

    for row_idx, row in enumerate(rows):
        html_parts.append("<tr>")
        cells = row.findall(qn("w:tc"))
        for cell in cells:
            tag = "th" if row_idx == 0 else "td"
            cell_text = handler._get_element_text(cell).strip()
            cell_html = _render_docx_cell_rich(cell, handler, qn)
            if cell_html:
                html_parts.append(f"<{tag}>{cell_html}</{tag}>")
            else:
                html_parts.append(f"<{tag}>{_html_escape(cell_text)}</{tag}>")
        html_parts.append("</tr>")

    html_parts.append("</table></div>")
    return "\n".join(html_parts)


def _render_docx_cell_rich(cell_element, handler, qn) -> str:
    """Render rich text within a table cell."""

    parts: List[str] = []
    for para in cell_element.findall(qn("w:p")):
        para_parts: List[str] = []
        for run in para.findall(qn("w:r")):
            run_html = _render_docx_run(run, handler)
            if run_html:
                para_parts.append(run_html)
        if para_parts:
            parts.append("".join(para_parts))

    return "<br>".join(parts)


# XLSX HTML generation
def _generate_xlsx_html(handler) -> str:
    """Return a full HTML page rendering an Excel workbook."""
    wb = handler._wb
    sheets_html: List[str] = []

    for idx, ws in enumerate(wb.worksheets, 1):
        sheet_html = _render_xlsx_sheet(ws, idx, handler)
        sheets_html.append(sheet_html)

    tabs_html = "".join(
        f'<button class="tab-btn {"active" if i == 0 else ""}" '
        f'onclick="switchTab(\'sheet-tab-{i}\')">{_html_escape(ws.title)}</button>'
        for i, ws in enumerate(wb.worksheets)
    )

    content_html = "\n".join(sheets_html)

    stats = handler.view_as_stats()
    stats_items = [
        f"<span>Sheets: {stats.get('sheet_count', 0)}</span>",
        f"<span>Cells: {stats.get('cell_count', 0)}</span>",
        f"<span>Formulas: {stats.get('formula_count', 0)}</span>",
    ]

    tab_bar = (
        f'<div class="tab-bar">{tabs_html}</div>' if len(wb.worksheets) > 1 else ""
    )

    return _wrap_html_page(
        title=os.path.basename(handler._file_path),
        doc_type="XLSX",
        stats_items=stats_items,
        content=f"{tab_bar}\n{content_html}",
        extra_css=_XLSX_CSS,
        extra_js=_XLSX_JS,
    )


def _render_xlsx_sheet(ws, idx, handler) -> str:
    """Render a single worksheet as an HTML table."""
    display_val = "block" if idx == 1 else "none"
    html_parts = [f'<div class="sheet-panel" id="sheet-tab-{idx - 1}" '
                  f'style="display:{display_val}">']

    # Find actual data bounds
    max_row = 0
    max_col = 0
    for row in ws.iter_rows():
        for cell in row:
            if cell.value is not None:
                max_row = max(max_row, cell.row)
                max_col = max(max_col, cell.column)

    if max_row == 0 or max_col == 0:
        html_parts.append("<p class='empty-sheet'>This sheet is empty.</p>")
        html_parts.append("</div>")
        return "\n".join(html_parts)

    # Render header row (column letters)
    html_parts.append('<table class="spreadsheet">')
    html_parts.append("<thead><tr><th class='row-header'></th>")
    for c in range(1, max_col + 1):
        from openpyxl.utils import get_column_letter
        letter = get_column_letter(c)
        html_parts.append(f"<th>{letter}</th>")
    html_parts.append("</tr></thead><tbody>")

    for r in range(1, max_row + 1):
        html_parts.append(f"<tr><td class='row-header'>{r}</td>")
        for c in range(1, max_col + 1):
            cell = ws.cell(row=r, column=c)
            cell_html = _render_xlsx_cell(cell)
            html_parts.append(cell_html)
        html_parts.append("</tr>")

    html_parts.append("</tbody></table>")
    html_parts.append("</div>")
    return "\n".join(html_parts)


def _render_xlsx_cell(cell) -> str:
    """Render a single Excel cell to an HTML <td>."""
    style_parts: List[str] = []

    # Font formatting
    if cell.font:
        if cell.font.bold:
            style_parts.append("font-weight:bold")
        if cell.font.italic:
            style_parts.append("font-style:italic")
        if cell.font.color and cell.font.color.rgb:
            try:
                rgb = str(cell.font.color.rgb)
                if len(rgb) == 8:
                    rgb = rgb[2:]  # strip alpha prefix
                style_parts.append(f"color:#{rgb}")
            except Exception:
                pass
        if cell.font.name:
            style_parts.append(f"font-family:'{cell.font.name}',sans-serif")
        if cell.font.size:
            try:
                size_pt = float(cell.font.size)
                style_parts.append(f"font-size:{size_pt}pt")
            except (ValueError, TypeError):
                pass

    # Alignment
    if cell.alignment:
        if cell.alignment.horizontal:
            style_parts.append(f"text-align:{cell.alignment.horizontal}")
        if cell.alignment.vertical:
            style_parts.append(f"vertical-align:{cell.alignment.vertical}")
        if cell.alignment.wrap_text:
            style_parts.append("white-space:normal;word-wrap:break-word")

    # Fill / background
    if cell.fill and cell.fill.patternType:
        try:
            if cell.fill.fgColor and cell.fill.fgColor.rgb:
                rgb = str(cell.fill.fgColor.rgb)
                if len(rgb) == 8:
                    rgb = rgb[2:]
                style_parts.append(f"background-color:#{rgb}")
        except Exception:
            pass

    # Value
    if cell.value is None:
        val = ""
    elif cell.data_type == "f":
        val = _html_escape(str(cell.value))
    elif isinstance(cell.value, (int, float)):
        val = str(cell.value)
    else:
        val = _html_escape(str(cell.value))

    # Number format hint
    css_class = "cell-empty" if cell.value is None else ""

    style_attr = ""
    if style_parts:
        style_attr = f' style="{";".join(style_parts)}"'

    return f'<td class="{css_class}"{style_attr}>{val}</td>'


# PPTX HTML generation
def _generate_pptx_html(handler) -> str:
    """Return a full HTML page rendering a PowerPoint presentation."""
    prs = handler._doc
    slides_html: List[str] = []

    for slide_idx, slide in enumerate(prs.slides, 1):
        slide_html = _render_pptx_slide(slide, slide_idx, handler)
        slides_html.append(slide_html)

    content_html = "\n".join(slides_html)

    stats = handler.view_as_stats()
    stats_items = [
        f"<span>Slides: {stats.get('slide_count', 0)}</span>",
        f"<span>Shapes: {stats.get('shape_count', 0)}</span>",
        f"<span>Images: {stats.get('image_count', 0)}</span>",
        f"<span>Charts: {stats.get('chart_count', 0)}</span>",
    ]

    nav_buttons = ""
    if len(prs.slides) > 1:
        nav_buttons = (
            '<div class="slide-nav">'
            '<button class="nav-btn" onclick="prevSlide()" title="Previous">&laquo; Prev</button>'
            '<span class="slide-counter" id="slideCounter">1 / 1</span>'
            '<button class="nav-btn" onclick="nextSlide()" title="Next">Next &raquo;</button>'
            '</div>'
        )

    return _wrap_html_page(
        title=os.path.basename(handler._file_path),
        doc_type="PPTX",
        stats_items=stats_items,
        content=f"{nav_buttons}\n{content_html}",
        extra_css="",
        extra_js=_PPTX_JS,
    )


def _render_pptx_slide(slide, slide_idx, handler) -> str:
    """Render a single slide as an HTML div with positioned shapes."""
    from ..handlers.pptx_handler import (
        _categorize_shapes,
        _fill_color_info,
        _get_slide_title,
        _shape_label,
        _shape_text,
    )
    from ..core.units import emu_to_cm, emu_to_pt

    # Slide background
    bg_color = _get_slide_bg(slide)

    # Slide dimensions for aspect ratio
    slide_w = handler._prs.slide_width
    slide_h = handler._prs.slide_height
    # Use a scale that maps the slide to a reasonable display size
    scale = 960 / max(slide_w, 1)
    display_w = slide_w * scale
    display_h = slide_h * scale

    title = _get_slide_title(slide)
    cats = _categorize_shapes(slide.shapes)

    slide_display = "block" if slide_idx == 1 else "none"
    html_parts = [
        f'<div class="slide-container" data-slide="{slide_idx}" '
        f'style="width:{display_w:.0f}px;height:{display_h:.0f}px;'
        f'background-color:{bg_color};display:{slide_display}"'
        f'>'
    ]

    for sh in slide.shapes:
        try:
            shape_html = _render_pptx_shape(
                sh, slide, cats, handler, scale
            )
            if shape_html:
                html_parts.append(shape_html)
        except Exception:
            # Skip shapes that can't be rendered
            continue

    html_parts.append("</div>")
    return "\n".join(html_parts)


def _get_slide_bg(slide) -> str:
    """Extract the slide background color."""
    try:
        from lxml import etree
        bg_elem = slide._element.find(".//{http://schemas.openxmlformats.org/drawingml/2006/main}solidFill")
        if bg_elem is not None:
            srgb = bg_elem.find("{http://schemas.openxmlformats.org/drawingml/2006/main}srgbClr")
            if srgb is not None:
                val = srgb.get("val", "")
                if val:
                    return f"#{val}"
    except Exception:
        pass
    return "#FFFFFF"


def _render_pptx_shape(shape, slide, cats, handler, scale: float) -> str:
    """Render a single shape to HTML."""
    from ..handlers.pptx_handler import (
        _fill_color_info,
        _shape_label,
        _shape_text,
    )
    from ..core.units import emu_to_cm

    from pptx.enum.shapes import MSO_SHAPE_TYPE

    try:
        st = shape.shape_type
    except Exception:
        return ""

    # Skip invisible shapes
    try:
        if not shape.visible:
            return ""
    except Exception:
        pass

    x = shape.left * scale
    y = shape.top * scale
    w = shape.width * scale
    h = shape.height * scale

    if w < 1 and h < 1:
        return ""

    fill = _fill_color_info(shape)
    fill_css = ""
    if fill.startswith("#"):
        fill_css = f"background-color:{fill};"

    style = (
        f"left:{x:.1f}px;top:{y:.1f}px;"
        f"width:{w:.1f}px;height:{h:.1f}px;"
        f"position:absolute;overflow:hidden;{fill_css}"
    )

    text = _shape_text(shape)
    text_css = ""

    # Tables
    if st == MSO_SHAPE_TYPE.TABLE and shape in cats["table"]:
        return _render_pptx_table(shape, x, y, w, h, scale)

    # Pictures
    if st == MSO_SHAPE_TYPE.PICTURE:
        # We can't embed images easily, so show a placeholder
        label = _shape_label(shape)
        return (
            f'<div class="shape picture-placeholder" style="{style}" '
            f'title="{_html_escape(shape.name)}">'
            f'<div class="placeholder-icon">{label}</div>'
            f'</div>'
        )

    # Text formatting
    text_css = _get_pptx_text_css(shape, scale)

    return (
        f'<div class="shape" style="{style}" '
        f'title="{_html_escape(shape.name)}">'
        f'<div class="shape-text" style="{text_css}">'
        f'{_html_escape(text) if text else ""}'
        f'</div></div>'
    )


def _render_pptx_table(shape, x, y, w, h, scale) -> str:
    """Render a PPTX table as HTML."""
    try:
        table = shape.table
    except Exception:
        return ""

    style = (
        f"left:{x:.1f}px;top:{y:.1f}px;"
        f"width:{w:.1f}px;height:{h:.1f}px;"
        f"position:absolute;overflow:auto;"
    )

    html_parts = [f'<div class="shape table-shape" style="{style}">']
    html_parts.append("<table class='pptx-table'>")

    for row_idx, row in enumerate(table.rows):
        html_parts.append("<tr>")
        for col_idx, cell in enumerate(row.cells):
            tag = "th" if row_idx == 0 else "td"
            cell_text = cell.text.strip().replace("\n", "<br>")
            html_parts.append(f"<{tag}>{_html_escape(cell_text)}</{tag}>")
        html_parts.append("</tr>")

    html_parts.append("</table></div>")
    return "\n".join(html_parts)


def _get_pptx_text_css(shape, scale) -> str:
    """Build CSS for text formatting inside a PPTX shape."""
    parts: List[str] = []

    try:
        if hasattr(shape, "text_frame"):
            tf = shape.text_frame
            if tf.paragraphs:
                para = tf.paragraphs[0]
                if para.alignment is not None:
                    align_map = {
                        0: "left", 1: "center", 2: "right", 3: "justify",
                    }
                    align = align_map.get(para.alignment, "left")
                    parts.append(f"text-align:{align}")

                if para.runs:
                    run = para.runs[0]
                    font = run.font
                    if font.size:
                        try:
                            from ..core.units import emu_to_pt
                            size_pt = emu_to_pt(font.size)
                            parts.append(f"font-size:{size_pt:.1f}pt")
                        except Exception:
                            pass
                    if font.bold:
                        parts.append("font-weight:bold")
                    if font.italic:
                        parts.append("font-style:italic")
                    if font.color and font.color.rgb:
                        try:
                            parts.append(f"color:#{font.color.rgb}")
                        except Exception:
                            pass
                    if font.name:
                        parts.append(f"font-family:'{font.name}',sans-serif")
    except Exception:
        pass

    parts.append("width:100%;height:100%;display:flex;align-items:center;justify-content:center;"
                 "box-sizing:border-box;padding:4px;")
    return ";".join(parts)


# ---------------------------------------------------------------------------
# Page wrapper
# ---------------------------------------------------------------------------

def _wrap_html_page(
    title: str,
    doc_type: str,
    stats_items: List[str],
    content: str,
    extra_css: str = "",
    extra_js: str = "",
) -> str:
    """Wrap *content* in a complete, self-contained HTML page."""
    stats_html = " | ".join(stats_items)

    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    return f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>{_html_escape(title)} - OfficeCLI Preview</title>
<style>
/* ===== Reset & Base ===== */
*, *::before, *::after {{ box-sizing: border-box; margin: 0; padding: 0; }}
body {{
    font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, 'Helvetica Neue', Arial, sans-serif;
    background: #f0f2f5;
    color: #1d1d1f;
    line-height: 1.6;
}}

/* ===== Header / Status Bar ===== */
.header {{
    background: linear-gradient(135deg, #1a1a2e 0%, #16213e 50%, #0f3460 100%);
    color: #fff;
    padding: 12px 24px;
    display: flex;
    align-items: center;
    justify-content: space-between;
    box-shadow: 0 2px 8px rgba(0,0,0,0.15);
    position: sticky;
    top: 0;
    z-index: 100;
}}
.header-left {{
    display: flex;
    align-items: center;
    gap: 12px;
}}
.header-left .logo {{
    font-size: 18px;
    font-weight: 700;
    letter-spacing: -0.5px;
}}
.header-left .doc-type {{
    background: rgba(255,255,255,0.15);
    padding: 2px 10px;
    border-radius: 12px;
    font-size: 11px;
    font-weight: 600;
    text-transform: uppercase;
    letter-spacing: 0.5px;
}}
.header-right {{
    display: flex;
    align-items: center;
    gap: 16px;
    font-size: 13px;
    opacity: 0.85;
}}
.header-right .stats {{ color: rgba(255,255,255,0.8); }}
.live-dot {{
    width: 8px; height: 8px;
    background: #4ade80;
    border-radius: 50%;
    display: inline-block;
    animation: pulse 2s infinite;
}}
@keyframes pulse {{
    0%, 100% {{ opacity: 1; }}
    50% {{ opacity: 0.4; }}
}}

/* ===== Main Content ===== */
.main {{
    max-width: 1100px;
    margin: 24px auto;
    padding: 0 24px 48px;
}}
.content-card {{
    background: #fff;
    border-radius: 12px;
    box-shadow: 0 1px 4px rgba(0,0,0,0.06), 0 4px 16px rgba(0,0,0,0.04);
    overflow: hidden;
}}

/* ===== DOCX Styles ===== */
.docx-content {{
    padding: 48px 64px;
    font-size: 15px;
    line-height: 1.75;
}}
.docx-content h1 {{
    font-size: 28px; font-weight: 700; margin: 32px 0 16px;
    color: #1a1a2e; border-bottom: 2px solid #0f3460; padding-bottom: 8px;
}}
.docx-content h2 {{
    font-size: 22px; font-weight: 600; margin: 24px 0 12px;
    color: #16213e;
}}
.docx-content h3 {{
    font-size: 18px; font-weight: 600; margin: 20px 0 10px;
    color: #2c3e50;
}}
.docx-content p {{
    margin: 8px 0;
}}
.table-container {{
    overflow-x: auto;
    margin: 16px 0;
}}
.docx-content table {{
    border-collapse: collapse;
    width: 100%;
    margin: 12px 0;
}}
.docx-content th {{
    background: #f8f9fa;
    font-weight: 600;
    text-align: left;
    padding: 10px 14px;
    border: 1px solid #dee2e6;
}}
.docx-content td {{
    padding: 10px 14px;
    border: 1px solid #dee2e6;
}}

/* ===== XLSX Styles ===== */
{extra_css}

/* ===== PPTX Styles ===== */
.slides-wrapper {{
    padding: 24px;
    display: flex;
    flex-direction: column;
    align-items: center;
}}
.slide-nav {{
    display: flex;
    align-items: center;
    justify-content: center;
    gap: 16px;
    padding: 16px;
}}
.nav-btn {{
    background: #1a1a2e;
    color: #fff;
    border: none;
    padding: 8px 20px;
    border-radius: 8px;
    font-size: 14px;
    font-weight: 500;
    cursor: pointer;
    transition: background 0.2s;
}}
.nav-btn:hover {{
    background: #0f3460;
}}
.slide-counter {{
    font-size: 14px;
    font-weight: 500;
    color: #666;
    min-width: 80px;
    text-align: center;
}}
.slide-container {{
    box-shadow: 0 4px 20px rgba(0,0,0,0.12);
    border-radius: 4px;
    margin: 16px auto;
    position: relative;
}}
.shape {{
    position: absolute;
}}
.shape-text {{
    overflow: hidden;
    text-overflow: ellipsis;
}}
.picture-placeholder {{
    background: #e9ecef;
    display: flex;
    align-items: center;
    justify-content: center;
    border: 1px dashed #adb5bd;
    border-radius: 4px;
}}
.placeholder-icon {{
    color: #6c757d;
    font-size: 12px;
    text-align: center;
    padding: 8px;
}}
.table-shape {{
    padding: 2px;
}}
.pptx-table {{
    border-collapse: collapse;
    width: 100%;
    font-size: 10px;
}}
.pptx-table th {{
    background: #f0f2f5;
    font-weight: 600;
    padding: 4px 6px;
    border: 1px solid #dee2e6;
    text-align: left;
}}
.pptx-table td {{
    padding: 4px 6px;
    border: 1px solid #dee2e6;
}}

/* ===== Footer ===== */
.footer {{
    text-align: center;
    padding: 16px;
    color: #999;
    font-size: 12px;
}}
</style>
</head>
<body>

<div class="header">
    <div class="header-left">
        <span class="logo">OfficeCLI</span>
        <span class="doc-type">{_html_escape(doc_type)}</span>
    </div>
    <div class="header-right">
        <span class="stats">{stats_html}</span>
        <span class="live-dot" title="Live watching"></span>
        <span>Auto-refresh</span>
    </div>
</div>

<div class="main">
    <div class="content-card">
        {content}
    </div>
</div>

<div class="footer">
    Generated by OfficeCLI &middot; {now} &middot; File: {_html_escape(title)}
</div>

<script>
// ===== Auto-refresh via SSE =====
let lastEventTime = Date.now();

function initSSE() {{
    try {{
        const es = new EventSource('/events');
        es.onmessage = function(event) {{
            const data = JSON.parse(event.data);
            if (data.type === 'refresh') {{
                window.location.reload();
            }}
        }};
        es.onerror = function() {{
            es.close();
            // Reconnect after 3s
            setTimeout(initSSE, 3000);
        }};
    }} catch (e) {{
        // SSE not available; fall back to polling
        setInterval(function() {{
            fetch('/api/refresh')
                .then(r => r.json())
                .then(data => {{
                    if (data.modified) window.location.reload();
                }})
                .catch(() => {{}});
        }}, 3000);
    }}
}}

// Keyboard navigation for slides
document.addEventListener('keydown', function(e) {{
    if (e.key === 'ArrowLeft' || e.key === 'ArrowUp') {{
        e.preventDefault();
        prevSlide();
    }} else if (e.key === 'ArrowRight' || e.key === 'ArrowDown' || e.key === ' ') {{
        e.preventDefault();
        nextSlide();
    }}
}});

{extra_js}
initSSE();
</script>
</body>
</html>"""


# ---------------------------------------------------------------------------
# Extra CSS for XLSX
# ---------------------------------------------------------------------------

_XLSX_CSS = """
.tab-bar {
    display: flex;
    gap: 2px;
    padding: 0;
    background: #f0f2f5;
    border-bottom: 1px solid #dee2e6;
}
.tab-btn {
    padding: 10px 20px;
    border: none;
    background: transparent;
    color: #666;
    font-size: 13px;
    font-weight: 500;
    cursor: pointer;
    border-bottom: 2px solid transparent;
    transition: all 0.2s;
}
.tab-btn:hover {
    color: #1a1a2e;
    background: #e9ecef;
}
.tab-btn.active {
    color: #1a1a2e;
    border-bottom-color: #0f3460;
    background: #fff;
}
.sheet-panel {
    padding: 16px;
}
.spreadsheet {
    border-collapse: collapse;
    width: 100%;
    font-size: 13px;
}
.spreadsheet th {
    background: #f8f9fa;
    font-weight: 600;
    padding: 6px 10px;
    border: 1px solid #dee2e6;
    text-align: center;
    color: #495057;
    position: sticky;
    top: 0;
    z-index: 1;
}
.spreadsheet td {
    padding: 5px 10px;
    border: 1px solid #dee2e6;
    max-width: 300px;
    overflow: hidden;
    text-overflow: ellipsis;
    white-space: nowrap;
}
.spreadsheet td.cell-empty {
    background: #fafafa;
}
.row-header {
    background: #f8f9fa;
    font-weight: 600;
    text-align: center;
    color: #6c757d;
    font-size: 12px;
    min-width: 40px;
    position: sticky;
    left: 0;
    z-index: 1;
}
.spreadsheet tbody tr:hover td {
    background: #e8f0fe !important;
}
.empty-sheet {
    text-align: center;
    color: #999;
    padding: 48px;
    font-size: 15px;
}
"""


# ---------------------------------------------------------------------------
# Extra JS for XLSX tab switching
# ---------------------------------------------------------------------------

_XLSX_JS = """
function switchTab(tabId) {
    // Hide all panels
    document.querySelectorAll('.sheet-panel').forEach(el => {
        el.style.display = 'none';
    });
    // Deactivate all tabs
    document.querySelectorAll('.tab-btn').forEach(el => {
        el.classList.remove('active');
    });
    // Show target
    const panel = document.getElementById(tabId);
    if (panel) panel.style.display = 'block';
    // Activate clicked tab
    event.target.classList.add('active');
}
"""


# ---------------------------------------------------------------------------
# Extra JS for PPTX slide navigation
# ---------------------------------------------------------------------------

_PPTX_JS = """
let currentSlide = 1;
let totalSlides = 1;

function updateSlideCounter() {
    const counters = document.querySelectorAll('.slide-counter');
    counters.forEach(el => {
        el.textContent = currentSlide + ' / ' + totalSlides;
    });
}

function showSlide(n) {
    const slides = document.querySelectorAll('.slide-container');
    totalSlides = slides.length;
    if (n < 1) n = 1;
    if (n > totalSlides) n = totalSlides;
    currentSlide = n;
    slides.forEach((el, i) => {
        el.style.display = (i + 1 === n) ? 'block' : 'none';
    });
    updateSlideCounter();
}

function nextSlide() { showSlide(currentSlide + 1); }
function prevSlide() { showSlide(currentSlide - 1); }

// Initialize slide count on load
document.addEventListener('DOMContentLoaded', function() {
    totalSlides = document.querySelectorAll('.slide-container').length;
    updateSlideCounter();
});
"""


# ---------------------------------------------------------------------------
# WatchServer
# ---------------------------------------------------------------------------

class WatchServer:
    """Flask-based live preview server for Office documents.

    Opens a document and serves a live HTML preview in the browser.
    Watches for file changes and auto-refreshes via SSE.

    Parameters:
        file_path: Path to the document (``.docx``, ``.xlsx``, or ``.pptx``).
        port:      HTTP port (default ``26315``).
    """

    def __init__(self, file_path: str, port: int = 26315) -> None:
        if not os.path.isfile(file_path):
            raise FileNotFoundError(f"File not found: {file_path}")

        self._file_path = os.path.abspath(file_path)
        self._file_type = _detect_file_type(self._file_path)
        self._port = port
        self._last_modified = os.path.getmtime(self._file_path)
        self._last_error: Optional[str] = None

        # Create Flask app
        self.app = Flask(
            __name__,
            static_folder=None,
            template_folder=None,
        )
        self.app.config["PROPAGATE_EXCEPTIONS"] = True

        self._setup_routes()

    # ------------------------------------------------------------------
    # Route setup
    # ------------------------------------------------------------------

    def _setup_routes(self) -> None:
        """Register all HTTP routes on the Flask app."""

        @self.app.route("/")
        def index():  # noqa: F811
            """Serve the HTML preview page."""
            try:
                html = self._generate_preview()
                return Response(html, mimetype="text/html; charset=utf-8")
            except Exception as exc:
                self._last_error = traceback.format_exc()
                return Response(
                    f"<h1>Error</h1><pre>{_html_escape(self._last_error)}</pre>",
                    status=500,
                    mimetype="text/html; charset=utf-8",
                )

        @self.app.route("/api/status")
        def status():  # noqa: F811
            """Return document metadata."""
            try:
                handler = _open_handler(self._file_path, self._file_type)
                try:
                    stats = handler.view_as_stats()
                    stats["file"] = os.path.basename(self._file_path)
                    stats["file_type"] = self._file_type
                    stats["file_size"] = os.path.getsize(self._file_path)
                    stats["last_modified"] = datetime.fromtimestamp(
                        self._last_modified
                    ).isoformat()
                    return jsonify({"success": True, "data": stats})
                finally:
                    handler.close()
            except Exception as exc:
                return jsonify({
                    "success": False,
                    "error": str(exc),
                }), 500

        @self.app.route("/api/refresh")
        def refresh():  # noqa: F811
            """Check whether the file has been modified since last load."""
            try:
                current_mtime = os.path.getmtime(self._file_path)
                modified = current_mtime > self._last_modified
                if modified:
                    self._last_modified = current_mtime
                return jsonify({"modified": modified})
            except Exception:
                return jsonify({"modified": False})

        @self.app.route("/events")
        def events():  # noqa: F811
            """SSE endpoint for auto-refresh."""
            def generate():
                while True:
                    try:
                        current_mtime = os.path.getmtime(self._file_path)
                        if current_mtime > self._last_modified:
                            self._last_modified = current_mtime
                            yield f"data: {json.dumps({'type': 'refresh'})}\n\n"
                    except Exception:
                        pass
                    # Send keepalive every 2 seconds to detect disconnects
                    yield f"data: {json.dumps({'type': 'ping'})}\n\n"
                    time.sleep(2)

            return Response(
                generate(),
                mimetype="text/event-stream",
                headers={
                    "Cache-Control": "no-cache",
                    "Connection": "keep-alive",
                    "X-Accel-Buffering": "no",
                },
            )

    # ------------------------------------------------------------------
    # HTML generation
    # ------------------------------------------------------------------

    def _generate_preview(self) -> str:
        """Generate the HTML preview for the current file."""
        handler = _open_handler(self._file_path, self._file_type)
        try:
            if self._file_type == "docx":
                return _generate_docx_html(handler)
            elif self._file_type == "xlsx":
                return _generate_xlsx_html(handler)
            elif self._file_type == "pptx":
                return _generate_pptx_html(handler)
        finally:
            handler.close()

        raise ValueError(f"Cannot generate preview for type: {self._file_type}")

    # ------------------------------------------------------------------
    # Run
    # ------------------------------------------------------------------

    def run(self, open_browser: bool = True, debug: bool = False) -> None:
        """Start the watch server.

        Parameters:
            open_browser: If ``True`` (default), automatically open the
                          preview URL in the default browser.
            debug:        Flask debug mode (default ``False``).
        """
        url = f"http://localhost:{self._port}"

        print(f"\n  OfficeCLI Watch Server")
        print(f"  {'=' * 40}")
        print(f"  File:    {self._file_path}")
        print(f"  Type:    {self._file_type}")
        print(f"  Preview: {url}")
        print(f"  {'=' * 40}\n")

        if open_browser:
            import webbrowser
            import threading
            threading.Timer(0.5, lambda: webbrowser.open(url)).start()

        self.app.run(
            host="0.0.0.0",
            port=self._port,
            debug=debug,
            threaded=True,
        )
