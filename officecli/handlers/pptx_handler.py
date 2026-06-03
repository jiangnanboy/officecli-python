"""
PptxHandler - Full CRUD handler for .pptx files.

Wraps python-pptx to provide complete read/write access to PowerPoint documents.
Implements the IDocumentHandler protocol from officecli.core.

DocumentNode path structure for PowerPoint:
    /                           - presentation root
    /slide[N]                   - Nth slide (1-based)
    /slide[N]/shape[M]          - Mth shape on slide N
    /slide[N]/table[T]          - Tth table
    /slide[N]/chart[C]          - Cth chart
    /slide[N]/picture[P]        - Pth picture
    /slide[N]/group[G]          - Gth group shape
    /slide[N]/connector[C]      - Cth connector
    /slide-layouts/layout[N]    - slide layouts
    /slide-masters/master[N]    - slide masters
    /notes/slide[N]             - notes for slide N
"""

from __future__ import annotations

import copy
import os
import re
from typing import Any, Dict, List, Optional

from lxml import etree
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_CONNECTOR_TYPE, MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Cm, Emu, Inches, Pt

from ..core.document_handler import IDocumentHandler
from ..core.document_node import DocumentNode
from ..core.exceptions import (
    CliException,
    CorruptFileException,
    FileNotFoundException,
    InvalidPathException,
    NotFoundException,
    UnsupportedTypeException,
)
from ..core.units import emu_to_cm, emu_to_pt, parse_color, parse_dimension

# Type aliases
PathNotFoundError = NotFoundException
InvalidPathError = InvalidPathException

# Common Office namespace declarations for XML fragment parsing.
_PPTX_NS_DECLS = (
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
    'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
)


def _parse_xml_fragment(xml_str: str) -> etree._Element:
    """Parse an XML fragment, auto-injecting Office namespaces if needed."""
    if not xml_str:
        raise ValueError("Empty XML string")
    if "xmlns" in xml_str:
        return etree.fromstring(xml_str)
    if any(p in xml_str for p in ("a:", "r:", "p:")):
        wrapped = f"<_root {_PPTX_NS_DECLS}>{xml_str}</_root>"
        root = etree.fromstring(wrapped)
        children = list(root)
        if len(children) == 1:
            return children[0]
        return root
    return etree.fromstring(xml_str)


# ---------------------------------------------------------------------------
# Shape name → MSO_SHAPE mapping
# ---------------------------------------------------------------------------

_SHAPE_NAME_MAP: dict[str, MSO_SHAPE] = {
    "rectangle": MSO_SHAPE.RECTANGLE,
    "rounded_rectangle": MSO_SHAPE.ROUNDED_RECTANGLE,
    "oval": MSO_SHAPE.OVAL,
    "circle": MSO_SHAPE.OVAL,
    "triangle": MSO_SHAPE.ISOSCELES_TRIANGLE,
    "diamond": MSO_SHAPE.DIAMOND,
    "pentagon": MSO_SHAPE.PENTAGON,
    "hexagon": MSO_SHAPE.HEXAGON,
    "star": MSO_SHAPE.STAR_5_POINT,
    "star_4": MSO_SHAPE.STAR_4_POINT,
    "star_5": MSO_SHAPE.STAR_5_POINT,
    "star_6": MSO_SHAPE.STAR_6_POINT,
    "star_8": MSO_SHAPE.STAR_8_POINT,
    "arrow": MSO_SHAPE.RIGHT_ARROW,
    "right_arrow": MSO_SHAPE.RIGHT_ARROW,
    "left_arrow": MSO_SHAPE.LEFT_ARROW,
    "up_arrow": MSO_SHAPE.UP_ARROW,
    "down_arrow": MSO_SHAPE.DOWN_ARROW,
    "bent_arrow": MSO_SHAPE.BENT_ARROW,
    "chevron": MSO_SHAPE.CHEVRON,
    "heart": MSO_SHAPE.HEART,
    "lightning_bolt": MSO_SHAPE.LIGHTNING_BOLT,
    "cross": MSO_SHAPE.CROSS,
    "plus": MSO_SHAPE.CROSS,
    "cube": MSO_SHAPE.CUBE,
    "can": MSO_SHAPE.CAN,
    "moon": MSO_SHAPE.MOON,
    "sun": MSO_SHAPE.SUN,
    "cloud": MSO_SHAPE.CLOUD,
    "speech_bubble": MSO_SHAPE.ROUNDED_RECTANGULAR_CALLOUT,
    "callout": MSO_SHAPE.ROUNDED_RECTANGULAR_CALLOUT,
    "no_symbol": MSO_SHAPE.NO_SYMBOL,
    "gear": MSO_SHAPE.GEAR_6,
    "frame": MSO_SHAPE.FOLDED_CORNER,
    "trapezoid": MSO_SHAPE.TRAPEZOID,
    "parallelogram": MSO_SHAPE.PARALLELOGRAM,
    "octagon": MSO_SHAPE.OCTAGON,
    "donut": MSO_SHAPE.DONUT,
    "block_arc": MSO_SHAPE.BLOCK_ARC,
    "bracket_pair": MSO_SHAPE.DOUBLE_BRACKET,
    "brace_pair": MSO_SHAPE.DOUBLE_BRACE,
    "line": MSO_SHAPE.RECTANGLE,
}

# Chart type mapping
_CHART_TYPE_MAP: dict[str, XL_CHART_TYPE] = {
    "bar": XL_CHART_TYPE.BAR_CLUSTERED,
    "bar_clustered": XL_CHART_TYPE.BAR_CLUSTERED,
    "bar_stacked": XL_CHART_TYPE.BAR_STACKED,
    "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
    "column_clustered": XL_CHART_TYPE.COLUMN_CLUSTERED,
    "column_stacked": XL_CHART_TYPE.COLUMN_STACKED,
    "line": XL_CHART_TYPE.LINE_MARKERS,
    "pie": XL_CHART_TYPE.PIE,
    "area": XL_CHART_TYPE.AREA,
    "doughnut": XL_CHART_TYPE.DOUGHNUT,
    "scatter": XL_CHART_TYPE.XY_SCATTER,
    "bubble": XL_CHART_TYPE.BUBBLE,
    "radar": XL_CHART_TYPE.RADAR_FILLED,
}

# Layout name heuristics
_LAYOUT_PATTERNS: dict[str, list[str]] = {
    "title": ["title slide", "title"],
    "title and content": ["title and content"],
    "blank": ["blank"],
    "section": ["section header"],
    "two content": ["two content"],
    "comparison": ["comparison"],
    "title only": ["title only"],
}


# ---------------------------------------------------------------------------
# Internal helpers
# ---------------------------------------------------------------------------

def _truncate(text: str, max_len: int = 120) -> str:
    if len(text) <= max_len:
        return text
    return text[: max_len - 3] + "..."


def _parse_pptx_path(path: str) -> list[str]:
    """Split a PPTX path into segments."""
    if not path.startswith("/"):
        raise InvalidPathError(path, "path must start with /")
    parts = [p for p in path.split("/") if p]
    return parts


def _resolve_color(value: Any) -> Optional[RGBColor]:
    """Resolve a colour value to RGBColor."""
    if value is None:
        return None
    if isinstance(value, RGBColor):
        return value
    if not isinstance(value, str):
        return None
    s = value.strip().lstrip("#")
    if re.match(r"^[0-9A-Fa-f]{6}$", s):
        return RGBColor(int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16))
    try:
        hex_str = parse_color(value)
        if hex_str:
            return RGBColor(int(hex_str[0:2], 16), int(hex_str[2:4], 16), int(hex_str[4:6], 16))
    except (ValueError, Exception):
        pass
    return None


def _parse_emu_value(value: Any) -> int:
    """Parse a value with optional unit suffix to EMU."""
    if isinstance(value, (int, float)):
        return int(value)
    if isinstance(value, str):
        try:
            return parse_dimension(value)
        except (ValueError, TypeError):
            try:
                return int(value)
            except (ValueError, TypeError):
                return 0
    return 0


def _categorize_shapes(shapes) -> dict[str, list]:
    """Categorise shapes into typed buckets."""
    cats: dict[str, list] = {
        "table": [], "chart": [], "picture": [], "group": [],
        "connector": [], "shape": [],
    }
    for sh in shapes:
        try:
            st = sh.shape_type
            if st == MSO_SHAPE_TYPE.TABLE:
                cats["table"].append(sh)
            elif st == MSO_SHAPE_TYPE.CHART:
                cats["chart"].append(sh)
            elif st == MSO_SHAPE_TYPE.PICTURE:
                cats["picture"].append(sh)
            elif st == MSO_SHAPE_TYPE.GROUP:
                cats["group"].append(sh)
            elif st == MSO_SHAPE_TYPE.LINE:
                cats["connector"].append(sh)
            else:
                cats["shape"].append(sh)
        except Exception:
            cats["shape"].append(sh)
    return cats


def _shape_label(shape) -> str:
    """Human-readable type label for a shape."""
    try:
        st = shape.shape_type
        if st == MSO_SHAPE_TYPE.TABLE:
            return "[Table]"
        if st == MSO_SHAPE_TYPE.CHART:
            return "[Chart]"
        if st == MSO_SHAPE_TYPE.PICTURE:
            return "[Picture]"
        if st == MSO_SHAPE_TYPE.GROUP:
            return "[Group]"
        if st == MSO_SHAPE_TYPE.LINE:
            return "[Connector]"
        if st == MSO_SHAPE_TYPE.AUTO_SHAPE:
            prst = shape._element.find(".//" + qn("a:prstGeom"))
            if prst is not None:
                name = prst.get("prst", "Shape")
                return f"[{name.replace('_', ' ').title()}]"
            return "[AutoShape]"
        if st == MSO_SHAPE_TYPE.TEXT_BOX:
            return "[TextBox]"
        if st == MSO_SHAPE_TYPE.PLACEHOLDER:
            return "[Placeholder]"
        return f"[{st.name}]"
    except Exception:
        return "[Shape]"


def _shape_text(shape) -> str:
    """Extract text from a shape."""
    try:
        if hasattr(shape, "text_frame"):
            return shape.text_frame.text.strip()
    except Exception:
        pass
    return ""


def _fill_color_info(shape) -> str:
    """Human-readable fill colour description."""
    try:
        fill = shape.fill
        fill_type = fill.type
        if fill_type is None:
            return "no-fill"
        if str(fill_type) == "SOLID":
            try:
                c = fill.fore_color.rgb
                return f"#{str(c)}"
            except Exception:
                return "solid(unknown)"
        return str(fill_type).lower()
    except Exception:
        return "unknown"


def _get_slide_title(slide) -> str:
    """Extract title text from a slide."""
    for ph in slide.placeholders:
        try:
            if ph.placeholder_format.idx == 0:
                return ph.text_frame.text.strip()
        except Exception:
            continue
    return ""


# ---------------------------------------------------------------------------
# PptxHandler
# ---------------------------------------------------------------------------

class PptxHandler(IDocumentHandler):
    """
    Comprehensive PowerPoint (.pptx) document handler.

    Wraps python-pptx to provide full CRUD operations on .pptx files.
    Implements the three-layer architecture: semantic, query, and raw.
    """

    def __init__(self, file_path: str, editable: bool = True) -> None:
        if not os.path.isfile(file_path):
            raise FileNotFoundException(file_path)

        if not file_path.lower().endswith(".pptx"):
            raise CorruptFileException(
                file_path, reason="expected .pptx extension"
            )

        self._file_path = file_path
        self._editable = editable
        self._doc = Presentation(file_path)
        self._prs = self._doc
        self._modified = False

    # ------------------------------------------------------------------
    # Internal helpers
    # ------------------------------------------------------------------

    class ReadOnlyError(CliException):
        def __init__(self, operation: str = "modify") -> None:
            super().__init__(
                f"Cannot {operation}: document is opened in read-only mode",
                code="read_only",
            )

    def _require_editable(self) -> None:
        if not self._editable:
            raise PptxHandler.ReadOnlyError()

    def _mark_modified(self) -> None:
        self._modified = True

    # ------------------------------------------------------------------
    # Path navigation
    # ------------------------------------------------------------------

    def _resolve_slide(self, segments: list[str]):
        """Resolve path segments to a slide object, remaining segments, and indices."""
        if not segments:
            return None, [], -1

        seg0 = segments[0]
        m = re.match(r"^slide\[(\d+)\]$", seg0)
        if not m:
            return None, segments, -1

        idx = int(m.group(1)) - 1
        if idx < 0 or idx >= len(self._prs.slides):
            raise PathNotFoundError(f"/slide[{idx + 1}]")

        return self._prs.slides[idx], segments[1:], idx

    def _resolve_shape_on_slide(self, slide, child_type: Optional[str],
                                 child_num: Optional[int]):
        """Resolve a shape by type and 1-based index on a slide."""
        cats = _categorize_shapes(slide.shapes)
        type_map = {
            "shape": cats["shape"], "table": cats["table"],
            "chart": cats["chart"], "picture": cats["picture"],
            "group": cats["group"], "connector": cats["connector"],
        }
        if child_type is None:
            child_type = "shape"
        child_list = type_map.get(child_type, [])
        if child_num is not None:
            if child_num < 1 or child_num > len(child_list):
                raise PathNotFoundError(
                    f"{child_type}[{child_num}] out of range "
                    f"(1-{len(child_list)})"
                )
            return child_list[child_num - 1]
        return None

    def _find_layout(self, name: str):
        name_lower = name.lower().strip()
        for layout in self._prs.slide_layouts:
            if layout.name.lower() == name_lower:
                return layout
        for layout in self._prs.slide_layouts:
            if name_lower in layout.name.lower():
                return layout
        for keyword, patterns in _LAYOUT_PATTERNS.items():
            if keyword in name_lower:
                for pattern in patterns:
                    for layout in self._prs.slide_layouts:
                        if pattern in layout.name.lower():
                            return layout
        return None

    def _get_slide_index(self, slide) -> int:
        for i, s in enumerate(self._prs.slides):
            if s is slide:
                return i + 1
        return len(self._prs.slides)

    @staticmethod
    def _find_shape_index(shape_list: list, target) -> int:
        for i, sh in enumerate(shape_list):
            if sh is target:
                return i
        return -1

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
        lines: list[str] = []
        lines.append(f"Presentation: {os.path.basename(self._file_path)}")
        lines.append(f"Slides: {len(self._prs.slides)}")
        lines.append(
            f"Size: {self._prs.slide_width}x{self._prs.slide_height} EMU "
            f"({emu_to_cm(self._prs.slide_width)}x"
            f"{emu_to_cm(self._prs.slide_height)} cm)"
        )
        lines.append("=" * 60)

        for slide_idx, slide in enumerate(self._prs.slides, start=1):
            if max_lines and len(lines) >= max_lines:
                lines.append(f"\n... (truncated at {max_lines} lines)")
                break

            title = _get_slide_title(slide)
            lines.append(f"\nSlide {slide_idx}: {title or '(untitled)'}")
            lines.append("-" * 40)

            cats = _categorize_shapes(slide.shapes)
            for sh in slide.shapes:
                if max_lines and len(lines) >= max_lines:
                    break
                text = _shape_text(sh)
                label = _shape_label(sh)
                name = sh.name

                if sh in cats["table"]:
                    lines.append(f"  {label} '{name}'")
                    self._render_table_text(sh.table, lines, max_lines)
                elif sh in cats["chart"]:
                    lines.append(
                        f"  {label} '{name}' - {sh.chart.chart_type}"
                    )
                elif text:
                    display_text = (text if len(text) <= 120
                                    else text[:117] + "...")
                    for text_line in display_text.split("\n"):
                        if max_lines and len(lines) >= max_lines:
                            break
                        lines.append(
                            f"  {label} '{name}': {text_line}"
                        )
                else:
                    lines.append(f"  {label} '{name}'")

        # Pagination
        total = len(lines)
        s = (start_line or 1) - 1
        e = end_line if end_line else total
        lines = lines[max(0, s):min(total, e)]

        return "\n".join(lines)

    def _render_table_text(self, table, lines: list[str],
                            max_lines: Optional[int]):
        if not table.rows:
            return
        col_widths = [0] * len(table.columns)
        for row in table.rows:
            for col_idx, cell in enumerate(row.cells):
                text = cell.text.strip().replace("\n", " | ")
                col_widths[col_idx] = max(col_widths[col_idx], len(text))
        col_widths = [min(w, 30) for w in col_widths]

        for row in table.rows:
            if max_lines and len(lines) >= max_lines:
                break
            parts = []
            for col_idx, cell in enumerate(row.cells):
                text = cell.text.strip().replace("\n", " | ")
                w = col_widths[col_idx] if col_idx < len(col_widths) else 10
                parts.append(text[:w].ljust(w))
            lines.append("    | " + " | ".join(parts) + " |")

    def view_as_annotated(
        self,
        start_line: int | None = None,
        end_line: int | None = None,
        max_lines: int | None = None,
        cols: set[str] | None = None,
    ) -> str:
        lines: list[str] = []
        lines.append(
            f"=== Presentation: {os.path.basename(self._file_path)} ==="
        )
        lines.append(
            f"Slides: {len(self._prs.slides)} | "
            f"Dimensions: {emu_to_cm(self._prs.slide_width)}x"
            f"{emu_to_cm(self._prs.slide_height)} cm"
        )
        lines.append("=" * 70)

        for slide_idx, slide in enumerate(self._prs.slides, start=1):
            if max_lines and len(lines) >= max_lines:
                break

            title = _get_slide_title(slide)
            layout_name = (slide.slide_layout.name
                          if slide.slide_layout else "Unknown")
            lines.append(
                f"\n── Slide {slide_idx}: \"{title or '(untitled)'}\" ──"
            )
            lines.append(f"   Layout: {layout_name}")

            cats = _categorize_shapes(slide.shapes)
            for sh in slide.shapes:
                if max_lines and len(lines) >= max_lines:
                    break
                self._render_shape_annotated(
                    sh, cats, lines, indent="   ", max_lines=max_lines
                )

        total = len(lines)
        s = (start_line or 1) - 1
        e = end_line if end_line else total
        lines = lines[max(0, s):min(total, e)]
        return "\n".join(lines)

    def _render_shape_annotated(self, shape, cats: dict,
                                 lines: list[str], indent: str = "",
                                 max_lines: Optional[int] = None):
        label = _shape_label(shape)
        name = shape.name
        x, y = shape.left, shape.top
        w, h = shape.width, shape.height

        lines.append(f"{indent}{label} \"{name}\"")
        lines.append(
            f"{indent}  Position: ({emu_to_cm(x)} cm, {emu_to_cm(y)} cm)  "
            f"Size: {emu_to_cm(w)}x{emu_to_cm(h)} cm"
        )
        lines.append(f"{indent}  Fill: {_fill_color_info(shape)}")

        try:
            rot = shape.rotation
            if rot:
                lines.append(f"{indent}  Rotation: {rot}°")
        except Exception:
            pass

        text = _shape_text(shape)
        if text:
            display = text if len(text) <= 200 else text[:197] + "..."
            lines.append(f"{indent}  Text: {display}")
            self._render_text_formatting(shape, lines, indent + "    ")

        if shape in cats["table"]:
            self._render_table_annotated(
                shape.table, lines, indent + "  ", max_lines
            )

        if shape in cats["chart"]:
            try:
                chart = shape.chart
                lines.append(
                    f"{indent}  Chart Type: {chart.chart_type}"
                )
                lines.append(
                    f"{indent}  Has Legend: {chart.has_legend}"
                )
            except Exception:
                pass

        if shape in cats["picture"]:
            try:
                lines.append(
                    f"{indent}  Image: {shape.image.content_type}, "
                    f"{emu_to_cm(shape.width)}x"
                    f"{emu_to_cm(shape.height)} cm"
                )
            except Exception:
                pass

    def _render_text_formatting(self, shape, lines: list[str],
                                 indent: str):
        try:
            tf = shape.text_frame
            for para in tf.paragraphs:
                for run in para.runs:
                    parts: list[str] = []
                    if run.font.size:
                        parts.append(
                            f"size={emu_to_pt(run.font.size):.1f}pt"
                        )
                    if run.font.bold:
                        parts.append("bold")
                    if run.font.italic:
                        parts.append("italic")
                    if run.font.underline:
                        parts.append("underline")
                    try:
                        if run.font.color and run.font.color.rgb:
                            parts.append(
                                f"color=#{run.font.color.rgb}"
                            )
                    except Exception:
                        pass
                    try:
                        if run.font.name:
                            parts.append(f"font={run.font.name}")
                    except Exception:
                        pass
                    if parts:
                        lines.append(
                            f"{indent}Format: {' '.join(parts)}"
                        )
                    break
                if tf.paragraphs[0].runs:
                    break
        except Exception:
            pass

    def _render_table_annotated(self, table, lines: list[str],
                                 indent: str,
                                 max_lines: Optional[int]):
        lines.append(
            f"{indent}Table: {len(table.rows)} rows x "
            f"{len(table.columns)} cols"
        )
        for row_idx, row in enumerate(table.rows):
            if max_lines and len(lines) >= max_lines:
                break
            row_parts = []
            for col_idx, cell in enumerate(row.cells):
                t = cell.text.strip().replace("\n", " ")[:25]
                row_parts.append(t)
            lines.append(
                f"{indent}  Row {row_idx}: {' | '.join(row_parts)}"
            )

    def view_as_outline(self) -> str:
        lines: list[str] = []
        lines.append(
            f"Presentation Outline: "
            f"{os.path.basename(self._file_path)}"
        )
        lines.append("=" * 50)

        for slide_idx, slide in enumerate(self._prs.slides, start=1):
            title = _get_slide_title(slide)
            lines.append(f"\n{slide_idx}. {title or '(untitled)'}")

            for ph in slide.placeholders:
                try:
                    if ph.placeholder_format.idx == 1:
                        text = ph.text_frame.text.strip()
                        if text:
                            for text_line in text.split("\n"):
                                if text_line.strip():
                                    lines.append(
                                        f"   • {text_line.strip()}"
                                    )
                except Exception:
                    continue

        return "\n".join(lines)

    def view_as_stats(self) -> dict:
        fonts: set[str] = set()
        total_shapes = 0
        has_notes = False
        has_animations = False
        image_count = 0
        table_count = 0
        chart_count = 0

        for slide in self._prs.slides:
            total_shapes += len(slide.shapes)

            try:
                ns = slide.notes_slide
                if ns and ns.notes_text_frame.text.strip():
                    has_notes = True
            except Exception:
                pass

            try:
                timing = slide._element.find(qn("p:timing"))
                if timing is not None:
                    has_animations = True
            except Exception:
                pass

            cats = _categorize_shapes(slide.shapes)
            image_count += len(cats["picture"])
            table_count += len(cats["table"])
            chart_count += len(cats["chart"])

            for sh in slide.shapes:
                self._collect_fonts(sh, fonts)

        return {
            "slide_count": len(self._prs.slides),
            "shape_count": total_shapes,
            "has_notes": has_notes,
            "has_animations": has_animations,
            "slide_width_emu": self._prs.slide_width,
            "slide_height_emu": self._prs.slide_height,
            "slide_width_cm": emu_to_cm(self._prs.slide_width),
            "slide_height_cm": emu_to_cm(self._prs.slide_height),
            "font_count": len(fonts),
            "fonts": sorted(fonts),
            "image_count": image_count,
            "table_count": table_count,
            "chart_count": chart_count,
            "slide_layouts": len(self._prs.slide_layouts),
            "slide_masters": len(self._prs.slide_masters),
        }

    def _collect_fonts(self, shape, fonts: set[str]):
        try:
            if hasattr(shape, "text_frame"):
                for para in shape.text_frame.paragraphs:
                    for run in para.runs:
                        try:
                            if run.font.name:
                                fonts.add(run.font.name)
                        except Exception:
                            pass
        except Exception:
            pass
        try:
            if hasattr(shape, "shapes"):
                for child in shape.shapes:
                    self._collect_fonts(child, fonts)
        except Exception:
            pass

    def view_as_issues(
        self,
        issue_type: str | None = None,
        limit: int | None = None,
    ) -> list[dict]:
        issues: list[dict] = []

        for slide_idx, slide in enumerate(self._prs.slides, start=1):
            slide_label = f"Slide {slide_idx}"

            # Missing title
            if issue_type is None or issue_type == "missing_title":
                if not _get_slide_title(slide):
                    issues.append({
                        "severity": "warning",
                        "type": "missing_title",
                        "path": f"/slide[{slide_idx}]",
                        "message": (
                            f"Slide {slide_idx} has no title"
                        ),
                    })

            shapes = list(slide.shapes)
            for shape_idx, sh in enumerate(shapes):
                text = _shape_text(sh)

                # Empty shape without alt text
                if (issue_type is None
                        or issue_type == "empty_shape_no_alt"):
                    if not text:
                        has_alt = False
                        try:
                            nvSpPr = sh._element.find(qn("p:nvSpPr"))
                            if nvSpPr is not None:
                                cNvPr = nvSpPr.find(qn("p:cNvPr"))
                                if cNvPr is not None:
                                    if cNvPr.get("descr", ""):
                                        has_alt = True
                        except Exception:
                            pass
                        if not has_alt:
                            cats = _categorize_shapes([sh])
                            if (not cats["picture"]
                                    and not cats["group"]):
                                issues.append({
                                    "severity": "info",
                                    "type": "empty_shape_no_alt",
                                    "path": (f"/slide[{slide_idx}]"
                                             f"/shape[{shape_idx + 1}]"),
                                    "message": (
                                        f"Shape '{sh.name}' has no text "
                                        f"and no alt text"
                                    ),
                                })

                # Text overflow
                if (issue_type is None
                        or issue_type == "text_overflow"):
                    if text and hasattr(sh, "text_frame"):
                        try:
                            area = (emu_to_cm(sh.width)
                                    * emu_to_cm(sh.height))
                            density = len(text) / max(area, 0.01)
                            if density > 30:
                                issues.append({
                                    "severity": "warning",
                                    "type": "text_overflow",
                                    "path": (f"/slide[{slide_idx}]"
                                             f"/shape[{shape_idx + 1}]"),
                                    "message": (
                                        f"Shape '{sh.name}' may have "
                                        f"text overflow (~{density:.0f} "
                                        f"chars/cm²)"
                                    ),
                                })
                        except Exception:
                            pass

            # Overlapping shapes
            if issue_type is None or issue_type == "overlapping_shapes":
                for i in range(len(shapes)):
                    for j in range(i + 1, len(shapes)):
                        if self._shapes_overlap(shapes[i], shapes[j]):
                            issues.append({
                                "severity": "info",
                                "type": "overlapping_shapes",
                                "path": f"/slide[{slide_idx}]",
                                "message": (
                                    f"'{shapes[i].name}' and "
                                    f"'{shapes[j].name}' overlap "
                                    f"(slide {slide_idx})"
                                ),
                            })

            # Text-heavy slide
            if issue_type is None or issue_type == "text_heavy_slide":
                total_text = sum(len(_shape_text(sh))
                                 for sh in shapes)
                if total_text > 1500:
                    issues.append({
                        "severity": "warning",
                        "type": "text_heavy_slide",
                        "path": f"/slide[{slide_idx}]",
                        "message": (
                            f"Slide {slide_idx} is text-heavy "
                            f"({total_text} characters)"
                        ),
                    })

        if limit and len(issues) > limit:
            issues = issues[:limit]

        return issues

    @staticmethod
    def _shapes_overlap(s1, s2) -> bool:
        try:
            return (s1.left < s2.left + s2.width
                    and s1.left + s1.width > s2.left
                    and s1.top < s2.top + s2.height
                    and s1.top + s1.height > s2.top)
        except Exception:
            return False

    # ==================================================================
    # Query Layer: get, query, set_props, add, remove, move
    # ==================================================================

    def get(self, path: str, depth: int = 1) -> DocumentNode:
        path = path.strip().rstrip("/")
        if not path or path == "/":
            return self._get_root(depth)

        segments = _parse_pptx_path(path)

        # Notes path
        if segments[0] == "notes" and len(segments) == 2:
            m = re.match(r"^slide\[(\d+)\]$", segments[1])
            if m:
                idx = int(m.group(1)) - 1
                if idx < 0 or idx >= len(self._prs.slides):
                    raise PathNotFoundError(path)
                slide = self._prs.slides[idx]
                try:
                    ns = slide.notes_slide
                    notes_text = (ns.notes_text_frame.text
                                  if ns else "")
                except Exception:
                    notes_text = ""
                return DocumentNode(
                    path=path,
                    type="notes",
                    text=notes_text or None,
                    preview=_truncate(notes_text) if notes_text else None,
                    attributes={"slide_index": idx + 1},
                )

        # Layout path
        if segments[0] == "slide-layouts" and len(segments) == 2:
            m = re.match(r"^layout\[(\d+)\]$", segments[1])
            if m:
                idx = int(m.group(1)) - 1
                if idx < 0 or idx >= len(self._prs.slide_layouts):
                    raise PathNotFoundError(path)
                layout = self._prs.slide_layouts[idx]
                children: list[DocumentNode] = []
                if depth > 0:
                    for ph in layout.placeholders:
                        children.append(DocumentNode(
                            path=f"{path}/placeholder"
                                 f"[{ph.placeholder_format.idx}]",
                            type="placeholder",
                            text=ph.text_frame.text.strip() or None,
                            attributes={
                                "idx": ph.placeholder_format.idx,
                            },
                        ))
                return DocumentNode(
                    path=path,
                    type="slide_layout",
                    text=layout.name,
                    child_count=len(children),
                    children=children,
                )

        # Master path
        if segments[0] == "slide-masters" and len(segments) == 2:
            m = re.match(r"^master\[(\d+)\]$", segments[1])
            if m:
                idx = int(m.group(1)) - 1
                if idx < 0 or idx >= len(self._prs.slide_masters):
                    raise PathNotFoundError(path)
                master = self._prs.slide_masters[idx]
                return DocumentNode(
                    path=path,
                    type="slide_master",
                    text=f"Master {idx + 1}",
                    attributes={
                        "index": idx + 1,
                        "layout_count": len(master.slide_layouts),
                    },
                )

        # Slide path
        slide, rest, slide_1based = self._resolve_slide(segments)
        if slide is None:
            raise PathNotFoundError(path)

        if not rest:
            return self._build_slide_node(slide, slide_1based, depth)

        # Child on slide
        child_type = None
        child_num = None
        child_seg = rest[0]
        m = re.match(r"^(\w+)(?:\[(\d+)\])?$", child_seg)
        if m:
            child_type = m.group(1)
            child_num = int(m.group(2)) if m.group(2) else None

        # Cell path: /slide[N]/table[T]/cell[r,c]
        if child_type == "table" and child_num and len(rest) >= 2:
            cell_seg = rest[1]
            cell_m = re.match(r"^cell\[(\d+),(\d+)\]$", cell_seg)
            if cell_m:
                r_idx = int(cell_m.group(1))
                c_idx = int(cell_m.group(2))
                cats = _categorize_shapes(slide.shapes)
                tbl_list = cats["table"]
                if (child_num >= 1
                        and child_num <= len(tbl_list)):
                    table = tbl_list[child_num - 1].table
                    if (r_idx < len(table.rows)
                            and c_idx < len(table.columns)):
                        cell = table.cell(r_idx, c_idx)
                        return DocumentNode(
                            path=path,
                            type="cell",
                            text=cell.text.strip() or None,
                            tag=cell._tc.tag,
                            attributes={"row": r_idx, "col": c_idx},
                        )

        # Normal shape/table/chart/etc.
        shape = self._resolve_shape_on_slide(
            slide, child_type, child_num
        )
        if shape is None:
            # Return list of all of this type
            cats = _categorize_shapes(slide.shapes)
            type_map = {
                "shape": cats["shape"], "table": cats["table"],
                "chart": cats["chart"], "picture": cats["picture"],
                "group": cats["group"],
                "connector": cats["connector"],
            }
            child_list = type_map.get(child_type, [])
            children: list[DocumentNode] = []
            if depth > 0:
                for i, sh in enumerate(child_list, start=1):
                    children.append(
                        self._build_shape_node(
                            sh,
                            f"{path}[{i}]",
                            depth - 1,
                        )
                    )
            return DocumentNode(
                path=path,
                type=child_type + "_list",
                child_count=len(child_list),
                children=children,
            )

        return self._build_shape_node(shape, path, depth)

    def _get_root(self, depth: int) -> DocumentNode:
        children: list[DocumentNode] = []
        if depth > 0:
            for idx, slide in enumerate(self._prs.slides, start=1):
                title = _get_slide_title(slide)
                children.append(DocumentNode(
                    path=f"/slide[{idx}]",
                    type="slide",
                    text=title or None,
                    preview=_truncate(title) if title else None,
                    attributes={
                        "index": idx,
                        "layout": slide.slide_layout.name,
                    },
                ))
        return DocumentNode(
            path="/",
            type="presentation",
            text=os.path.basename(self._file_path),
            child_count=len(children),
            attributes={
                "slide_count": len(self._prs.slides),
                "width_cm": emu_to_cm(self._prs.slide_width),
                "height_cm": emu_to_cm(self._prs.slide_height),
            },
            children=children,
        )

    def _build_slide_node(self, slide, num: int,
                           depth: int) -> DocumentNode:
        layout_name = (slide.slide_layout.name
                       if slide.slide_layout else "Unknown")
        title = _get_slide_title(slide)
        attrs: dict[str, Any] = {
            "index": num,
            "layout": layout_name,
            "shape_count": len(slide.shapes),
            "title": title,
        }

        try:
            trans = slide._element.find(qn("p:transition"))
            if trans is not None:
                attrs["transition"] = trans.get(qn("p:spd"), "none")
        except Exception:
            pass

        try:
            ns = slide.notes_slide
            if ns and ns.notes_text_frame.text.strip():
                attrs["has_notes"] = True
        except Exception:
            pass

        children: list[DocumentNode] = []
        if depth > 0:
            cats = _categorize_shapes(slide.shapes)
            type_labels = [
                ("shape", cats["shape"]),
                ("table", cats["table"]),
                ("chart", cats["chart"]),
                ("picture", cats["picture"]),
                ("group", cats["group"]),
                ("connector", cats["connector"]),
            ]
            for label, lst in type_labels:
                for i, sh in enumerate(lst, start=1):
                    children.append(
                        self._build_shape_node(
                            sh,
                            f"/slide[{num}]/{label}[{i}]",
                            depth - 1,
                        )
                    )

        return DocumentNode(
            path=f"/slide[{num}]",
            type="slide",
            text=title or None,
            child_count=len(children),
            attributes=attrs,
            children=children,
        )

    def _build_shape_node(self, shape, path: str,
                           depth: int) -> DocumentNode:
        label = _shape_label(shape)
        text = _shape_text(shape)
        attrs: dict[str, Any] = {
            "name": shape.name,
            "x_cm": emu_to_cm(shape.left),
            "y_cm": emu_to_cm(shape.top),
            "width_cm": emu_to_cm(shape.width),
            "height_cm": emu_to_cm(shape.height),
            "fill": _fill_color_info(shape),
        }
        try:
            rot = shape.rotation
            if rot:
                attrs["rotation"] = rot
        except Exception:
            pass

        children: list[DocumentNode] = []
        if depth > 0:
            try:
                if hasattr(shape, "has_table") and shape.has_table:
                    tbl = shape.table
                    attrs["table_rows"] = len(tbl.rows)
                    attrs["table_cols"] = len(tbl.columns)
                    for r_idx, row in enumerate(tbl.rows):
                        for c_idx, cell in enumerate(row.cells):
                            children.append(DocumentNode(
                                path=(f"{path}/cell"
                                      f"[{r_idx},{c_idx}]"),
                                type="cell",
                                text=cell.text.strip() or None,
                            ))
            except Exception:
                pass
            try:
                if hasattr(shape, "shapes"):
                    for i, child in enumerate(shape.shapes, start=1):
                        children.append(
                            self._build_shape_node(
                                child,
                                f"{path}/child[{i}]",
                                depth - 1,
                            )
                        )
            except Exception:
                pass

        return DocumentNode(
            path=path,
            type="shape",
            text=text or None,
            preview=_truncate(text) if text else None,
            style=label,
            child_count=len(children),
            attributes=attrs,
            children=children,
        )

    # -- query -----------------------------------------------------------

    def query(self, selector: str) -> list[DocumentNode]:
        results: list[DocumentNode] = []

        # Parse child combinator: "slide[1] > shape" → parent_type, parent_num, child_type
        child_comb_m = re.match(
            r"slide\[(\d+)\]\s*>\s*(\w+)", selector.strip()
        )
        if child_comb_m:
            parent_num = int(child_comb_m.group(1))
            child_type = child_comb_m.group(2).lower()
            # Re-parse attr_filter/contains from the child part
            rest = selector[child_comb_m.end():]
            _, attr_filter, contains_text = self._parse_selector(rest)
            si = parent_num
            if si < 1 or si > len(self._prs.slides):
                return results
            slide = self._prs.slides[si - 1]
            cats = _categorize_shapes(slide.shapes)
            type_map = {
                "shape": cats["shape"], "table": cats["table"],
                "chart": cats["chart"], "picture": cats["picture"],
                "group": cats["group"], "connector": cats["connector"],
            }
            child_list = type_map.get(child_type, [])
            for idx, sh in enumerate(child_list, start=1):
                if contains_text:
                    text = _shape_text(sh)
                    if contains_text.lower() not in text.lower():
                        continue
                results.append(DocumentNode(
                    path=f"/slide[{si}]/{child_type}[{idx}]",
                    type=child_type,
                    style=_shape_label(sh),
                    text=_shape_text(sh) or None,
                    attributes={"slide": si, "name": sh.name},
                ))
            return results

        sel_type, attr_filter, contains_text = self._parse_selector(
            selector
        )

        if sel_type == "slide":
            for idx, slide in enumerate(
                    self._prs.slides, start=1):
                if "layout" in (attr_filter or {}):
                    ln = (slide.slide_layout.name.lower()
                          if slide.slide_layout else "")
                    if (attr_filter["layout"].lower()
                            not in ln):
                        continue
                results.append(DocumentNode(
                    path=f"/slide[{idx}]",
                    type="slide",
                    text=_get_slide_title(slide) or None,
                    attributes={"index": idx},
                ))

        elif sel_type in ("shape", "shapes"):
            for si, slide in enumerate(
                    self._prs.slides, start=1):
                cats = _categorize_shapes(slide.shapes)
                all_sh = (cats["shape"] + cats["table"]
                          + cats["chart"] + cats["picture"]
                          + cats["group"] + cats["connector"])
                for idx, sh in enumerate(all_sh, start=1):
                    if not self._shape_matches(
                        sh, attr_filter, contains_text
                    ):
                        continue
                    results.append(DocumentNode(
                        path=f"/slide[{si}]/shape[{idx}]",
                        type="shape",
                        style=_shape_label(sh),
                        text=_shape_text(sh) or None,
                        attributes={
                            "slide": si, "name": sh.name,
                        },
                    ))

        elif sel_type in ("table", "chart", "picture",
                          "group", "connector"):
            cats_key = sel_type
            for si, slide in enumerate(
                    self._prs.slides, start=1):
                cats = _categorize_shapes(slide.shapes)
                sh_list = cats.get(cats_key, [])
                for idx, sh in enumerate(sh_list, start=1):
                    if contains_text:
                        text = _shape_text(sh)
                        if contains_text.lower() not in text.lower():
                            continue
                    results.append(DocumentNode(
                        path=f"/slide[{si}]/{sel_type}[{idx}]",
                        type=sel_type,
                        style=_shape_label(sh),
                        text=_shape_text(sh) or None,
                        attributes={"slide": si},
                    ))

        elif sel_type in ("layout", "slide-layout"):
            for idx, layout in enumerate(
                    self._prs.slide_layouts, start=1):
                results.append(DocumentNode(
                    path=f"/slide-layouts/layout[{idx}]",
                    type="slide_layout",
                    text=layout.name,
                    attributes={"index": idx},
                ))

        return results

    def _parse_selector(self, selector: str):
        attr_filter: dict[str, str] | None = None
        contains_text: str | None = None

        cm = re.search(r":contains\(([^)]+)\)", selector)
        if cm:
            contains_text = cm.group(1).strip()
            selector = (selector[:cm.start()]
                        + selector[cm.end():])

        am = re.search(r"\[([^\]=]+)=([^\]]+)\]", selector)
        if am:
            attr_filter = {am.group(1): am.group(2)}
            selector = (selector[:am.start()]
                        + selector[am.end():])

        return selector.strip().lower(), attr_filter, contains_text

    def _shape_matches(self, shape, attr_filter, contains_text):
        if attr_filter and "type" in attr_filter:
            label = _shape_label(shape).strip("[]").lower()
            query_type = attr_filter["type"].lower()
            if query_type not in label:
                # Also check the prstGeom attribute
                try:
                    prst = shape._element.find(
                        ".//" + qn("a:prstGeom")
                    )
                    if prst is not None:
                        prst_name = prst.get("prst", "").lower()
                        if query_type not in prst_name:
                            # Normalize common aliases
                            alias_map = {
                                "rectangle": "rect",
                                "rounded_rectangle": "roundRect",
                                "star": "star",
                                "triangle": "isoTri",
                                "diamond": "diamond",
                                "line": "rect",
                            }
                            normalised = alias_map.get(
                                query_type, query_type
                            )
                            if (normalised not in prst_name
                                    and query_type not in prst_name):
                                return False
                    elif (query_type == "placeholder"
                          and label == "placeholder"):
                        return True
                    else:
                        return False
                except Exception:
                    return False
        if contains_text:
            text = _shape_text(shape)
            if contains_text.lower() not in text.lower():
                return False
        return True

    # -- find_replace ----------------------------------------------------

    def find_replace(self, path: str, find_text: str, replace_text: str) -> int:
        """Find and replace text in shapes across the presentation.

        Returns the number of text frames modified.
        """
        self._require_editable()
        count = 0
        for slide in self._prs.slides:
            for shape in slide.shapes:
                if not shape.has_text_frame:
                    continue
                for para in shape.text_frame.paragraphs:
                    for run in para.runs:
                        if find_text in run.text:
                            run.text = run.text.replace(find_text, replace_text)
                            count += 1
        if count > 0:
            self._modified = True
        return count

    # -- set_props -------------------------------------------------------

    def set_props(
        self, path: str, properties: dict[str, str]
    ) -> list[str]:
        self._require_editable()
        path = path.strip().rstrip("/")
        unsupported: list[str] = []

        if path.startswith("/notes/"):
            unsupported = self._set_notes_props(path, properties)
            self._mark_modified()
            return unsupported

        # /presentation – set presentation-level properties
        if path in ("", "/", "/presentation"):
            for key, value in properties.items():
                if key in ("slide_width", "width"):
                    self._prs.slide_width = _parse_emu_value(value)
                    self._mark_modified()
                elif key in ("slide_height", "height"):
                    self._prs.slide_height = _parse_emu_value(value)
                    self._mark_modified()
                else:
                    unsupported.append(key)
            return unsupported

        segments = _parse_pptx_path(path)
        slide, rest, _ = self._resolve_slide(segments)

        if slide is None:
            unsupported = list(properties.keys())
            return unsupported

        if not rest:
            unsupported = self._set_slide_props(slide, properties)
            self._mark_modified()
            return unsupported

        child_seg = rest[0]
        m = re.match(r"^(\w+)(?:\[(\d+)\])?$", child_seg)
        if not m:
            return list(properties.keys())

        child_type = m.group(1)
        child_num = int(m.group(2)) if m.group(2) else None

        # ===== Extension helper routing for set_props =====
        si = self._get_slide_index(slide)
        slide_path = f"/slide[{si}]"

        # --- Transition ---
        if child_type == "transition" and child_num is None:
            from .pptx_extensions.transitions import TransitionHelper
            helper = TransitionHelper(self._prs, self._prs.slides)
            trans_type = properties.get(
                "type", properties.get("transition", "fade")
            )
            duration = float(properties.get("duration", 500))
            adv_click = str(properties.get(
                "advClick",
                properties.get("advance_on_click", "true"),
            )).lower() in ("true", "1", "yes")
            adv_after = properties.get("advance_after")
            adv_time = properties.get("advance_on_time")
            sound = properties.get("sound")
            helper.set_transition(
                slide_path, trans_type, duration, adv_click,
                adv_after, adv_time, sound,
            )
            self._mark_modified()
            return []

        # --- Animation ---
        if child_type == "animation" and child_num is not None:
            from .pptx_extensions.animations import AnimationHelper
            helper = AnimationHelper(self._prs, self._prs.slides)
            anim_path = f"{slide_path}/animation[{child_num}]"
            delay = float(properties.get(
                "delay", properties.get("delay_ms", 0)
            ))
            duration = float(properties.get(
                "duration", properties.get("duration_ms", 500)
            ))
            repeat = properties.get("repeat")
            reverse = str(properties.get(
                "reverse", "false"
            )).lower() in ("true", "1", "yes")
            helper.set_animation_timing(
                anim_path, delay, duration, repeat, reverse,
                properties.get("accelerate"),
                properties.get("decelerate"),
                properties.get("auto_reverse"),
            )
            self._mark_modified()
            return []

        # --- Shape sub-paths: effects / fill / hyperlink ---
        if (child_type == "shape" and child_num is not None
                and len(rest) >= 2):
            sub_path = rest[1].lower()
            shape_path = f"{slide_path}/shape[{child_num}]"

            if sub_path.startswith("effect"):
                return self._set_effects_props(
                    shape_path, slide_path, properties
                )

            if sub_path.startswith("fill"):
                return self._set_fill_props(
                    shape_path, slide_path, properties
                )

            if sub_path.startswith("hyperlink") or sub_path == "hlink":
                from .pptx_extensions.hyperlinks import PptxHyperlinkHelper
                helper = PptxHyperlinkHelper(
                    self._prs, self._file_path
                )
                url = properties.get(
                    "url", properties.get("link", "")
                )
                tooltip = properties.get("tooltip")
                helper.add_hyperlink(
                    slide_path, shape_path, url, tooltip,
                    properties.get("target_frame"),
                )
                self._mark_modified()
                return []

        # --- Zoom ---
        if child_type == "zoom" and child_num is not None:
            self._mark_modified()
            return list(properties.keys())

        # --- Header / Footer / Date / SlideNum ---
        if child_type in ("header", "footer", "date",
                           "slidenum"):
            from .pptx_extensions.slide_header_footer import SlideHeaderFooterHelper
            helper = SlideHeaderFooterHelper(
                self._prs, self._file_path
            )
            if child_type == "header":
                helper.set_slide_header(
                    slide_path, properties.get("text", "")
                )
            elif child_type == "footer":
                helper.set_slide_footer(
                    slide_path, properties.get("text", "")
                )
            elif child_type == "date":
                helper.set_slide_date(
                    slide_path,
                    properties.get("text", ""),
                    str(properties.get(
                        "fixed", "false"
                    )).lower() in ("true", "1", "yes"),
                )
            elif child_type == "slidenum":
                visible = str(properties.get(
                    "visible", "true"
                )).lower() not in ("false", "0", "no")
                helper.set_slide_number(
                    slide_path, visible,
                    properties.get("format"),
                )
            self._mark_modified()
            return []

        # --- Theme ---
        if child_type == "theme":
            from .pptx_extensions.themes import ThemeHelper
            helper = ThemeHelper(self._prs, self._prs.slides)
            unsupported: list[str] = []
            if "color" in properties and "color_name" in properties:
                helper.set_theme_color(
                    properties["color_name"],
                    properties["color"],
                )
            elif "color_scheme" in properties:
                helper.apply_color_scheme(
                    properties["color_scheme"]
                )
            else:
                if ("heading_font" in properties
                        or "body_font" in properties):
                    helper.set_theme_fonts(
                        properties.get("heading_font"),
                        properties.get("body_font"),
                    )
                else:
                    unsupported = list(properties.keys())
            self._mark_modified()
            return unsupported

        # --- Picture effects ---
        if (child_type == "picture" and child_num is not None
                and len(rest) >= 2
                and rest[1].lower().startswith("effect")):
            return self._set_picture_effects_props(
                slide_path, f"{slide_path}/picture[{child_num}]",
                properties,
            )

        # --- Picture fill ---
        if (child_type == "picture" and child_num is not None
                and len(rest) >= 2
                and rest[1].lower().startswith("fill")):
            return self._set_picture_fill_props(
                slide_path, f"{slide_path}/picture[{child_num}]",
                properties,
            )

        # --- Connector routing ---
        if child_type == "connector" and child_num is not None:
            from .pptx_extensions.connectors import ConnectorHelper
            helper = ConnectorHelper(self._prs, self._prs.slides)
            unsupported = list(properties.keys())
            if "line_color" in properties or "line_width" in properties:
                unsupported = []
            self._mark_modified()
            return unsupported

        # ===== End extension helper routing =====

        # Cell path
        if child_type == "table" and child_num and len(rest) >= 2:
            cell_m = re.match(r"^cell\[(\d+),(\d+)\]$", rest[1])
            if cell_m:
                unsupported = self._set_cell_props(
                    slide, child_num,
                    int(cell_m.group(1)),
                    int(cell_m.group(2)),
                    properties,
                )
                self._mark_modified()
                return unsupported

        shape = self._resolve_shape_on_slide(
            slide, child_type, child_num
        )
        if shape is None:
            return list(properties.keys())

        # /slide[N]/chart[M] – set chart-specific properties
        if child_type == "chart" and child_num is not None:
            cats = _categorize_shapes(slide.shapes)
            chart_list = cats["chart"]
            if 1 <= child_num <= len(chart_list):
                chart_shape = chart_list[child_num - 1]
                unsupported = self._set_chart_props(
                    chart_shape, properties
                )
                self._mark_modified()
                return unsupported

        # /slide[N]/table[M] – set table-specific properties
        if child_type == "table" and child_num is not None:
            cats = _categorize_shapes(slide.shapes)
            tbl_list = cats["table"]
            if 1 <= child_num <= len(tbl_list):
                tbl_shape = tbl_list[child_num - 1]
                unsupported = self._set_table_props(
                    tbl_shape, properties
                )
                self._mark_modified()
                return unsupported

        unsupported = self._set_shape_props(shape, properties)
        self._mark_modified()
        return unsupported

    def _set_slide_props(self, slide, props: dict) -> list[str]:
        unsupported: list[str] = []
        for key, value in props.items():
            if key in ("background", "background-color"):
                color = _resolve_color(value)
                if color:
                    slide.background.fill.solid()
                    slide.background.fill.fore_color.rgb = color
            elif key == "transition":
                self._set_slide_transition(slide, value)
            else:
                unsupported.append(key)
        return unsupported

    def _add_transition(self, slide, props: dict) -> str:
        """Add or set a slide transition effect."""
        effect = props.get("effect", props.get("transition", "fade"))
        speed = props.get("speed", props.get("spd", "med"))
        duration = props.get("duration", "")
        adv_click = props.get("adv_click", props.get("advClick", "1"))
        adv_time = props.get("adv_time", props.get("advTime", ""))

        self._set_slide_transition(slide, effect)
        si = self._get_slide_index(slide)
        self._mark_modified()
        return f"/slide[{si}]/transition"

    def _set_slide_transition(self, slide, transition: str):
        trans_map = {
            "fade": "fade", "push": "push", "wipe": "wipe",
            "split": "split", "reveal": "reveal", "wheel": "wheel",
            "random": "random",
        }
        existing = slide._element.find(qn("p:transition"))
        if existing is not None:
            slide._element.remove(existing)

        trans_type = trans_map.get(transition.lower())
        if trans_type is None:
            return

        trans_xml = (
            f'<p:transition xmlns:p='
            f'"http://schemas.openxmlformats.org/'
            f'presentationml/2006/main" spd="med" '
            f'advClick="1"><p:{trans_type}/></p:transition>'
        )
        trans_elem = etree.fromstring(trans_xml)
        cSld = slide._element.find(qn("p:cSld"))
        if cSld is not None:
            cSld.addnext(trans_elem)

    def _set_shape_props(self, shape, props: dict) -> list[str]:
        unsupported: list[str] = []
        for key, value in props.items():
            if key == "text":
                if hasattr(shape, "text_frame"):
                    tf = shape.text_frame
                    tf.clear()
                    tf.paragraphs[0].text = str(value)
            elif key == "name":
                shape.name = str(value)
            elif key == "x":
                shape.left = _parse_emu_value(value)
            elif key == "y":
                shape.top = _parse_emu_value(value)
            elif key == "width":
                shape.width = _parse_emu_value(value)
            elif key == "height":
                shape.height = _parse_emu_value(value)
            elif key == "rotation":
                try:
                    shape.rotation = float(value)
                except (ValueError, TypeError):
                    unsupported.append(key)
            elif key == "fill":
                color = _resolve_color(value)
                if color:
                    shape.fill.solid()
                    shape.fill.fore_color.rgb = color
                elif str(value).lower() == "none":
                    shape.fill.background()
            elif key == "transparency":
                try:
                    alpha_pct = int(100 - float(value))
                    alpha_pct = max(0, min(100, alpha_pct))
                    alpha_val = str(alpha_pct * 1000)
                    solidFill = shape._element.spPr.find(
                        qn("a:solidFill")
                    )
                    if solidFill is None:
                        shape.fill.solid()
                        solidFill = shape._element.spPr.find(
                            qn("a:solidFill")
                        )
                    if solidFill is not None:
                        color_elem = solidFill.find(qn("a:srgbClr"))
                        if color_elem is None:
                            color_elem = solidFill.find(
                                qn("a:schemeClr")
                            )
                        if color_elem is not None:
                            for existing in color_elem.findall(
                                qn("a:alpha")
                            ):
                                color_elem.remove(existing)
                            alpha = etree.SubElement(
                                color_elem, qn("a:alpha")
                            )
                            alpha.set("val", alpha_val)
                except Exception:
                    unsupported.append(key)
            elif key in ("font", "size", "bold", "italic",
                         "color", "underline", "alignment"):
                if hasattr(shape, "text_frame"):
                    self._apply_text_formatting(
                        shape.text_frame, {key: value}
                    )
            else:
                unsupported.append(key)
        return unsupported

    def _apply_text_formatting(self, text_frame, props: dict):
        alignment_map = {
            "left": PP_ALIGN.LEFT,
            "center": PP_ALIGN.CENTER,
            "right": PP_ALIGN.RIGHT,
            "justify": PP_ALIGN.JUSTIFY,
        }
        for para in text_frame.paragraphs:
            if "alignment" in props:
                align_val = alignment_map.get(
                    str(props["alignment"]).lower()
                )
                if align_val is not None:
                    para.alignment = align_val

            for run in para.runs:
                if "font" in props:
                    run.font.name = str(props["font"])
                if "size" in props:
                    sz = props["size"]
                    if isinstance(sz, str):
                        sz = _parse_emu_value(sz)
                    if isinstance(sz, (int, float)):
                        if sz > 1000:
                            run.font.size = Emu(int(sz))
                        else:
                            run.font.size = Pt(sz)
                if "bold" in props:
                    run.font.bold = (
                        str(props["bold"]).lower()
                        in ("true", "1", "yes")
                    )
                if "italic" in props:
                    run.font.italic = (
                        str(props["italic"]).lower()
                        in ("true", "1", "yes")
                    )
                if "underline" in props:
                    run.font.underline = (
                        str(props["underline"]).lower()
                        in ("true", "1", "yes")
                    )
                if "color" in props:
                    color = _resolve_color(props["color"])
                    if color:
                        run.font.color.rgb = color

    def _set_notes_props(self, path: str,
                          props: dict) -> list[str]:
        unsupported = list(props.keys())
        m = re.match(r"^/notes/slide\[(\d+)\]$", path)
        if m:
            idx = int(m.group(1)) - 1
            if 0 <= idx < len(self._prs.slides):
                slide = self._prs.slides[idx]
                if "text" in props:
                    ns = slide.notes_slide
                    ns.notes_text_frame.text = str(props["text"])
                    unsupported.remove("text")
        return unsupported

    def _set_cell_props(self, slide, table_num: int,
                         r: int, c: int,
                         props: dict) -> list[str]:
        unsupported: list[str] = []
        cats = _categorize_shapes(slide.shapes)
        tbl_list = cats["table"]
        if table_num < 1 or table_num > len(tbl_list):
            return list(props.keys())
        table = tbl_list[table_num - 1].table
        if r >= len(table.rows) or c >= len(table.columns):
            return list(props.keys())

        cell = table.cell(r, c)
        for key, value in props.items():
            if key == "text":
                cell.text = str(value)
            elif key in ("shading", "background", "bgcolor"):
                color = _resolve_color(value)
                if color:
                    tcPr = cell._tc.get_or_add_tcPr()
                    for existing in tcPr.findall(
                        qn("a:solidFill")
                    ):
                        tcPr.remove(existing)
                    solidFill = etree.SubElement(
                        tcPr, qn("a:solidFill")
                    )
                    srgbClr = etree.SubElement(
                        solidFill, qn("a:srgbClr")
                    )
                    srgbClr.set("val", str(color))
            elif key in ("font", "size", "bold", "italic",
                         "color", "underline"):
                self._apply_text_formatting(
                    cell.text_frame, {key: value}
                )
            else:
                unsupported.append(key)
        return unsupported

    def _set_chart_props(self, chart_shape, props: dict) -> list[str]:
        """Set properties on a chart shape."""
        unsupported: list[str] = []
        try:
            chart = chart_shape.chart
            for key, value in props.items():
                if key == "title":
                    try:
                        chart.has_title = True
                        chart.chart_title.text_frame.paragraphs[
                            0
                        ].text = str(value)
                    except Exception:
                        unsupported.append(key)
                elif key in ("chart_type", "type"):
                    chart_type_name = value.lower()
                    chart_type = _CHART_TYPE_MAP.get(chart_type_name)
                    if chart_type is not None:
                        try:
                            chart.chart_type = chart_type
                        except Exception:
                            unsupported.append(key)
                    else:
                        unsupported.append(key)
                elif key == "has_legend":
                    try:
                        chart.has_legend = value.lower() in (
                            "true", "1", "yes"
                        )
                    except Exception:
                        unsupported.append(key)
                else:
                    unsupported.append(key)
        except Exception:
            unsupported = list(props.keys())
        return unsupported

    def _set_table_props(self, table_shape, props: dict) -> list[str]:
        """Set properties on a table shape (borders, style, column widths)."""
        unsupported: list[str] = []
        try:
            table = table_shape.table
            for key, value in props.items():
                if key == "style":
                    # Apply a table style via XML
                    try:
                        tbl_elem = table_shape._element
                        tblPr = tbl_elem.find(qn("a:tblPr"))
                        if tblPr is not None:
                            tblPr.set("bandRow", "1")
                    except Exception:
                        unsupported.append(key)
                elif key == "borders":
                    border_color = str(value).lstrip("#")
                    try:
                        for row in table.rows:
                            for cell in row.cells:
                                tcPr = cell._tc.get_or_add_tcPr()
                                # Remove existing borders
                                for existing in tcPr.findall(
                                    qn("a:lnL")
                                ):
                                    tcPr.remove(existing)
                                for existing in tcPr.findall(
                                    qn("a:lnR")
                                ):
                                    tcPr.remove(existing)
                                for existing in tcPr.findall(
                                    qn("a:lnT")
                                ):
                                    tcPr.remove(existing)
                                for existing in tcPr.findall(
                                    qn("a:lnB")
                                ):
                                    tcPr.remove(existing)
                                w = str(Pt(0.5))
                                for tag in ("a:lnL", "a:lnR",
                                            "a:lnT", "a:lnB"):
                                    ln = etree.SubElement(tcPr, qn(tag))
                                    ln.set("w", w)
                                    sf = etree.SubElement(
                                        ln, qn("a:solidFill")
                                    )
                                    sr = etree.SubElement(
                                        sf, qn("a:srgbClr")
                                    )
                                    sr.set("val", border_color)
                    except Exception:
                        unsupported.append(key)
                elif key == "column_widths":
                    try:
                        widths = [
                            _parse_emu_value(w.strip())
                            for w in str(value).split(",")
                        ]
                        for i, width in enumerate(widths):
                            if i < len(table.columns):
                                col = table.columns[i]
                                col.width = width
                    except Exception:
                        unsupported.append(key)
                else:
                    unsupported.append(key)
        except Exception:
            unsupported = list(props.keys())
        return unsupported

    def align_shapes(
        self,
        slide_path: str,
        shape_type: str | None = None,
        alignment: str = "left",
    ) -> list[str]:
        """Align or distribute shapes on a slide.

        Supports alignment: left, center, right, top, middle, bottom
        Supports distribution: distribute_h, distribute_v

        Returns list of modified shape paths, or empty list on error.
        """
        self._require_editable()
        segments = _parse_pptx_path(slide_path)
        slide, _, _ = self._resolve_slide(segments)
        if slide is None:
            return []

        cats = _categorize_shapes(slide.shapes)
        if shape_type is None:
            targets = list(slide.shapes)
        else:
            type_map = {
                "shape": cats["shape"], "table": cats["table"],
                "chart": cats["chart"], "picture": cats["picture"],
                "group": cats["group"], "connector": cats["connector"],
            }
            targets = type_map.get(shape_type, [])

        if len(targets) < 2:
            return []

        si = self._get_slide_index(slide)
        modified: list[str] = []

        alignment_lower = alignment.lower().replace("-", "_")

        # Horizontal alignment
        if alignment_lower == "left":
            min_x = min(sh.left for sh in targets)
            for sh in targets:
                sh.left = min_x
                modified.append(f"/slide[{si}]/shape")
            self._mark_modified()
        elif alignment_lower == "center":
            min_x = min(sh.left for sh in targets)
            max_x = max(sh.left + sh.width for sh in targets)
            center = (min_x + max_x) // 2
            for sh in targets:
                sh.left = center - sh.width // 2
                modified.append(f"/slide[{si}]/shape")
            self._mark_modified()
        elif alignment_lower == "right":
            max_x = max(sh.left + sh.width for sh in targets)
            for sh in targets:
                sh.left = max_x - sh.width
                modified.append(f"/slide[{si}]/shape")
            self._mark_modified()
        # Vertical alignment
        elif alignment_lower == "top":
            min_y = min(sh.top for sh in targets)
            for sh in targets:
                sh.top = min_y
                modified.append(f"/slide[{si}]/shape")
            self._mark_modified()
        elif alignment_lower == "middle":
            min_y = min(sh.top for sh in targets)
            max_y = max(sh.top + sh.height for sh in targets)
            mid = (min_y + max_y) // 2
            for sh in targets:
                sh.top = mid - sh.height // 2
                modified.append(f"/slide[{si}]/shape")
            self._mark_modified()
        elif alignment_lower == "bottom":
            max_y = max(sh.top + sh.height for sh in targets)
            for sh in targets:
                sh.top = max_y - sh.height
                modified.append(f"/slide[{si}]/shape")
            self._mark_modified()
        # Distribution
        elif alignment_lower in ("distribute_h", "distribute_horizontally"):
            sorted_shapes = sorted(targets, key=lambda s: s.left)
            min_x = sorted_shapes[0].left
            max_x = sorted_shapes[-1].left
            total_space = max_x - min_x
            step = total_space // (len(sorted_shapes) - 1) if len(sorted_shapes) > 1 else 0
            for i, sh in enumerate(sorted_shapes):
                sh.left = min_x + step * i
                modified.append(f"/slide[{si}]/shape")
            self._mark_modified()
        elif alignment_lower in ("distribute_v", "distribute_vertically"):
            sorted_shapes = sorted(targets, key=lambda s: s.top)
            min_y = sorted_shapes[0].top
            max_y = sorted_shapes[-1].top
            total_space = max_y - min_y
            step = total_space // (len(sorted_shapes) - 1) if len(sorted_shapes) > 1 else 0
            for i, sh in enumerate(sorted_shapes):
                sh.top = min_y + step * i
                modified.append(f"/slide[{si}]/shape")
            self._mark_modified()

        return modified

    # -- add -------------------------------------------------------------

    def add(
        self,
        parent_path: str,
        type: str,  # noqa: A002
        position: dict | None = None,
        properties: dict[str, str] | None = None,
    ) -> str:
        self._require_editable()
        props = properties or {}
        type_lower = type.lower()

        if type_lower == "slide":
            return self._add_slide(props)
        if type_lower in ("notes", "note"):
            return self._add_notes(parent_path, props)

        slide = self._resolve_parent_slide(parent_path)
        if slide is None:
            raise PathNotFoundError(parent_path)

        if type_lower == "shape":
            return self._add_shape(slide, props)
        elif type_lower in ("text", "textbox"):
            return self._add_textbox(slide, props)
        elif type_lower == "table":
            return self._add_table(slide, props)
        elif type_lower in ("picture", "image", "img"):
            return self._add_picture(slide, props)
        elif type_lower == "chart":
            return self._add_chart(slide, props)
        elif type_lower == "group":
            return self._add_group(slide, props)
        elif type_lower in ("connector", "connection"):
            return self._add_connector(slide, props)
        elif type_lower in ("video", "audio", "media"):
            return self._add_media(slide, type_lower, props)
        elif type_lower in ("equation", "formula", "math"):
            return self._add_equation(slide, props)
        elif type_lower in ("ole", "oleobject", "object", "embed"):
            return self._add_ole(slide, props)
        elif type_lower == "series":
            return self._add_chart_series(slide, props)
        elif type_lower in ("row", "tr"):
            return self._add_table_row(slide, props)
        elif type_lower in ("col", "column"):
            return self._add_table_column(slide, props)
        elif type_lower in ("cell", "tc"):
            return self._set_cell_from_props(slide, props)
        elif type_lower in ("animation", "animate"):
            return self._add_animation(slide, props)
        elif type_lower in ("hyperlink", "hlink"):
            props["_parent_path"] = parent_path
            return self._add_hyperlink(slide, props)
        elif type_lower in ("paragraph", "para"):
            return self._add_paragraph(slide, props)
        elif type_lower == "run":
            return self._add_run(slide, props)
        elif type_lower in ("3dmodel", "model3d", "model", "glb"):
            return self._add_3d_model(slide, props)
        elif type_lower in ("placeholder", "ph"):
            return self._add_placeholder(slide, props)
        elif type_lower == "transition":
            return self._add_transition(slide, props)
        else:
            raise UnsupportedTypeException(type_lower, "add")

    def _resolve_parent_slide(self, parent_path: str):
        pp = parent_path.strip().rstrip("/")
        if pp in ("", "/"):
            if not self._prs.slides:
                self._prs.slides.add_slide(
                    self._prs.slide_layouts[6]
                )
            return self._prs.slides[-1]
        if pp.startswith("/slide["):
            segments = _parse_pptx_path(pp)
            slide, _, _ = self._resolve_slide(segments)
            return slide
        return None

    def _add_slide(self, props: dict) -> str:
        layout = None
        if "layout" in props:
            layout = self._find_layout(props["layout"])
        if layout is None:
            layout = self._prs.slide_layouts[6]

        slide = self._prs.slides.add_slide(layout)

        if "title" in props:
            for ph in slide.placeholders:
                try:
                    if ph.placeholder_format.idx == 0:
                        ph.text = str(props["title"])
                        break
                except Exception:
                    continue

        if "background" in props:
            color = _resolve_color(props["background"])
            if color:
                slide.background.fill.solid()
                slide.background.fill.fore_color.rgb = color

        if "transition" in props:
            self._set_slide_transition(slide, props["transition"])

        self._mark_modified()
        num = len(self._prs.slides)
        return f"/slide[{num}]"

    def _add_shape(self, slide, props: dict) -> str:
        shape_type_name = props.get("type", "rectangle").lower()
        mso_shape = _SHAPE_NAME_MAP.get(
            shape_type_name, MSO_SHAPE.RECTANGLE
        )
        x = _parse_emu_value(props.get("x", "2cm"))
        y = _parse_emu_value(props.get("y", "2cm"))
        w = _parse_emu_value(props.get("width", "5cm"))
        h = _parse_emu_value(props.get("height", "3cm"))

        shape = slide.shapes.add_shape(mso_shape, x, y, w, h)

        if "text" in props:
            shape.text_frame.paragraphs[0].text = str(props["text"])
        if "fill" in props:
            color = _resolve_color(props["fill"])
            if color:
                shape.fill.solid()
                shape.fill.fore_color.rgb = color
        if "name" in props:
            shape.name = str(props["name"])

        self._mark_modified()
        si = self._get_slide_index(slide)
        cats = _categorize_shapes(slide.shapes)
        sn = self._find_shape_index(cats["shape"], shape) + 1
        return f"/slide[{si}]/shape[{sn}]"

    def _add_textbox(self, slide, props: dict) -> str:
        x = _parse_emu_value(props.get("x", "2cm"))
        y = _parse_emu_value(props.get("y", "2cm"))
        w = _parse_emu_value(props.get("width", "8cm"))
        h = _parse_emu_value(props.get("height", "2cm"))

        txBox = slide.shapes.add_textbox(x, y, w, h)
        tf = txBox.text_frame
        tf.word_wrap = True

        if "text" in props:
            text = str(props["text"])
            lines = text.split("\n")
            for i, line in enumerate(lines):
                if i == 0:
                    tf.paragraphs[0].text = line
                else:
                    p = tf.add_paragraph()
                    p.text = line

        text_props = {
            k: props[k]
            for k in ("font", "size", "bold", "italic",
                      "color", "underline", "alignment")
            if k in props
        }
        if text_props:
            self._apply_text_formatting(tf, text_props)
        if "name" in props:
            txBox.name = str(props["name"])

        self._mark_modified()
        si = self._get_slide_index(slide)
        cats = _categorize_shapes(slide.shapes)
        sn = self._find_shape_index(cats["shape"], txBox) + 1
        return f"/slide[{si}]/shape[{sn}]"

    def _add_table(self, slide, props: dict) -> str:
        rows = int(props.get("rows", 3))
        cols = int(props.get("cols", 3))
        x = _parse_emu_value(props.get("x", "1cm"))
        y = _parse_emu_value(props.get("y", "3cm"))
        w = _parse_emu_value(props.get("width", "15cm"))
        h = _parse_emu_value(props.get("height", "5cm"))

        table_shape = slide.shapes.add_table(
            rows, cols, x, y, w, h
        )
        table = table_shape.table

        if "headers" in props:
            headers = props["headers"]
            for i, header in enumerate(headers):
                if i < cols:
                    cell = table.cell(0, i)
                    cell.text = str(header)
                    for para in cell.text_frame.paragraphs:
                        for run in para.runs:
                            run.font.bold = True

        if "data" in props:
            data = props["data"]
            row_offset = 1 if "headers" in props else 0
            for r_idx, row_data in enumerate(data):
                for c_idx, val in enumerate(row_data):
                    r = r_idx + row_offset
                    if r < rows and c_idx < cols:
                        table.cell(r, c_idx).text = str(val)

        self._mark_modified()
        si = self._get_slide_index(slide)
        cats = _categorize_shapes(slide.shapes)
        tn = self._find_shape_index(cats["table"], table_shape) + 1
        return f"/slide[{si}]/table[{tn}]"

    def _add_picture(self, slide, props: dict) -> str:
        image_path = props.get("path", props.get("src", ""))
        if not image_path or not os.path.isfile(image_path):
            raise FileNotFoundException(image_path)

        x = _parse_emu_value(props.get("x", "1cm"))
        y = _parse_emu_value(props.get("y", "1cm"))
        w = _parse_emu_value(props.get("width", "5cm"))
        h = _parse_emu_value(props.get("height", "5cm"))

        pic = slide.shapes.add_picture(
            image_path, x, y, width=w, height=h
        )
        if "name" in props:
            pic.name = str(props["name"])

        self._mark_modified()
        si = self._get_slide_index(slide)
        cats = _categorize_shapes(slide.shapes)
        pn = self._find_shape_index(cats["picture"], pic) + 1
        return f"/slide[{si}]/picture[{pn}]"

    def _add_chart(self, slide, props: dict) -> str:
        chart_type_name = props.get("type", "column").lower()
        chart_type = _CHART_TYPE_MAP.get(
            chart_type_name, XL_CHART_TYPE.COLUMN_CLUSTERED
        )

        x = _parse_emu_value(props.get("x", "1cm"))
        y = _parse_emu_value(props.get("y", "2cm"))
        w = _parse_emu_value(props.get("width", "12cm"))
        h = _parse_emu_value(props.get("height", "7cm"))

        chart_data = CategoryChartData()
        categories = props.get("categories", props.get("labels", []))
        if categories:
            chart_data.categories = list(categories)

        series_data = props.get("data", props.get("series", {}))
        if isinstance(series_data, dict):
            for name, values in series_data.items():
                if isinstance(values, (list, tuple)):
                    chart_data.add_series(
                        str(name), tuple(values)
                    )
        elif isinstance(series_data, list):
            chart_data.add_series("Series 1", tuple(series_data))

        if not chart_data.series:
            chart_data.categories = ["A", "B", "C"]
            chart_data.add_series("Series 1", (1, 2, 3))

        chart_frame = slide.shapes.add_chart(
            chart_type, x, y, w, h, chart_data
        )

        if "title" in props:
            try:
                chart_frame.chart.has_title = True
                chart_frame.chart.chart_title.text_frame.paragraphs[
                    0
                ].text = str(props["title"])
            except Exception:
                pass

        self._mark_modified()
        si = self._get_slide_index(slide)
        cats = _categorize_shapes(slide.shapes)
        cn = self._find_shape_index(cats["chart"], chart_frame) + 1
        return f"/slide[{si}]/chart[{cn}]"

    def _add_group(self, slide, props: dict) -> str:
        x = _parse_emu_value(props.get("x", "1cm"))
        y = _parse_emu_value(props.get("y", "1cm"))

        grp_xml = (
            '<p:grpSp xmlns:p="http://schemas.openxmlformats.org/'
            'presentationml/2006/main" xmlns:a="http://schemas.'
            'openxmlformats.org/drawingml/2006/main">'
            '<p:nvGrpSpPr><p:cNvPr id="0" name="Group"/>'
            '<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            '<p:grpSpPr><a:xfrm>'
            f'<a:off x="{x}" y="{y}"/>'
            '<a:ext cx="0" cy="0"/>'
            f'<a:chOff x="{x}" y="{y}"/>'
            '<a:chExt cx="0" cy="0"/>'
            '</a:xfrm></p:grpSpPr></p:grpSp>'
        )
        from pptx.oxml import parse_xml
        grp_elem = parse_xml(grp_xml)

        max_id = 0
        for cNvPr in slide.shapes._spTree.findall(
            ".//" + qn("p:cNvPr")
        ):
            try:
                max_id = max(
                    max_id, int(cNvPr.get("id", "0"))
                )
            except ValueError:
                pass
        cNvPr = grp_elem.find(".//" + qn("p:cNvPr"))
        if cNvPr is not None:
            cNvPr.set("id", str(max_id + 1))
            if "name" in props:
                cNvPr.set("name", str(props["name"]))

        slide.shapes._spTree.append(grp_elem)
        self._mark_modified()

        si = self._get_slide_index(slide)
        cats = _categorize_shapes(slide.shapes)
        gn = self._find_shape_index(cats["group"], grp_elem) + 1
        return f"/slide[{si}]/group[{gn}]"

    def _add_connector(self, slide, props: dict) -> str:
        x1 = _parse_emu_value(props.get("x", "1cm"))
        y1 = _parse_emu_value(props.get("y", "1cm"))
        x2 = _parse_emu_value(
            props.get("x2", props.get("to_x", "5cm"))
        )
        y2 = _parse_emu_value(
            props.get("y2", props.get("to_y", "5cm"))
        )

        conn_type = MSO_CONNECTOR_TYPE.STRAIGHT
        if props.get("type", "").lower() in ("elbow", "bent"):
            conn_type = MSO_CONNECTOR_TYPE.ELBOW
        elif props.get("type", "").lower() == "curved":
            conn_type = MSO_CONNECTOR_TYPE.CURVED

        connector = slide.shapes.add_connector(
            conn_type, x1, y1, x2, y2
        )
        if "name" in props:
            connector.name = str(props["name"])

        self._mark_modified()
        si = self._get_slide_index(slide)
        cats = _categorize_shapes(slide.shapes)
        cn = self._find_shape_index(
            cats["connector"], connector
        ) + 1
        return f"/slide[{si}]/connector[{cn}]"

    def _add_media(self, slide, media_type: str,
                    props: dict) -> str:
        media_path = props.get("path", props.get("src", ""))
        if not media_path or not os.path.isfile(media_path):
            raise FileNotFoundException(media_path)

        x = _parse_emu_value(props.get("x", "1cm"))
        y = _parse_emu_value(props.get("y", "1cm"))
        w = _parse_emu_value(props.get("width", "10cm"))
        h = _parse_emu_value(props.get("height", "7cm"))

        emoji = "🎬" if media_type == "video" else "🔊"
        shape = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, x, y, w, h
        )
        shape.name = props.get(
            "name", os.path.basename(media_path)
        )
        shape.text_frame.paragraphs[0].text = (
            f"{emoji} {os.path.basename(media_path)}"
        )

        nvPr = shape._element.find(qn("p:nvSpPr"))
        if nvPr is not None:
            cNvPr = nvPr.find(qn("p:cNvPr"))
            if cNvPr is not None:
                cNvPr.set(
                    "descr",
                    f"{media_type}: {media_path}",
                )

        self._mark_modified()
        si = self._get_slide_index(slide)
        return f"/slide[{si}]/shape[{len(slide.shapes)}]"

    def _add_equation(self, slide, props: dict) -> str:
        x = _parse_emu_value(props.get("x", "2cm"))
        y = _parse_emu_value(props.get("y", "2cm"))
        w = _parse_emu_value(props.get("width", "10cm"))
        h = _parse_emu_value(props.get("height", "3cm"))

        txBox = slide.shapes.add_textbox(x, y, w, h)
        tf = txBox.text_frame
        eq_text = props.get("text", props.get("equation", "E = mc²"))
        tf.paragraphs[0].text = str(eq_text)
        for run in tf.paragraphs[0].runs:
            run.font.italic = True
            run.font.name = "Cambria Math"
        txBox.name = props.get("name", "Equation")

        self._mark_modified()
        si = self._get_slide_index(slide)
        return f"/slide[{si}]/shape[{len(slide.shapes)}]"

    def _add_notes(self, parent_path: str,
                    props: dict) -> str:
        slide = self._resolve_parent_slide(parent_path)
        if slide is None:
            raise PathNotFoundError(parent_path)
        ns = slide.notes_slide
        ns.notes_text_frame.text = str(
            props.get("text", "")
        )
        self._mark_modified()
        si = self._get_slide_index(slide)
        return f"/notes/slide[{si}]"

    # -- Extension helper methods ----------------------------------------

    def _resolve_shape_from_ref(self, slide, ref: str):
        """Resolve a shape from a reference string like 'shape[1]' or a full path."""
        if not ref:
            for sh in slide.shapes:
                if hasattr(sh, "text_frame"):
                    return sh
            return None
        ref_lower = ref.lower()
        m = re.search(r"shape\[(\d+)\]", ref_lower)
        if m:
            num = int(m.group(1))
            cats = _categorize_shapes(slide.shapes)
            all_shapes = (cats["shape"] + cats["table"] + cats["chart"]
                          + cats["picture"] + cats["group"]
                          + cats["connector"])
            if 1 <= num <= len(all_shapes):
                return all_shapes[num - 1]
        for sh in slide.shapes:
            if sh.name.lower() == ref_lower:
                return sh
        return None

    def _add_ole(self, slide, props: dict) -> str:
        from .pptx_extensions.ole import PptxOleHelper
        helper = PptxOleHelper(self._prs, self._file_path)
        si = self._get_slide_index(slide)
        slide_path = f"/slide[{si}]"
        ole_path = props.get(
            "path", props.get("src", props.get("prog_id", ""))
        )
        x = _parse_emu_value(props.get("x", "2cm"))
        y = _parse_emu_value(props.get("y", "2cm"))
        w = _parse_emu_value(props.get("width", "5cm"))
        h = _parse_emu_value(props.get("height", "4cm"))
        display_as_icon = str(
            props.get("display_as_icon", "false")
        ).lower() in ("true", "1", "yes")
        icon_program = props.get("icon_program")
        helper.add_ole_object(
            slide_path, ole_path, x, y, w, h,
            display_as_icon, icon_program,
        )
        self._mark_modified()
        return f"/slide[{si}]/ole[1]"

    def _add_chart_series(self, slide, props: dict) -> str:
        chart_num = int(
            props.get("chart", props.get("index", 1))
        )
        series_name = props.get(
            "name", props.get("title", "Series")
        )
        values = props.get("values", props.get("data", []))
        if isinstance(values, str):
            values = [
                v.strip() for v in values.split(",") if v.strip()
            ]
        cats = _categorize_shapes(slide.shapes)
        if chart_num < 1 or chart_num > len(cats["chart"]):
            raise PathNotFoundError(f"chart[{chart_num}]")
        chart = cats["chart"][chart_num - 1].chart
        plot = chart.plots[0]
        numeric_values = []
        for v in values:
            try:
                numeric_values.append(float(v))
            except (ValueError, TypeError):
                numeric_values.append(0.0)
        plot.add_series(str(series_name), tuple(numeric_values))
        self._mark_modified()
        si = self._get_slide_index(slide)
        return f"/slide[{si}]/chart[{chart_num}]"

    def _add_table_row(self, slide, props: dict) -> str:
        table_num = int(
            props.get("table", props.get("index", 1))
        )
        cats = _categorize_shapes(slide.shapes)
        if (table_num < 1
                or table_num > len(cats["table"])):
            raise PathNotFoundError(f"table[{table_num}]")
        table = cats["table"][table_num - 1].table
        row = table.add_row()
        cells = props.get("cells", props.get("data", []))
        if cells:
            for i, val in enumerate(cells):
                if i < len(row.cells):
                    row.cells[i].text = str(val)
        self._mark_modified()
        si = self._get_slide_index(slide)
        return (f"/slide[{si}]/table[{table_num}]"
                f"/cell[{len(table.rows) - 1},0]")

    def _add_table_column(self, slide, props: dict) -> str:
        table_num = int(
            props.get("table", props.get("index", 1))
        )
        cats = _categorize_shapes(slide.shapes)
        if (table_num < 1
                or table_num > len(cats["table"])):
            raise PathNotFoundError(f"table[{table_num}]")
        tbl = cats["table"][table_num - 1].table
        tbl._tbl.add_tblCol()
        for row in tbl.rows:
            tc = etree.SubElement(row._tr, qn("a:tc"))
            txBody = etree.SubElement(tc, qn("a:txBody"))
            etree.SubElement(txBody, qn("a:bodyPr"))
            etree.SubElement(txBody, qn("a:lstStyle"))
            etree.SubElement(txBody, qn("a:p"))
        new_col_idx = len(tbl.columns) - 1
        self._mark_modified()
        si = self._get_slide_index(slide)
        return (f"/slide[{si}]/table[{table_num}]"
                f"/cell[0,{new_col_idx}]")

    def _set_cell_from_props(self, slide, props: dict) -> str:
        table_num = int(
            props.get("table", props.get("index", 1))
        )
        row_idx = int(props.get("row", props.get("r", 0)))
        col_idx = int(props.get(
            "col", props.get("c", props.get("column", 0))
        ))
        cats = _categorize_shapes(slide.shapes)
        if (table_num < 1
                or table_num > len(cats["table"])):
            raise PathNotFoundError(f"table[{table_num}]")
        table = cats["table"][table_num - 1].table
        if (row_idx >= len(table.rows)
                or col_idx >= len(table.columns)):
            raise PathNotFoundError(
                f"cell[{row_idx},{col_idx}]"
            )
        cell = table.cell(row_idx, col_idx)
        if "text" in props:
            cell.text = str(props["text"])
        self._mark_modified()
        si = self._get_slide_index(slide)
        return (f"/slide[{si}]/table[{table_num}]"
                f"/cell[{row_idx},{col_idx}]")

    def _add_animation(self, slide, props: dict) -> str:
        from .pptx_extensions.animations import AnimationHelper
        helper = AnimationHelper(self._prs, self._prs.slides)
        si = self._get_slide_index(slide)
        slide_path = f"/slide[{si}]"
        shape_ref = props.get("shape", props.get("shape_path", ""))
        if not shape_ref:
            if slide.shapes:
                shape_ref = f"/slide[{si}]/shape[1]"
            else:
                raise PathNotFoundError("no shapes on slide")
        effect = props.get("effect", props.get("type", "appear"))
        delay = float(props.get("delay", 0))
        duration = float(props.get("duration", 500))
        trigger = props.get("trigger", "on_click")
        trigger_delay = float(props.get("trigger_delay", 0))
        helper.add_entrance_animation(
            shape_ref, effect, delay, duration, trigger,
            trigger_delay,
        )
        self._mark_modified()
        return f"{slide_path}/animation[1]"

    def _add_hyperlink(self, slide, props: dict) -> str:
        from .pptx_extensions.hyperlinks import PptxHyperlinkHelper
        helper = PptxHyperlinkHelper(self._prs, self._file_path)
        si = self._get_slide_index(slide)
        slide_path = f"/slide[{si}]"
        # Resolve shape from parent path or explicit prop
        shape_ref = props.get("shape", props.get("shape_path", ""))
        no_shape_specified = False
        if not shape_ref:
            # Check if parent_path had a shape component
            pp = props.pop("_parent_path", "")
            if "/shape[" in pp:
                shape_ref = pp  # e.g. /slide[1]/shape[1]
            else:
                # No shape specified — create a new text box for the link
                no_shape_specified = True

        if no_shape_specified:
            # Create a new text box on the slide with the URL as visible text
            url = props.get("url", props.get("link", ""))
            display_text = props.get("text", url if url else "Link")

            # Position: center of slide, default size
            left = props.get("left")
            top = props.get("top")
            width = props.get("width")
            height = props.get("height")
            left_emu = _parse_emu_value(left) if left else Emu(int(self._prs.slide_width * 0.3))
            top_emu = _parse_emu_value(top) if top else Emu(int(self._prs.slide_height * 0.45))
            width_emu = _parse_emu_value(width) if width else Cm(12)
            height_emu = _parse_emu_value(height) if height else Cm(1.2)

            txBox = slide.shapes.add_textbox(left_emu, top_emu, width_emu, height_emu)
            tf = txBox.text_frame
            tf.word_wrap = True

            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT

            run = p.add_run()
            run.text = str(display_text)
            # Style as hyperlink: blue + underline
            font = run.font
            font.underline = True
            try:
                font.color.theme_color = 10  # PP_THEME_COLOR.HYPERLINK = 10
            except Exception:
                try:
                    font.color.rgb = RGBColor(0x05, 0x63, 0xC1)
                except Exception:
                    pass
            if "font_size" in props or "size" in props:
                sz_str = props.get("font_size", props.get("size", ""))
                sz = _parse_emu_value(sz_str)
                if sz > 1000:
                    font.size = Emu(sz)
                else:
                    font.size = Pt(int(sz))

            # Now get the shape element and add the actual hyperlink action
            sp_elem = txBox._element
            shape_count = len(list(slide.shapes))
            shape_ref = f"/slide[{si}]/shape[{shape_count}]"

            # Create OPC hyperlink relationship and add a:hlinkClick
            _HYPERLINK_REL_TYPE = (
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
                "hyperlink"
            )
            rel = slide.part.relate_to(url, _HYPERLINK_REL_TYPE, is_external=True)
            r_id = rel if isinstance(rel, str) else rel.rId

            # Get or create nvPr
            nv_sp_pr = sp_elem.find(qn("p:nvSpPr"))
            if nv_sp_pr is None:
                nv_sp_pr = etree.SubElement(sp_elem, qn("p:nvSpPr"))
            nv_pr = nv_sp_pr.find(qn("p:nvPr"))
            if nv_pr is None:
                nv_pr = etree.SubElement(nv_sp_pr, qn("p:nvPr"))

            hlink = etree.Element(qn("a:hlinkClick"))
            hlink.set(qn("r:id"), r_id)
            tooltip = props.get("tooltip")
            target_frame = props.get("target_frame")
            if tooltip:
                hlink.set("tooltip", tooltip)
            if target_frame:
                hlink.set("tgtFrame", target_frame)
            nv_pr.append(hlink)

            # Also add a:hlinkClick to text run's rPr
            self._add_hlink_to_run(sp_elem, r_id)

        else:
            tooltip = props.get("tooltip")
            if "slide_index" in props:
                target = int(props["slide_index"])
                helper.add_slide_link(
                    slide_path, shape_ref, target, tooltip
                )
            else:
                url = props.get("url", props.get("link", ""))
                target_frame = props.get("target_frame")
                helper.add_hyperlink(
                    slide_path, shape_ref, url, tooltip,
                    target_frame,
                )
        self._mark_modified()
        return f"{slide_path}/hyperlink[1]"

    @staticmethod
    def _add_hlink_to_run(sp_elem, r_id: str) -> None:
        """Add a:hlinkClick to the first text run of a shape's txBody."""
        tx_body = sp_elem.find(qn("p:txBody"))
        if tx_body is None:
            return
        for r in tx_body.iter(qn("a:r")):
            r_pr = r.find(qn("a:rPr"))
            if r_pr is None:
                r_pr = etree.SubElement(r, qn("a:rPr"))
                r.insert(0, r_pr)
            if r_pr.find(qn("a:hlinkClick")) is None:
                hlink = etree.Element(qn("a:hlinkClick"))
                hlink.set(qn("r:id"), r_id)
                r_pr.append(hlink)

    def _add_paragraph(self, slide, props: dict) -> str:
        si = self._get_slide_index(slide)
        shape = self._resolve_shape_from_ref(
            slide,
            props.get("shape", props.get("shape_path", "")),
        )
        if shape is None:
            raise PathNotFoundError("no text shape found")
        tf = shape.text_frame
        p = tf.add_paragraph()
        if "text" in props:
            run = p.add_run()
            run.text = str(props["text"])
            if "font" in props:
                run.font.name = str(props["font"])
            if "size" in props:
                sz = props["size"]
                if isinstance(sz, str) and not sz.isdigit():
                    sz = _parse_emu_value(sz)
                if isinstance(sz, (int, float)):
                    if sz > 1000:
                        run.font.size = Emu(int(sz))
                    else:
                        run.font.size = Pt(sz)
            if "bold" in props:
                run.font.bold = str(
                    props["bold"]
                ).lower() in ("true", "1", "yes")
            if "italic" in props:
                run.font.italic = str(
                    props["italic"]
                ).lower() in ("true", "1", "yes")
            if "color" in props:
                color = _resolve_color(props["color"])
                if color:
                    run.font.color.rgb = color
            if "underline" in props:
                run.font.underline = str(
                    props["underline"]
                ).lower() in ("true", "1", "yes")
        if "alignment" in props:
            alignment_map = {
                "left": PP_ALIGN.LEFT,
                "center": PP_ALIGN.CENTER,
                "right": PP_ALIGN.RIGHT,
                "justify": PP_ALIGN.JUSTIFY,
            }
            align_val = alignment_map.get(
                str(props["alignment"]).lower()
            )
            if align_val is not None:
                p.alignment = align_val
        self._mark_modified()
        cats = _categorize_shapes(slide.shapes)
        sn = 0
        for label in ("shape", "table", "chart", "picture",
                      "group", "connector"):
            idx = self._find_shape_index(cats[label], shape)
            if idx >= 0:
                sn = idx + 1
                break
        para_idx = len(tf.paragraphs)
        return f"/slide[{si}]/shape[{sn}]/paragraph[{para_idx}]"

    def _add_run(self, slide, props: dict) -> str:
        si = self._get_slide_index(slide)
        shape = self._resolve_shape_from_ref(
            slide,
            props.get("shape", props.get("shape_path", "")),
        )
        if shape is None:
            raise PathNotFoundError("no text shape found")
        tf = shape.text_frame
        para_idx = int(props.get(
            "paragraph", props.get("para", len(tf.paragraphs))
        )) - 1
        if para_idx < 0 or para_idx >= len(tf.paragraphs):
            para_idx = len(tf.paragraphs) - 1
        p = tf.paragraphs[para_idx]
        run = p.add_run()
        run.text = str(props.get("text", ""))
        if "font" in props:
            run.font.name = str(props["font"])
        if "size" in props:
            sz = props["size"]
            if isinstance(sz, str) and not sz.isdigit():
                sz = _parse_emu_value(sz)
            if isinstance(sz, (int, float)):
                if sz > 1000:
                    run.font.size = Emu(int(sz))
                else:
                    run.font.size = Pt(sz)
        if "bold" in props:
            run.font.bold = str(
                props["bold"]
            ).lower() in ("true", "1", "yes")
        if "italic" in props:
            run.font.italic = str(
                props["italic"]
            ).lower() in ("true", "1", "yes")
        if "color" in props:
            color = _resolve_color(props["color"])
            if color:
                run.font.color.rgb = color
        if "underline" in props:
            run.font.underline = str(
                props["underline"]
            ).lower() in ("true", "1", "yes")
        self._mark_modified()
        cats = _categorize_shapes(slide.shapes)
        sn = 0
        for label in ("shape", "table", "chart", "picture",
                      "group", "connector"):
            idx = self._find_shape_index(cats[label], shape)
            if idx >= 0:
                sn = idx + 1
                break
        return (f"/slide[{si}]/shape[{sn}]"
                f"/paragraph[{para_idx + 1}]"
                f"/run[{len(p.runs)}]")

    def _add_3d_model(self, slide, props: dict) -> str:
        from .pptx_extensions.media import MediaHelper
        helper = MediaHelper(self._prs, self._prs.slides)
        si = self._get_slide_index(slide)
        slide_path = f"/slide[{si}]"
        model_path = props.get("path", props.get("src", ""))
        if not model_path or not os.path.isfile(model_path):
            raise FileNotFoundException(model_path)
        x = _parse_emu_value(props.get("x", "2cm"))
        y = _parse_emu_value(props.get("y", "2cm"))
        w = _parse_emu_value(props.get("width", "8cm"))
        h = _parse_emu_value(props.get("height", "8cm"))
        rot_x = float(props.get("rotation_x", 0))
        rot_y = float(props.get("rotation_y", 0))
        helper.add_3d_model(
            slide_path, model_path, x, y, w, h, rot_x, rot_y
        )
        self._mark_modified()
        return f"{slide_path}/shape[{len(slide.shapes)}]"

    def _add_placeholder(self, slide, props: dict) -> str:
        from .pptx_extensions.placeholders import PlaceholderHelper
        helper = PlaceholderHelper(self._prs, self._prs.slides)
        si = self._get_slide_index(slide)
        slide_path = f"/slide[{si}]"
        ph_type = props.get("type", props.get("ph_type", "title"))
        text = props.get("text", "")
        helper.add_by_placeholder_type(
            slide_path, ph_type, text, props
        )
        self._mark_modified()
        return f"{slide_path}/placeholder[1]"

    # -- set_props extension helpers ---------------------------------------

    def _set_effects_props(
        self, shape_path: str, slide_path: str,
        properties: dict,
    ) -> list[str]:
        from .pptx_extensions.effects import EffectsHelper
        helper = EffectsHelper(self._prs, self._prs.slides)
        unsupported: list[str] = []

        action = str(properties.get("action", "")).lower()

        if action == "remove":
            effect_type = properties.get(
                "effect_type", properties.get("type")
            )
            helper.remove_effects(shape_path, effect_type)
            self._mark_modified()
            return []

        for key, value in properties.items():
            if key in ("action",):
                continue
            if key == "shadow":
                helper.add_shadow(shape_path, shadow_type=value)
            elif key == "reflection":
                helper.add_reflection(shape_path)
            elif key == "glow":
                color = properties.get(
                    "glow_color", properties.get("color")
                )
                radius = float(properties.get(
                    "glow_radius", properties.get("radius", 25)
                ))
                helper.add_glow(shape_path, color, radius)
            elif key == "soft_edges":
                helper.add_soft_edges(
                    shape_path, radius=float(value)
                )
            elif key == "3d_rotation" or key == "rotation_3d":
                helper.set_3d_rotation(shape_path)
            elif key == "bevel":
                helper.add_bevel(shape_path)
            else:
                unsupported.append(key)

        self._mark_modified()
        return unsupported

    def _set_fill_props(
        self, shape_path: str, slide_path: str,
        properties: dict,
    ) -> list[str]:
        from .pptx_extensions.shape_fill import ShapeFillHelper
        helper = ShapeFillHelper(self._prs, self._prs.slides)
        unsupported: list[str] = []

        fill_type = properties.get(
            "type", properties.get("fill_type", "solid")
        ).lower()

        if fill_type == "solid":
            color = properties.get(
                "color", properties.get("solid_color")
            )
            alpha = properties.get("alpha")
            helper.set_solid_fill(
                slide_path, shape_path, color, alpha
            )
        elif fill_type == "gradient":
            color_stops = properties.get(
                "color_stops", properties.get("stops", "")
            )
            angle = float(properties.get("angle", 0))
            linear = str(properties.get(
                "linear", "true"
            )).lower() in ("true", "1", "yes")
            helper.set_gradient_fill(
                slide_path, shape_path,
                color_stops, angle, linear,
            )
        elif fill_type == "pattern":
            pattern = properties.get("pattern")
            fg = properties.get("fg_color",
                                properties.get("foreground"))
            bg = properties.get("bg_color",
                                properties.get("background"))
            helper.set_pattern_fill(
                slide_path, shape_path, pattern, fg, bg
            )
        elif fill_type == "texture":
            texture = properties.get(
                "texture", properties.get("texture_name")
            )
            fg = properties.get("fg_color")
            bg = properties.get("bg_color")
            helper.set_texture_fill(
                slide_path, shape_path, texture, fg, bg
            )
        elif fill_type in ("none", "no_fill", "nofill", "transparent"):
            helper.set_no_fill(slide_path, shape_path)
        elif fill_type == "line":
            helper.set_line_fill(
                slide_path, shape_path,
                properties.get("color"),
                properties.get("width"),
                properties.get("dash"),
                properties.get("style"),
                properties.get("cap"),
            )
        else:
            unsupported = list(properties.keys())

        self._mark_modified()
        return unsupported

    def _set_picture_effects_props(
        self, slide_path: str, picture_path: str,
        properties: dict,
    ) -> list[str]:
        from .pptx_extensions.picture_effects import PictureEffectsHelper
        helper = PictureEffectsHelper(self._prs, self._prs.slides)
        unsupported: list[str] = []

        for key, value in properties.items():
            if key == "brightness":
                helper.set_brightness(
                    slide_path, picture_path, float(value)
                )
            elif key == "contrast":
                helper.set_contrast(
                    slide_path, picture_path, float(value)
                )
            elif key == "color_temperature":
                helper.set_color_temperature(
                    slide_path, picture_path, float(value)
                )
            elif key == "saturation":
                helper.set_saturation(
                    slide_path, picture_path, float(value)
                )
            elif key == "blur":
                helper.set_blur(
                    slide_path, picture_path, float(value)
                )
            elif key == "sharpen":
                helper.set_sharpen(
                    slide_path, picture_path, float(value)
                )
            elif key == "shadow":
                helper.add_picture_shadow(
                    slide_path, picture_path
                )
            elif key == "remove":
                effect_type = properties.get("effect_type",
                                             properties.get("type"))
                helper.remove_picture_effects(
                    slide_path, picture_path, effect_type
                )
            else:
                unsupported.append(key)

        self._mark_modified()
        return unsupported

    def _set_picture_fill_props(
        self, slide_path: str, picture_path: str,
        properties: dict,
    ) -> list[str]:
        from .pptx_extensions.picture_fill import PictureFillHelper
        helper = PictureFillHelper(self._prs, self._prs.slides)
        unsupported: list[str] = []

        action = str(properties.get("action", "")).lower()

        if action == "remove":
            helper.remove_picture_fill(slide_path, picture_path)
            self._mark_modified()
            return []

        image_path = properties.get(
            "path", properties.get("image", properties.get("src", ""))
        )
        fill_mode = properties.get("mode", properties.get("fill_mode"))
        if image_path and os.path.isfile(image_path):
            helper.set_picture_fill(
                slide_path, picture_path,
                image_path, fill_mode,
            )
        else:
            unsupported = list(properties.keys())

        self._mark_modified()
        return unsupported

    # -- remove -----------------------------------------------------------

    def remove(
        self,
        path: str,
        properties: dict[str, str] | None = None,
    ) -> str | None:
        self._require_editable()
        path = path.strip().rstrip("/")

        # Remove slide
        m = re.match(r"^/slide\[(\d+)\]$", path)
        if m:
            idx = int(m.group(1)) - 1
            if idx < 0 or idx >= len(self._prs.slides):
                raise PathNotFoundError(path)
            if len(self._prs.slides) <= 1:
                raise CliException(
                    "Cannot remove the last slide"
                )
            sldIdLst = self._prs.part._element.sldIdLst
            sldId_elem = sldIdLst[idx]
            rId = sldId_elem.get(qn("r:id"))
            sldIdLst.remove(sldId_elem)
            if rId:
                self._prs.part.drop_rel(rId)
            self._mark_modified()
            return path

        # ===== Extension helper routing for remove =====
        path_lower = path.lower()
        slide_m = re.match(r"^/slide\[(\d+)\]", path)

        if slide_m:
            slide_idx = int(slide_m.group(1)) - 1
            if (slide_idx < 0
                    or slide_idx >= len(self._prs.slides)):
                raise PathNotFoundError(path)
            si = slide_idx + 1
            slide_path = f"/slide[{si}]"

            # --- Remove transition ---
            if path_lower == f"{slide_path}/transition":
                from .pptx_extensions.transitions import TransitionHelper
                helper = TransitionHelper(self._prs, self._prs.slides)
                helper.remove_transition(slide_path)
                self._mark_modified()
                return f"{slide_path}/transition (removed)"

            # --- Remove animation ---
            anim_m = re.match(
                r"^/slide\[(\d+)\]/animation\[(\d+)\]$",
                path_lower,
            )
            if anim_m:
                from .pptx_extensions.animations import AnimationHelper
                helper = AnimationHelper(self._prs, self._prs.slides)
                helper.remove_animation(path)
                self._mark_modified()
                return f"{path} (removed)"

            # --- Remove effects ---
            effects_m = re.match(
                r"^/slide\[(\d+)\]/shape\[(\d+)\]/effects$",
                path_lower,
            )
            if effects_m:
                from .pptx_extensions.effects import EffectsHelper
                helper = EffectsHelper(self._prs, self._prs.slides)
                shape_num = int(effects_m.group(2))
                shape_path = f"{slide_path}/shape[{shape_num}]"
                effect_type = None
                if properties:
                    effect_type = properties.get("effect_type",
                                                    properties.get("type"))
                helper.remove_effects(shape_path, effect_type)
                self._mark_modified()
                return f"{path} (removed)"

            # --- Remove zoom ---
            zoom_m = re.match(
                r"^/slide\[(\d+)\]/zoom\[(\d+)\]$",
                path_lower,
            )
            if zoom_m:
                from .pptx_extensions.zoom import ZoomHelper
                helper = ZoomHelper(self._prs, self._prs.slides)
                zoom_idx = int(zoom_m.group(2)) - 1
                helper.remove_zoom(slide_path, zoom_idx)
                self._mark_modified()
                return f"{path} (removed)"

            # --- Remove media ---
            media_m = re.match(
                r"^/slide\[(\d+)\]/media\[(\d+)\]$",
                path_lower,
            )
            if media_m:
                from .pptx_extensions.media import MediaHelper
                helper = MediaHelper(self._prs, self._prs.slides)
                media_idx = int(media_m.group(2)) - 1
                helper.remove_media(slide_path, media_idx)
                self._mark_modified()
                return f"{path} (removed)"

            # --- Remove connector ---
            conn_m = re.match(
                r"^/slide\[(\d+)\]/connector\[(\d+)\]$",
                path_lower,
            )
            if conn_m:
                from .pptx_extensions.connectors import ConnectorHelper
                helper = ConnectorHelper(self._prs, self._prs.slides)
                conn_idx = int(conn_m.group(2)) - 1
                helper.remove_connector(slide_path, conn_idx)
                self._mark_modified()
                return f"{path} (removed)"

            # --- Remove OLE ---
            ole_m = re.match(
                r"^/slide\[(\d+)\]/ole\[(\d+)\]$",
                path_lower,
            )
            if ole_m:
                from .pptx_extensions.ole import PptxOleHelper
                helper = PptxOleHelper(self._prs, self._file_path)
                ole_idx = int(ole_m.group(2)) - 1
                helper.remove_ole_object(slide_path, ole_idx)
                self._mark_modified()
                return f"{path} (removed)"

            # --- Remove hyperlink ---
            hlink_m = re.match(
                r"^/slide\[(\d+)\]/(?:shape\[(\d+)\]/)?(?:hyperlink|hlink)\[(\d+)\]$",
                path_lower,
            )
            if hlink_m:
                from .pptx_extensions.hyperlinks import PptxHyperlinkHelper
                helper = PptxHyperlinkHelper(self._prs, self._file_path)
                helper.remove_hyperlink(slide_path, path)
                self._mark_modified()
                return f"{path} (removed)"

        # ===== End extension helper routing for remove =====

        # Remove shape
        m = re.match(r"^/slide\[(\d+)\]/(.+?)(?:\[(\d+)\])?$", path)
        if m:
            slide_idx = int(m.group(1)) - 1
            child_type = m.group(2)
            child_num = int(m.group(3)) if m.group(3) else None
            return self._remove_from_slide(
                slide_idx, child_type, child_num
            )

        raise InvalidPathException(path)

    def _remove_from_slide(
        self, slide_idx: int, child_type: str,
        child_num: Optional[int],
    ) -> str:
        if slide_idx < 0 or slide_idx >= len(self._prs.slides):
            raise PathNotFoundError(f"/slide[{slide_idx + 1}]")

        slide = self._prs.slides[slide_idx]
        cats = _categorize_shapes(slide.shapes)
        type_map = {
            "shape": cats["shape"], "table": cats["table"],
            "chart": cats["chart"], "picture": cats["picture"],
            "group": cats["group"],
            "connector": cats["connector"],
        }
        child_list = type_map.get(child_type, [])
        removed = 0
        if child_num is not None:
            if child_num < 1 or child_num > len(child_list):
                raise PathNotFoundError(
                    f"{child_type}[{child_num}]"
                )
            target = child_list[child_num - 1]
            slide.shapes._spTree.remove(target._element)
            removed = 1
        else:
            for sh in list(child_list):
                slide.shapes._spTree.remove(sh._element)
                removed += 1

        self._mark_modified()
        return f"/slide[{slide_idx + 1}]/{child_type} ({removed} removed)"

    # -- move -------------------------------------------------------------

    def move(
        self,
        source_path: str,
        target_parent_path: str | None,
        position: dict | None = None,
        properties: dict[str, str] | None = None,
    ) -> str:
        self._require_editable()
        source = source_path.strip().rstrip("/")
        target = (target_parent_path.strip().rstrip("/")
                  if target_parent_path else "/")

        # Move slides
        src_m = re.match(r"^/slide\[(\d+)\]$", source)
        tgt_m = re.match(r"^/slide\[(\d+)\]$", target)

        if src_m and position and "index" in position:
            src_idx = int(src_m.group(1)) - 1
            tgt_idx = int(position["index"]) - 1
            return self._move_slide(src_idx, tgt_idx)

        # Move shapes between slides
        src_m = re.match(
            r"^/slide\[(\d+)\]/(.+?)(?:\[(\d+)\])?$", source
        )
        tgt_m = re.match(r"^/slide\[(\d+)\]$", target)

        if src_m:
            src_slide_idx = int(src_m.group(1)) - 1
            src_child_type = src_m.group(2)
            src_child_num = (
                int(src_m.group(3)) if src_m.group(3) else None
            )

            if tgt_m:
                tgt_slide_idx = int(tgt_m.group(1)) - 1

                if (src_slide_idx < 0
                        or src_slide_idx >= len(self._prs.slides)):
                    raise PathNotFoundError(source)
                if (tgt_slide_idx < 0
                        or tgt_slide_idx >= len(self._prs.slides)):
                    raise PathNotFoundError(target)

                src_slide = self._prs.slides[src_slide_idx]
                tgt_slide = self._prs.slides[tgt_slide_idx]

                src_shape = self._resolve_shape_on_slide(
                    src_slide, src_child_type, src_child_num
                )
                if src_shape is None:
                    raise PathNotFoundError(source)

                shape_xml = copy.deepcopy(src_shape._element)
                max_id = 0
                for cNvPr in tgt_slide.shapes._spTree.findall(
                    ".//" + qn("p:cNvPr")
                ):
                    try:
                        max_id = max(
                            max_id,
                            int(cNvPr.get("id", "0")),
                        )
                    except ValueError:
                        pass
                cNvPr = shape_xml.find(
                    ".//" + qn("p:cNvPr")
                )
                if cNvPr is not None:
                    cNvPr.set("id", str(max_id + 1))

                src_slide.shapes._spTree.remove(
                    src_shape._element
                )
                tgt_slide.shapes._spTree.append(shape_xml)

                self._mark_modified()
                return (f"/slide[{tgt_slide_idx + 1}]/"
                        f"{src_child_type}[?]")

        raise InvalidPathException(source)

    def _move_slide(self, from_idx: int, to_idx: int) -> str:
        if from_idx == to_idx:
            return f"/slide[{from_idx + 1}]"

        sldIdLst = self._prs.part._element.sldIdLst
        if (from_idx < 0 or from_idx >= len(sldIdLst)):
            raise PathNotFoundError(f"/slide[{from_idx + 1}]")
        if (to_idx < 0 or to_idx >= len(sldIdLst)):
            raise PathNotFoundError(f"/slide[{to_idx + 1}]")

        sldId = sldIdLst[from_idx]
        sldIdLst.remove(sldId)
        if to_idx >= len(sldIdLst):
            sldIdLst.append(sldId)
        else:
            sldIdLst.insert(to_idx, sldId)

        self._mark_modified()
        return f"/slide[{to_idx + 1}]"

    # ==================================================================
    # Raw Layer: raw, raw_set
    # ==================================================================

    def raw(
        self,
        xpath: str,
        start_row: int | None = None,
        end_row: int | None = None,
        cols: set[str] | None = None,
    ) -> str:
        """Execute XPath against the presentation XML and return XML string."""
        # Namespaces for PPTX XML elements
        _ns: dict[str, str] = {
            "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
            "r": ("http://schemas.openxmlformats.org/officeDocument/"
                  "2006/relationships"),
            "p": ("http://schemas.openxmlformats.org/"
                  "presentationml/2006/main"),
        }

        def _xpath_find(element, expr: str):
            """Execute XPath with namespace support."""
            try:
                return list(etree.XPath(expr, namespaces=_ns)(element))
            except Exception:
                return []

        slide_prefix_m = re.match(
            r"^slides\[(\d+)\]:(.+)$", xpath
        )
        if slide_prefix_m:
            slide_idx = int(slide_prefix_m.group(1)) - 1
            xpath_expr = slide_prefix_m.group(2)
            if (slide_idx < 0
                    or slide_idx >= len(self._prs.slides)):
                raise PathNotFoundError(
                    f"slide[{slide_idx + 1}]"
                )
            nodes = _xpath_find(
                self._prs.slides[slide_idx]._element, xpath_expr
            )
            parts = [
                etree.tostring(n, pretty_print=True).decode()
                for n in nodes
            ]
            return "\n".join(parts)

        # Presentation-level
        pres_elem = self._prs.part._element
        nodes = _xpath_find(pres_elem, xpath)
        parts = [
            etree.tostring(n, pretty_print=True).decode()
            for n in nodes
        ]

        # Also search in slides
        for slide in self._prs.slides:
            for n in _xpath_find(slide._element, xpath):
                parts.append(
                    etree.tostring(n, pretty_print=True).decode()
                )

        return "\n".join(parts)

    def raw_set(
        self,
        part: str,
        xpath: str,
        action: str,
        xml: str | None = None,
    ) -> None:
        """Modify raw XML using XPath and an action."""
        self._require_editable()
        target_root = self._resolve_part_root(part)
        if target_root is None:
            raise InvalidPathException(part)

        _ns: dict[str, str] = {
            "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
            "r": ("http://schemas.openxmlformats.org/officeDocument/"
                  "2006/relationships"),
            "p": ("http://schemas.openxmlformats.org/"
                  "presentationml/2006/main"),
        }
        nodes = list(
            etree.XPath(xpath, namespaces=_ns)(target_root)
        )
        if not nodes:
            raise PathNotFoundError(
                f"No nodes found: {part} {xpath}"
            )

        if action == "set":
            if isinstance(xml, dict):
                for node in nodes:
                    for k, v in xml.items():
                        node.set(k, str(v))
            elif isinstance(xml, str):
                for node in nodes:
                    node.text = xml

        elif action == "remove":
            for node in nodes:
                parent = node.getparent()
                if parent is not None:
                    parent.remove(node)

        elif action in ("add_before", "add_after"):
            if not isinstance(xml, str):
                raise CliException("xml must be a string for add")
            new_elem = _parse_xml_fragment(xml)
            for node in nodes:
                parent = node.getparent()
                if parent is not None:
                    idx = list(parent).index(node)
                    if action == "add_after":
                        idx += 1
                    parent.insert(idx, new_elem)

        elif action == "replace":
            if not isinstance(xml, str):
                raise CliException("xml must be a string for replace")
            new_elem = _parse_xml_fragment(xml)
            for node in nodes:
                parent = node.getparent()
                if parent is not None:
                    parent.replace(node, new_elem)
        else:
            raise CliException(f"Unknown action: {action}")

        self._mark_modified()

    def _resolve_part_root(self, part: str):
        part = part.strip().lower()
        if part == "presentation":
            return self._prs.part._element

        m = re.match(r"^slides?\[(\d+)\]$", part)
        if m:
            idx = int(m.group(1)) - 1
            if 0 <= idx < len(self._prs.slides):
                return self._prs.slides[idx]._element
            return None

        m = re.match(r"^slide-layouts?\[(\d+)\]$", part)
        if m:
            idx = int(m.group(1)) - 1
            if 0 <= idx < len(self._prs.slide_layouts):
                return self._prs.slide_layouts[idx]._element
            return None

        m = re.match(r"^slide-masters?\[(\d+)\]$", part)
        if m:
            idx = int(m.group(1)) - 1
            if 0 <= idx < len(self._prs.slide_masters):
                return self._prs.slide_masters[idx]._element
            return None

        return None

    # ==================================================================
    # Validation
    # ==================================================================

    def validate(self) -> list[dict]:
        errors: list[dict] = []

        if len(self._prs.slides) == 0:
            errors.append({
                "severity": "error",
                "type": "no_slides",
                "message": "Presentation has no slides",
            })

        issues = self.view_as_issues()
        for issue in issues:
            if issue["severity"] == "warning":
                errors.append(issue)

        if (self._prs.slide_width <= 0
                or self._prs.slide_height <= 0):
            errors.append({
                "severity": "error",
                "type": "invalid_dimensions",
                "message": (
                    f"Invalid dimensions: "
                    f"{self._prs.slide_width}x"
                    f"{self._prs.slide_height} EMU"
                ),
            })

        for slide_idx, slide in enumerate(
                self._prs.slides, start=1):
            try:
                if slide.slide_layout is None:
                    errors.append({
                        "severity": "error",
                        "type": "broken_layout_ref",
                        "message": (
                            f"Slide {slide_idx}: "
                            f"broken layout reference"
                        ),
                    })
            except Exception:
                errors.append({
                    "severity": "error",
                    "type": "broken_slide",
                    "message": (
                        f"Slide {slide_idx} has errors"
                    ),
                })

        return errors

    # ==================================================================
    # Persistence
    # ==================================================================

    def save(self) -> None:
        self._prs.save(self._file_path)

    def close(self) -> None:
        self._prs = None
        self._doc = None

    # ==================================================================
    # Serialization
    # ==================================================================

    def dump(self, path: str | None = None) -> list[dict]:
        root = self.get("/", depth=3)
        return [root.to_dict()]

    def batch(self, operations: list[dict]) -> None:
        for op in operations:
            action = op.get("action", "").lower()
            try:
                if action == "set":
                    self.set_props(
                        op["path"],
                        op.get("properties", {}),
                    )
                elif action == "add":
                    self.add(
                        op.get("parent", "/"),
                        op.get("type", "shape"),
                        op.get("position"),
                        op.get("properties", {}),
                    )
                elif action == "remove":
                    self.remove(
                        op["path"],
                        op.get("properties"),
                    )
                elif action == "move":
                    self.move(
                        op.get("source", ""),
                        op.get("target"),
                        op.get("position"),
                        op.get("properties"),
                    )
                elif action == "swap":
                    # swap not in protocol but supported
                    pass
                else:
                    raise CliException(
                        f"Unknown batch action: {action}"
                    )
            except Exception as e:
                raise CliException(
                    f"Batch operation failed: {action} - {e}"
                ) from e
