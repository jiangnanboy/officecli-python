"""
Schema-driven built-in help system for OfficeCLI.

Provides :class:`HelpSystem` which generates context-sensitive help
from comprehensive schema definitions for DOCX, XLSX, and PPTX formats.
The schema covers all element types, their paths, properties (with types,
defaults, and examples), commands, arguments, and common workflows.

"""

from __future__ import annotations

import textwrap
from typing import Any, Dict, List, Optional

# ===========================================================================
# Schema Data
# ===========================================================================

# ---------------------------------------------------------------------------
# DOCX Schema
# ---------------------------------------------------------------------------

_DOCX_SCHEMA: Dict[str, Any] = {
    "format": "docx",
    "display_name": "Word Document (.docx)",
    "description": "Microsoft Word documents supporting rich text, tables, "
                   "images, styles, sections, headers/footers, and more.",

    "root_path": "/",
    "path_separator": "/",

    "elements": {
        "/": {
            "name": "root",
            "display_name": "Document Root",
            "description": "The root of the Word document tree.",
            "children": ["body", "styles", "sections", "headers", "footers", "document"],
        },
        "/body": {
            "name": "body",
            "display_name": "Document Body",
            "description": "Contains all paragraphs, tables, and content of the document.",
            "children": ["p", "tbl"],
            "examples": [
                "officecli get document.docx /body",
                "officecli view document.docx text",
            ],
        },
        "/body/p[N]": {
            "name": "paragraph",
            "display_name": "Paragraph",
            "description": "A paragraph of text with optional runs of formatted text.",
            "children": ["r"],
            "properties": {
                "style": {
                    "type": "string",
                    "description": "Paragraph style name (e.g., 'Heading1', 'Normal').",
                    "default": "Normal",
                    "examples": ["Heading1", "Heading2", "Title", "Quote", "ListParagraph"],
                },
                "alignment": {
                    "type": "string",
                    "description": "Text alignment.",
                    "default": "left",
                    "allowed": ["left", "center", "right", "both", "justify"],
                    "examples": ["center", "justify"],
                },
                "text": {
                    "type": "string",
                    "description": "Set the full text of the paragraph (replaces existing).",
                    "default": None,
                    "examples": ["Hello World"],
                },
                "spacing_before": {
                    "type": "string",
                    "description": "Space before paragraph (e.g., '12pt', '0.5in').",
                    "default": "0pt",
                    "examples": ["12pt", "0.3in"],
                },
                "spacing_after": {
                    "type": "string",
                    "description": "Space after paragraph (e.g., '12pt', '0.5in').",
                    "default": "0pt",
                    "examples": ["12pt", "0.3in"],
                },
                "indent_left": {
                    "type": "string",
                    "description": "Left indentation (e.g., '0.5in').",
                    "default": "0in",
                    "examples": ["0.5in", "1cm"],
                },
                "indent_first_line": {
                    "type": "string",
                    "description": "First line indent (e.g., '0.5in').",
                    "default": "0in",
                    "examples": ["0.5in"],
                },
                "keep_together": {
                    "type": "bool",
                    "description": "Keep paragraph on one page.",
                    "default": False,
                    "examples": [True],
                },
                "page_break_before": {
                    "type": "bool",
                    "description": "Insert page break before this paragraph.",
                    "default": False,
                    "examples": [True],
                },
            },
            "examples": [
                "officecli get document.docx /body/p[1]",
                "officecli set document.docx /body/p[1] --prop style=Heading1",
                "officecli add document.docx /body --type paragraph --prop text='New paragraph'",
            ],
        },
        "/body/p[N]/r[M]": {
            "name": "run",
            "display_name": "Text Run",
            "description": "A contiguous run of text with uniform formatting.",
            "properties": {
                "text": {
                    "type": "string",
                    "description": "Text content of the run.",
                    "default": None,
                    "examples": ["bold text", "Hello World"],
                },
                "bold": {
                    "type": "bool",
                    "description": "Bold formatting.",
                    "default": False,
                    "examples": [True],
                },
                "italic": {
                    "type": "bool",
                    "description": "Italic formatting.",
                    "default": False,
                    "examples": [True],
                },
                "underline": {
                    "type": "bool",
                    "description": "Underline formatting.",
                    "default": False,
                    "examples": [True],
                },
                "strike": {
                    "type": "bool",
                    "description": "Strikethrough formatting.",
                    "default": False,
                    "examples": [True],
                },
                "font": {
                    "type": "string",
                    "description": "Font family name.",
                    "default": None,
                    "examples": ["Calibri", "Arial", "Times New Roman"],
                },
                "size": {
                    "type": "string",
                    "description": "Font size (e.g., '12pt', '24pt').",
                    "default": None,
                    "examples": ["12pt", "14pt", "18pt"],
                },
                "color": {
                    "type": "string",
                    "description": "Font color (hex without #, e.g., 'FF0000' for red).",
                    "default": None,
                    "examples": ["FF0000", "2E74B5", "000000"],
                },
                "highlight": {
                    "type": "string",
                    "description": "Text highlight color.",
                    "default": None,
                    "allowed": ["yellow", "green", "cyan", "magenta", "blue", "red",
                                 "darkYellow", "darkGreen", "darkCyan", "darkMagenta",
                                 "darkBlue", "darkRed", "darkGray", "lightGray", "white"],
                    "examples": ["yellow", "green"],
                },
                "superscript": {
                    "type": "bool",
                    "description": "Superscript text.",
                    "default": False,
                    "examples": [True],
                },
                "subscript": {
                    "type": "bool",
                    "description": "Subscript text.",
                    "default": False,
                    "examples": [True],
                },
                "small_caps": {
                    "type": "bool",
                    "description": "Small capitals.",
                    "default": False,
                    "examples": [True],
                },
                "all_caps": {
                    "type": "bool",
                    "description": "All capitals.",
                    "default": False,
                    "examples": [True],
                },
            },
            "examples": [
                "officecli set document.docx /body/p[1]/r[1] --prop bold=true --prop color=FF0000",
            ],
        },
        "/body/tbl[N]": {
            "name": "table",
            "display_name": "Table",
            "description": "A table with rows and cells.",
            "children": ["tr"],
            "properties": {
                "style": {
                    "type": "string",
                    "description": "Table style name.",
                    "default": None,
                    "examples": ["Table Grid", "Light Shading", "Medium Shading"],
                },
                "rows": {
                    "type": "int",
                    "description": "Number of rows (for creation only).",
                    "default": None,
                    "examples": [3, 5, 10],
                },
                "cols": {
                    "type": "int",
                    "description": "Number of columns (for creation only).",
                    "default": None,
                    "examples": [3, 4],
                },
                "width": {
                    "type": "string",
                    "description": "Table width.",
                    "default": "auto",
                    "examples": ["6in", "100%", "auto"],
                },
            },
            "examples": [
                "officecli get document.docx /body/tbl[1]",
                "officecli add document.docx /body --type table --prop rows=3 --prop cols=4",
            ],
        },
        "/body/tbl[N]/tr[M]/tc[K]": {
            "name": "cell",
            "display_name": "Table Cell",
            "description": "A cell within a table row.",
            "properties": {
                "text": {
                    "type": "string",
                    "description": "Cell text content.",
                    "default": None,
                    "examples": ["Cell content"],
                },
                "width": {
                    "type": "string",
                    "description": "Cell width.",
                    "default": "auto",
                    "examples": ["2in"],
                },
                "shading": {
                    "type": "string",
                    "description": "Background shading color.",
                    "default": None,
                    "examples": ["E7E6E6", "D9E2F3"],
                },
                "merge": {
                    "type": "string",
                    "description": "Merge directive (e.g., 'continue' or 'restart').",
                    "default": None,
                    "examples": ["continue", "restart"],
                },
            },
            "examples": [
                "officecli set document.docx /body/tbl[1]/tr[1]/tc[1] --prop text='Header'",
            ],
        },
        "/headers/header[N]": {
            "name": "header",
            "display_name": "Header",
            "description": "A page header section.",
            "children": ["p"],
            "examples": ["officecli get document.docx /headers/header[1]"],
        },
        "/footers/footer[N]": {
            "name": "footer",
            "display_name": "Footer",
            "description": "A page footer section.",
            "children": ["p"],
            "examples": ["officecli get document.docx /footers/footer[1]"],
        },
        "/styles": {
            "name": "styles",
            "display_name": "Styles",
            "description": "Collection of defined styles (paragraph, character, table).",
            "examples": ["officecli get document.docx /styles"],
        },
        "/sections/section[N]": {
            "name": "section",
            "display_name": "Section",
            "description": "A page section with its own headers, footers, and page setup.",
            "properties": {
                "page_width": {"type": "string", "description": "Page width.", "default": "8.5in", "examples": ["8.5in", "A4"]},
                "page_height": {"type": "string", "description": "Page height.", "default": "11in", "examples": ["11in", "A4"]},
                "orientation": {"type": "string", "description": "Page orientation.", "default": "portrait", "allowed": ["portrait", "landscape"], "examples": ["landscape"]},
                "margins": {"type": "string", "description": "Page margins.", "default": "1in", "examples": ["1in", "2cm"]},
            },
            "examples": ["officecli get document.docx /sections/section[1]"],
        },
        "/document": {
            "name": "document",
            "display_name": "Document Properties",
            "description": "Core properties: title, author, subject, keywords, etc.",
            "properties": {
                "title": {"type": "string", "description": "Document title.", "default": None, "examples": ["My Report"]},
                "author": {"type": "string", "description": "Author name.", "default": None, "examples": ["Jane Doe"]},
                "subject": {"type": "string", "description": "Subject.", "default": None, "examples": ["Quarterly Report"]},
                "keywords": {"type": "string", "description": "Keywords.", "default": None, "examples": ["report, Q4, finance"]},
                "category": {"type": "string", "description": "Category.", "default": None, "examples": ["Finance"]},
                "comments": {"type": "string", "description": "Comments.", "default": None, "examples": ["Draft version"]},
            },
            "examples": [
                "officecli get document.docx /document",
                "officecli set document.docx /document --prop title='Q4 Report' --prop author='Jane'",
            ],
        },
    },

    "commands": {
        "create": {
            "description": "Create a new Word document.",
            "args": ["file", "--type", "--title"],
            "examples": [
                "officecli create report.docx --title 'Quarterly Report'",
                "officecli create letter.docx --type docx",
            ],
        },
        "view": {
            "description": "View document content in various modes.",
            "modes": ["text", "annotated", "outline", "stats", "issues", "html"],
            "args": ["file", "mode", "--page", "--start-line", "--end-line", "--max-lines", "-o"],
            "examples": [
                "officecli view report.docx text",
                "officecli view report.docx annotated --start-line 1 --end-line 50",
                "officecli view report.docx stats",
                "officecli view report.docx issues",
                "officecli view report.docx html -o preview.html",
            ],
        },
        "get": {
            "description": "Get element details at a specific path.",
            "args": ["file", "path", "--depth"],
            "examples": [
                "officecli get report.docx /body/p[1]",
                "officecli get report.docx /body/p[1] --depth 3",
            ],
        },
        "query": {
            "description": "Find elements using CSS-like selectors.",
            "selectors": [
                "paragraph[style=Heading1]",
                "paragraph[style=Title]",
                "table",
                "run[bold=true]",
                "p[alignment=center]",
            ],
            "args": ["file", "selector"],
            "examples": [
                "officecli query report.docx 'paragraph[style=Heading1]'",
                "officecli query report.docx 'table'",
            ],
        },
        "set": {
            "description": "Set properties on a document element.",
            "args": ["file", "path", "--prop"],
            "examples": [
                "officecli set report.docx /body/p[1] --prop style=Heading1",
                "officecli set report.docx /body/p[1]/r[1] --prop bold=true --prop color=FF0000",
                "officecli set report.docx /document --prop title='Updated Title'",
            ],
        },
        "add": {
            "description": "Add a new element to the document.",
            "types": ["paragraph", "table", "run"],
            "args": ["file", "parent_path", "--type", "--prop", "--index", "--after", "--before"],
            "examples": [
                "officecli add report.docx /body --type paragraph --prop text='Introduction'",
                "officecli add report.docx /body --type table --prop rows=3 --prop cols=4",
            ],
        },
        "remove": {
            "description": "Remove an element from the document.",
            "args": ["file", "path"],
            "examples": ["officecli remove report.docx /body/p[5]"],
        },
        "move": {
            "description": "Move an element to a new location.",
            "args": ["file", "source_path", "--to", "--index", "--after", "--before"],
            "examples": [
                "officecli move report.docx /body/p[10] --to /body --index 2",
            ],
        },
        "swap": {
            "description": "Swap two elements.",
            "args": ["file", "path1", "path2"],
            "examples": ["officecli swap report.docx /body/p[1] /body/p[2]"],
        },
        "batch": {
            "description": "Execute multiple operations in a single command.",
            "args": ["file", "--input", "--commands", "--force"],
            "examples": [
                "officecli batch report.docx --input ops.json",
                "officecli batch report.docx --commands '[{\"action\":\"set\",...}]'",
            ],
        },
        "merge": {
            "description": "Merge a template with data to create a new document.",
            "args": ["template", "output", "data"],
            "examples": [
                "officecli merge template.docx output.docx '{\"name\":\"John\"}'",
                "officecli merge template.docx output.docx data.json",
            ],
        },
        "dump": {
            "description": "Export the document tree as JSON.",
            "args": ["file", "path"],
            "examples": [
                "officecli dump report.docx",
                "officecli dump report.docx /body",
            ],
        },
        "validate": {
            "description": "Check the document for issues.",
            "args": ["file"],
            "examples": ["officecli validate report.docx"],
        },
        "raw": {
            "description": "View raw XML using XPath queries.",
            "args": ["file", "xpath", "--part"],
            "examples": [
                "officecli raw report.docx '//w:p[1]'",
                "officecli raw report.docx '//w:t'",
            ],
        },
        "raw-set": {
            "description": "Modify raw XML in the document.",
            "args": ["file", "--xpath", "--action", "--xml", "--part"],
            "actions": ["append", "replace", "remove", "before", "after"],
            "examples": [
                "officecli raw-set report.docx --xpath '//w:p[1]' --action append --xml '<w:r><w:t>New</w:t></w:r>'",
            ],
        },
    },

    "workflows": [
        {
            "name": "Create a new document with headings",
            "steps": [
                "officecli create report.docx --title 'My Report'",
                "officecli add report.docx /body --type paragraph --prop style=Title --prop text='My Report'",
                "officecli add report.docx /body --type paragraph --prop style=Heading1 --prop text='Section 1'",
                "officecli add report.docx /body --type paragraph --prop text='Content goes here.'",
            ],
        },
        {
            "name": "Batch-update all headings",
            "steps": [
                "officecli view report.docx annotated",
                "officecli query report.docx 'paragraph[style=Heading1]'",
                "officecli set report.docx /body/p[N] --prop font=Calibri --prop color=2E74B5",
            ],
        },
        {
            "name": "Generate a report from template",
            "steps": [
                "officecli create template.docx --title '{{title}}'",
                "officecli merge template.docx output.docx '{\"title\":\"Q4 Report\",\"author\":\"Jane\"}'",
            ],
        },
    ],
}

# ---------------------------------------------------------------------------
# XLSX Schema
# ---------------------------------------------------------------------------

_XLSX_SCHEMA: Dict[str, Any] = {
    "format": "xlsx",
    "display_name": "Excel Workbook (.xlsx)",
    "description": "Microsoft Excel workbooks with sheets, cells, formulas, "
                   "charts, tables, pivot tables, and conditional formatting.",

    "root_path": "/",
    "path_separator": "/",

    "elements": {
        "/": {
            "name": "root",
            "display_name": "Workbook Root",
            "description": "The root of the workbook tree.",
            "children": ["sheet"],
        },
        "/sheet[N]": {
            "name": "sheet",
            "display_name": "Worksheet",
            "description": "A worksheet containing rows, cells, and optionally charts and tables.",
            "children": ["cell", "row", "col", "table", "chart", "image"],
            "properties": {
                "name": {
                    "type": "string",
                    "description": "Sheet name (max 31 characters).",
                    "default": "Sheet1",
                    "examples": ["Sales Data", "Summary"],
                },
                "tab_color": {
                    "type": "string",
                    "description": "Tab color (hex without #).",
                    "default": None,
                    "examples": ["FF0000", "2E74B5"],
                },
                "hidden": {
                    "type": "bool",
                    "description": "Hide the sheet.",
                    "default": False,
                    "examples": [True],
                },
                "freeze_panes": {
                    "type": "string",
                    "description": "Freeze panes at a cell reference.",
                    "default": None,
                    "examples": ["A2", "B1"],
                },
            },
            "examples": [
                "officecli get data.xlsx /sheet[1]",
                "officecli set data.xlsx /sheet[1] --prop name='Q4 Results'",
            ],
        },
        "/sheet[N]/cell[A1]": {
            "name": "cell",
            "display_name": "Cell",
            "description": "A cell identified by its A1-style reference.",
            "properties": {
                "value": {
                    "type": "any",
                    "description": "Cell value (number, string, boolean, or None).",
                    "default": None,
                    "examples": [42, "Hello", True, 3.14],
                },
                "formula": {
                    "type": "string",
                    "description": "Cell formula (starts with =).",
                    "default": None,
                    "examples": ["=SUM(A1:A10)", "=VLOOKUP(A1,B:C,2,FALSE)", "=IF(A1>0,\"Yes\",\"No\")"],
                },
                "number_format": {
                    "type": "string",
                    "description": "Number format string.",
                    "default": "General",
                    "examples": ["0.00", "$#,##0.00", "0%", "MM/DD/YYYY", "@ (text)"],
                },
                "font": {
                    "type": "string",
                    "description": "Font family.",
                    "default": None,
                    "examples": ["Calibri", "Arial"],
                },
                "size": {
                    "type": "string",
                    "description": "Font size.",
                    "default": None,
                    "examples": ["12pt"],
                },
                "bold": {
                    "type": "bool",
                    "description": "Bold text.",
                    "default": False,
                    "examples": [True],
                },
                "italic": {
                    "type": "bool",
                    "description": "Italic text.",
                    "default": False,
                    "examples": [True],
                },
                "color": {
                    "type": "string",
                    "description": "Font color.",
                    "default": None,
                    "examples": ["FF0000", "000000"],
                },
                "fill": {
                    "type": "string",
                    "description": "Background fill color.",
                    "default": None,
                    "examples": ["FFFF00", "D9E2F3"],
                },
                "alignment": {
                    "type": "string",
                    "description": "Text alignment.",
                    "default": "left",
                    "allowed": ["left", "center", "right"],
                    "examples": ["center"],
                },
                "wrap_text": {
                    "type": "bool",
                    "description": "Enable text wrapping.",
                    "default": False,
                    "examples": [True],
                },
                "border": {
                    "type": "string",
                    "description": "Border style.",
                    "default": None,
                    "allowed": ["thin", "medium", "thick", "dashed", "dotted", "double"],
                    "examples": ["thin"],
                },
            },
            "examples": [
                "officecli set data.xlsx /sheet[1]/cell[A1] --prop value='Name'",
                "officecli set data.xlsx /sheet[1]/cell[B2] --prop formula='=SUM(B1:B10)'",
                "officecli set data.xlsx /sheet[1]/cell[A1] --prop bold=true --prop fill=D9E2F3",
            ],
        },
        "/sheet[N]/row[M]": {
            "name": "row",
            "display_name": "Row",
            "description": "A row in the worksheet.",
            "properties": {
                "height": {
                    "type": "string",
                    "description": "Row height.",
                    "default": None,
                    "examples": ["30pt"],
                },
                "hidden": {
                    "type": "bool",
                    "description": "Hide the row.",
                    "default": False,
                    "examples": [True],
                },
            },
            "examples": ["officecli get data.xlsx /sheet[1]/row[1]"],
        },
        "/sheet[N]/col[A]": {
            "name": "col",
            "display_name": "Column",
            "description": "A column in the worksheet.",
            "properties": {
                "width": {
                    "type": "string",
                    "description": "Column width.",
                    "default": None,
                    "examples": ["20pt", "15"],
                },
                "hidden": {
                    "type": "bool",
                    "description": "Hide the column.",
                    "default": False,
                    "examples": [True],
                },
            },
            "examples": ["officecli get data.xlsx /sheet[1]/col[A]"],
        },
        "/sheet[N]/table[T]": {
            "name": "table",
            "display_name": "Table",
            "description": "A structured table object in the worksheet.",
            "properties": {
                "name": {
                    "type": "string",
                    "description": "Table name.",
                    "default": None,
                    "examples": ["SalesData", "Table1"],
                },
                "style": {
                    "type": "string",
                    "description": "Table style name.",
                    "default": "TableStyleMedium9",
                    "examples": ["TableStyleMedium2", "TableStyleDark1"],
                },
                "show_header_row": {
                    "type": "bool",
                    "description": "Show the header row.",
                    "default": True,
                    "examples": [False],
                },
            },
            "examples": ["officecli get data.xlsx /sheet[1]/table[1]"],
        },
        "/sheet[N]/chart[C]": {
            "name": "chart",
            "display_name": "Chart",
            "description": "A chart embedded in the worksheet.",
            "properties": {
                "title": {
                    "type": "string",
                    "description": "Chart title.",
                    "default": None,
                    "examples": ["Revenue Chart"],
                },
                "chart_type": {
                    "type": "string",
                    "description": "Chart type.",
                    "default": None,
                    "allowed": ["bar", "line", "pie", "area", "scatter", "doughnut"],
                    "examples": ["bar", "line"],
                },
                "left": {
                    "type": "string",
                    "description": "Chart position (left).",
                    "default": None,
                    "examples": ["A10"],
                },
                "width": {
                    "type": "string",
                    "description": "Chart width.",
                    "default": None,
                    "examples": ["15cm"],
                },
                "height": {
                    "type": "string",
                    "description": "Chart height.",
                    "default": None,
                    "examples": ["10cm"],
                },
            },
            "examples": ["officecli get data.xlsx /sheet[1]/chart[1]"],
        },
    },

    "commands": {
        "create": {
            "description": "Create a new Excel workbook.",
            "args": ["file", "--type", "--title"],
            "examples": [
                "officecli create data.xlsx --title 'Sheet1'",
                "officecli create finance.xlsx",
            ],
        },
        "view": {
            "description": "View workbook content in various modes.",
            "modes": ["text", "annotated", "outline", "stats", "issues", "html"],
            "args": ["file", "mode", "--start-line", "--end-line", "--max-lines", "--cols", "-o"],
            "examples": [
                "officecli view data.xlsx text --cols 'A,C,E'",
                "officecli view data.xlsx stats",
                "officecli view data.xlsx outline",
            ],
        },
        "get": {
            "description": "Get element details at a path.",
            "args": ["file", "path", "--depth"],
            "examples": [
                "officecli get data.xlsx /sheet[1]",
                "officecli get data.xlsx /sheet[1]/cell[A1]",
                "officecli get data.xlsx /sheet[1]/table[1] --depth 2",
            ],
        },
        "query": {
            "description": "Find elements using CSS-like selectors.",
            "selectors": [
                "cell[type=formula]",
                "sheet[name=Sales*]",
                "chart",
                "table",
            ],
            "args": ["file", "selector"],
            "examples": [
                "officecli query data.xlsx 'cell[type=formula]'",
                "officecli query data.xlsx 'sheet'",
            ],
        },
        "set": {
            "description": "Set properties on a workbook element.",
            "args": ["file", "path", "--prop"],
            "examples": [
                "officecli set data.xlsx /sheet[1]/cell[A1] --prop value='Total'",
                "officecli set data.xlsx /sheet[1]/cell[B10] --prop formula='=SUM(B1:B9)'",
                "officecli set data.xlsx /sheet[1] --prop name='Results'",
            ],
        },
        "add": {
            "description": "Add a new element to the workbook.",
            "types": ["sheet", "row", "column"],
            "args": ["file", "parent_path", "--type", "--prop", "--index", "--after", "--before"],
            "examples": [
                "officecli add data.xlsx / --type sheet --prop name='Summary'",
            ],
        },
        "remove": {
            "description": "Remove an element from the workbook.",
            "args": ["file", "path"],
            "examples": ["officecli remove data.xlsx /sheet[3]"],
        },
        "batch": {
            "description": "Execute multiple operations in a single command.",
            "args": ["file", "--input", "--commands", "--force"],
            "examples": [
                "officecli batch data.xlsx --input cells.json",
            ],
        },
        "dump": {
            "description": "Export the workbook tree as JSON.",
            "args": ["file", "path"],
            "examples": [
                "officecli dump data.xlsx",
                "officecli dump data.xlsx /sheet[1]",
            ],
        },
        "validate": {
            "description": "Check the workbook for issues.",
            "args": ["file"],
            "examples": ["officecli validate data.xlsx"],
        },
    },

    "workflows": [
        {
            "name": "Create a formatted data sheet",
            "steps": [
                "officecli create data.xlsx --title 'Q4 Data'",
                "officecli set data.xlsx /sheet[1]/cell[A1] --prop value='Name' --prop bold=true --prop fill=D9E2F3",
                "officecli set data.xlsx /sheet[1]/cell[B1] --prop value='Amount' --prop bold=true --prop fill=D9E2F3",
                "officecli set data.xlsx /sheet[1]/cell[A2] --prop value='Project A'",
                "officecli set data.xlsx /sheet[1]/cell[B2] --prop value=15000 --prop number_format='$#,##0'",
            ],
        },
        {
            "name": "Add summary formulas",
            "steps": [
                "officecli set data.xlsx /sheet[1]/cell[B10] --prop formula='=SUM(B2:B9)' --prop bold=true",
                "officecli set data.xlsx /sheet[1]/cell[B10] --prop number_format='$#,##0'",
            ],
        },
    ],
}

# ---------------------------------------------------------------------------
# PPTX Schema
# ---------------------------------------------------------------------------

_PPTX_SCHEMA: Dict[str, Any] = {
    "format": "pptx",
    "display_name": "PowerPoint Presentation (.pptx)",
    "description": "Microsoft PowerPoint presentations with slides, shapes, "
                   "text, tables, charts, images, transitions, and animations.",

    "root_path": "/",
    "path_separator": "/",

    "elements": {
        "/": {
            "name": "root",
            "display_name": "Presentation Root",
            "description": "The root of the presentation tree.",
            "children": ["slide", "slide-layouts", "slide-masters", "notes"],
        },
        "/slide[N]": {
            "name": "slide",
            "display_name": "Slide",
            "description": "A presentation slide containing shapes, text, images, etc.",
            "children": ["shape", "table", "chart", "picture", "group"],
            "properties": {
                "layout": {
                    "type": "string",
                    "description": "Slide layout name.",
                    "default": None,
                    "examples": ["Title Slide", "Title and Content", "Blank", "Two Content"],
                },
                "name": {
                    "type": "string",
                    "description": "Slide name.",
                    "default": None,
                    "examples": ["Introduction", "Summary"],
                },
                "transition": {
                    "type": "string",
                    "description": "Slide transition effect.",
                    "default": None,
                    "allowed": ["fade", "push", "wipe", "split", "reveal", "zoom", "none"],
                    "examples": ["fade", "push"],
                },
                "transition_duration": {
                    "type": "string",
                    "description": "Transition duration.",
                    "default": "0.5s",
                    "examples": ["1s", "0.3s"],
                },
            },
            "examples": [
                "officecli get presentation.pptx /slide[1]",
                "officecli set presentation.pptx /slide[1] --prop transition=fade",
            ],
        },
        "/slide[N]/shape[M]": {
            "name": "shape",
            "display_name": "Shape",
            "description": "A shape on a slide (textbox, rectangle, arrow, etc.).",
            "properties": {
                "text": {
                    "type": "string",
                    "description": "Text content of the shape.",
                    "default": None,
                    "examples": ["Slide Title", "Click here"],
                },
                "type": {
                    "type": "string",
                    "description": "Shape type (read-only, for querying).",
                    "default": None,
                    "allowed": ["text", "rectangle", "roundRectangle", "oval", "triangle",
                                 "arrow", "line", "freeform", "group"],
                    "examples": ["text", "rectangle"],
                },
                "left": {
                    "type": "int",
                    "description": "Horizontal position in EMUs (1 inch = 914400 EMUs).",
                    "default": None,
                    "examples": [100, 914400],
                },
                "top": {
                    "type": "int",
                    "description": "Vertical position in EMUs.",
                    "default": None,
                    "examples": [100, 914400],
                },
                "width": {
                    "type": "int",
                    "description": "Width in EMUs.",
                    "default": None,
                    "examples": [914400],
                },
                "height": {
                    "type": "int",
                    "description": "Height in EMUs.",
                    "default": None,
                    "examples": [457200],
                },
                "fill": {
                    "type": "string",
                    "description": "Fill color (hex without #).",
                    "default": None,
                    "examples": ["4472C4", "FF0000", "transparent"],
                },
                "fill_gradient": {
                    "type": "string",
                    "description": "Gradient fill description.",
                    "default": None,
                    "examples": ["linear:45:#4472C4:#ED7D31"],
                },
                "rotation": {
                    "type": "int",
                    "description": "Rotation in degrees (0-360).",
                    "default": 0,
                    "examples": [45, 90, 180],
                },
                "bold": {
                    "type": "bool",
                    "description": "Bold text.",
                    "default": False,
                    "examples": [True],
                },
                "italic": {
                    "type": "bool",
                    "description": "Italic text.",
                    "default": False,
                    "examples": [True],
                },
                "font": {
                    "type": "string",
                    "description": "Font family.",
                    "default": None,
                    "examples": ["Calibri", "Arial"],
                },
                "size": {
                    "type": "string",
                    "description": "Font size.",
                    "default": None,
                    "examples": ["14pt", "18pt", "24pt", "36pt"],
                },
                "color": {
                    "type": "string",
                    "description": "Text color (hex without #).",
                    "default": None,
                    "examples": ["FFFFFF", "000000", "2E74B5"],
                },
                "alignment": {
                    "type": "string",
                    "description": "Text alignment within shape.",
                    "default": "left",
                    "allowed": ["left", "center", "right", "justify"],
                    "examples": ["center"],
                },
                "shadow": {
                    "type": "bool",
                    "description": "Apply drop shadow.",
                    "default": False,
                    "examples": [True],
                },
                "opacity": {
                    "type": "int",
                    "description": "Shape opacity (0-100).",
                    "default": 100,
                    "examples": [50, 80],
                },
                "border_color": {
                    "type": "string",
                    "description": "Border/outline color.",
                    "default": None,
                    "examples": ["333333"],
                },
                "border_width": {
                    "type": "string",
                    "description": "Border width.",
                    "default": None,
                    "examples": ["1pt", "2pt"],
                },
            },
            "examples": [
                "officecli get presentation.pptx /slide[1]/shape[1]",
                "officecli set presentation.pptx /slide[1]/shape[1] --prop text='New Title'",
                "officecli set presentation.pptx /slide[1]/shape[2] --prop left=100 --prop top=200 --prop fill=4472C4",
                "officecli add presentation.pptx /slide[1] --type shape --prop text='Click me' --prop left=500 --prop top=300",
            ],
        },
        "/slide[N]/table[T]": {
            "name": "table",
            "display_name": "Table",
            "description": "A table on a slide.",
            "properties": {
                "rows": {
                    "type": "int",
                    "description": "Number of rows.",
                    "default": None,
                    "examples": [3, 5],
                },
                "cols": {
                    "type": "int",
                    "description": "Number of columns.",
                    "default": None,
                    "examples": [3, 4],
                },
                "style": {
                    "type": "string",
                    "description": "Table style.",
                    "default": None,
                    "examples": ["Medium Style 2", "No Style"],
                },
            },
            "examples": [
                "officecli add presentation.pptx /slide[1] --type table --prop rows=3 --prop cols=4",
            ],
        },
        "/slide[N]/chart[C]": {
            "name": "chart",
            "display_name": "Chart",
            "description": "A chart on a slide.",
            "properties": {
                "chart_type": {
                    "type": "string",
                    "description": "Chart type.",
                    "default": "bar",
                    "allowed": ["bar", "line", "pie", "area", "scatter", "doughnut",
                                 "column_clustered", "column_stacked"],
                    "examples": ["bar", "pie"],
                },
                "title": {
                    "type": "string",
                    "description": "Chart title.",
                    "default": None,
                    "examples": ["Revenue by Quarter"],
                },
                "left": {"type": "int", "description": "Left position.", "default": None},
                "top": {"type": "int", "description": "Top position.", "default": None},
                "width": {"type": "int", "description": "Width.", "default": None},
                "height": {"type": "int", "description": "Height.", "default": None},
            },
            "examples": [
                "officecli add presentation.pptx /slide[2] --type chart --prop chart_type=bar",
            ],
        },
        "/slide[N]/picture[P]": {
            "name": "picture",
            "display_name": "Picture",
            "description": "An image/picture on a slide.",
            "properties": {
                "left": {"type": "int", "description": "Left position.", "default": None},
                "top": {"type": "int", "description": "Top position.", "default": None},
                "width": {"type": "int", "description": "Width.", "default": None},
                "height": {"type": "int", "description": "Height.", "default": None},
            },
            "examples": ["officecli get presentation.pptx /slide[1]/picture[1]"],
        },
        "/slide[N]/group[G]": {
            "name": "group",
            "display_name": "Group Shape",
            "description": "A group of shapes treated as one element.",
            "children": ["shape", "picture", "table"],
            "examples": ["officecli get presentation.pptx /slide[1]/group[1]"],
        },
        "/slide-layouts/layout[N]": {
            "name": "slide-layout",
            "display_name": "Slide Layout",
            "description": "A reusable slide layout template.",
            "examples": ["officecli get presentation.pptx /slide-layouts/layout[1]"],
        },
        "/slide-masters/master[N]": {
            "name": "slide-master",
            "display_name": "Slide Master",
            "description": "The master slide template controlling theme defaults.",
            "examples": ["officecli get presentation.pptx /slide-masters/master[1]"],
        },
        "/notes/slide[N]": {
            "name": "slide-notes",
            "display_name": "Slide Notes",
            "description": "Speaker notes for a slide.",
            "properties": {
                "text": {
                    "type": "string",
                    "description": "Notes text.",
                    "default": None,
                    "examples": ["Speaker notes go here."],
                },
            },
            "examples": [
                "officecli set presentation.pptx /notes/slide[1] --prop text='Remember to emphasize Q4 results.'",
            ],
        },
    },

    "commands": {
        "create": {
            "description": "Create a new presentation.",
            "args": ["file", "--type", "--title", "--layout"],
            "examples": [
                "officecli create slides.pptx --title 'Q4 Presentation' --layout 'Title Slide'",
                "officecli create deck.pptx",
            ],
        },
        "view": {
            "description": "View presentation content.",
            "modes": ["text", "annotated", "outline", "stats", "issues", "html"],
            "args": ["file", "mode", "--page", "--start-line", "--end-line", "--max-lines", "-o"],
            "examples": [
                "officecli view slides.pptx text",
                "officecli view slides.pptx outline",
                "officecli view slides.pptx html --page 1",
                "officecli view slides.pptx stats",
            ],
        },
        "get": {
            "description": "Get element details at a path.",
            "args": ["file", "path", "--depth"],
            "examples": [
                "officecli get slides.pptx /slide[1]",
                "officecli get slides.pptx /slide[1]/shape[1] --depth 2",
                "officecli get slides.pptx /slide-layouts/layout[3]",
            ],
        },
        "query": {
            "description": "Find elements using selectors.",
            "selectors": [
                "shape",
                "shape[type=text]",
                "shape[fill!=transparent]",
                "table",
                "chart",
                "picture",
            ],
            "args": ["file", "selector"],
            "examples": [
                "officecli query slides.pptx 'shape[type=text]'",
                "officecli query slides.pptx 'chart'",
            ],
        },
        "set": {
            "description": "Set properties on a presentation element.",
            "args": ["file", "path", "--prop"],
            "examples": [
                "officecli set slides.pptx /slide[1]/shape[1] --prop text='Updated Title'",
                "officecli set slides.pptx /slide[1]/shape[2] --prop fill=4472C4 --prop width=914400",
                "officecli set slides.pptx /slide[1]/shape[1] --prop font=Calibri --prop size=24pt --prop color=FFFFFF",
            ],
        },
        "add": {
            "description": "Add a new element to the presentation.",
            "types": ["slide", "shape", "table", "chart", "picture"],
            "args": ["file", "parent_path", "--type", "--prop", "--index", "--after", "--before"],
            "examples": [
                "officecli add slides.pptx / --type slide --prop layout='Title and Content'",
                "officecli add slides.pptx /slide[1] --type shape --prop text='New Box' --prop left=100 --prop top=200",
            ],
        },
        "remove": {
            "description": "Remove an element from the presentation.",
            "args": ["file", "path"],
            "examples": ["officecli remove slides.pptx /slide[3]", "officecli remove slides.pptx /slide[1]/shape[2]"],
        },
        "move": {
            "description": "Move an element to a new location.",
            "args": ["file", "source_path", "--to", "--index", "--after", "--before"],
            "examples": [
                "officecli move slides.pptx /slide[5] --to / --index 2",
                "officecli move slides.pptx /slide[1]/shape[3] --to /slide[2]",
            ],
        },
        "swap": {
            "description": "Swap two elements.",
            "args": ["file", "path1", "path2"],
            "examples": ["officecli swap slides.pptx /slide[1] /slide[2]"],
        },
        "batch": {
            "description": "Execute multiple operations.",
            "args": ["file", "--input", "--commands", "--force"],
            "examples": ["officecli batch slides.pptx --input slides_ops.json"],
        },
        "dump": {
            "description": "Export the presentation tree as JSON.",
            "args": ["file", "path"],
            "examples": ["officecli dump slides.pptx"],
        },
        "validate": {
            "description": "Check for issues.",
            "args": ["file"],
            "examples": ["officecli validate slides.pptx"],
        },
    },

    "workflows": [
        {
            "name": "Create a presentation with formatted slides",
            "steps": [
                "officecli create deck.pptx --title 'Q4 Results' --layout 'Title Slide'",
                "officecli add deck.pptx / --type slide --prop layout='Title and Content'",
                "officecli add deck.pptx /slide[2] --type shape --prop text='Revenue: $5.2M' --prop size=24pt --prop bold=true",
                "officecli add deck.pptx / --type slide --prop layout='Title and Content'",
                "officecli add deck.pptx /slide[3] --type chart --prop chart_type=bar",
            ],
        },
        {
            "name": "Apply consistent branding",
            "steps": [
                "officecli query deck.pptx 'shape[type=text]'",
                "officecli set deck.pptx /slide[N]/shape[M] --prop font=Calibri --prop color=2E74B5",
            ],
        },
    ],
}

# ---------------------------------------------------------------------------
# Schema Registry
# ---------------------------------------------------------------------------

_SCHEMAS: Dict[str, Dict[str, Any]] = {
    "docx": _DOCX_SCHEMA,
    "xlsx": _XLSX_SCHEMA,
    "pptx": _PPTX_SCHEMA,
}


# ===========================================================================
# HelpSystem
# ===========================================================================

class HelpSystem:
    """Built-in help system

    Generates context-sensitive help from comprehensive schema definitions.
    Each method returns a formatted string suitable for terminal display.
    """

    @staticmethod
    def show_root_help() -> str:
        """Show main help with all commands and global options."""
        lines: List[str] = [
            "",
            "OfficeCLI — Command-line interface for Office documents",
            "=" * 60,
            "",
            "Usage: officecli [OPTIONS] COMMAND [ARGS]...",
            "",
            "Global Options:",
            "  --json          Output results as JSON envelopes",
            "  --version       Show version number",
            "  --help          Show this help message",
            "",
            "Commands:",
        ]

        commands = [
            ("create", "Create a blank document"),
            ("view", "View document content (text/annotated/outline/stats/issues/html)"),
            ("get", "Get element at a specific path"),
            ("query", "Find elements using CSS-like selectors"),
            ("set", "Set properties on an element"),
            ("add", "Add a new element"),
            ("remove", "Remove an element"),
            ("move", "Move element to a new location"),
            ("swap", "Swap two elements"),
            ("validate", "Validate document structure"),
            ("batch", "Execute batch operations from JSON"),
            ("dump", "Export document tree as JSON"),
            ("merge", "Merge template with data"),
            ("raw", "View raw XML via XPath"),
            ("raw-set", "Modify raw XML"),
            ("config", "Get/set configuration values"),
            ("help", "Show format-specific help"),
            ("install", "Install OfficeCLI components"),
            ("plugin", "Manage plugins"),
            ("refresh", "Refresh fields, TOC, and references"),
        ]

        for cmd, desc in commands:
            lines.append(f"  {cmd:20s}  {desc}")

        lines.extend([
            "",
            "Format-specific help:",
            "  officecli help docx     Word document paths, properties, and examples",
            "  officecli help xlsx     Excel workbook paths, properties, and examples",
            "  officecli help pptx     PowerPoint paths, properties, and examples",
            "",
            "Quick examples:",
            "  officecli create report.docx --title 'My Report'",
            "  officecli view report.docx annotated --start-line 1 --end-line 50",
            "  officecli set report.docx /body/p[1] --prop bold=true",
            "  officecli query report.docx 'paragraph[style=Heading1]'",
            "  officecli batch report.docx --input operations.json",
            "  officecli validate report.docx",
            "",
        ])

        return "\n".join(lines)

    @staticmethod
    def show_format_help(fmt: str) -> str:
        """Show format-specific help including elements, properties, and examples.

        Args:
            fmt: Format name ('docx', 'xlsx', or 'pptx').

        Returns:
            Formatted help string.
        """
        schema = _SCHEMAS.get(fmt.lower())
        if schema is None:
            return f"Unknown format: {fmt}\nSupported formats: docx, xlsx, pptx"

        lines: List[str] = []
        lines.append("")
        lines.append(f"OfficeCLI — {schema['display_name']}")
        lines.append("=" * 60)
        lines.append(f"  {schema['description']}")
        lines.append("")

        # Element types.
        lines.append("Element Types & Paths:")
        lines.append("-" * 40)
        for path_pattern, elem in schema["elements"].items():
            display = elem.get("display_name", path_pattern)
            lines.append(f"  {path_pattern:35s}  {display}")
            desc = elem.get("description", "")
            if desc:
                lines.append(f"  {'':35s}  {desc}")
            lines.append("")

        # All properties summary table.
        lines.append("All Properties:")
        lines.append("-" * 40)
        _print_all_properties(lines, schema["elements"])

        lines.append("")
        lines.append("Commands:")
        lines.append("-" * 40)
        for cmd_name, cmd_info in schema["commands"].items():
            lines.append(f"  {cmd_name}")
            lines.append(f"    {cmd_info.get('description', '')}")
            if "modes" in cmd_info:
                lines.append(f"    Modes: {', '.join(cmd_info['modes'])}")
            if "types" in cmd_info:
                lines.append(f"    Element types: {', '.join(cmd_info['types'])}")
            if "selectors" in cmd_info:
                lines.append(f"    Selectors: {', '.join(cmd_info['selectors'])}")
            if "actions" in cmd_info:
                lines.append(f"    Actions: {', '.join(cmd_info['actions'])}")
            lines.append("")

        # Workflows.
        if schema.get("workflows"):
            lines.append("Common Workflows:")
            lines.append("-" * 40)
            for wf in schema["workflows"]:
                lines.append(f"  [{wf['name']}]")
                for i, step in enumerate(wf["steps"], 1):
                    lines.append(f"    {i}. {step}")
                lines.append("")

        return "\n".join(lines)

    @staticmethod
    def show_command_help(fmt: str, command: str, element: Optional[str] = None) -> str:
        """Show help for a specific command, optionally filtered by element type.

        Args:
            fmt:     Format name.
            command: Command name.
            element: Optional element type to scope the help.

        Returns:
            Formatted help string.
        """
        schema = _SCHEMAS.get(fmt.lower())
        if schema is None:
            return f"Unknown format: {fmt}\nSupported formats: docx, xlsx, pptx"

        cmd_info = schema["commands"].get(command)
        if cmd_info is None:
            available = ", ".join(sorted(schema["commands"].keys()))
            return f"Unknown command: {command}\nAvailable commands for {fmt}: {available}"

        lines: List[str] = []
        lines.append("")
        lines.append(f"Command: officecli {command} ({schema['display_name']})")
        lines.append("=" * 60)
        lines.append(f"  {cmd_info.get('description', '')}")
        lines.append("")

        # Arguments.
        if "args" in cmd_info:
            lines.append("Arguments:")
            for arg in cmd_info["args"]:
                lines.append(f"  {arg}")
            lines.append("")

        # Element-specific properties.
        if element:
            elem_info = _find_element(schema["elements"], element)
            if elem_info:
                lines.append(f"Properties for '{element}':")
                _print_element_properties(lines, elem_info, indent=2)
            else:
                lines.append(f"  (No additional properties for element type: {element})")

        # Examples.
        if "examples" in cmd_info:
            lines.append("Examples:")
            for ex in cmd_info["examples"]:
                lines.append(f"  {ex}")
            lines.append("")

        # Related element examples.
        if element:
            elem_info = _find_element(schema["elements"], element)
            if elem_info and "examples" in elem_info:
                lines.append(f"Element examples:")
                for ex in elem_info["examples"]:
                    lines.append(f"  {ex}")
                lines.append("")

        return "\n".join(lines)

    @staticmethod
    def show_property_help(fmt: str, element: str, prop: str) -> str:
        """Show detailed help for a specific property.

        Args:
            fmt:     Format name.
            element: Element type name.
            prop:    Property name.

        Returns:
            Formatted help string.
        """
        schema = _SCHEMAS.get(fmt.lower())
        if schema is None:
            return f"Unknown format: {fmt}"

        elem_info = _find_element(schema["elements"], element)
        if elem_info is None:
            return f"Unknown element type: {element}\nUse 'officecli help {fmt}' to see all elements."

        properties = elem_info.get("properties", {})
        prop_info = properties.get(prop)
        if prop_info is None:
            available = ", ".join(sorted(properties.keys()))
            return f"Unknown property: {prop}\nAvailable properties for {element}: {available}"

        lines: List[str] = []
        lines.append("")
        lines.append(f"Property: {element}.{prop}")
        lines.append("=" * 60)
        lines.append(f"  Type:        {prop_info.get('type', 'any')}")
        lines.append(f"  Description: {prop_info.get('description', '')}")
        lines.append(f"  Default:     {prop_info.get('default', '(none)')}")

        if "allowed" in prop_info:
            lines.append(f"  Allowed:     {', '.join(prop_info['allowed'])}")

        if "pattern" in prop_info:
            lines.append(f"  Pattern:     {prop_info['pattern']}")

        if "examples" in prop_info:
            examples = prop_info["examples"]
            if isinstance(examples, list) and len(examples) > 0:
                lines.append(f"  Examples:")
                for ex in examples:
                    lines.append(f"    --prop {prop}={ex}")

        lines.append("")

        # Show related context.
        lines.append(f"Usage:")
        lines.append(f"  officecli set document.{fmt} <{element}_path> --prop {prop}=<value>")
        lines.append("")

        return "\n".join(lines)

    @staticmethod
    def get_schema(fmt: str) -> Dict[str, Any]:
        """Get the complete schema dictionary for a format.

        Args:
            fmt: Format name ('docx', 'xlsx', or 'pptx').

        Returns:
            The full schema dict.

        Raises:
            CliException: If the format is unknown.
        """
        from ..core.exceptions import CliException

        schema = _SCHEMAS.get(fmt.lower())
        if schema is None:
            raise CliException(
                f"Unknown format: {fmt}",
                code="unsupported_type",
                suggestion="Supported formats: docx, xlsx, pptx",
            )
        return schema


# ===========================================================================
# Internal helpers
# ===========================================================================

def _find_element(elements: Dict[str, Any], element_name: str) -> Optional[Dict[str, Any]]:
    """Find an element by its 'name' field in the schema."""
    for _path, elem in elements.items():
        if elem.get("name") == element_name:
            return elem
    return None


def _print_element_properties(lines: List[str], elem_info: Dict[str, Any], indent: int = 2) -> None:
    """Format element properties into lines."""
    prefix = " " * indent
    properties = elem_info.get("properties", {})
    if not properties:
        lines.append(f"{prefix}(no settable properties)")
        return

    for prop_name, prop_info in properties.items():
        ptype = prop_info.get("type", "any")
        desc = prop_info.get("description", "")
        default = prop_info.get("default", "")
        lines.append(f"{prefix}{prop_name:<20s}  ({ptype})")
        if desc:
            lines.append(f"{prefix}{'':20s}  {desc}")
        if default != "" and default is not None:
            lines.append(f"{prefix}{'':20s}  default: {default}")
        if "allowed" in prop_info:
            lines.append(f"{prefix}{'':20s}  allowed: {', '.join(prop_info['allowed'])}")
        if "examples" in prop_info and prop_info["examples"]:
            lines.append(f"{prefix}{'':20s}  e.g.: {prop_name}={prop_info['examples'][0]}")


def _print_all_properties(lines: List[str], elements: Dict[str, Any]) -> None:
    """Print a consolidated table of all properties across all elements."""
    seen: Dict[str, str] = {}
    for _path, elem in elements.items():
        name = elem.get("name", _path)
        for prop_name, prop_info in elem.get("properties", {}).items():
            if prop_name not in seen:
                ptype = prop_info.get("type", "any")
                seen[prop_name] = ptype
                lines.append(f"  {prop_name:<20s}  ({ptype})  — {prop_info.get('description', '')}")
