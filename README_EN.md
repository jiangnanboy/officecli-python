# OfficeCLI Python

**OfficeCLI Python** is a command-line interface (CLI) tool for creating, reading, modifying, and querying Office documents (`.docx`, `.xlsx`, `.pptx`). 

README：[English](README_EN.md) | [中文](README.md)

- **Multi-format support**: `.docx` (Word), `.xlsx` (Excel), `.pptx` (PowerPoint)
- **CRUD operations**: Create, Read (view/get/query), Update (set/add/remove/move/swap), Delete
- **Document node tree**: Navigate documents using CSS-like path selectors (e.g., `/slide[1]/shape[2]`)
- **Template merging**: Jinja2-based template engine for document generation
- **Formula evaluator**: 195+ Excel formula functions (math, financial, statistical, string, logical, information)
- **MCP server**: Model Context Protocol JSON-RPC server for AI integration
- **Watch server**: Flask-based real-time preview server
- **JSON output mode**: Machine-parseable output with `--json` flag
- **Property auto-correct**: Levenshtein-based typo correction for property names
- **Batch operations**: Execute multiple commands from a batch file
- **Skill/Plugin system**: Extensible via custom skills and plugins

## Project Stats

| Metric | Value |
|--------|-------|
| Python files | 73 |
| Lines of code | ~50,000 |
| CLI commands | 29 |
| Word add types | 44 |
| Excel add types | 34 |
| PPTX add types | 23 |
| Formula functions | 195+ |
| Word extensions | 15 modules |
| Excel extensions | 12 modules |
| PPTX extensions | 16 modules |

## Installation

### Prerequisites

- **Python 3.9+** (tested on 3.9, 3.10, 3.11, 3.12, 3.13)

### Install from source

```bash
# Clone or download the project
cd officecli-python

# Install in development mode (editable)
pip install -e .

# Or install with all optional dependencies
pip install -e ".[all]"

# Or install only core dependencies
pip install -e .
```

### Install dependencies manually

```bash
pip install python-docx openpyxl python-pptx lxml Jinja2 click
```

### Optional dependencies

```bash
# Watch server (real-time preview)
pip install flask

# Development/testing
pip install pytest pytest-cov
```

### Verify installation

```bash
officecli --version
# Output: officecli, version 0.1.0

officecli --help
# Shows all available commands
```

## Quick Start

### 1. Create a Document

```bash
# Create a blank Word document
officecli create report.docx --title "Monthly Report"

# Create a blank Excel workbook
officecli create data.xlsx --title "Sales"

# Create a blank PowerPoint presentation
officecli create slides.pptx --title "Q4 Presentation" --layout "Title Slide"

# Create with locale-specific defaults (e.g., Chinese fonts)
officecli create report.docx --locale zh-CN

# Create a minimal blank document (no default content)
officecli create blank.pptx --minimal
```

### 2. View a Document

```bash
# View as plain text
officecli view report.docx text

# View with annotations (type markers, element paths)
officecli view report.docx annotated

# View document outline/structure
officecli view slides.pptx outline

# View document statistics
officecli view report.docx stats

# View potential issues (empty elements, broken refs)
officecli view report.docx issues

# Generate HTML preview
officecli view slides.pptx html -o preview.html

# Generate SVG overview (PPTX)
officecli view slides.pptx svg -o overview.svg

# Generate PDF (requires LibreOffice)
officecli view report.docx pdf -o output.pdf

# View form fields / template placeholders
officecli view template.docx forms

# View with line range
officecli view report.docx text --start-line 10 --end-line 50

# View Excel with column filter
officecli view data.xlsx text --cols "Name,Amount,Date"

# JSON output mode
officecli --json view report.docx stats
```

### 3. Get an Element

```bash
# Get root element
officecli get report.docx /

# Get first paragraph with depth 2
officecli get report.docx /paragraph[1] --depth 2

# Get a specific table cell
officecli get report.docx /table[1]/row[2]/cell[3]

# Get a slide shape
officecli get slides.pptx /slide[1]/shape[2] --depth 3

# Get and save binary content (e.g., embedded image)
officecli get report.docx /picture[1] --save image.png
```

### 4. Set Properties

```bash
# Set bold and font size on a paragraph
officecli set report.docx /paragraph[1] --prop bold=true --prop font-size=14pt

# Set text content
officecli set report.docx /paragraph[2] --prop text="Hello World"

# Set font color
officecli set report.docx /paragraph[1] --prop font-color=FF0000

# Set alignment
officecli set report.docx /paragraph[3] --prop alignment=center

# Find and replace text
officecli set report.docx / --find "old text" --replace "new text"

# Set cell value in Excel
officecli set data.xlsx /sheet[1]/cell[A1] --prop value="Total"

# Set column width
officecli set data.xlsx /sheet[1]/col[A] --prop width=20

# Set fill color on a cell
officecli set data.xlsx /sheet[1]/cell[B2] --prop fill-color=FFFF00

# Set slide background
officecli set slides.pptx /slide[1] --prop background-color=4472C4
```

### 5. Add Elements

```bash
# Add a paragraph to a Word document
officecli add report.docx / --type paragraph --prop text="New paragraph"

# Add a paragraph with formatting
officecli add report.docx / --type paragraph \
  --prop text="Bold heading" \
  --prop bold=true \
  --prop font-size=18pt

# Add a table
officecli add report.docx / --type table --prop rows=3 --prop cols=4

# Add a row to an existing table
officecli add report.docx /table[1] --type row --index 2

# Add an image
officecli add report.docx / --type picture --prop src=logo.png --prop width=200px

# Add a hyperlink
officecli add report.docx /paragraph[1] --type hyperlink \
  --prop url="https://example.com" --prop text="Click here"

# Add a header
officecli add report.docx /section[1] --type header --prop text="Report Header"

# Add a footer with page number
officecli add report.docx /section[1] --type footer --prop text="Page " --prop page-number=true

# Add a bookmark
officecli add report.docx /paragraph[2] --type bookmark --prop name="chapter1"

# Add a comment
officecli add report.docx /paragraph[1] --type comment --prop text="Review this"

# Add a watermark
officecli add report.docx / --type watermark --prop text="CONFIDENTIAL"

# Add a TOC
officecli add report.docx / --type toc

# Add a footnote
officecli add report.docx /paragraph[1] --type footnote --prop text="Additional info"

# Add a page break
officecli add report.docx /paragraph[3] --type pagebreak

# Add a section break
officecli add report.docx / --type section --prop orientation=landscape

# Add a chart
officecli add report.docx / --type chart --prop chart-type=bar --prop title="Sales Chart"

# Add a style
officecli add report.docx / --type style --prop name="CustomHeading" --prop bold=true

# Excel: Add a new sheet
officecli add data.xlsx / --type sheet --prop name="Summary"

# Excel: Add a row of data
officecli add data.xlsx /sheet[1] --type row --prop values="Alice,100,200"

# Excel: Add a named range
officecli add data.xlsx /sheet[1] --type namedrange --prop name="TotalRange" --prop ref="A1:D10"

# Excel: Add a chart
officecli add data.xlsx /sheet[1] --type chart --prop chart-type=column --prop title="Revenue"

# Excel: Add a pivot table
officecli add data.xlsx /sheet[1] --type pivot_table \
  --prop source="Sheet1!A1:D100" --prop target="E1"

# Excel: Add data validation
officecli add data.xlsx /sheet[1]/cell[A1] --type validation \
  --prop type=list --prop formula1='"Yes,No,Maybe"'

# Excel: Add a conditional format
officecli add data.xlsx /sheet[1]/range[A1:A10] --type conditional_format \
  --prop condition=greaterThan --prop formula="100" --prop fill-color=FF0000

# Excel: Add an auto-filter
officecli add data.xlsx /sheet[1]/range[A1:D10] --type autofilter

# PPTX: Add a new slide
officecli add slides.pptx / --type slide --prop layout="Title and Content"

# PPTX: Add a text box
officecli add slides.pptx /slide[1] --type shape \
  --prop shape-type=textbox --prop text="Hello" --prop x=100 --prop y=200

# PPTX: Add a picture
officecli add slides.pptx /slide[1] --type picture --prop src=image.png

# PPTX: Add an animation
officecli add slides.pptx /slide[1]/shape[1] --type animation \
  --prop effect=fade --prop trigger=onPage

# PPTX: Add a slide transition
officecli add slides.pptx /slide[1] --type transition --prop effect=fade

# PPTX: Add speaker notes
officecli add slides.pptx /slide[1] --type notes --prop text="Speaker notes here"

# PPTX: Add a connector line
officecli add slides.pptx /slide[1] --type connector \
  --prop start-x=100 --prop start-y=100 --prop end-x=300 --prop end-y=300

# Clone from existing element
officecli add report.docx / --type paragraph --from /paragraph[1]
```

### 6. Remove Elements

```bash
# Remove a paragraph
officecli remove report.docx /paragraph[3]

# Remove a table row with shift
officecli remove data.xlsx /sheet[1]/row[5] --shift up

# Remove a column with shift
officecli remove data.xlsx /sheet[1]/col[C] --shift left

# Remove a slide
officecli remove slides.pptx /slide[3]

# Remove a shape
officecli remove slides.pptx /slide[1]/shape[2]
```

### 7. Move and Swap

```bash
# Move a paragraph to after another
officecli move report.docx /paragraph[2] --to / --after /paragraph[5]

# Move to specific index
officecli move report.docx /paragraph[1] --to / --index 10

# Move a slide in a presentation
officecli move slides.pptx /slide[3] --to / --index 1

# Swap two elements
officecli swap report.docx /paragraph[1] /paragraph[5]
```

### 8. Query (CSS-like Selectors)

```bash
# Find all paragraphs
officecli query report.docx paragraph

# Find all bold paragraphs
officecli query report.docx "paragraph[bold=true]"

# Find all tables
officecli query report.docx table

# Find all images
officecli query report.docx picture

# Find all shapes on slide 1
officecli query slides.pptx "slide[1] > shape"

# Find text containing a keyword
officecli query report.docx paragraph --find "important"

# Find all hyperlinks
officecli query report.docx hyperlink
```

### 9. Batch Operations

```bash
# Execute commands from a batch file
officecli batch commands.txt

# Example batch file content:
# create output.docx --title "Batch Report"
# add output.docx / --type paragraph --prop text="Section 1"
# add output.docx / --type paragraph --prop text="Section 2"
# save output.docx
```

### 10. Merge Documents

```bash
# Merge multiple documents
officecli merge report.docx --input appendix.docx --input data.docx

# Merge with template variables
officecli merge template.docx --data data.json -o output.docx
```

### 11. Template Merging (Jinja2)

```bash
# Merge a template with JSON data
officecli merge template.docx --data '{"name": "Alice", "date": "2024-01-01"}'

# Merge with a data file
officecli merge template.pptx --data @variables.json -o result.pptx

# Template syntax in documents uses {{variable}} placeholders
```

### 12. Dump Document as JSON

```bash
# Dump entire document structure as JSON
officecli dump report.docx

# Dump with specific depth
officecli dump report.docx --depth 5

# Dump to file
officecli dump report.docx -o structure.json
```

### 13. Validate Documents

```bash
# Check for structural issues
officecli validate report.docx

# Check with JSON output
officecli --json validate report.docx
```

### 14. Raw XML Access

```bash
# Get raw XML of an element
officecli raw report.docx /paragraph[1]

# Set raw XML on an element
officecli raw-set report.docx /paragraph[1] --xml "<w:p><w:r><w:t>New</w:t></w:r></w:p>"
```

### 15. Import Content

```bash
# Import content from another file
officecli import report.docx --from appendix.docx --path /paragraph

# Import data from CSV into Excel
officecli import data.xlsx --from data.csv --sheet "Sheet1"
```

### 16. Save and Open

```bash
# Save current document explicitly
officecli save report.docx

# Save to a different file
officecli save report.docx -o report_backup.docx

# Open a document in the default application
officecli open report.docx

# Close a document (cleanup)
officecli close report.docx
```

### 17. Watch Server (Real-time Preview)

```bash
# Start watch server for a document
officecli watch start report.docx --port 8080

# Unwatch a document
officecli watch stop report.docx

# Watch with auto-reload interval
officecli watch start slides.pptx --port 9090 --interval 2
```

### 18. MCP Server (AI Integration)

```bash
# Start MCP JSON-RPC server for AI agents
officecli mcp --port 3001

# Start in stdio mode (for pipe-based communication)
officecli mcp --stdio
```

### 19. Skills and Plugins

```bash
# List available skills
officecli skills

# Load a custom skill
officecli load_skill my_skill.py

# List installed plugins
officecli plugins

# Install a plugin
officecli install plugin-name

# Check for updates
officecli update-check
```

## CLI Commands Reference

| Command | Description |
|---------|-------------|
| `create` | Create a blank document (.docx, .xlsx, .pptx) |
| `view` | View document content (text, annotated, outline, stats, issues, html, svg, pdf, forms) |
| `get` | Get element at a path |
| `set` | Set properties on an element |
| `add` | Add a new element to a document |
| `remove` | Remove an element at a path |
| `move` | Move an element to a new location |
| `swap` | Swap two elements |
| `query` | CSS-like query on document elements |
| `batch` | Execute commands from a batch file |
| `dump` | Dump document structure as JSON |
| `merge` | Merge documents or apply templates |
| `validate` | Validate document structure |
| `raw` | Get raw XML of an element |
| `raw-set` | Set raw XML on an element |
| `config` | Get/set configuration |
| `help` | Show detailed help for a command |
| `import` | Import content from another file |
| `save` | Save the current document |
| `open` | Open document in default application |
| `close` | Close a document handle |
| `watch` | Start/stop real-time preview server |
| `skills` | List available skills |
| `load_skill` | Load a custom skill |
| `mcp` | Start MCP JSON-RPC server |
| `refresh` | Refresh internal state |
| `plugins` | List installed plugins |
| `install` | Install a plugin |
| `update-check` | Check for available updates |
| `add-part` | Add a document part/relationship |

### Global Options

| Option | Description |
|--------|-------------|
| `--json` | Output results as JSON envelope |
| `--version` | Show version information |
| `--help` | Show help for a command |

## Path Selector Syntax

OfficeCLI uses a CSS-like path selector to navigate document elements:

```
/                           Root element
/paragraph[1]                First paragraph
/paragraph[last]             Last paragraph
/table[2]/row[3]/cell[1]   First cell in 3rd row of 2nd table
/slide[1]/shape[2]          2nd shape on slide 1
/sheet[1]/cell[A1]          Cell A1 on sheet 1
/sheet[1]/range[A1:D10]     Cell range A1:D10
/section[1]/header          Header of first section
/body/paragraph              All paragraphs in body
/slide > shape              Direct child shapes of slide
```

### Supported Element Types for Add

#### Word (.docx) - 44 types
`paragraph`, `run`, `table`, `row`, `col`, `cell`, `tab`, `ptab`, `chart`, `picture`, `ole`, `comment`, `bookmark`, `hyperlink`, `section`, `footnote`, `endnote`, `toc`, `style`, `header`, `footer`, `pagebreak`, `sdt`, `watermark`, `textbox`, `shape`, `formfield`, `ins`, `del`, `moveto`, `movefrom`, `equation`, `field`, `symbol`, `break`, `numbering`, `indent`, `property`, `modify`, `restore`, `sectpr`, `bookmarkstart`, `bookmarkend`

#### Excel (.xlsx) - 34 types
`sheet`, `row`, `cell`, `namedrange`, `comment`, `validation`, `autofilter`, `conditional_format`, `conditional_format_cell`, `conditional_format_unique`, `conditional_format_duplicate`, `conditional_format_above_average`, `conditional_format_below_average`, `conditional_format_top10`, `conditional_format_bottom10`, `ole`, `picture`, `shape`, `table`, `chart`, `pivot_table`, `slicer`, `col`, `pagebreak`, `rowbreak`, `colbreak`, `sparkline`, `sort`, `protection`, `freeze`, `print_area`, `print_title`, `group`, `outline`

#### PowerPoint (.pptx) - 23 types
`slide`, `shape`, `picture`, `ole`, `chart`, `series`, `table`, `equation`, `notes`, `video`, `connector`, `group`, `placeholder`, `row`, `col`, `cell`, `animation`, `hyperlink`, `paragraph`, `run`, `3dmodel`, `transition`, `audio`

## Supported Properties for Set

### Common Properties
| Property | Description | Example |
|----------|-------------|---------|
| `text` | Text content | `--prop text="Hello"` |
| `bold` | Bold formatting | `--prop bold=true` |
| `italic` | Italic formatting | `--prop italic=true` |
| `underline` | Underline | `--prop underline=true` |
| `strikethrough` | Strikethrough | `--prop strikethrough=true` |
| `font-size` | Font size | `--prop font-size=14pt` |
| `font-name` / `font-family` | Font family | `--prop font-name=Arial` |
| `font-color` / `color` | Text color (hex) | `--prop font-color=FF0000` |
| `background-color` / `fill-color` | Background color | `--prop fill-color=FFFF00` |
| `alignment` / `align` | Text alignment | `--prop alignment=center` |
| `valign` | Vertical alignment | `--prop valign=middle` |
| `width` | Element width | `--prop width=200px` |
| `height` | Element height | `--prop height=100px` |
| `orientation` | Page orientation | `--prop orientation=landscape` |

### Excel-specific
| Property | Description | Example |
|----------|-------------|---------|
| `value` | Cell value | `--prop value="100"` |
| `number-format` | Number format | `--prop number-format=0.00` |
| `row-height` | Row height | `--prop row-height=25` |
| `col-width` | Column width | `--prop col-width=20` |
| `merge` | Merge cells | `--prop merge=true` |
| `wrap` | Text wrap | `--prop wrap=true` |

## Template Merging

OfficeCLI supports Jinja2-style template merging. Place `{{variable}}` placeholders in your document, then merge with data:

```bash
# Create a template document with placeholders like {{name}}, {{date}}, etc.
# Then merge with JSON data:
officecli merge template.docx --data '{"name": "Alice", "title": "Manager", "date": "2024-01-15"}'
```

You can also use complex Jinja2 features:
- Conditionals: `{% if condition %}...{% endif %}`
- Loops: `{% for item in items %}{{item.name}}{% endfor %}`
- Filters: `{{name | upper}}`

## Formula Evaluator

OfficeCLI includes a built-in Excel formula evaluator with 195+ functions:

### Categories
- **Math**: `SUM`, `AVERAGE`, `COUNT`, `MIN`, `MAX`, `ABS`, `ROUND`, `POWER`, `SQRT`, `LOG`, `EXP`, `MOD`, `CEILING`, `FLOOR`, `INT`, `TRUNC`, `SIGN`, `PRODUCT`, `QUOTIENT`, `AGGREGATE`
- **Trigonometric**: `SIN`, `COS`, `TAN`, `ASIN`, `ACOS`, `ATAN`, `ATAN2`, `RADIANS`, `DEGREES`, `SINH`, `COSH`, `TANH`, `PI`
- **Statistical**: `STDEV`, `STDEVP`, `VAR`, `VARP`, `MEDIAN`, `MODE`, `PERCENTILE`, `QUARTILE`, `RANK`, `LARGE`, `SMALL`, `COUNTIF`, `SUMIF`, `AVERAGEIF`, `COUNTIFS`, `SUMIFS`, `AVERAGEIFS`, `FREQUENCY`, `CORREL`, `FORECAST`, `TREND`, `GROWTH`, `INTERCEPT`, `SLOPE`, `RSQ`, `STEYX`
- **Financial**: `PMT`, `FV`, `PV`, `NPV`, `IRR`, `NPER`, `RATE`, `DB`, `DDB`, `SLN`, `SYD`, `VDB`, `EFFECT`, `NOMINAL`, `CUMIPMT`, `CUMPRINC`
- **String**: `CONCATENATE`, `LEFT`, `RIGHT`, `MID`, `LEN`, `UPPER`, `LOWER`, `TRIM`, `SUBSTITUTE`, `REPLACE`, `FIND`, `SEARCH`, `TEXT`, `VALUE`, `REPT`, `EXACT`, `CHAR`, `CODE`, `FIXED`
- **Date/Time**: `YEAR`, `MONTH`, `DAY`, `HOUR`, `MINUTE`, `SECOND`, `DATE`, `TIME`, `NOW`, `TODAY`, `DATEDIF`, `WEEKDAY`, `WEEKNUM`, `EDATE`, `EOMONTH`, `YEARFRAC`, `DAYS360`, `NETWORKDAYS`
- **Logical**: `IF`, `AND`, `OR`, `NOT`, `XOR`, `IFERROR`, `IFNA`, `SWITCH`, `IFS`
- **Information**: `ISBLANK`, `ISNUMBER`, `ISTEXT`, `ISERROR`, `ISNA`, `ISFORMULA`, `TYPE`, `N`, `NA`
- **Lookup/Reference**: `VLOOKUP`, `HLOOKUP`, `INDEX`, `MATCH`, `OFFSET`, `INDIRECT`, `ROW`, `COLUMN`, `ROWS`, `COLUMNS`, `ADDRESS`, `CHOOSE`, `TRANSPOSE`
- **Database**: `DSUM`, `DAVERAGE`, `DCOUNT`, `DCOUNTA`, `DMAX`, `DMIN`

## Project Structure

```
officecli-python/
├── pyproject.toml              # Project metadata and dependencies
├── README.md                   # This file
├── officecli/
│   ├── __init__.py             # Package init, version
│   ├── __main__.py             # Entry point for `python -m officecli`
│   ├── commands/
│   │   ├── cli.py              # Main CLI with 29 commands
│   │   ├── builtin_help.py     # Built-in help system
│   │   ├── install.py          # Plugin installation
│   │   ├── plugins.py          # Plugin management
│   │   ├── refresh.py          # State refresh
│   │   ├── resident.py         # Resident mode (long-running)
│   │   └── update_checker.py   # Version update checker
│   ├── core/
│   │   ├── document_handler.py # Base handler interface (IDocumentHandler)
│   │   ├── document_node.py    # Document tree node model
│   │   ├── exceptions.py      # Custom exceptions
│   │   ├── formula_evaluator.py # Excel formula engine (195+ functions)
│   │   ├── mcp_server.py       # MCP JSON-RPC server
│   │   ├── output_formatter.py # JSON/text output formatting
│   │   ├── parse_helpers.py    # Property/position parsing utilities
│   │   ├── template_merger.py  # Jinja2 template merging
│   │   ├── units.py            # EMU/PT/CM unit conversions
│   │   └── watch_server.py     # Flask real-time preview server
│   └── handlers/
│       ├── word_handler.py     # Word (.docx) handler
│       ├── excel_handler.py    # Excel (.xlsx) handler
│       ├── pptx_handler.py     # PowerPoint (.pptx) handler
│       ├── word_extensions/    # 15 Word extension modules
│       │   ├── bookmarks.py    # Bookmark management
│       │   ├── comments.py     # Comment management
│       │   ├── equations.py    # Equation insertion
│       │   ├── fields.py       # Word field codes
│       │   ├── footnotes.py    # Footnote/endnote management
│       │   ├── form_fields.py  # Form field handling
│       │   ├── headers_footers.py # Header/footer management
│       │   ├── hyperlinks.py   # Hyperlink management
│       │   ├── i18n.py         # Internationalization
│       │   ├── images.py       # Image insertion
│       │   ├── sdt.py          # Structured document tags
│       │   ├── sections.py     # Section/page setup
│       │   ├── styles.py       # Style management
│       │   ├── toc.py          # Table of contents
│       │   └── watermark.py    # Watermark insertion
│       ├── excel_extensions/   # 12 Excel extension modules
│       │   ├── autofilter.py   # Auto-filter management
│       │   ├── conditional_format.py # Conditional formatting
│       │   ├── images.py       # Image insertion
│       │   ├── named_ranges.py # Named range management
│       │   ├── pivot_table.py  # Pivot table management
│       │   ├── print_settings.py # Print area/title settings
│       │   ├── protection.py   # Sheet/workbook protection
│       │   ├── shapes.py       # Shape management
│       │   ├── slicer.py       # Slicer management
│       │   ├── sort.py         # Data sorting
│       │   ├── sparklines.py   # Sparkline management
│       │   └── validation.py   # Data validation
│       └── pptx_extensions/    # 16 PPTX extension modules
│           ├── animations.py    # Animation effects
│           ├── comments_rtl.py  # Comments and RTL text
│           ├── connectors.py   # Connector shapes
│           ├── equations.py    # Equation insertion
│           ├── effects.py      # Shape effects
│           ├── hyperlinks.py   # Hyperlink management
│           ├── media.py        # Audio/video media
│           ├── notes_rtl.py    # Speaker notes and RTL
│           ├── ole.py          # OLE objects
│           ├── picture_effects.py # Picture effects
│           ├── picture_fill.py  # Picture fill
│           ├── placeholders.py # Placeholder management
│           ├── shape_fill.py   # Shape fill
│           ├── slide_header_footer.py # Slide headers/footers
│           ├── themes.py       # Theme management
│           ├── transitions.py  # Slide transitions
│           └── zoom.py         # Slide zoom settings
```

## Running as Python Module

```bash
# Run directly with python -m
python -m officecli create test.docx

# Run with JSON output
python -m officecli --json view test.docx stats

# Run with verbose output
python -m officecli --verbose create test.xlsx
```

## Use Cases

### For AI Agents
```bash
# Create a formatted report
officecli create report.docx --title "AI Report"
officecli add report.docx / --type paragraph --prop text="Executive Summary"
officecli add report.docx / --type paragraph --prop bold=true --prop font-size=16pt --prop text="Q4 Results"
officecli add report.docx / --type table --prop rows=5 --prop cols=3

# Batch mode for multi-step operations
echo 'create output.docx
add output.docx / --type paragraph --prop text="Title"
add output.docx / --type paragraph --prop text="Content"' | officecli batch -
```

### For Automation/CI
```bash
# Validate documents in a pipeline
officecli validate report.docx

# Generate reports from templates
officecli merge template.docx --data @report_data.json -o report_$(date +%Y%m%d).docx

# Extract data from spreadsheets
officecli --json get data.xlsx /sheet[1]/cell[A1] > cell_value.json
```

### For Document Processing
```bash
# Bulk find and replace
officecli set document.docx / --find "CompanyA" --replace "CompanyB"

# Reformat all paragraphs
officecli set document.docx /paragraph --prop font-name=Calibri --prop font-size=11pt

# Extract all images
officecli query document.docx picture | jq '.[].path'
```

## Configuration

Configuration is managed through the `config` command:

```bash
# View current configuration
officecli config

# Set a configuration value
officecli config set editor.theme dark
```

## Dependencies

| Package | Version | Purpose |
|---------|---------|---------|
| `python-docx` | >=1.0.0 | Read/write .docx files |
| `openpyxl` | >=3.1.0 | Read/write .xlsx files |
| `python-pptx` | >=1.0.0 | Read/write .pptx files |
| `lxml` | >=4.9.0 | XML processing |
| `Jinja2` | >=3.1.0 | Template merging |
| `click` | >=8.1.0 | CLI framework |
| `flask` (optional) | >=3.0.0 | Watch server |

## Contact
Email：2229029156@qq.com

## License

Apache License 2.0 - See [LICENSE](LICENSE) for details.

