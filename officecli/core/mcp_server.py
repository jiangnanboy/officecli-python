"""
MCP (Model Context Protocol) server for OfficeCLI.

Exposes document operations as tools via the JSON-RPC 2.0 protocol over
stdin/stdout, making OfficeCLI usable from AI coding assistants such as
Claude Code, Cursor, and Windsurf.

The server implements the MCP specification (``2024-11-05`` protocol version)
and registers the following tools:

    - ``officecli_create``   – create a blank document
    - ``officecli_view``     – view document content
    - ``officecli_get``      – get element at path
    - ``officecli_set``      – set properties on element
    - ``officecli_add``      – add element to document
    - ``officecli_remove``   – remove element from document
    - ``officecli_query``    – query elements with CSS-like selector
    - ``officecli_merge``    – merge template with data
    - ``officecli_batch``    – execute batch operations
    - ``officecli_validate`` – validate document

Usage (from Claude Code / Cursor)::

    # In your MCP settings, configure the server command:
    {
        "command": "python",
        "args": ["-m", "officecli.core.mcp_server"]
    }

Or run directly::

    echo '{"jsonrpc":"2.0","id":1,"method":"initialize","params":{}}' | python -m officecli.core.mcp_server
"""

from __future__ import annotations

import json
import os
import sys
import traceback
from datetime import datetime
from typing import Any, Dict, List, Optional


# ---------------------------------------------------------------------------
# Version
# ---------------------------------------------------------------------------

_SERVER_NAME = "officecli"
_SERVER_VERSION = "0.1.0"
_PROTOCOL_VERSION = "2024-11-05"


# ---------------------------------------------------------------------------
# Tool definitions
# ---------------------------------------------------------------------------

def _get_tools() -> List[Dict[str, Any]]:
    """Return the list of tool definitions exposed by this MCP server."""
    return [
        {
            "name": "officecli_create",
            "description": (
                "Create a blank Office document (.docx, .xlsx, or .pptx). "
                "Optionally set a title for the document."
            ),
            "inputSchema": {
                "type": "object",
                "properties": {
                    "file": {
                        "type": "string",
                        "description": "Output file path for the new document.",
                    },
                    "type": {
                        "type": "string",
                        "enum": ["docx", "xlsx", "pptx"],
                        "description": "Type of document to create.",
                    },
                    "title": {
                        "type": "string",
                        "description": "Optional title for the new document.",
                    },
                },
                "required": ["file", "type"],
            },
        },
        {
            "name": "officecli_view",
            "description": (
                "View document content in various modes.  Modes: "
                "'text' (plain text), 'annotated' (with style/format info), "
                "'outline' (structural overview), 'stats' (statistics), "
                "'issues' (detect problems)."
            ),
            "inputSchema": {
                "type": "object",
                "properties": {
                    "file": {
                        "type": "string",
                        "description": "Path to the document file.",
                    },
                    "mode": {
                        "type": "string",
                        "enum": ["text", "annotated", "outline", "stats", "issues"],
                        "default": "text",
                        "description": "View mode.",
                    },
                    "max_lines": {
                        "type": "integer",
                        "description": "Maximum number of lines to return.",
                    },
                },
                "required": ["file"],
            },
        },
        {
            "name": "officecli_get",
            "description": (
                "Get an element at a specific path in the document tree. "
                "Returns a DocumentNode with text, formatting, and children."
            ),
            "inputSchema": {
                "type": "object",
                "properties": {
                    "file": {
                        "type": "string",
                        "description": "Path to the document file.",
                    },
                    "path": {
                        "type": "string",
                        "description": (
                            "Document path, e.g. '/body/p[1]', '/slide[1]/shape[2]', "
                            "'/sheet[1]/cell[A1]'"
                        ),
                    },
                    "depth": {
                        "type": "integer",
                        "default": 1,
                        "description": "How many levels of children to include.",
                    },
                },
                "required": ["file", "path"],
            },
        },
        {
            "name": "officecli_set",
            "description": (
                "Set properties on a document element at the given path. "
                "Returns the list of properties that were successfully changed."
            ),
            "inputSchema": {
                "type": "object",
                "properties": {
                    "file": {
                        "type": "string",
                        "description": "Path to the document file.",
                    },
                    "path": {
                        "type": "string",
                        "description": "Path to the target element.",
                    },
                    "props": {
                        "type": "object",
                        "description": (
                            "Key-value pairs of properties to set, e.g. "
                            "{'text': 'Hello', 'bold': true, 'fontSize': '14pt'}."
                        ),
                    },
                },
                "required": ["file", "path", "props"],
            },
        },
        {
            "name": "officecli_add",
            "description": (
                "Add a new element to the document at the specified parent path. "
                "Returns the path of the newly created element."
            ),
            "inputSchema": {
                "type": "object",
                "properties": {
                    "file": {
                        "type": "string",
                        "description": "Path to the document file.",
                    },
                    "parent_path": {
                        "type": "string",
                        "description": "Path to the parent element.",
                    },
                    "type": {
                        "type": "string",
                        "description": (
                            "Type of element to add, e.g. 'paragraph', 'slide', "
                            "'shape', 'table', 'row', 'cell'."
                        ),
                    },
                    "props": {
                        "type": "object",
                        "description": "Initial properties for the new element.",
                    },
                },
                "required": ["file", "parent_path", "type"],
            },
        },
        {
            "name": "officecli_remove",
            "description": (
                "Remove an element from the document at the specified path. "
                "Returns the path of the removed element, or null if not found."
            ),
            "inputSchema": {
                "type": "object",
                "properties": {
                    "file": {
                        "type": "string",
                        "description": "Path to the document file.",
                    },
                    "path": {
                        "type": "string",
                        "description": "Path to the element to remove.",
                    },
                },
                "required": ["file", "path"],
            },
        },
        {
            "name": "officecli_query",
            "description": (
                "Query elements in the document using a CSS-like selector. "
                "Examples: 'paragraph', 'paragraph[style=Heading1]', "
                "'slide', 'cell[type=formula]', 'shape:contains(text)'."
            ),
            "inputSchema": {
                "type": "object",
                "properties": {
                    "file": {
                        "type": "string",
                        "description": "Path to the document file.",
                    },
                    "selector": {
                        "type": "string",
                        "description": "CSS-like selector string.",
                    },
                },
                "required": ["file", "selector"],
            },
        },
        {
            "name": "officecli_merge",
            "description": (
                "Merge a template document with data.  Replaces {{key}} "
                "placeholders in the template with values from the data dict. "
                "Supports Jinja2 template syntax including loops and conditions."
            ),
            "inputSchema": {
                "type": "object",
                "properties": {
                    "template": {
                        "type": "string",
                        "description": "Path to the template document.",
                    },
                    "output": {
                        "type": "string",
                        "description": "Path for the output (merged) document.",
                    },
                    "data": {
                        "type": "object",
                        "description": "Dictionary of replacement values.",
                    },
                },
                "required": ["template", "output", "data"],
            },
        },
        {
            "name": "officecli_batch",
            "description": (
                "Execute a batch of operations on a document atomically. "
                "Each operation is a dict with 'action' key ('get', 'set', "
                "'add', 'remove') and relevant parameters."
            ),
            "inputSchema": {
                "type": "object",
                "properties": {
                    "file": {
                        "type": "string",
                        "description": "Path to the document file.",
                    },
                    "operations": {
                        "type": "array",
                        "items": {
                            "type": "object",
                            "properties": {
                                "action": {
                                    "type": "string",
                                    "enum": ["get", "set", "add", "remove"],
                                },
                            },
                        },
                        "description": "List of operation dictionaries.",
                    },
                },
                "required": ["file", "operations"],
            },
        },
        {
            "name": "officecli_validate",
            "description": (
                "Run validation checks on a document.  Returns a list of "
                "issues found (empty list if the document is valid)."
            ),
            "inputSchema": {
                "type": "object",
                "properties": {
                    "file": {
                        "type": "string",
                        "description": "Path to the document file.",
                    },
                },
                "required": ["file"],
            },
        },
    ]


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _detect_file_type(file_path: str) -> str:
    """Detect document type from file extension."""
    ext = os.path.splitext(file_path)[1].lower()
    type_map = {".docx": "docx", ".xlsx": "xlsx", ".pptx": "pptx"}
    ft = type_map.get(ext)
    if ft is None:
        raise ValueError(
            f"Unsupported file type '{ext}'.  "
            f"Supported: {', '.join(type_map)}"
        )
    return ft


def _open_handler(file_path: str, file_type: str, editable: bool = True):
    """Open the appropriate document handler."""
    if file_type == "docx":
        from ..handlers.word_handler import WordHandler
        return WordHandler(file_path, editable=editable)
    elif file_type == "xlsx":
        from ..handlers.excel_handler import ExcelHandler
        return ExcelHandler(file_path, editable=editable)
    elif file_type == "pptx":
        from ..handlers.pptx_handler import PptxHandler
        return PptxHandler(file_path, editable=editable)
    raise ValueError(f"Unknown file type: {file_type}")


def _result_content(text: str = "", mime: str = "text/plain") -> List[Dict[str, Any]]:
    """Build a standard MCP ``result.content`` list."""
    return [{"type": "text", "text": text}]


def _error_content(message: str) -> List[Dict[str, Any]]:
    """Build an MCP error content list."""
    return [{"type": "text", "text": f"Error: {message}"}]


# ---------------------------------------------------------------------------
# Tool implementations
# ---------------------------------------------------------------------------

def _tool_create(args: Dict[str, Any]) -> List[Dict[str, Any]]:
    """Create a blank document."""
    file_path = args["file"]
    doc_type = args["type"]
    title = args.get("title", "")

    # Ensure parent directory exists
    parent = os.path.dirname(file_path)
    if parent:
        os.makedirs(parent, exist_ok=True)

    if doc_type == "docx":
        from docx import Document
        doc = Document()
        if title:
            doc.add_heading(title, level=1)
        doc.save(file_path)

    elif doc_type == "xlsx":
        from openpyxl import Workbook
        wb = Workbook()
        if title:
            ws = wb.active
            ws.title = title[:31]  # sheet name max 31 chars
        wb.save(file_path)

    elif doc_type == "pptx":
        from pptx import Presentation
        prs = Presentation()
        if title:
            slide_layout = prs.slide_layouts[0]  # Title slide
            slide = prs.slides.add_slide(slide_layout)
            for ph in slide.placeholders:
                if ph.placeholder_format.idx == 0:
                    ph.text = title
        prs.save(file_path)

    else:
        return _error_content(f"Unsupported document type: {doc_type}")

    return _result_content(
        f"Created {doc_type} document: {file_path}"
    )


def _tool_view(args: Dict[str, Any]) -> List[Dict[str, Any]]:
    """View document content."""
    file_path = args["file"]
    mode = args.get("mode", "text")
    max_lines = args.get("max_lines")

    file_type = _detect_file_type(file_path)
    handler = _open_handler(file_path, file_type, editable=False)
    try:
        if mode == "text":
            result = handler.view_as_text(max_lines=max_lines)
        elif mode == "annotated":
            result = handler.view_as_annotated(max_lines=max_lines)
        elif mode == "outline":
            result = handler.view_as_outline()
        elif mode == "stats":
            stats = handler.view_as_stats()
            # Pretty-print the stats dict
            result = json.dumps(stats, indent=2, ensure_ascii=False)
        elif mode == "issues":
            issues = handler.view_as_issues()
            if not issues:
                result = "No issues found."
            else:
                lines = [f"[{i.get('severity', '?')}] {i['type']}: {i['message']}" for i in issues]
                result = "\n".join(lines)
        else:
            return _error_content(f"Unknown view mode: {mode}")

        return _result_content(result)
    finally:
        handler.close()


def _tool_get(args: Dict[str, Any]) -> List[Dict[str, Any]]:
    """Get an element at a path."""
    file_path = args["file"]
    path = args["path"]
    depth = args.get("depth", 1)

    file_type = _detect_file_type(file_path)
    handler = _open_handler(file_path, file_type, editable=False)
    try:
        node = handler.get(path, depth=depth)
        return _result_content(node.to_json())
    finally:
        handler.close()


def _tool_set(args: Dict[str, Any]) -> List[Dict[str, Any]]:
    """Set properties on an element."""
    file_path = args["file"]
    path = args["path"]
    props = args.get("props", {})

    file_type = _detect_file_type(file_path)
    handler = _open_handler(file_path, file_type, editable=True)
    try:
        changed = handler.set_props(path, props)
        handler.save()
        handler.close()
        return _result_content(
            f"Properties set on {path}. Changed: {changed if changed else 'none'}"
        )
    except Exception as exc:
        handler.close()
        return _error_content(str(exc))


def _tool_add(args: Dict[str, Any]) -> List[Dict[str, Any]]:
    """Add an element to the document."""
    file_path = args["file"]
    parent_path = args["parent_path"]
    elem_type = args["type"]
    props = args.get("props")

    file_type = _detect_file_type(file_path)
    handler = _open_handler(file_path, file_type, editable=True)
    try:
        new_path = handler.add(
            parent_path,
            type=elem_type,
            properties=props,
        )
        handler.save()
        handler.close()
        return _result_content(f"Added {elem_type} at {new_path}")
    except Exception as exc:
        handler.close()
        return _error_content(str(exc))


def _tool_remove(args: Dict[str, Any]) -> List[Dict[str, Any]]:
    """Remove an element from the document."""
    file_path = args["file"]
    path = args["path"]

    file_type = _detect_file_type(file_path)
    handler = _open_handler(file_path, file_type, editable=True)
    try:
        removed_path = handler.remove(path)
        handler.save()
        handler.close()
        msg = f"Removed {removed_path}" if removed_path else "Nothing was removed"
        return _result_content(msg)
    except Exception as exc:
        handler.close()
        return _error_content(str(exc))


def _tool_query(args: Dict[str, Any]) -> List[Dict[str, Any]]:
    """Query elements with a CSS-like selector."""
    file_path = args["file"]
    selector = args["selector"]

    file_type = _detect_file_type(file_path)
    handler = _open_handler(file_path, file_type, editable=False)
    try:
        nodes = handler.query(selector)
        if not nodes:
            return _result_content(
                f"No elements found matching selector: {selector}"
            )

        # Build a summary of results
        lines = [f"Found {len(nodes)} element(s) matching '{selector}':\n"]
        for node in nodes:
            preview = node.preview or node.text or ""
            preview = preview[:80] + ("..." if len(preview) > 80 else "")
            line = f"  {node.path} [{node.type}]"
            if preview:
                line += f" — {preview}"
            lines.append(line)

        return _result_content("\n".join(lines))
    finally:
        handler.close()


def _tool_merge(args: Dict[str, Any]) -> List[Dict[str, Any]]:
    """Merge a template with data."""
    template_path = args["template"]
    output_path = args["output"]
    data = args.get("data", {})

    try:
        from ..core.template_merger import merge_template
    except ImportError as exc:
        return _error_content(
            f"Template merger not available: {exc}"
        )

    try:
        count = merge_template(template_path, output_path, data)
        return _result_content(
            f"Merged template: {count} placeholders replaced. "
            f"Output: {output_path}"
        )
    except Exception as exc:
        return _error_content(str(exc))


def _tool_batch(args: Dict[str, Any]) -> List[Dict[str, Any]]:
    """Execute batch operations."""
    file_path = args["file"]
    operations = args.get("operations", [])

    file_type = _detect_file_type(file_path)
    handler = _open_handler(file_path, file_type, editable=True)
    try:
        results = handler.batch(operations)
        handler.save()
        handler.close()

        # Summarise results
        lines = [f"Executed {len(results)} operation(s):\n"]
        for i, result in enumerate(results):
            status = "OK" if result.get("success") else "FAILED"
            lines.append(f"  [{i+1}] {status}: {result.get('message', '')}")

        return _result_content("\n".join(lines))
    except Exception as exc:
        handler.close()
        return _error_content(str(exc))


def _tool_validate(args: Dict[str, Any]) -> List[Dict[str, Any]]:
    """Validate a document."""
    file_path = args["file"]

    file_type = _detect_file_type(file_path)
    handler = _open_handler(file_path, file_type, editable=False)
    try:
        issues = handler.view_as_issues()
        handler.close()

        if not issues:
            return _result_content("Document is valid — no issues found.")

        lines = [f"Found {len(issues)} issue(s):\n"]
        for issue in issues:
            severity = issue.get("severity", "?")
            itype = issue.get("type", "unknown")
            path = issue.get("path", "")
            message = issue.get("message", "")
            lines.append(f"  [{severity}] {itype} ({path}): {message}")

        return _result_content("\n".join(lines))
    finally:
        handler.close()


# ---------------------------------------------------------------------------
# Tool dispatch
# ---------------------------------------------------------------------------

_TOOL_DISPATCH: Dict[str, Any] = {
    "officecli_create": _tool_create,
    "officecli_view": _tool_view,
    "officecli_get": _tool_get,
    "officecli_set": _tool_set,
    "officecli_add": _tool_add,
    "officecli_remove": _tool_remove,
    "officecli_query": _tool_query,
    "officecli_merge": _tool_merge,
    "officecli_batch": _tool_batch,
    "officecli_validate": _tool_validate,
}


# ---------------------------------------------------------------------------
# MCP Server
# ---------------------------------------------------------------------------

class McpServer:
    """MCP (Model Context Protocol) server for OfficeCLI.

    Implements the JSON-RPC 2.0 protocol over stdin/stdout, exposing
    document operations as MCP tools.  This allows AI assistants such as
    Claude Code and Cursor to create, read, modify, and validate Office
    documents.

    Supported MCP methods:

    * ``initialize``      – protocol handshake
    * ``notifications/initialized`` – acknowledged (no-op)
    * ``tools/list``      – list available tools
    * ``tools/call``      – execute a tool

    Example session::

        >>> import json
        >>> req = {"jsonrpc":"2.0","id":1,"method":"initialize","params":{}}
        >>> resp = server.handle_request(req)
        >>> print(json.dumps(resp))
        {"jsonrpc":"2.0","id":1,"result":{"protocolVersion":"2024-11-05",...}}
    """

    def __init__(self) -> None:
        self._tools = _get_tools()

    # ------------------------------------------------------------------
    # JSON-RPC helpers
    # ------------------------------------------------------------------

    @staticmethod
    def _ok(req_id: Any, result: Any) -> Dict[str, Any]:
        """Build a JSON-RPC success response."""
        return {
            "jsonrpc": "2.0",
            "id": req_id,
            "result": result,
        }

    @staticmethod
    def _err(req_id: Any, code: int, message: str, data: Any = None) -> Dict[str, Any]:
        """Build a JSON-RPC error response."""
        error: Dict[str, Any] = {"code": code, "message": message}
        if data is not None:
            error["data"] = data
        return {
            "jsonrpc": "2.0",
            "id": req_id,
            "error": error,
        }

    # ------------------------------------------------------------------
    # Request handling
    # ------------------------------------------------------------------

    def handle_request(self, request: Dict[str, Any]) -> Dict[str, Any]:
        """Handle a single JSON-RPC request.

        Parameters:
            request: A JSON-RPC 2.0 request dictionary.

        Returns:
            A JSON-RPC 2.0 response dictionary.
        """
        method = request.get("method", "")
        params = request.get("params", {})
        req_id = request.get("id")

        # --- initialize ---
        if method == "initialize":
            return self._ok(req_id, {
                "protocolVersion": _PROTOCOL_VERSION,
                "capabilities": {
                    "tools": {},
                },
                "serverInfo": {
                    "name": _SERVER_NAME,
                    "version": _SERVER_VERSION,
                },
            })

        # --- notifications/initialized (no response) ---
        if method == "notifications/initialized":
            # This is a notification; MCP spec says no response needed.
            # But since we're using JSON-RPC over line-delimited JSON,
            # we should not send a response.  We signal this by returning None.
            return None  # type: ignore[return-value]

        # --- ping (for keepalive) ---
        if method == "ping":
            return self._ok(req_id, {})

        # --- tools/list ---
        if method == "tools/list":
            return self._ok(req_id, {"tools": self._tools})

        # --- tools/call ---
        if method == "tools/call":
            return self._handle_tool_call(req_id, params)

        # --- unknown method ---
        return self._err(req_id, -32601, f"Method not found: {method}")

    def _handle_tool_call(
        self,
        req_id: Any,
        params: Dict[str, Any],
    ) -> Dict[str, Any]:
        """Dispatch a ``tools/call`` request to the appropriate tool."""
        tool_name = params.get("name", "")
        arguments = params.get("arguments", {})

        tool_fn = _TOOL_DISPATCH.get(tool_name)
        if tool_fn is None:
            return self._err(
                req_id,
                -32601,
                f"Unknown tool: {tool_name}",
            )

        try:
            content = tool_fn(arguments)
            return self._ok(req_id, {
                "content": content,
            })
        except FileNotFoundError as exc:
            return self._err(
                req_id, -32602,
                f"File not found: {exc}",
            )
        except ValueError as exc:
            return self._err(
                req_id, -32602,
                f"Invalid argument: {exc}",
            )
        except Exception as exc:
            return self._err(
                req_id, -32603,
                f"Internal error: {exc}",
                data={"traceback": traceback.format_exc()},
            )

    # ------------------------------------------------------------------
    # Main loop
    # ------------------------------------------------------------------

    def run(self) -> None:
        """Run the MCP server, reading JSON-RPC requests from stdin
        and writing responses to stdout.

        Each line on stdin must be a complete JSON object.  The server
        runs until EOF is received on stdin.
        """
        # Write MCP startup log to stderr (not stdout, which is for JSON-RPC)
        print(
            f"[MCP] {_SERVER_NAME} v{_SERVER_VERSION} "
            f"(protocol {_PROTOCOL_VERSION})",
            file=sys.stderr,
        )

        for line in sys.stdin:
            line = line.strip()
            if not line:
                continue

            try:
                request = json.loads(line)
            except json.JSONDecodeError as exc:
                print(
                    json.dumps(self._err(None, -32700, f"Parse error: {exc}")),
                    flush=True,
                )
                continue

            try:
                response = self.handle_request(request)
            except Exception as exc:
                response = self._err(
                    request.get("id"),
                    -32603,
                    f"Internal error: {exc}",
                    data={"traceback": traceback.format_exc()},
                )

            # Notifications get no response (None return)
            if response is not None:
                print(json.dumps(response, ensure_ascii=False), flush=True)


# ---------------------------------------------------------------------------
# CLI entry point
# ---------------------------------------------------------------------------

def main() -> None:
    """Entry point for ``python -m officecli.core.mcp_server``."""
    server = McpServer()
    server.run()


if __name__ == "__main__":
    main()
