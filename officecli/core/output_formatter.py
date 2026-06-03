"""
Output formatting utilities for OfficeCLI.

Provides helpers to wrap results, errors, and raw text in consistent
JSON / plain-text envelopes suitable for CLI consumption and piping.
"""

from __future__ import annotations

import json
from typing import Any, Dict, Optional


# ---------------------------------------------------------------------------
# JSON envelope
# ---------------------------------------------------------------------------

def format_json(data: Any, *, success: bool = True) -> str:
    """Wrap *data* in a ``{"success": bool, "data": ...}`` envelope.

    Args:
        data:    Any JSON-serialisable value.
        success: Whether the operation succeeded.

    Returns:
        A pretty-printed JSON string.
    """
    envelope: Dict[str, Any] = {"success": success}
    if success:
        envelope["data"] = data
    else:
        # When success is False, data is treated as error info.
        envelope["error"] = data
    return json.dumps(envelope, ensure_ascii=False, indent=2)


# ---------------------------------------------------------------------------
# Plain text
# ---------------------------------------------------------------------------

def format_text(text: str) -> str:
    """Return *text* as-is (identity helper for a consistent API).

    This is useful when a caller holds a format specifier (e.g. ``"json"`` or
    ``"text"``) and needs a single dispatch point.

    Args:
        text: The plain text to return.

    Returns:
        The same string, stripped of trailing whitespace.
    """
    return text.rstrip()


# ---------------------------------------------------------------------------
# Success envelope
# ---------------------------------------------------------------------------

def format_envelope(text: str) -> str:
    """Wrap *text* in a minimal success envelope.

    Returns::

        {"success": true, "message": "<text>"}

    Args:
        text: Human-readable message.

    Returns:
        JSON string.
    """
    return json.dumps(
        {"success": True, "message": text},
        ensure_ascii=False,
        indent=2,
    )


# ---------------------------------------------------------------------------
# Error envelope
# ---------------------------------------------------------------------------

def format_error(
    message: str,
    code: str = "unknown_error",
    suggestion: str = "",
) -> str:
    """Build a JSON error envelope.

    Returns::

        {
            "success": false,
            "error": {
                "code": "<code>",
                "message": "<message>",
                "suggestion": "<suggestion>"
            }
        }

    Args:
        message:    Human-readable error description.
        code:       Machine-readable error code.
        suggestion: Optional hint for resolving the issue.

    Returns:
        JSON string.
    """
    error_obj: Dict[str, str] = {
        "code": code,
        "message": message,
    }
    if suggestion:
        error_obj["suggestion"] = suggestion

    envelope: Dict[str, Any] = {
        "success": False,
        "error": error_obj,
    }
    return json.dumps(envelope, ensure_ascii=False, indent=2)
