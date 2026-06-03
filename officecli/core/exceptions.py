"""
Custom exceptions for OfficeCLI.

Provides :class:`CliException` as the base for all user-facing errors, a
catalogue of well-known error codes, and a helper to format error responses
as JSON envelopes.
"""

from __future__ import annotations

import json
from typing import Any, Dict, Optional


# ---------------------------------------------------------------------------
# Well-known error codes
# ---------------------------------------------------------------------------

class ErrorCode:
    """Catalogue of error codes used across OfficeCLI."""

    NOT_FOUND = "not_found"
    INVALID_VALUE = "invalid_value"
    UNSUPPORTED_PROPERTY = "unsupported_property"
    INVALID_PATH = "invalid_path"
    UNSUPPORTED_TYPE = "unsupported_type"
    MISSING_PROPERTY = "missing_property"
    FILE_NOT_FOUND = "file_not_found"
    FILE_LOCKED = "file_locked"
    INVALID_SELECTOR = "invalid_selector"
    CORRUPT_FILE = "corrupt_file"
    PERMISSION_DENIED = "permission_denied"
    UNKNOWN_ERROR = "unknown_error"


# ---------------------------------------------------------------------------
# Exception class
# ---------------------------------------------------------------------------

class CliException(Exception):
    """Base exception for all OfficeCLI errors.

    Attributes:
        code:       Machine-readable error code (e.g. ``"not_found"``).
        suggestion: Human-readable suggestion for how to fix the issue.
        help_text:  Extended help / documentation reference.
    """

    def __init__(
        self,
        message: str,
        code: str = ErrorCode.UNKNOWN_ERROR,
        suggestion: str = "",
        help_text: str = "",
    ) -> None:
        super().__init__(message)
        self.code: str = code
        self.suggestion: str = suggestion
        self.help_text: str = help_text

    def to_dict(self) -> Dict[str, Any]:
        """Return the exception as a plain dictionary (for JSON serialisation)."""
        d: Dict[str, Any] = {
            "success": False,
            "error": {
                "code": self.code,
                "message": str(self),
            },
        }
        if self.suggestion:
            d["error"]["suggestion"] = self.suggestion
        if self.help_text:
            d["error"]["help"] = self.help_text
        return d


# ---------------------------------------------------------------------------
# Convenience subclasses
# ---------------------------------------------------------------------------

class NotFoundException(CliException):
    """Raised when a requested path, node, or resource is not found."""

    def __init__(self, path: str = "", message: str = "") -> None:
        msg = message or f"Path or resource not found: {path}"
        super().__init__(
            msg,
            code=ErrorCode.NOT_FOUND,
            suggestion="Check the path and try again.",
        )


class InvalidValueException(CliException):
    """Raised when a value fails validation."""

    def __init__(self, value: Any = "", reason: str = "") -> None:
        msg = f"Invalid value: {value}"
        if reason:
            msg += f" — {reason}"
        super().__init__(
            msg,
            code=ErrorCode.INVALID_VALUE,
        )


class UnsupportedPropertyException(CliException):
    """Raised when a property is not supported for the target node type."""

    def __init__(self, prop: str = "", node_type: str = "") -> None:
        msg = f"Unsupported property: {prop}"
        if node_type:
            msg += f" for node type '{node_type}'"
        super().__init__(
            msg,
            code=ErrorCode.UNSUPPORTED_PROPERTY,
        )


class InvalidPathException(CliException):
    """Raised when a path string cannot be parsed or navigated."""

    def __init__(self, path: str = "", reason: str = "") -> None:
        msg = f"Invalid path: {path}"
        if reason:
            msg += f" — {reason}"
        super().__init__(
            msg,
            code=ErrorCode.INVALID_PATH,
        )


class UnsupportedTypeException(CliException):
    """Raised when an operation is applied to an unsupported node type."""

    def __init__(self, node_type: str = "", operation: str = "") -> None:
        msg = f"Unsupported type: {node_type}"
        if operation:
            msg += f" for operation '{operation}'"
        super().__init__(
            msg,
            code=ErrorCode.UNSUPPORTED_TYPE,
        )


class MissingPropertyException(CliException):
    """Raised when a required property is missing."""

    def __init__(self, prop: str = "", context: str = "") -> None:
        msg = f"Missing required property: {prop}"
        if context:
            msg += f" (context: {context})"
        super().__init__(
            msg,
            code=ErrorCode.MISSING_PROPERTY,
        )


class FileNotFoundException(CliException):
    """Raised when a file cannot be found on disk."""

    def __init__(self, path: str = "") -> None:
        super().__init__(
            f"File not found: {path}",
            code=ErrorCode.FILE_NOT_FOUND,
            suggestion="Check that the file exists and the path is correct.",
        )


class FileLockedException(CliException):
    """Raised when a file is locked by another process."""

    def __init__(self, path: str = "") -> None:
        super().__init__(
            f"File is locked: {path}",
            code=ErrorCode.FILE_LOCKED,
            suggestion="Close the file in other applications and try again.",
        )


class InvalidSelectorException(CliException):
    """Raised when a query selector cannot be parsed."""

    def __init__(self, selector: str = "", reason: str = "") -> None:
        msg = f"Invalid selector: {selector}"
        if reason:
            msg += f" — {reason}"
        super().__init__(
            msg,
            code=ErrorCode.INVALID_SELECTOR,
        )


class CorruptFileException(CliException):
    """Raised when a file appears to be corrupt or not a valid Office format."""

    def __init__(self, path: str = "", reason: str = "") -> None:
        msg = f"File is corrupt or not a valid Office document: {path}"
        if reason:
            msg += f" — {reason}"
        super().__init__(
            msg,
            code=ErrorCode.CORRUPT_FILE,
            suggestion="Try opening and re-saving the file in its native application.",
        )


# ---------------------------------------------------------------------------
# Error formatting helper
# ---------------------------------------------------------------------------

def format_error_response(
    code: str,
    message: str,
    suggestion: str = "",
    help_text: str = "",
) -> str:
    """Build a JSON error envelope string.

    Args:
        code:       Machine-readable error code.
        message:    Human-readable error message.
        suggestion: Optional fix suggestion.
        help_text:  Optional extended help text.

    Returns:
        JSON string with the structure::

            {
                "success": false,
                "error": {
                    "code": "<code>",
                    "message": "<message>",
                    "suggestion": "<suggestion>",
                    "help": "<help_text>"
                }
            }
    """
    error_obj: Dict[str, str] = {
        "code": code,
        "message": message,
    }
    if suggestion:
        error_obj["suggestion"] = suggestion
    if help_text:
        error_obj["help"] = help_text

    envelope: Dict[str, Any] = {
        "success": False,
        "error": error_obj,
    }
    return json.dumps(envelope, ensure_ascii=False, indent=2)
