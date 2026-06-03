"""
OfficeCLI Core - Core interfaces, models, and exceptions.

Re-exports all public symbols for convenient imports:
    from officecli.core import CliException, DocumentNode, IDocumentHandler
"""

from .document_handler import IDocumentHandler
from .document_node import DocumentNode
from .exceptions import (
    CliException,
    CorruptFileException,
    FileLockedException,
    FileNotFoundException,
    InvalidPathException,
    InvalidSelectorException,
    InvalidValueException,
    MissingPropertyException,
    NotFoundException,
    UnsupportedPropertyException,
    UnsupportedTypeException,
    format_error_response,
)

__all__ = [
    "IDocumentHandler",
    "DocumentNode",
    "CliException",
    "NotFoundException",
    "InvalidValueException",
    "UnsupportedPropertyException",
    "InvalidPathException",
    "UnsupportedTypeException",
    "MissingPropertyException",
    "FileNotFoundException",
    "FileLockedException",
    "InvalidSelectorException",
    "CorruptFileException",
    "format_error_response",
]
