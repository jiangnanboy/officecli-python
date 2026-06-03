"""
Parsing helper utilities for OfficeCLI.

Provides functions to parse CLI property strings, navigate document paths,
and determine insert positions for add operations.
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from typing import Any, Dict, List, Optional

from .document_node import DocumentNode
from .exceptions import InvalidPathException, InvalidValueException


# ---------------------------------------------------------------------------
# Property parsing
# ---------------------------------------------------------------------------

_PROP_ESCAPE_RE = re.compile(r"\\([=])")


def parse_props(props: List[str]) -> Dict[str, str]:
    """Parse ``["key=value", ...]`` style property arguments.

    Examples::

        >>> parse_props(["title=Hello", "color=FF0000", "font=Arial"])
        {'title': 'Hello', 'color': 'FF0000', 'font': 'Arial'}

    Backslash-escaped equals signs are respected::

        >>> parse_props(["formula=IF(A1>0\\,B1\\,C1)"])
        {'formula': 'IF(A1>0,B1,C1)'}

    Args:
        props: List of ``"key=value"`` strings.

    Returns:
        Dictionary mapping property names to string values.

    Raises:
        InvalidValueException: If any entry lacks an ``=`` sign.
    """
    result: Dict[str, str] = {}
    for entry in props:
        entry = entry.strip()
        if not entry:
            continue

        # Find the first unescaped '='
        idx: Optional[int] = None
        i = 0
        while i < len(entry):
            if entry[i] == "\\" and i + 1 < len(entry):
                i += 2  # skip escaped char
                continue
            if entry[i] == "=":
                idx = i
                break
            i += 1

        if idx is None:
            raise InvalidValueException(
                entry,
                reason="Property must be in 'key=value' format",
            )

        key = entry[:idx].strip()
        value = _PROP_ESCAPE_RE.sub(r"\1", entry[idx + 1 :]).strip()

        if not key:
            raise InvalidValueException(
                entry,
                reason="Property key cannot be empty",
            )

        result[key] = value

    return result


# ---------------------------------------------------------------------------
# Path resolution
# ---------------------------------------------------------------------------

_PATH_SEGMENT_RE = re.compile(
    r"""
    ^(?P<name>[a-zA-Z_][a-zA-Z0-9_]*)
      (?:\[(?P<index>\d+)\])?$
    """,
    re.VERBOSE,
)


def resolve_path(path: str, root_node: DocumentNode) -> DocumentNode:
    """Navigate a slash-separated path through the document node tree.

    Path syntax::

        /slide[1]/shape[2]        → first slide, second shape
        /body/p[3]                → body, third paragraph
        /                         → root node itself

    Indexes are **1-based** (matching typical Office XML semantics).

    Args:
        path:      Slash-separated path string.
        root_node: The root of the document tree.

    Returns:
        The :class:`DocumentNode` at the given path.

    Raises:
        InvalidPathException: If the path is malformed or the node is not found.
    """
    if not path or path == "/":
        return root_node

    if not path.startswith("/"):
        raise InvalidPathException(path, reason="Path must start with '/'")

    segments = [seg for seg in path.split("/") if seg]
    current: DocumentNode = root_node

    for seg in segments:
        m = _PATH_SEGMENT_RE.match(seg)
        if not m:
            raise InvalidPathException(
                path,
                reason=f"Invalid path segment: {seg!r}",
            )

        name = m.group("name")
        index_str = m.group("index")
        index = int(index_str) if index_str is not None else 1

        # Search children whose type matches the segment name.
        matching: List[DocumentNode] = [
            child
            for child in current.children
            if child.type.lower() == name.lower() or child.tag.lower() == name.lower()
        ]

        if not matching:
            raise InvalidPathException(
                path,
                reason=f"No child of type '{name}' found under '{current.path or '/'}'. "
                       f"Available: {[c.type or c.tag for c in current.children]}",
            )

        # 1-based index
        if index < 1 or index > len(matching):
            raise InvalidPathException(
                path,
                reason=f"Index {index} out of range for '{name}' (have {len(matching)} items)",
            )

        current = matching[index - 1]

    return current


# ---------------------------------------------------------------------------
# Insert position
# ---------------------------------------------------------------------------

@dataclass
class InsertPosition:
    """Describes where a new node should be inserted.

    Attributes:
        index:   0-based index at which to insert. ``None`` means append.
        after:   Path (or node type) after which to insert.
        before:  Path (or node type) before which to insert.
    """

    index: Optional[int] = None
    after: Optional[str] = None
    before: Optional[str] = None


def parse_insert_position(options: Dict[str, Any]) -> InsertPosition:
    """Create an :class:`InsertPosition` from a dictionary of options.

    Recognised keys (mutually exclusive, first match wins):

    - ``"index"``: Integer → :attr:`InsertPosition.index`
    - ``"after"``: String  → :attr:`InsertPosition.after`
    - ``"before"``: String → :attr:`InsertPosition.before`

    Args:
        options: Arbitrary options dictionary.

    Returns:
        An :class:`InsertPosition` instance (may have all fields ``None``
        for default append behaviour).
    """
    pos = InsertPosition()

    if "index" in options and options["index"] is not None:
        idx = options["index"]
        if isinstance(idx, str):
            idx = int(idx)
        pos.index = int(idx)

    elif "after" in options and options["after"] is not None:
        pos.after = str(options["after"])

    elif "before" in options and options["before"] is not None:
        pos.before = str(options["before"])

    return pos
