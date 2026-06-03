"""
Universal document node representation.

Provides the :class:`DocumentNode` dataclass that acts as a tree structure
for representing any Office document (DOCX, XLSX, PPTX) in a unified way.
Each node carries a path, tag, type, optional text/preview, formatting
information, and child nodes.
"""

from __future__ import annotations

import json
from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional


@dataclass
class DocumentNode:
    """A single node in the universal document tree.

    Attributes:
        path:        Absolute path in the tree, e.g. ``"/slide[1]/shape[2]"``.
        tag:         XML tag name (e.g. ``"p:sp"``, ``"w:p"``).
        type:        Semantic type hint (e.g. ``"slide"``, ``"paragraph"``, ``"table"``).
        text:        Extracted plain-text content of this node (and its descendants
                     when appropriate).
        preview:     Short preview / summary of text (truncated).
        style:       Name of the applied style (e.g. ``"Title1"``, ``"Normal"``).
        child_count: Number of direct children.
        format:      Formatting dictionary (bold, italic, font-size, colour, …).
        attributes:  Arbitrary key-value attributes from the underlying XML element.
        children:    Ordered list of child :class:`DocumentNode` instances.
    """

    path: str = ""
    tag: str = ""
    type: str = ""
    text: Optional[str] = None
    preview: Optional[str] = None
    style: Optional[str] = None
    child_count: int = 0
    format: Dict[str, Any] = field(default_factory=dict)
    attributes: Dict[str, Any] = field(default_factory=dict)
    children: List["DocumentNode"] = field(default_factory=list)
    binary: Optional[bytes] = None

    # ------------------------------------------------------------------
    # Serialisation
    # ------------------------------------------------------------------

    def to_dict(self) -> dict:
        """Convert this node (and its subtree) to a plain :class:`dict`.

        Returns:
            A JSON-serialisable dictionary representation.
        """
        d: dict[str, Any] = {
            "path": self.path,
            "tag": self.tag,
            "type": self.type,
        }

        if self.text is not None:
            d["text"] = self.text
        if self.preview is not None:
            d["preview"] = self.preview
        if self.style is not None:
            d["style"] = self.style
        if self.child_count != 0:
            d["childCount"] = self.child_count
        if self.format:
            d["format"] = self.format
        if self.attributes:
            d["attributes"] = self.attributes
        if self.children:
            d["children"] = [child.to_dict() for child in self.children]

        return d

    def to_json(self, *, indent: int = 2, ensure_ascii: bool = False) -> str:
        """Serialise this node (and its subtree) to a JSON string.

        Args:
            indent:      Number of spaces for pretty-printing.
            ensure_ascii: If ``False`` (default), non-ASCII characters are emitted
                          as-is instead of being escaped.

        Returns:
            A JSON string.
        """
        return json.dumps(self.to_dict(), indent=indent, ensure_ascii=ensure_ascii)

    # ------------------------------------------------------------------
    # Deserialisation
    # ------------------------------------------------------------------

    @staticmethod
    def from_dict(d: dict) -> "DocumentNode":
        """Create a :class:`DocumentNode` from a plain dictionary.

        Args:
            d: Dictionary produced by :meth:`to_dict`.

        Returns:
            A fully populated :class:`DocumentNode` instance (including children).
        """
        node = DocumentNode(
            path=d.get("path", ""),
            tag=d.get("tag", ""),
            type=d.get("type", ""),
            text=d.get("text"),
            preview=d.get("preview"),
            style=d.get("style"),
            child_count=d.get("childCount", 0),
            format=d.get("format", {}),
            attributes=d.get("attributes", {}),
        )

        for child_dict in d.get("children", []):
            node.children.append(DocumentNode.from_dict(child_dict))

        # Keep child_count in sync with the actual children list.
        if node.children:
            node.child_count = len(node.children)

        return node

    @staticmethod
    def from_json(json_str: str) -> "DocumentNode":
        """Create a :class:`DocumentNode` from a JSON string.

        Args:
            json_str: JSON string produced by :meth:`to_json`.

        Returns:
            A fully populated :class:`DocumentNode` instance.
        """
        return DocumentNode.from_dict(json.loads(json_str))

    # ------------------------------------------------------------------
    # Tree helpers
    # ------------------------------------------------------------------

    def find_child(self, tag: Optional[str] = None, type: Optional[str] = None) -> Optional["DocumentNode"]:
        """Find the first direct child matching *tag* and/or *type*."""
        for child in self.children:
            if tag and child.tag != tag:
                continue
            if type and child.type != type:
                continue
            return child
        return None

    def find_children(self, tag: Optional[str] = None, type: Optional[str] = None) -> List["DocumentNode"]:
        """Return all direct children matching *tag* and/or *type*."""
        results: List["DocumentNode"] = []
        for child in self.children:
            if tag and child.tag != tag:
                continue
            if type and child.type != type:
                continue
            results.append(child)
        return results

    def walk(self) -> list[tuple["DocumentNode", int]]:
        """Depth-first traversal yielding ``(node, depth)`` tuples."""
        stack: list[tuple["DocumentNode", int]] = [(self, 0)]
        result: list[tuple["DocumentNode", int]] = []
        while stack:
            node, depth = stack.pop()
            result.append((node, depth))
            # Push children in reverse order so leftmost is visited first.
            for child in reversed(node.children):
                stack.append((child, depth + 1))
        return result

    def flatten_text(self) -> str:
        """Recursively collect text from this node and all descendants."""
        parts: list[str] = []
        if self.text:
            parts.append(self.text)
        for child in self.children:
            child_text = child.flatten_text()
            if child_text:
                parts.append(child_text)
        return "".join(parts)

    def __repr__(self) -> str:
        return (
            f"DocumentNode(path={self.path!r}, tag={self.tag!r}, "
            f"type={self.type!r}, children={len(self.children)})"
        )
