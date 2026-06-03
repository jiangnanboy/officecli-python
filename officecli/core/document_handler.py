"""
Base document handler protocol for OfficeCLI.

Defines :class:`IDocumentHandler` — the abstract interface that every
concrete document handler (DOCX, XLSX, PPTX) must implement.  The
interface is declared as a :class:`typing.Protocol` so that structural
sub-typing is used rather than inheritance; any class that provides the
required methods automatically satisfies the protocol.

The protocol is organised into logical layers:

* **Semantic Layer**  — human-friendly views (text, outline, stats, issues).
* **Query Layer**     — CRUD operations on the document node tree.
* **Raw Layer**       — direct XML access for advanced use-cases.
* **Lifecycle**       — save, close.
* **Batch / Dump**    — bulk operations and full tree export.
* **Validate**        — document health checks.
"""

from __future__ import annotations

from typing import Any, Dict, List, Optional

from .document_node import DocumentNode


class IDocumentHandler:
    """Protocol defining the full API surface for an Office document handler.

    Implementations are expected to wrap a specific file format (DOCX, XLSX,
    PPTX) and expose both a semantic query/mutation API and a low-level raw
    XML access layer.
    """

    # ------------------------------------------------------------------
    # Semantic Layer
    # ------------------------------------------------------------------

    def view_as_text(
        self,
        start_line: Optional[int] = None,
        end_line: Optional[int] = None,
        max_lines: Optional[int] = None,
        cols: Optional[int] = None,
    ) -> str:
        """Return the document content as plain text.

        Args:
            start_line: First line to include (1-based). ``None`` → start of doc.
            end_line:   Last line to include (1-based). ``None`` → end of doc.
            max_lines:  Maximum number of lines to return. ``None`` → unlimited.
            cols:       Maximum characters per line (text wrapping). ``None`` → no wrap.

        Returns:
            Plain-text representation of the document.
        """
        ...

    def view_as_annotated(
        self,
        start_line: Optional[int] = None,
        end_line: Optional[int] = None,
        max_lines: Optional[int] = None,
        cols: Optional[int] = None,
    ) -> str:
        """Return the document content with annotation markers.

        Each paragraph/element is prefixed with a path label so users can
        identify the corresponding node for further operations.

        Returns:
            Annotated plain-text representation.
        """
        ...

    def view_as_outline(self) -> str:
        """Return a structural outline of the document.

        Shows the tree hierarchy with indentation, node types, and brief
        text previews for each node.

        Returns:
            Outline string.
        """
        ...

    def view_as_stats(self) -> Dict[str, Any]:
        """Return document statistics.

        Typical keys: ``paragraphs``, ``tables``, ``images``, ``slides``,
        ``words``, ``characters``, ``pages`` (estimated).

        Returns:
            Dictionary of statistics.
        """
        ...

    def view_as_issues(
        self,
        issue_type: Optional[str] = None,
        limit: Optional[int] = None,
    ) -> List[Dict[str, Any]]:
        """Detect and return document issues / warnings.

        Issue types include spelling, accessibility, formatting inconsistencies,
        broken links, missing alt text, etc.

        Args:
            issue_type: Filter to a specific issue category. ``None`` → all.
            limit:      Maximum number of issues to return. ``None`` → unlimited.

        Returns:
            List of issue dictionaries (``type``, ``message``, ``path``, ``severity``).
        """
        ...

    # ------------------------------------------------------------------
    # Query Layer
    # ------------------------------------------------------------------

    def get(self, path: str, depth: int = 1) -> DocumentNode:
        """Retrieve a node by path.

        Args:
            path:  Document tree path (e.g. ``"/slide[1]/shape[2]"``).
            depth: How many levels of children to include (default 1).

        Returns:
            A :class:`DocumentNode` rooted at *path*.
        """
        ...

    def query(self, selector: str) -> List[DocumentNode]:
        """Select nodes matching a CSS-like selector.

        Selector syntax (subset)::

            slide              → all slides
            slide[1]           → first slide
            shape[type="text"] → shapes where type == "text"
            p[style="Title"]   → paragraphs with Title style

        Args:
            selector: A selector string.

        Returns:
            List of matching :class:`DocumentNode` instances.
        """
        ...

    def set_props(
        self,
        path: str,
        properties: Dict[str, Any],
    ) -> List[str]:
        """Set properties on a node.

        Args:
            path:       Target node path.
            properties: Key-value pairs to set (e.g. ``{"bold": true, "font-size": "14pt"}``).

        Returns:
            List of property names that were actually changed.
        """
        ...

    def add(
        self,
        parent_path: str,
        type: str,
        position: Optional[Dict[str, Any]] = None,
        properties: Optional[Dict[str, Any]] = None,
    ) -> str:
        """Add a new child node.

        Args:
            parent_path: Path of the parent node.
            type:        Type of the new node (e.g. ``"paragraph"``, ``"slide"``).
            position:    Insert position options (``index``, ``after``, ``before``).
            properties:  Initial properties for the new node.

        Returns:
            The path of the newly created node.
        """
        ...

    def remove(
        self,
        path: str,
        properties: Optional[Dict[str, Any]] = None,
    ) -> Optional[str]:
        """Remove a node.

        Args:
            path:       Path of the node to remove.
            properties: Optional additional criteria.

        Returns:
            Path of the removed node, or ``None`` if nothing was removed.
        """
        ...

    def move(
        self,
        source_path: str,
        target_parent_path: Optional[str] = None,
        position: Optional[Dict[str, Any]] = None,
        properties: Optional[Dict[str, Any]] = None,
    ) -> str:
        """Move a node to a new location.

        Args:
            source_path:        Path of the node to move.
            target_parent_path: Path of the new parent (``None`` → same parent).
            position:           Insert position within the target.
            properties:         Optional additional parameters.

        Returns:
            The new path of the moved node.
        """
        ...

    def swap(self, path1: str, path2: str) -> str:
        """Swap the positions of two sibling nodes.

        Args:
            path1: Path of the first node.
            path2: Path of the second node.

        Returns:
            Confirmation message string.
        """
        ...

    # ------------------------------------------------------------------
    # Raw Layer
    # ------------------------------------------------------------------

    def raw(self, xpath: str) -> str:
        """Query raw XML using an XPath expression.

        Args:
            xpath: XPath query string.

        Returns:
            XML string of matching nodes.
        """
        ...

    def raw_set(
        self,
        part: str,
        xpath: str,
        action: str,
        xml: str,
    ) -> None:
        """Modify raw XML in a specific document part.

        Args:
            part:   Document part name (e.g. ``"word/document.xml"``).
            xpath:  XPath to the target element(s).
            action: One of ``"set"``, ``"replace"``, ``"insert"``, ``"remove"``.
            xml:    XML string to set / insert.
        """
        ...

    # ------------------------------------------------------------------
    # Lifecycle
    # ------------------------------------------------------------------

    def save(self) -> None:
        """Persist all changes back to the source file."""
        ...

    def close(self) -> None:
        """Release resources and close the document."""
        ...

    # ------------------------------------------------------------------
    # Batch / Dump
    # ------------------------------------------------------------------

    def dump(self, path: Optional[str] = None) -> List[Dict[str, Any]]:
        """Export the entire document tree (or a subtree) as a list of dicts.

        Args:
            path: Root path to dump. ``None`` → entire document.

        Returns:
            List of serialised node dictionaries.
        """
        ...

    def batch(self, operations: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
        """Execute a batch of operations atomically.

        Each operation is a dict with at least an ``"action"`` key
        (``"get"``, ``"set"``, ``"add"``, ``"remove"``, ``"move"``).

        Args:
            operations: List of operation dictionaries.

        Returns:
            List of result dictionaries, one per operation.
        """
        ...

    # ------------------------------------------------------------------
    # Validate
    # ------------------------------------------------------------------

    def validate(self) -> List[Dict[str, Any]]:
        """Run validation checks on the document.

        Returns a list of issues found (empty list if the document is valid).

        Returns:
            List of validation result dictionaries.
        """
        ...
