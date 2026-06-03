# Copyright 2026 OfficeCLI (officecli.ai)
# SPDX-License-Identifier: Apache-2.0

"""Named range helper for Excel (.xlsx) files.

Provides CRUD operations for defined names (named ranges) in an Excel
workbook.  Named ranges can be scoped to the entire workbook or to a
specific sheet.

Usage::

    helper = NamedRangeHelper(wb)
    helper.add_named_range('SalesData', "'Sales'!$A$1:$E$1000")
    helper.add_named_range('TaxRate', "'Config'!$B$2", scope="'Config'")
    helper.list_named_ranges()
"""

from __future__ import annotations

import re
from typing import Any

from openpyxl.workbook.defined_name import DefinedName


# ---------------------------------------------------------------------------
# Internal helpers
# ---------------------------------------------------------------------------

def _normalise_scope(scope: str) -> str | None:
    """Normalise a scope string to either ``None`` (workbook) or a sheet name.

    Accepts ``"workbook"``, ``"Workbook"``, or a sheet name.
    """
    if scope is None:
        return None
    scope = scope.strip().strip("'\"")
    if scope.lower() == "workbook":
        return None
    return scope


def _get_local_sheet_id(wb: Any, scope: str | None) -> int | None:
    """Resolve a scope string to a ``localSheetId`` integer.

    Returns ``None`` for workbook-scoped names, or the 0-based sheet
    index for sheet-scoped names.
    """
    if scope is None:
        return None
    if scope not in wb.sheetnames:
        raise KeyError(f"Sheet '{scope}' not found in workbook.")
    return wb.sheetnames.index(scope)


def _format_scope_display(scope: str | None) -> str:
    """Return a human-readable scope string."""
    return "workbook" if scope is None else scope


# ---------------------------------------------------------------------------
# NamedRangeHelper
# ---------------------------------------------------------------------------

class NamedRangeHelper:
    """Named range management for Excel workbooks.

    Parameters:
        wb: An openpyxl :class:`~openpyxl.workbook.workbook.Workbook` instance.

    Example::

        from openpyxl import load_workbook
        wb = load_workbook('report.xlsx')
        helper = NamedRangeHelper(wb)
        helper.add_named_range('SalesData', "'Sales'!$A$1:$E$1000")
        helper.add_named_range('TaxRate', "'Config'!$B$2", scope="'Config'")
        info = helper.get_named_range('SalesData')
        helper.modify_named_range('SalesData', "'Sales'!$A$1:$F$2000")
        wb.save('report_updated.xlsx')
    """

    def __init__(self, wb: Any) -> None:
        self._wb = wb

    # ------------------------------------------------------------------
    # Add
    # ------------------------------------------------------------------

    def add_named_range(
        self,
        name: str,
        range_str: str,
        scope: str = "workbook",
    ) -> str:
        """Add a named range to the workbook.

        Args:
            name: The name for the defined range.  Must be a valid Excel
                name (no spaces, does not start with a digit, no special
                characters except ``_`` and ``.``).
            range_str: The range reference, e.g.
                ``"'Sheet1'!$A$1:$E$100"`` or ``"Sheet1!A1:E100"``.
                The formula must include a sheet reference.
            scope: Scope for the named range.  Use ``"workbook"`` for
                global scope, or a sheet name for sheet-local scope.

        Returns:
            The fully qualified name of the created range
            (e.g. ``"SalesData"`` or ``"'Sheet1'!TaxRate"``).

        Raises:
            ValueError: If the name is invalid or already exists in the
                same scope.
            KeyError: If the scope references a sheet that does not
                exist.
        """
        self._validate_name(name)
        scope_norm = _normalise_scope(scope)
        local_sheet_id = _get_local_sheet_id(self._wb, scope_norm)

        # Check for duplicates
        existing = self._find_defined_name(name, scope_norm)
        if existing is not None:
            raise ValueError(
                f"A named range '{name}' already exists in scope "
                f"'{_format_scope_display(scope_norm)}'. "
                f"Use modify_named_range() to change it."
            )

        # Create the defined name
        dn = DefinedName(
            name=name,
            attr_text=range_str,
        )
        if local_sheet_id is not None:
            dn.localSheetId = local_sheet_id

        self._wb.defined_names.add(dn)

        qualified = name if scope_norm is None else f"'{scope_norm}'!{name}"
        return qualified

    # ------------------------------------------------------------------
    # Get
    # ------------------------------------------------------------------

    def get_named_range(self, name: str) -> dict[str, Any]:
        """Get information about a named range.

        Args:
            name: The name of the defined range.

        Returns:
            A dict with keys ``name``, ``ref``, ``scope``, ``hidden``,
            ``comment``, and ``local_sheet_id``.

        Raises:
            KeyError: If the named range does not exist.
        """
        dn = self._resolve_defined_name(name)
        if dn is None:
            raise KeyError(f"Named range '{name}' not found.")

        scope = None
        if dn.localSheetId is not None:
            sheet_idx = int(dn.localSheetId)
            if 0 <= sheet_idx < len(self._wb.sheetnames):
                scope = self._wb.sheetnames[sheet_idx]

        return {
            "name": dn.name,
            "ref": dn.attr_text,
            "scope": _format_scope_display(scope),
            "hidden": dn.hidden,
            "comment": dn.comment,
            "local_sheet_id": dn.localSheetId,
            "destinations": list(dn.destinations) if dn.destinations else [],
        }

    # ------------------------------------------------------------------
    # List
    # ------------------------------------------------------------------

    def list_named_ranges(self) -> list[dict[str, Any]]:
        """List all named ranges in the workbook.

        Returns:
            A list of dicts with keys ``name``, ``ref``, ``scope``,
            ``hidden`` for each defined name.
        """
        results: list[dict[str, Any]] = []

        for dn in self._wb.defined_names.values():
            scope = None
            if dn.localSheetId is not None:
                sheet_idx = int(dn.localSheetId)
                if 0 <= sheet_idx < len(self._wb.sheetnames):
                    scope = self._wb.sheetnames[sheet_idx]

            results.append(
                {
                    "name": dn.name,
                    "ref": dn.attr_text,
                    "scope": _format_scope_display(scope),
                    "hidden": dn.hidden,
                }
            )

        return results

    # ------------------------------------------------------------------
    # Remove
    # ------------------------------------------------------------------

    def remove_named_range(self, name: str) -> None:
        """Remove a named range from the workbook.

        If multiple defined names share the same base name (but differ in
        scope), all matching names are removed unless a scope qualifier
        is included (e.g. ``"'Sheet1'!TaxRate"``).

        Args:
            name: The name to remove.  Can optionally be scoped:
                ``"'Sheet1'!TaxRate"``.

        Raises:
            KeyError: If the named range does not exist.
        """
        target_name, scope = self._parse_scoped_name(name)

        # Find matching defined names
        to_remove: list[str] = []
        for key, dn in self._wb.defined_names.items():
            if dn.name == target_name:
                if scope is not None:
                    # Verify scope matches
                    dn_scope = None
                    if dn.localSheetId is not None:
                        sheet_idx = int(dn.localSheetId)
                        if 0 <= sheet_idx < len(self._wb.sheetnames):
                            dn_scope = self._wb.sheetnames[sheet_idx]
                    if dn_scope == scope:
                        to_remove.append(key)
                else:
                    to_remove.append(key)

        if not to_remove:
            raise KeyError(f"Named range '{name}' not found.")

        for key in to_remove:
            del self._wb.defined_names[key]

    # ------------------------------------------------------------------
    # Modify
    # ------------------------------------------------------------------

    def modify_named_range(
        self,
        name: str,
        new_range: str,
    ) -> None:
        """Change the reference range of an existing named range.

        Args:
            name: The name of the defined range to modify.
            new_range: The new range reference.

        Raises:
            KeyError: If the named range does not exist.
        """
        dn = self._resolve_defined_name(name)
        if dn is None:
            raise KeyError(f"Named range '{name}' not found.")

        dn.attr_text = new_range

    # ------------------------------------------------------------------
    # Internal helpers
    # ------------------------------------------------------------------

    def _validate_name(self, name: str) -> None:
        """Validate an Excel named range name.

        Raises:
            ValueError: If the name is invalid.
        """
        if not name or not name.strip():
            raise ValueError("Named range name cannot be empty.")

        name = name.strip()

        # Length check (max 255 chars in Excel)
        if len(name) > 255:
            raise ValueError(
                f"Named range name too long ({len(name)} chars, max 255)."
            )

        # Excel naming rules for ASCII names:
        # - First character: letter, underscore, or backslash
        # - Subsequent: letter, digit, underscore, dot
        # - No spaces
        # - Not a cell reference like A1, R1C1
        #
        # Non-ASCII names (Chinese, Japanese, Korean, etc.) are fully
        # supported by Excel and openpyxl.  We only apply the strict
        # regex to names that are purely ASCII.
        if all(ord(c) < 128 for c in name):
            # Pure ASCII name — enforce strict rules
            if not re.match(r"^[A-Za-z_\\][A-Za-z0-9_.]*$", name):
                raise ValueError(
                    f"Invalid named range name '{name}'. "
                    f"Names must start with a letter or underscore and contain "
                    f"only letters, digits, underscores, and periods."
                )
        else:
            # Non-ASCII name — just ensure no spaces, tabs, or control chars
            if any(c in name for c in " \t\n\r\x00"):
                raise ValueError(
                    f"Invalid named range name '{name}'. "
                    f"Names must not contain spaces or control characters."
                )

        # Check it doesn't look like a cell reference
        cell_re = re.compile(
            r"^[A-Za-z]+[0-9]+$"
        )
        if cell_re.match(name) and len(name) <= 7:
            # Check if it's actually a valid cell reference
            try:
                from openpyxl.utils import column_index_from_string
                letters = re.match(r"^([A-Za-z]+)", name).group(1).upper()
                if len(letters) <= 3:  # Excel supports up to XFD
                    col_idx = column_index_from_string(letters)
                    num = int(re.match(r"[A-Za-z]+([0-9]+)", name).group(1))
                    if 1 <= col_idx <= 16384 and 1 <= num <= 1048576:
                        raise ValueError(
                            f"Name '{name}' looks like a cell reference "
                            f"and cannot be used as a named range."
                        )
            except Exception:
                # If the column check fails, it's not a valid cell ref
                pass

        # Reserved names
        reserved = frozenset(
            {
                "C", "c", "R", "r",
                "Consolidate_Area", "Database", "Criteria",
                "Extract", "Print_Area", "Print_Titles",
                "Recorder", "Auto_Open", "Auto_Close",
                "Auto_Activate", "Auto_Deactivate",
                "Sheet_Title",
            }
        )
        if name in reserved:
            raise ValueError(
                f"'{name}' is a reserved Excel name."
            )

    def _find_defined_name(
        self, name: str, scope: str | None
    ) -> DefinedName | None:
        """Find a defined name by name and scope."""
        for dn in self._wb.defined_names.values():
            if dn.name != name:
                continue
            if scope is not None:
                dn_scope = None
                if dn.localSheetId is not None:
                    sheet_idx = int(dn.localSheetId)
                    if 0 <= sheet_idx < len(self._wb.sheetnames):
                        dn_scope = self._wb.sheetnames[sheet_idx]
                if dn_scope != scope:
                    continue
            return dn
        return None

    def _resolve_defined_name(
        self, name: str
    ) -> DefinedName | None:
        """Resolve a name (possibly scoped) to a DefinedName.

        Supports:
        - Plain name: ``'SalesData'``
        - Scoped name: ``"'Sheet1'!TaxRate"``
        """
        target_name, scope = self._parse_scoped_name(name)
        return self._find_defined_name(target_name, scope)

    @staticmethod
    def _parse_scoped_name(name: str) -> tuple[str, str | None]:
        """Parse a potentially scoped name into ``(base_name, scope)``.

        If the name contains ``!``, the part before ``!`` is the scope
        and the part after is the name.  Quotes are stripped.
        """
        if "!" in name:
            parts = name.split("!", 1)
            scope = parts[0].strip().strip("'\"")
            base = parts[1].strip().strip("'\"")
            return base, scope
        return name, None
