# Copyright 2026 OfficeCLI (officecli.ai)
# SPDX-License-Identifier: Apache-2.0

"""Sheet and workbook protection helper for Excel.

Provides operations to protect/unprotect worksheets and workbooks,
configure fine-grained permission flags, and query protection status
via openpyxl.
"""

from __future__ import annotations

import re
from typing import Any

from openpyxl.worksheet.protection import SheetProtection
from openpyxl.worksheet.worksheet import Worksheet

from ...core.exceptions import CliException


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------


def _resolve_sheet(workbook: Any, sheet_path: str) -> Worksheet:
    """Resolve *sheet_path* to an openpyxl ``Worksheet``."""
    if not sheet_path:
        raise CliException(
            "Sheet path is required.",
            code="invalid_path",
            suggestion='Provide a path like "/sheet[1]" or a sheet name.',
        )

    m = re.match(r"^/?sheet\[(\d+)\]$", sheet_path.strip(), re.IGNORECASE)
    if m:
        idx = int(m.group(1))
        sheets = list(workbook.worksheets)
        if idx < 1 or idx > len(sheets):
            raise CliException(
                f"Sheet index {idx} out of range (1..{len(sheets)}).",
                code="not_found",
            )
        return sheets[idx - 1]

    if sheet_path in workbook.sheetnames:
        return workbook[sheet_path]

    raise CliException(
        f"Sheet '{sheet_path}' not found.",
        code="not_found",
        suggestion="Check the sheet name or index.",
    )


def _build_sheet_protection(
    password: str = "",
    allow_select_locked: bool = True,
    allow_select_unlocked: bool = True,
    allow_format_cells: bool = False,
    allow_format_columns: bool = False,
    allow_format_rows: bool = False,
    allow_insert_columns: bool = False,
    allow_insert_rows: bool = False,
    allow_insert_hyperlinks: bool = False,
    allow_delete_columns: bool = False,
    allow_delete_rows: bool = False,
    allow_sort: bool = False,
    allow_autofilter: bool = False,
    allow_pivot_tables: bool = False,
) -> SheetProtection:
    """Build a ``SheetProtection`` instance with the given flags."""
    return SheetProtection(
        sheet=True,
        password=password or None,
        selectLockedCells=allow_select_locked,
        selectUnlockedCells=allow_select_unlocked,
        formatCells=allow_format_cells,
        formatColumns=allow_format_columns,
        formatRows=allow_format_rows,
        insertColumns=allow_insert_columns,
        insertRows=allow_insert_rows,
        insertHyperlinks=allow_insert_hyperlinks,
        deleteColumns=allow_delete_columns,
        deleteRows=allow_delete_rows,
        sort=allow_sort,
        autoFilter=allow_autofilter,
        pivotTables=allow_pivot_tables,
    )


def _protection_to_dict(protection: SheetProtection | None) -> dict[str, Any]:
    """Serialise a ``SheetProtection`` object to a plain dict.

    If *protection* is ``None`` (unprotected), returns a dict with
    ``protected: False``.
    """
    if protection is None:
        return {"protected": False}

    info: dict[str, Any] = {
        "protected": protection.sheet,
        "algorithm_name": protection.algorithmName,
        "hash_value": protection.hashValue[:16] + "..." if protection.hashValue else None,
        "salt_value": bool(protection.saltValue),
        "spin_count": protection.spinCount,
        "allow_select_locked_cells": protection.selectLockedCells,
        "allow_select_unlocked_cells": protection.selectUnlockedCells,
        "allow_format_cells": protection.formatCells,
        "allow_format_columns": protection.formatColumns,
        "allow_format_rows": protection.formatRows,
        "allow_insert_columns": protection.insertColumns,
        "allow_insert_rows": protection.insertRows,
        "allow_insert_hyperlinks": protection.insertHyperlinks,
        "allow_delete_columns": protection.deleteColumns,
        "allow_delete_rows": protection.deleteRows,
        "allow_sort": protection.sort,
        "allow_autofilter": protection.autoFilter,
        "allow_pivot_tables": protection.pivotTables,
        "allow_objects": protection.objects,
        "allow_scenarios": protection.scenarios,
    }
    return info


# ---------------------------------------------------------------------------
# ProtectionHelper
# ---------------------------------------------------------------------------


class ProtectionHelper:
    """Sheet and workbook protection operations.

    Supports fine-grained permission control for worksheet protection
    (format cells, insert rows, sort, auto-filter, pivot tables, etc.)
    and workbook-level structure locking.
    """

    def protect_sheet(
        self,
        workbook: Any,
        sheet_path: str,
        password: str = "",
        allow_select_locked: bool = True,
        allow_select_unlocked: bool = True,
        allow_format_cells: bool = False,
        allow_format_columns: bool = False,
        allow_format_rows: bool = False,
        allow_insert_columns: bool = False,
        allow_insert_rows: bool = False,
        allow_insert_hyperlinks: bool = False,
        allow_delete_columns: bool = False,
        allow_delete_rows: bool = False,
        allow_sort: bool = False,
        allow_autofilter: bool = False,
        allow_pivot_tables: bool = False,
    ) -> None:
        """Protect a worksheet with optional fine-grained permissions.

        Parameters
        ----------
        workbook : openpyxl.Workbook
        sheet_path : str
            ``/sheet[N]`` (1-based) or sheet name.
        password : str
            Protection password (leave empty for password-less protection).
        allow_* : bool
            Individual permission flags.  Default values are restrictive
            (only selection of locked/unlocked cells is allowed).
        """
        ws = _resolve_sheet(workbook, sheet_path)

        protection = _build_sheet_protection(
            password=password,
            allow_select_locked=allow_select_locked,
            allow_select_unlocked=allow_select_unlocked,
            allow_format_cells=allow_format_cells,
            allow_format_columns=allow_format_columns,
            allow_format_rows=allow_format_rows,
            allow_insert_columns=allow_insert_columns,
            allow_insert_rows=allow_insert_rows,
            allow_insert_hyperlinks=allow_insert_hyperlinks,
            allow_delete_columns=allow_delete_columns,
            allow_delete_rows=allow_delete_rows,
            allow_sort=allow_sort,
            allow_autofilter=allow_autofilter,
            allow_pivot_tables=allow_pivot_tables,
        )
        ws.protection = protection

    def unprotect_sheet(self, workbook: Any, sheet_path: str, password: str = "") -> None:
        """Remove worksheet protection.

        .. note::

            openpyxl does **not** verify passwords.  If the sheet is
            protected with a password, calling this method will still
            remove protection regardless of the password provided.
            Password verification is performed by Excel at runtime.
        """
        ws = _resolve_sheet(workbook, sheet_path)
        ws.protection = SheetProtection(sheet=False)

    def protect_workbook(
        self,
        workbook: Any,
        password: str = "",
        lock_structure: bool = True,
        lock_windows: bool = False,
    ) -> None:
        """Protect the workbook structure (and optionally window positions).

        Parameters
        ----------
        password : str
            Protection password.
        lock_structure : bool
            Prevent users from adding, deleting, hiding, or renaming sheets.
        lock_windows : bool
            Prevent users from moving or resizing workbook windows.
        """
        workbook.security.workbookPassword = password or ""
        workbook.security.lockStructure = lock_structure
        workbook.security.lockWindows = lock_windows

    def unprotect_workbook(self, workbook: Any, password: str = "") -> None:
        """Remove workbook protection.

        .. note::

            As with sheet protection, openpyxl does not verify passwords.
        """
        workbook.security.workbookPassword = ""
        workbook.security.lockStructure = False
        workbook.security.lockWindows = False

    def is_sheet_protected(self, workbook: Any, sheet_path: str) -> bool:
        """Return ``True`` if the sheet is protected.

        Parameters
        ----------
        workbook : openpyxl.Workbook
        sheet_path : str
            ``/sheet[N]`` (1-based) or sheet name.

        Returns
        -------
        bool
        """
        ws = _resolve_sheet(workbook, sheet_path)
        return ws.protection.sheet

    def get_sheet_protection_info(self, workbook: Any, sheet_path: str) -> dict[str, Any]:
        """Return detailed protection info for a sheet.

        Returns
        -------
        dict
            Contains ``protected`` flag, algorithm info, and all individual
            permission flags.
        """
        ws = _resolve_sheet(workbook, sheet_path)
        return _protection_to_dict(ws.protection)

    def is_workbook_protected(self, workbook: Any) -> bool:
        """Return ``True`` if the workbook structure is locked."""
        return bool(workbook.security.lockStructure)

    def get_workbook_protection_info(self, workbook: Any) -> dict[str, Any]:
        """Return workbook protection details.

        Returns
        -------
        dict
            Contains ``lock_structure``, ``lock_windows``, and
            ``has_password`` flags.
        """
        sec = workbook.security
        return {
            "lock_structure": bool(sec.lockStructure),
            "lock_windows": bool(sec.lockWindows),
            "has_password": bool(sec.workbookPassword),
        }
