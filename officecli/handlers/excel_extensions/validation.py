# Copyright 2026 OfficeCLI (officecli.ai)
# SPDX-License-Identifier: Apache-2.0

"""Data validation helper for Excel worksheets.

Provides CRUD operations for data validation rules via openpyxl.

Supported validation types:
    whole, decimal, list, date, time, textLength, custom

Supported operators:
    between, notBetween, equal, notEqual, greaterThan, lessThan,
    greaterThanOrEqual, lessThanOrEqual

Alert styles:
    stop, warning, information
"""

from __future__ import annotations

import re
from typing import Any

from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.worksheet import Worksheet

from ...core.exceptions import CliException, InvalidValueException

# ---------------------------------------------------------------------------
# Valid option look-ups
# ---------------------------------------------------------------------------

_VALIDATION_TYPES = frozenset(
    {
        "whole",
        "decimal",
        "list",
        "date",
        "time",
        "textLength",
        "custom",
    }
)

_VALIDATION_OPERATORS = frozenset(
    {
        "between",
        "notBetween",
        "equal",
        "notEqual",
        "greaterThan",
        "lessThan",
        "greaterThanOrEqual",
        "lessThanOrEqual",
    }
)

_ERROR_STYLES = frozenset({"stop", "warning", "information"})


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


def _serialise_dv(dv: DataValidation) -> dict[str, Any]:
    """Convert a ``DataValidation`` to a plain dict for inspection."""
    info: dict[str, Any] = {
        "type": dv.type,
        "operator": dv.operator,
        "formula1": dv.formula1,
        "formula2": dv.formula2,
        "allow_blank": dv.allowBlank,
        "show_input_message": dv.showInputMessage,
        "show_error_message": dv.showErrorMessage,
        "error_style": dv.errorStyle,
        "input_title": dv.promptTitle or "",
        "input_message": dv.prompt or "",
        "error_title": dv.errorTitle or "",
        "error_message": dv.error or "",
        "ranges": [str(sq) for sq in dv.cells.ranges] if dv.cells.ranges else [],
    }
    return info


# ---------------------------------------------------------------------------
# ValidationHelper
# ---------------------------------------------------------------------------


class ValidationHelper:
    """Data validation CRUD for Excel worksheets."""

    def add_validation(
        self,
        workbook: Any,
        sheet_path: str,
        range: str,
        validation_type: str = "list",
        operator: str = "between",
        formula1: str = "",
        formula2: str = "",
        allow_blank: bool = True,
        show_input_message: bool = True,
        show_error_message: bool = True,
        input_title: str = "",
        input_message: str = "",
        error_title: str = "",
        error_message: str = "",
        error_style: str = "stop",
    ) -> str:
        """Add a data validation rule to a sheet.

        Parameters
        ----------
        workbook : openpyxl.Workbook
        sheet_path : str
            ``/sheet[N]`` (1-based) or sheet name.
        range : str
            Cell range, e.g. ``"A1:A10"``.
        validation_type : str
            One of ``whole``, ``decimal``, ``list``, ``date``, ``time``,
            ``textLength``, ``custom``.
        operator : str
            One of ``between``, ``notBetween``, ``equal``, ``notEqual``,
            ``greaterThan``, ``lessThan``, ``greaterThanOrEqual``,
            ``lessThanOrEqual``.
        formula1, formula2 : str
            Constraint formulas (e.g. ``"1,2,3"`` for a list,
            ``"10"`` / ``"100"`` for between).
        error_style : str
            One of ``stop``, ``warning``, ``information``.

        Returns
        -------
        str
            Confirmation message.
        """
        ws = _resolve_sheet(workbook, sheet_path)

        vtype = validation_type.strip()
        if vtype not in _VALIDATION_TYPES:
            raise InvalidValueException(
                validation_type,
                reason=f"Must be one of: {', '.join(sorted(_VALIDATION_TYPES))}",
            )

        op = operator.strip()
        if op not in _VALIDATION_OPERATORS:
            raise InvalidValueException(
                operator,
                reason=f"Must be one of: {', '.join(sorted(_VALIDATION_OPERATORS))}",
            )

        if error_style not in _ERROR_STYLES:
            raise InvalidValueException(
                error_style,
                reason=f"Must be one of: {', '.join(sorted(_ERROR_STYLES))}",
            )

        # For list type, formula1 should not start with = unless it's a named range
        if vtype == "list" and formula1 and not formula1.startswith("="):
            # Enclose in quotes so openpyxl treats it as a comma-separated list
            if "," in formula1:
                formula1 = f'"{formula1}"'

        dv = DataValidation(
            type=vtype,
            operator=op,
            formula1=formula1 or None,
            formula2=formula2 or None,
            allow_blank=allow_blank,
            showInputMessage=show_input_message,
            showErrorMessage=show_error_message,
            promptTitle=input_title or None,
            prompt=input_message or None,
            errorTitle=error_title or None,
            error=error_message or None,
            errorStyle=error_style,
        )
        dv.sqref = range
        ws.add_data_validation(dv)
        return f"Added {vtype} validation on {ws.title}!{range}"

    def list_validations(self, workbook: Any, sheet_path: str) -> list[dict]:
        """Return all data validations on a sheet as a list of dicts."""
        ws = _resolve_sheet(workbook, sheet_path)
        result: list[dict] = []
        for dv in ws.data_validations.dataValidation:
            result.append(_serialise_dv(dv))
        return result

    def get_validation(self, workbook: Any, sheet_path: str, index: int) -> dict:
        """Return a single data validation by index.

        Parameters
        ----------
        index : int
            0-based index into the validation list.

        Returns
        -------
        dict
            Serialised data validation.
        """
        ws = _resolve_sheet(workbook, sheet_path)
        validations = ws.data_validations.dataValidation
        if index < 0 or index >= len(validations):
            raise CliException(
                f"Validation index {index} out of range (0..{len(validations) - 1}).",
                code="not_found",
            )
        return _serialise_dv(validations[index])

    def remove_validation(self, workbook: Any, sheet_path: str, index: int) -> None:
        """Remove a data validation by index."""
        ws = _resolve_sheet(workbook, sheet_path)
        validations = ws.data_validations.dataValidation
        if index < 0 or index >= len(validations):
            raise CliException(
                f"Validation index {index} out of range (0..{len(validations) - 1}).",
                code="not_found",
            )
        dv = validations[index]
        ws.data_validations.dataValidation.remove(dv)

    def clear_validations(self, workbook: Any, sheet_path: str) -> None:
        """Remove all data validations from a sheet."""
        ws = _resolve_sheet(workbook, sheet_path)
        ws.data_validations.dataValidation.clear()
