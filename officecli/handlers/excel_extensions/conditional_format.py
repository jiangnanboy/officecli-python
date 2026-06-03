# Copyright 2026 OfficeCLI (officecli.ai)
# SPDX-License-Identifier: Apache-2.0

"""Conditional formatting helper for Excel worksheets.

Provides full conditional formatting support via openpyxl:
  - CellIs: value comparisons (greaterThan, lessThan, between, equal, etc.)
  - ColorScale: 2-color or 3-color gradient
  - DataBar: horizontal bar in cell
  - IconSet: icon indicators
  - Top10: top/bottom N items or percent
  - AboveAverage / BelowAverage
  - DuplicateValues / UniqueValues
  - ContainsText / NotContainsText / BeginsWith / EndsWith
  - Expression: custom formula
  - TimePeriod: yesterday, today, tomorrow, last7Days, etc.
"""

from __future__ import annotations

import re
from builtins import range as _builtins_range
from typing import Any

from openpyxl.formatting.rule import (
    CellIsRule,
    ColorScaleRule,
    DataBarRule,
    FormatObject,
    FormulaRule,
    IconSet,
    Rule,
)
from openpyxl.styles import Border, Font, PatternFill, Side
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.worksheet.worksheet import Worksheet

from ...core.exceptions import CliException, InvalidValueException
from ...core.units import parse_color

# ---------------------------------------------------------------------------
# Valid operator / type look-ups
# ---------------------------------------------------------------------------

_CELL_IS_OPERATORS = frozenset(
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

_TEXT_OPERATORS = frozenset(
    {
        "containsText",
        "notContainsText",
        "beginsWith",
        "endsWith",
    }
)

_COLOR_SCALE_TYPES = frozenset({"min", "max", "num", "percent", "percentile"})

_TIME_PERIODS = frozenset(
    {
        "yesterday",
        "today",
        "tomorrow",
        "last7Days",
        "thisWeek",
        "lastWeek",
        "nextWeek",
        "thisMonth",
        "lastMonth",
        "nextMonth",
        "thisQuarter",
        "lastQuarter",
        "nextQuarter",
        "thisYear",
        "lastYear",
        "nextYear",
    }
)

_ICON_STYLES = frozenset(
    {
        "3Arrows",
        "3ArrowsGray",
        "3Flags",
        "3Signs",
        "3Symbols",
        "3Symbols2",
        "3TrafficLights1",
        "3TrafficLights2",
        "4Arrows",
        "4ArrowsGray",
        "4Rating",
        "4RedToBlack",
        "4TrafficLights",
        "5Arrows",
        "5ArrowsGray",
        "5Quarters",
        "5Rating",
    }
)

# Number of icons per style for generating cfvo thresholds
_ICONS_PER_STYLE: dict[str, int] = {}
for _s in _ICON_STYLES:
    if _s.startswith("5"):
        _ICONS_PER_STYLE[_s] = 5
    elif _s.startswith("4"):
        _ICONS_PER_STYLE[_s] = 4
    else:
        _ICONS_PER_STYLE[_s] = 3

# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------


def _resolve_sheet(workbook: Any, sheet_path: str) -> Worksheet:
    """Resolve *sheet_path* to an openpyxl ``Worksheet``.

    Supports both ``/sheet[N]`` (1-based index) and plain sheet name.
    """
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

    # Plain name lookup
    if sheet_path in workbook.sheetnames:
        return workbook[sheet_path]

    raise CliException(
        f"Sheet '{sheet_path}' not found.",
        code="not_found",
        suggestion="Check the sheet name or index.",
    )


def _parse_color_hex(color: str | None) -> str | None:
    """Normalise a colour string to 6-digit hex (or *None*)."""
    if color is None:
        return None
    try:
        return parse_color(color)
    except ValueError as exc:
        raise InvalidValueException(color, reason=str(exc)) from exc


def _make_fill(color_hex: str | None) -> PatternFill | None:
    if color_hex is None:
        return None
    return PatternFill(start_color=color_hex, end_color=color_hex, fill_type="solid")


def _make_font(color_hex: str | None, bold: bool = False, italic: bool = False) -> Font | None:
    if color_hex is None and not bold and not italic:
        return None
    return Font(color=color_hex, bold=bold, italic=italic)


def _make_border(color_hex: str | None) -> Border | None:
    if color_hex is None:
        return None
    side = Side(style="thin", color=color_hex)
    return Border(left=side, right=side, top=side, bottom=side)


# ---------------------------------------------------------------------------
# ConditionalFormatHelper
# ---------------------------------------------------------------------------


class ConditionalFormatHelper:
    """Full conditional formatting support for Excel worksheets.

    Each method accepts a *workbook* (``openpyxl.Workbook``) and a
    *sheet_path* (``/sheet[N]`` or sheet name) and delegates to the
    corresponding openpyxl conditional formatting rule.
    """

    # ------------------------------------------------------------------
    # CellIs
    # ------------------------------------------------------------------

    def add_cell_is_rule(
        self,
        workbook: Any,
        sheet_path: str,
        range: str,
        operator: str,
        formula: str | list[str],
        fill_color: str | None = None,
        font_color: str | None = None,
        font_bold: bool = False,
        font_italic: bool = False,
        border_color: str | None = None,
    ) -> str:
        """Add a cell-value based conditional format.

        Parameters
        ----------
        workbook : openpyxl.Workbook
        sheet_path : str
            ``/sheet[N]`` (1-based) or sheet name.
        range : str
            Cell range, e.g. ``"A1:A10"``.
        operator : str
            One of *between*, *notBetween*, *equal*, *notEqual*,
            *greaterThan*, *lessThan*, *greaterThanOrEqual*, *lessThanOrEqual*.
        formula : str | list[str]
            Value(s) for comparison.
        fill_color, font_color, border_color : str | None
            6-digit hex, named colour, or ``rgb()`` notation.
        font_bold, font_italic : bool

        Returns
        -------
        str
            Confirmation message.
        """
        ws = _resolve_sheet(workbook, sheet_path)
        op = operator.strip()
        if op not in _CELL_IS_OPERATORS:
            raise InvalidValueException(
                operator,
                reason=f"Must be one of: {', '.join(sorted(_CELL_IS_OPERATORS))}",
            )

        if isinstance(formula, str):
            formula = [formula]
        # openpyxl expects string formula values
        formulas = [str(f) for f in formula]

        # Some operators need exactly 2 formula values
        if op in ("between", "notBetween"):
            if len(formulas) != 2:
                raise InvalidValueException(
                    formula,
                    reason=f"Operator '{op}' requires exactly 2 formula values.",
                )
        else:
            if len(formulas) != 1:
                raise InvalidValueException(
                    formula,
                    reason=f"Operator '{op}' requires exactly 1 formula value.",
                )

        fill_hex = _parse_color_hex(fill_color)
        font_hex = _parse_color_hex(font_color)
        border_hex = _parse_color_hex(border_color)

        rule = CellIsRule(
            operator=op,
            formula=formulas,
            fill=_make_fill(fill_hex),
            font=_make_font(font_hex, bold=font_bold, italic=font_italic),
            border=_make_border(border_hex),
        )
        ws.conditional_formatting.add(range, rule)
        return f"Added CellIs rule ('{op}') on {ws.title}!{range}"

    # ------------------------------------------------------------------
    # ColorScale
    # ------------------------------------------------------------------

    def add_color_scale(
        self,
        workbook: Any,
        sheet_path: str,
        range: str,
        min_color: str,
        max_color: str,
        mid_color: str | None = None,
        min_type: str = "min",
        max_type: str = "max",
        mid_type: str = "percentile",
    ) -> str:
        """Add a color scale rule (2-color or 3-color gradient).

        Parameters
        ----------
        min_type, max_type, mid_type : str
            One of ``min``, ``max``, ``num``, ``percent``, ``percentile``.
        """
        ws = _resolve_sheet(workbook, sheet_path)

        for name, val in [("min_type", min_type), ("max_type", max_type), ("mid_type", mid_type)]:
            if val not in _COLOR_SCALE_TYPES:
                raise InvalidValueException(
                    val,
                    reason=f"{name} must be one of: {', '.join(sorted(_COLOR_SCALE_TYPES))}",
                )

        min_hex = _parse_color_hex(min_color)
        max_hex = _parse_color_hex(max_color)
        mid_hex = _parse_color_hex(mid_color)

        if mid_hex is None:
            rule = ColorScaleRule(
                start_type=min_type,
                start_color=min_hex,
                end_type=max_type,
                end_color=max_hex,
            )
        else:
            rule = ColorScaleRule(
                start_type=min_type,
                start_color=min_hex,
                mid_type=mid_type,
                mid_color=mid_hex,
                end_type=max_type,
                end_color=max_hex,
            )
        ws.conditional_formatting.add(range, rule)
        label = "3-color" if mid_hex else "2-color"
        return f"Added {label} color scale on {ws.title}!{range}"

    # ------------------------------------------------------------------
    # DataBar
    # ------------------------------------------------------------------

    def add_data_bar(
        self,
        workbook: Any,
        sheet_path: str,
        range: str,
        color: str = "638EC6",
        min_type: str = "min",
        max_type: str = "max",
        show_value: bool = True,
    ) -> str:
        """Add a data bar rule."""
        ws = _resolve_sheet(workbook, sheet_path)

        for name, val in [("min_type", min_type), ("max_type", max_type)]:
            if val not in _COLOR_SCALE_TYPES:
                raise InvalidValueException(
                    val,
                    reason=f"{name} must be one of: {', '.join(sorted(_COLOR_SCALE_TYPES))}",
                )

        color_hex = _parse_color_hex(color)
        rule = DataBarRule(
            start_type=min_type,
            start_value=0,
            end_type=max_type,
            end_value=100,
            color=color_hex,
            showValue=show_value,
        )
        ws.conditional_formatting.add(range, rule)
        return f"Added data bar on {ws.title}!{range}"

    # ------------------------------------------------------------------
    # IconSet
    # ------------------------------------------------------------------

    def add_icon_set(
        self,
        workbook: Any,
        sheet_path: str,
        range: str,
        icon_style: str = "3TrafficLights1",
        reverse: bool = False,
        show_value: bool = True,
    ) -> str:
        """Add an icon set rule.

        Parameters
        ----------
        icon_style : str
            e.g. ``3Arrows``, ``3TrafficLights1``, ``3Symbols``, ``4Arrows``, ``5Arrows``.
        """
        ws = _resolve_sheet(workbook, sheet_path)

        if icon_style not in _ICON_STYLES:
            raise InvalidValueException(
                icon_style,
                reason=f"Must be one of: {', '.join(sorted(_ICON_STYLES))}",
            )

        # Build default cfvo thresholds (min / percentiles / max)
        n = _ICONS_PER_STYLE.get(icon_style, 3)
        cfvo = [FormatObject(type='min')]
        for i in _builtins_range(1, n - 1):
            pct = round(100 * i / (n - 1)) if n > 2 else 50
            cfvo.append(FormatObject(type='percentile', val=pct))
        cfvo.append(FormatObject(type='max'))
        rule = Rule(type='iconSet')
        rule.iconSet = IconSet(
            iconSet=icon_style,
            showValue=show_value,
            reverse=reverse,
            cfvo=cfvo,
        )
        ws.conditional_formatting.add(range, rule)
        return f"Added icon set ('{icon_style}') on {ws.title}!{range}"

    # ------------------------------------------------------------------
    # Top10
    # ------------------------------------------------------------------

    def add_top10_rule(
        self,
        workbook: Any,
        sheet_path: str,
        range: str,
        top: bool = True,
        percent: bool = False,
        rank: int = 10,
        fill_color: str | None = None,
    ) -> str:
        """Add a Top10 (or bottom-N) rule."""
        ws = _resolve_sheet(workbook, sheet_path)

        if rank < 1 or rank > 1000:
            raise InvalidValueException(rank, reason="Rank must be between 1 and 1000.")

        fill_hex = _parse_color_hex(fill_color)

        rule = Rule(type="top10", percent=percent, rank=rank)
        rule.bottom = not top
        if fill_hex:
            rule.dxf = DifferentialStyle(fill=_make_fill(fill_hex))
        ws.conditional_formatting.add(range, rule)
        direction = "top" if top else "bottom"
        unit = "percent" if percent else "items"
        return f"Added {direction} {rank} {unit} rule on {ws.title}!{range}"

    # ------------------------------------------------------------------
    # AboveAverage
    # ------------------------------------------------------------------

    def add_above_average(
        self,
        workbook: Any,
        sheet_path: str,
        range: str,
        above: bool = True,
        fill_color: str | None = None,
    ) -> str:
        """Add an above-average or below-average rule."""
        ws = _resolve_sheet(workbook, sheet_path)
        fill_hex = _parse_color_hex(fill_color)

        rule = Rule(type='aboveAverage')
        rule.aboveAverage = above
        if fill_hex:
            rule.dxf = DifferentialStyle(fill=_make_fill(fill_hex))
        ws.conditional_formatting.add(range, rule)
        label = "above" if above else "below"
        return f"Added {label}-average rule on {ws.title}!{range}"

    # ------------------------------------------------------------------
    # Text rules
    # ------------------------------------------------------------------

    def add_text_rule(
        self,
        workbook: Any,
        sheet_path: str,
        range: str,
        operator: str,
        text: str,
        fill_color: str | None = None,
    ) -> str:
        """Add a text-based conditional format.

        Parameters
        ----------
        operator : str
            One of ``containsText``, ``notContainsText``, ``beginsWith``, ``endsWith``.
        text : str
            The text to match.
        """
        ws = _resolve_sheet(workbook, sheet_path)
        op = operator.strip()
        if op not in _TEXT_OPERATORS:
            raise InvalidValueException(
                operator,
                reason=f"Must be one of: {', '.join(sorted(_TEXT_OPERATORS))}",
            )

        fill_hex = _parse_color_hex(fill_color)
        fill = _make_fill(fill_hex)

        if op == "containsText":
            rule = Rule(type='containsText', text=text)
            if fill_hex:
                rule.dxf = DifferentialStyle(fill=_make_fill(fill_hex))
        elif op == "notContainsText":
            # openpyxl does not have a dedicated NotContainsTextRule;
            # use FormulaRule with NOT(ISNUMBER(SEARCH(...)))
            escaped = text.replace('"', '""')
            formula = f'=NOT(ISNUMBER(SEARCH("{escaped}",A1)))'
            rule = FormulaRule(formula=[formula], fill=fill)
        elif op == "beginsWith":
            escaped = text.replace('"', '""')
            formula = f'=LEFT(A1,{len(text)})="{escaped}"'
            rule = FormulaRule(formula=[formula], fill=fill)
        elif op == "endsWith":
            escaped = text.replace('"', '""')
            formula = f'=RIGHT(A1,{len(text)})="{escaped}"'
            rule = FormulaRule(formula=[formula], fill=fill)
        else:
            raise InvalidValueException(operator, reason="Unsupported text operator.")

        ws.conditional_formatting.add(range, rule)
        return f"Added text rule ('{op}') on {ws.title}!{range}"

    # ------------------------------------------------------------------
    # Duplicate / Unique
    # ------------------------------------------------------------------

    def add_duplicate_rule(
        self,
        workbook: Any,
        sheet_path: str,
        range: str,
        duplicate: bool = True,
        fill_color: str | None = None,
    ) -> str:
        """Add a duplicate or unique values rule."""
        ws = _resolve_sheet(workbook, sheet_path)
        fill_hex = _parse_color_hex(fill_color)
        fill = _make_fill(fill_hex)

        if duplicate:
            rule = Rule(type='duplicateValues')
        else:
            rule = Rule(type='uniqueValues')
        if fill_hex:
            rule.dxf = DifferentialStyle(fill=fill)
        ws.conditional_formatting.add(range, rule)
        label = "duplicate" if duplicate else "unique"
        return f"Added {label} values rule on {ws.title}!{range}"

    # ------------------------------------------------------------------
    # Expression / Formula
    # ------------------------------------------------------------------

    def add_formula_rule(
        self,
        workbook: Any,
        sheet_path: str,
        range: str,
        formula: str,
        fill_color: str | None = None,
    ) -> str:
        """Add a custom formula-based conditional format.

        Parameters
        ----------
        formula : str
            An Excel formula string (may or may not start with ``=``).
        """
        ws = _resolve_sheet(workbook, sheet_path)

        if not formula or not isinstance(formula, str):
            raise InvalidValueException(formula, reason="Formula must be a non-empty string.")

        # Ensure leading =
        f = formula.strip()
        if not f.startswith("="):
            f = "=" + f

        fill_hex = _parse_color_hex(fill_color)
        rule = FormulaRule(formula=[f], fill=_make_fill(fill_hex))
        ws.conditional_formatting.add(range, rule)
        return f"Added formula rule on {ws.title}!{range}"

    # ------------------------------------------------------------------
    # TimePeriod
    # ------------------------------------------------------------------

    def add_time_period_rule(
        self,
        workbook: Any,
        sheet_path: str,
        range: str,
        time_period: str,
        fill_color: str | None = None,
    ) -> str:
        """Add a time-period based conditional format.

        Parameters
        ----------
        time_period : str
            One of ``yesterday``, ``today``, ``tomorrow``, ``last7Days``,
            ``thisWeek``, ``lastWeek``, ``nextWeek``, ``thisMonth``,
            ``lastMonth``, ``nextMonth``, ``thisQuarter``, ``lastQuarter``,
            ``nextQuarter``, ``thisYear``, ``lastYear``, ``nextYear``.
        """
        ws = _resolve_sheet(workbook, sheet_path)
        tp = time_period.strip()
        if tp not in _TIME_PERIODS:
            raise InvalidValueException(
                time_period,
                reason=f"Must be one of: {', '.join(sorted(_TIME_PERIODS))}",
            )

        fill_hex = _parse_color_hex(fill_color)
        rule = Rule(type='timePeriod', timePeriod=tp)
        if fill_hex:
            rule.dxf = DifferentialStyle(fill=_make_fill(fill_hex))
        ws.conditional_formatting.add(range, rule)
        return f"Added time period rule ('{tp}') on {ws.title}!{range}"

    # ------------------------------------------------------------------
    # ContainsBlanks / NotContainsBlanks
    # ------------------------------------------------------------------

    def add_blank_rule(
        self,
        workbook: Any,
        sheet_path: str,
        range: str,
        blanks: bool = True,
        fill_color: str | None = None,
    ) -> str:
        """Add a contains-blanks or not-contains-blanks rule."""
        ws = _resolve_sheet(workbook, sheet_path)
        fill_hex = _parse_color_hex(fill_color)
        fill = _make_fill(fill_hex)

        if blanks:
            rule = Rule(type='containsBlanks')
        else:
            rule = Rule(type='notContainsBlanks')
        if fill_hex:
            rule.dxf = DifferentialStyle(fill=fill)
        ws.conditional_formatting.add(range, rule)
        label = "contains-blanks" if blanks else "not-contains-blanks"
        return f"Added {label} rule on {ws.title}!{range}"

    # ------------------------------------------------------------------
    # List / Remove / Clear
    # ------------------------------------------------------------------

    def list_conditional_formats(self, workbook: Any, sheet_path: str) -> list[dict]:
        """Return all conditional formatting rules on a sheet as dicts.

        Each dict contains ``range``, ``type``, ``index``, and other
        type-specific fields.
        """
        ws = _resolve_sheet(workbook, sheet_path)
        result: list[dict] = []
        for idx, cf in enumerate(ws.conditional_formatting):
            sqref_str = str(cf.sqref)
            for rule in cf.rules:
                info: dict[str, Any] = {
                    "index": idx,
                    "range": sqref_str,
                    "type": getattr(rule, "type", type(rule).__name__),
                }

                # CellIsRule specifics
                if hasattr(rule, "operator"):
                    info["operator"] = rule.operator
                if hasattr(rule, "formula"):
                    info["formula"] = rule.formula

                # AboveAverageRule
                if hasattr(rule, "above_average"):
                    info["above_average"] = rule.above_average

                # Top10 specifics
                if hasattr(rule, "top"):
                    info["top"] = rule.top
                if hasattr(rule, "percent"):
                    info["percent"] = rule.percent
                if hasattr(rule, "rank"):
                    info["rank"] = rule.rank

                # ColorScale
                if hasattr(rule, "start_color"):
                    info["start_color"] = str(rule.start_color) if rule.start_color else None
                if hasattr(rule, "end_color"):
                    info["end_color"] = str(rule.end_color) if rule.end_color else None
                if hasattr(rule, "mid_color") and rule.mid_color:
                    info["mid_color"] = str(rule.mid_color)

                # IconSet
                if hasattr(rule, "icon_style"):
                    info["icon_style"] = rule.icon_style
                if hasattr(rule, "reverse"):
                    info["reverse"] = rule.reverse

                # DataBar
                if hasattr(rule, "color"):
                    info["color"] = str(rule.color) if rule.color else None
                if hasattr(rule, "showValue"):
                    info["show_value"] = rule.showValue

                # Formula / Expression
                if hasattr(rule, "formula") and rule.formula:
                    info["formula"] = rule.formula

                # Time period
                if hasattr(rule, "timePeriod"):
                    info["time_period"] = rule.timePeriod

                # Dxf (formatting)
                if hasattr(rule, "dxf") and rule.dxf:
                    dxf = rule.dxf
                    if dxf.fill and dxf.fill.fgColor:
                        info["fill_color"] = str(dxf.fill.fgColor.rgb) if dxf.fill.fgColor.rgb else None
                    if dxf.font and dxf.font.color:
                        info["font_color"] = str(dxf.font.color.rgb) if dxf.font.color.rgb else None

                result.append(info)
        return result

    def remove_conditional_format(
        self,
        workbook: Any,
        sheet_path: str,
        index: int,
    ) -> None:
        """Remove a conditional format rule by index.

        The *index* is 0-based, matching the order returned by
        :meth:`list_conditional_formats`.
        """
        ws = _resolve_sheet(workbook, sheet_path)
        cf_list = list(ws.conditional_formatting)
        if index < 0 or index >= len(cf_list):
            raise CliException(
                f"Conditional format index {index} out of range (0..{len(cf_list) - 1}).",
                code="not_found",
            )
        # The conditional formatting list yields ConditionalFormatting objects;
        # get the sqref string from each and use it to delete.
        target = cf_list[index]
        target_sqref = str(target.sqref)
        del ws.conditional_formatting[target_sqref]

    def clear_conditional_formats(self, workbook: Any, sheet_path: str) -> None:
        """Remove all conditional formatting from a sheet."""
        ws = _resolve_sheet(workbook, sheet_path)
        for cf in list(ws.conditional_formatting):
            del ws.conditional_formatting[str(cf.sqref)]
