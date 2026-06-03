# Copyright 2026 OfficeCLI (officecli.ai)
# SPDX-License-Identifier: Apache-2.0

"""Excel (.xlsx) handler extension modules.

Provides advanced Excel features built on top of openpyxl:

- :class:`~.pivot_table.PivotTableHelper` — create and manage pivot tables
- :class:`~.slicer.SlicerHelper` — create and manage slicers for pivot tables
- :class:`~.sort.SortHelper` — multi-key sorting with formatting awareness
- :class:`~.autofilter.AutoFilterHelper` — auto-filter operations on sheets
- :class:`~.named_ranges.NamedRangeHelper` — named range management
- :class:`~.conditional_format.ConditionalFormatHelper` — conditional formatting
- :class:`~.validation.ValidationHelper` — data validation CRUD
- :class:`~.images.ImageHelper` — image operations
- :class:`~.sparklines.SparklineHelper` — sparkline operations
- :class:`~.shapes.ShapeHelper` — shape operations
- :class:`~.print_settings.PrintSettingsHelper` — print/page setup
- :class:`~.protection.ProtectionHelper` — sheet & workbook protection
"""

from __future__ import annotations

from .autofilter import AutoFilterHelper
from .named_ranges import NamedRangeHelper
from .pivot_table import PivotTableHelper
from .slicer import SlicerHelper
from .sort import SortHelper

# Pre-existing modules – import lazily to avoid hard failures
try:
    from .conditional_format import ConditionalFormatHelper  # noqa: F401
except Exception:
    ConditionalFormatHelper = None  # type: ignore[assignment,misc]

try:
    from .images import ImageHelper  # noqa: F401
except Exception:
    ImageHelper = None  # type: ignore[assignment,misc]

try:
    from .print_settings import PrintSettingsHelper  # noqa: F401
except Exception:
    PrintSettingsHelper = None  # type: ignore[assignment,misc]

try:
    from .protection import ProtectionHelper  # noqa: F401
except Exception:
    ProtectionHelper = None  # type: ignore[assignment,misc]

try:
    from .shapes import ShapeHelper  # noqa: F401
except Exception:
    ShapeHelper = None  # type: ignore[assignment,misc]

try:
    from .sparklines import SparklineHelper  # noqa: F401
except Exception:
    SparklineHelper = None  # type: ignore[assignment,misc]

try:
    from .validation import ValidationHelper  # noqa: F401
except Exception:
    ValidationHelper = None  # type: ignore[assignment,misc]

__all__ = [
    "PivotTableHelper",
    "SlicerHelper",
    "SortHelper",
    "AutoFilterHelper",
    "NamedRangeHelper",
    "ConditionalFormatHelper",
    "ImageHelper",
    "PrintSettingsHelper",
    "ProtectionHelper",
    "ShapeHelper",
    "SparklineHelper",
    "ValidationHelper",
]
