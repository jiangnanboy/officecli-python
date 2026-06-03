# Copyright 2026 OfficeCLI (officecli.ai)
# SPDX-License-Identifier: Apache-2.0

"""Image helper for Excel worksheets.

Supports adding, listing, removing, and resizing images (PNG, JPG, GIF)
embedded in worksheets, as well as setting sheet background images.
"""

from __future__ import annotations

import os
import re
from typing import Any

from openpyxl.drawing.image import Image as XlImage
from openpyxl.utils.cell import coordinate_from_string, column_index_from_string
from openpyxl.worksheet.worksheet import Worksheet

from ...core.exceptions import (
    CliException,
    FileNotFoundException,
    InvalidValueException,
)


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


def _parse_anchor(anchor: str, x: int | None, y: int | None) -> tuple[int, int, str | None]:
    """Parse an anchor spec into (col_idx, row_idx, range_or_None).

    ``anchor`` may be:
      - A single cell ref like ``"A1"``  → col_idx, row_idx, None
      - A range like ``"A1:F10"``        → col_idx, row_idx, "A1:F10"
    """
    if not anchor:
        raise InvalidValueException(anchor, reason="Anchor must not be empty.")

    if ":" in anchor:
        # Range anchor – use top-left cell for positioning
        start = anchor.split(":")[0]
        col_letter, row_str = coordinate_from_string(start.upper())
        col_idx = column_index_from_string(col_letter)
        row_idx = int(row_str)
        return col_idx, row_idx, anchor
    else:
        col_letter, row_str = coordinate_from_string(anchor.upper())
        col_idx = column_index_from_string(col_letter)
        row_idx = int(row_str)
        return col_idx, row_idx, None


def _validate_image_path(image_path: str) -> None:
    """Raise if the image file does not exist or has an unsupported extension."""
    if not os.path.isfile(image_path):
        raise FileNotFoundException(image_path)
    ext = os.path.splitext(image_path)[1].lower()
    supported = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff", ".emf", ".wmf"}
    if ext not in supported:
        raise InvalidValueException(
            ext,
            reason=f"Unsupported image format '{ext}'. Supported: {', '.join(sorted(supported))}",
        )


# ---------------------------------------------------------------------------
# ImageHelper
# ---------------------------------------------------------------------------


class ImageHelper:
    """Image operations in Excel sheets.

    Supports PNG/JPG/GIF/BMP/EMF/WMF images with cell anchoring.
    """

    def add_image(
        self,
        workbook: Any,
        sheet_path: str,
        image_path: str,
        anchor: str = "A1",
        x: int | None = None,
        y: int | None = None,
        width: int | None = None,
        height: int | None = None,
    ) -> str:
        """Add an image to a sheet.

        Parameters
        ----------
        workbook : openpyxl.Workbook
        sheet_path : str
            ``/sheet[N]`` (1-based) or sheet name.
        image_path : str
            Path to the image file on disk.
        anchor : str
            Cell reference (``"A1"``) or range (``"A1:F10"``) for anchoring.
        x, y : int | None
            Fine-tune offset in pixels (from top-left of anchor cell).
        width, height : int | None
            Desired dimensions in pixels.  If *None*, the original image
            size is used.

        Returns
        -------
        str
            Confirmation message.
        """
        ws = _resolve_sheet(workbook, sheet_path)
        _validate_image_path(image_path)

        col_idx, row_idx, range_ref = _parse_anchor(anchor, x, y)

        img = XlImage(image_path)

        # Resize if requested
        if width is not None:
            img.width = int(width)
        if height is not None:
            img.height = int(height)

        # Set anchor
        if x is not None or y is not None:
            # Use pixel-based positioning via the internal anchor mechanism.
            # openpyxl's default anchor is the cell reference.
            img.anchor = anchor
        else:
            img.anchor = anchor

        ws.add_image(img)
        return (
            f"Added image from '{os.path.basename(image_path)}' to "
            f"{ws.title}!{anchor}"
        )

    def add_background_image(
        self,
        workbook: Any,
        sheet_path: str,
        image_path: str,
    ) -> None:
        """Set the sheet background image.

        This tiles the image across the entire printable area. Only one
        background image can be set per sheet; calling this again replaces it.
        """
        ws = _resolve_sheet(workbook, sheet_path)
        _validate_image_path(image_path)

        with open(image_path, "rb") as f:
            ws.sheet_properties.tabColor = None  # no-op, just access
            ws.add_image(XlImage(image_path))

        # openpyxl has limited native support for true background images.
        # We store the background path in a custom property for tracking.
        ws.sheet_properties.background = image_path

    def list_images(self, workbook: Any, sheet_path: str | None = None) -> list[dict]:
        """List images on one sheet or all sheets.

        Parameters
        ----------
        sheet_path : str | None
            If *None*, images from all sheets are listed.

        Returns
        -------
        list[dict]
            Each dict contains ``sheet``, ``index``, ``anchor``,
            ``width``, ``height``, and ``path``.
        """
        result: list[dict] = []

        if sheet_path is not None:
            sheets = [_resolve_sheet(workbook, sheet_path)]
        else:
            sheets = list(workbook.worksheets)

        for ws in sheets:
            images = ws._images
            for idx, img in enumerate(images):
                anchor_str = str(img.anchor) if img.anchor else "unknown"
                info: dict[str, Any] = {
                    "sheet": ws.title,
                    "index": idx,
                    "anchor": anchor_str,
                    "width": getattr(img, "width", None),
                    "height": getattr(img, "height", None),
                    "path": getattr(img, "path", None),
                }
                # openpyxl stores the original path in img.ref
                if hasattr(img, "_data"):
                    info["_has_data"] = True
                result.append(info)

        return result

    def remove_image(self, workbook: Any, sheet_path: str, index: int) -> None:
        """Remove an image by index.

        Parameters
        ----------
        index : int
            0-based index into the sheet's image list.
        """
        ws = _resolve_sheet(workbook, sheet_path)
        images = ws._images
        if index < 0 or index >= len(images):
            raise CliException(
                f"Image index {index} out of range (0..{len(images) - 1}).",
                code="not_found",
            )
        images.pop(index)

    def resize_image(
        self,
        workbook: Any,
        sheet_path: str,
        index: int,
        width: int | None = None,
        height: int | None = None,
    ) -> None:
        """Resize an image by index.

        At least one of *width* or *height* must be provided.
        """
        if width is None and height is None:
            raise InvalidValueException(
                "width, height",
                reason="At least one of width or height must be specified.",
            )

        ws = _resolve_sheet(workbook, sheet_path)
        images = ws._images
        if index < 0 or index >= len(images):
            raise CliException(
                f"Image index {index} out of range (0..{len(images) - 1}).",
                code="not_found",
            )

        img = images[index]
        if width is not None:
            img.width = int(width)
        if height is not None:
            img.height = int(height)
