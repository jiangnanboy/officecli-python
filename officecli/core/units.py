"""
Core unit conversion utilities for OfficeCLI.

Provides conversions between EMU (English Metric Units) and common units
(cm, inch, point, pixel), plus parsing of dimension strings, colors, font sizes,
and spacing values used throughout Office documents.
"""

from __future__ import annotations

import re
from typing import Optional, Tuple, Union

# ---------------------------------------------------------------------------
# EMU (English Metric Units) conversion constants
# ---------------------------------------------------------------------------
# 1 inch = 914400 EMU
EMU_PER_INCH: int = 914400
EMU_PER_CM: int = 360000  # 914400 / 2.54
EMU_PER_PT: int = 12700   # 914400 / 72
EMU_PER_PX: int = 9525    # 914400 / 96  (at 96 DPI)

# ---------------------------------------------------------------------------
# EMU conversion helpers
# ---------------------------------------------------------------------------

def emu_to_cm(emu: Union[int, float]) -> float:
    """Convert EMU to centimetres."""
    return emu / EMU_PER_CM


def cm_to_emu(cm: Union[int, float]) -> int:
    """Convert centimetres to EMU (rounded to int)."""
    return int(round(cm * EMU_PER_CM))


def emu_to_inch(emu: Union[int, float]) -> float:
    """Convert EMU to inches."""
    return emu / EMU_PER_INCH


def inch_to_emu(inch: Union[int, float]) -> int:
    """Convert inches to EMU (rounded to int)."""
    return int(round(inch * EMU_PER_INCH))


def emu_to_pt(emu: Union[int, float]) -> float:
    """Convert EMU to points."""
    return emu / EMU_PER_PT


def pt_to_emu(pt: Union[int, float]) -> int:
    """Convert points to EMU (rounded to int)."""
    return int(round(pt * EMU_PER_PT))


def emu_to_px(emu: Union[int, float], dpi: int = 96) -> int:
    """Convert EMU to pixels at the given DPI (default 96)."""
    return int(round(emu / (EMU_PER_INCH / dpi)))


def px_to_emu(px: Union[int, float], dpi: int = 96) -> int:
    """Convert pixels to EMU at the given DPI (default 96)."""
    return int(round(px * (EMU_PER_INCH / dpi)))


# ---------------------------------------------------------------------------
# Dimension parsing
# ---------------------------------------------------------------------------

_DIM_RE = re.compile(
    r"""^
    \s*
    (?P<value>-?\d+(?:\.\d+)?)
    \s*
    (?P<unit>cm|in|pt|px|mm)?
    \s*
    $""",
    re.IGNORECASE | re.VERBOSE,
)


def parse_dimension(s: str) -> int:
    """Parse a dimension string and return its value in EMU.

    Supported formats:
        - Raw EMU:  "914400"
        - cm:       "2cm",  "2 cm"
        - mm:       "10mm", "10 mm"
        - inch:     "1in",  "1 in"
        - point:    "72pt", "72 pt"
        - pixel:    "96px", "96 px"

    Returns:
        Integer EMU value.

    Raises:
        ValueError: If the string cannot be parsed.
    """
    if not isinstance(s, str):
        raise TypeError(f"parse_dimension() expects a string, got {type(s).__name__}")

    s = s.strip()
    if not s:
        raise ValueError("Empty dimension string")

    m = _DIM_RE.match(s)
    if not m:
        raise ValueError(f"Cannot parse dimension: {s!r}")

    value = float(m.group("value"))
    unit = (m.group("unit") or "").lower()

    if unit == "" or unit == "emu":
        # Bare number → treated as raw EMU
        return int(value)
    if unit == "cm":
        return cm_to_emu(value)
    if unit == "mm":
        return cm_to_emu(value / 10.0)
    if unit == "in":
        return inch_to_emu(value)
    if unit == "pt":
        return pt_to_emu(value)
    if unit == "px":
        return px_to_emu(value)

    raise ValueError(f"Unknown dimension unit: {unit!r}")


# ---------------------------------------------------------------------------
# Named colour map
# ---------------------------------------------------------------------------

_NAMED_COLORS: dict[str, str] = {
    "black":       "000000",
    "white":       "FFFFFF",
    "red":         "FF0000",
    "green":       "008000",
    "blue":        "0000FF",
    "yellow":      "FFFF00",
    "cyan":        "00FFFF",
    "magenta":     "FF00FF",
    "orange":      "FFA500",
    "purple":      "800080",
    "gray":        "808080",
    "grey":        "808080",
    "darkred":     "8B0000",
    "darkgreen":   "006400",
    "darkblue":    "00008B",
    "lightgray":   "D3D3D3",
    "lightgrey":   "D3D3D3",
    "navy":        "000080",
    "teal":        "008080",
    "maroon":      "800000",
    "olive":       "808000",
    "lime":        "00FF00",
    "aqua":        "00FFFF",
    "silver":      "C0C0C0",
    "fuchsia":     "FF00FF",
    "pink":        "FFC0CB",
    "brown":       "A52A2A",
    "gold":        "FFD700",
    "indigo":      "4B0082",
    "violet":      "EE82EE",
    "coral":       "FF7F50",
    "salmon":      "FA8072",
    "khaki":       "F0E68C",
    "lavender":    "E6E6FA",
    "beige":       "F5F5DC",
    "wheat":       "F5DEB3",
    "ivory":       "FFFFF0",
    "tan":         "D2B48C",
    "tomato":      "FF6347",
    "turquoise":   "40E0D0",
    "crimson":     "DC143C",
    "chocolate":   "D2691E",
    "forestgreen": "228B22",
    "darkorange":  "FF8C00",
    "deeppink":    "FF1493",
    "hotpink":     "FF69B4",
    "orchid":      "DA70D6",
    "plum":        "DDA0DD",
    "sienna":      "A0522D",
    "peru":        "CD853F",
    "slategray":   "708090",
    "steelblue":   "4682B4",
    "darkcyan":    "008B8B",
    "darkmagenta": "8B008B",
    "darkviolet":  "9400D3",
    "springgreen": "00FF7F",
    "yellowgreen": "9ACD32",
    "skyblue":     "87CEEB",
    "lightblue":   "ADD8E6",
    "lightgreen":  "90EE90",
    "lightyellow": "FFFFE0",
    "lightpink":   "FFB6C1",
    "mediumblue":  "0000CD",
    "royalblue":   "4169E1",
}

# Office theme colour aliases
_THEME_COLORS: dict[str, str] = {
    "accent1":    "4472C4",
    "accent2":    "ED7D31",
    "accent3":    "A5A5A5",
    "accent4":    "FFC000",
    "accent5":    "5B9BD5",
    "accent6":    "70AD47",
    "dk1":        "000000",
    "dk2":        "44546A",
    "lt1":        "FFFFFF",
    "lt2":        "E7E6E6",
    "hlink":      "0563C1",
    "folhlink":   "954F72",
    "folHlink":   "954F72",
    "dark1":      "000000",
    "dark2":      "44546A",
    "light1":     "FFFFFF",
    "light2":     "E7E6E6",
    "hyperlink":  "0563C1",
    "followedhyperlink": "954F72",
}

_HEX_RE = re.compile(r"^#?([0-9a-fA-F]{3}|[0-9a-fA-F]{6})$")
_RGB_RE = re.compile(
    r"^\s*rgb\s*\(\s*(\d{1,3})\s*,\s*(\d{1,3})\s*,\s*(\d{1,3})\s*\)\s*$",
    re.IGNORECASE,
)
_RGBA_RE = re.compile(
    r"^\s*rgba\s*\(\s*(\d{1,3})\s*,\s*(\d{1,3})\s*,\s*(\d{1,3})\s*,\s*([01]?\.\d+)\s*\)\s*$",
    re.IGNORECASE,
)


def parse_color(s: str) -> str:
    """Parse a colour string and return a 6-digit uppercase hex string (no leading #).

    Supported formats:
        - Hex:           "#FF0000", "FF0000", "#F00", "F00"
        - Named:         "red", "blue", "darkgreen"
        - RGB notation:  "rgb(255, 0, 0)", "RGB(255,0,0)"
        - RGBA notation: "rgba(255, 0, 0, 0.5)"  (alpha is discarded)
        - Theme colours: "accent1", "dk1", "lt2", "hlink"

    Returns:
        6-character uppercase hex string, e.g. "FF0000".

    Raises:
        ValueError: If the colour cannot be parsed.
    """
    if not isinstance(s, str):
        raise TypeError(f"parse_color() expects a string, got {type(s).__name__}")

    s = s.strip()

    # Empty / transparent
    if s in ("", "transparent", "none", "auto"):
        return "000000"

    # Hex colour
    hex_match = _HEX_RE.match(s)
    if hex_match:
        hex_val = hex_match.group(1).upper()
        # Expand 3-digit shorthand
        if len(hex_val) == 3:
            hex_val = "".join(ch * 2 for ch in hex_val)
        return hex_val

    # rgb() notation
    rgb_match = _RGB_RE.match(s)
    if rgb_match:
        r, g, b = int(rgb_match.group(1)), int(rgb_match.group(2)), int(rgb_match.group(3))
        if not all(0 <= v <= 255 for v in (r, g, b)):
            raise ValueError(f"RGB values must be 0-255: {s!r}")
        return f"{r:02X}{g:02X}{b:02X}"

    # rgba() notation (alpha ignored)
    rgba_match = _RGBA_RE.match(s)
    if rgba_match:
        r, g, b = int(rgba_match.group(1)), int(rgba_match.group(2)), int(rgba_match.group(3))
        if not all(0 <= v <= 255 for v in (r, g, b)):
            raise ValueError(f"RGBA values must be 0-255: {s!r}")
        return f"{r:02X}{g:02X}{b:02X}"

    # Theme colour (case-insensitive)
    lower = s.lower()
    if lower in _THEME_COLORS:
        return _THEME_COLORS[lower]

    # Named colour (case-insensitive)
    if lower in _NAMED_COLORS:
        return _NAMED_COLORS[lower].upper()

    raise ValueError(f"Cannot parse colour: {s!r}")


# ---------------------------------------------------------------------------
# Font-size parsing
# ---------------------------------------------------------------------------

_FONTSIZE_RE = re.compile(
    r"""^\s*
    (?P<value>\d+(?:\.\d+)?)
    \s*(?P<unit>pt|px)?
    \s*$""",
    re.IGNORECASE | re.VERBOSE,
)


def parse_font_size(s: str) -> float:
    """Parse a font-size string and return the size in points.

    Supported formats:
        - Points (explicit):  "14pt", "10.5pt"
        - Points (bare):      "14", "10.5"   → assumed pt
        - Pixels:              "20px"          → converted using 96 DPI (1 pt ≈ 1.333 px)

    Returns:
        Float value in points.

    Raises:
        ValueError: If the string cannot be parsed.
    """
    if not isinstance(s, str):
        raise TypeError(f"parse_font_size() expects a string, got {type(s).__name__}")

    s = s.strip()
    if not s:
        raise ValueError("Empty font-size string")

    m = _FONTSIZE_RE.match(s)
    if not m:
        raise ValueError(f"Cannot parse font size: {s!r}")

    value = float(m.group("value"))
    unit = (m.group("unit") or "pt").lower()

    if unit == "pt":
        return value
    if unit == "px":
        return value * 72.0 / 96.0  # px → pt at 96 DPI

    raise ValueError(f"Unknown font-size unit: {unit!r}")


# ---------------------------------------------------------------------------
# Spacing parsing
# ---------------------------------------------------------------------------

class SpacingValue:
    """Represents a parsed spacing value.

    Attributes:
        kind: One of ``'pt'``, ``'cm'``, ``'multiplier'``, ``'percent'``, ``'emu'``.
        value: The numeric value.
    """

    __slots__ = ("kind", "value")

    def __init__(self, kind: str, value: float) -> None:
        self.kind = kind
        self.value = value

    def to_emu(self) -> int:
        """Convert the spacing to EMU."""
        if self.kind == "pt":
            return pt_to_emu(self.value)
        if self.kind == "cm":
            return cm_to_emu(self.value)
        if self.kind == "emu":
            return int(round(self.value))
        # For multiplier/percent there is no fixed EMU; use a reasonable default
        # of 12pt line spacing as the base, which is a common paragraph default.
        base_pt = 12.0
        if self.kind == "multiplier":
            return pt_to_emu(self.value * base_pt)
        if self.kind == "percent":
            return pt_to_emu((self.value / 100.0) * base_pt)
        raise RuntimeError(f"Unknown spacing kind: {self.kind}")

    def to_points(self, base_pt: float = 12.0) -> float:
        """Convert the spacing to points, using *base_pt* for relative values."""
        if self.kind == "pt":
            return self.value
        if self.kind == "cm":
            return self.value / 2.54 * 72.0
        if self.kind == "multiplier":
            return self.value * base_pt
        if self.kind == "percent":
            return (self.value / 100.0) * base_pt
        if self.kind == "emu":
            return emu_to_pt(self.value)
        raise RuntimeError(f"Unknown spacing kind: {self.kind}")

    def __repr__(self) -> str:
        return f"SpacingValue(kind={self.kind!r}, value={self.value})"


_SPACING_RE = re.compile(
    r"""^\s*
    (?P<value>-?\d+(?:\.\d+)?)
    \s*
    (?P<unit>pt|cm|px|mm|x|%|emu)?
    \s*$""",
    re.IGNORECASE | re.VERBOSE,
)


def parse_spacing(s: str) -> SpacingValue:
    """Parse a spacing string and return a :class:`SpacingValue`.

    Supported formats:
        - Points:   ``"12pt"``, ``"6pt"``
        - cm:       ``"0.5cm"``, ``"1cm"``
        - mm:       ``"5mm"``
        - Multiplier: ``"1.5x"``, ``"2x"``
        - Percent:  ``"150%"``, ``"200%"``
        - Raw EMU:  ``"240000emu"``
        - Bare number: ``"12"`` → assumed pt

    Returns:
        :class:`SpacingValue` instance.
    """
    if not isinstance(s, str):
        raise TypeError(f"parse_spacing() expects a string, got {type(s).__name__}")

    s = s.strip()
    if not s:
        raise ValueError("Empty spacing string")

    m = _SPACING_RE.match(s)
    if not m:
        raise ValueError(f"Cannot parse spacing: {s!r}")

    value = float(m.group("value"))
    unit = (m.group("unit") or "pt").lower()

    if unit == "pt":
        return SpacingValue("pt", value)
    if unit == "cm":
        return SpacingValue("cm", value)
    if unit == "mm":
        return SpacingValue("cm", value / 10.0)
    if unit == "px":
        return SpacingValue("pt", value * 72.0 / 96.0)
    if unit == "x":
        return SpacingValue("multiplier", value)
    if unit == "%":
        return SpacingValue("percent", value)
    if unit == "emu":
        return SpacingValue("emu", value)

    raise ValueError(f"Unknown spacing unit: {unit!r}")
