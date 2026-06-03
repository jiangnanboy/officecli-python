"""
PictureEffectsHelper - Picture adjustment and effect operations for PowerPoint.

Provides methods to set brightness, contrast, colour temperature,
saturation, blur, sharpen, and shadow effects on picture shapes
(``p:pic``).  Uses the OOXML colour transform and effect elements
within ``a:blip`` and ``a:effectLst``.

Brightness and contrast use ``a:lum``, colour temperature and
saturation use ``a:hsl``, blur uses ``a:blur`` (child of
``a:blip``), and shadow effects use ``a:outerShdw`` / ``a:innerShdw``
in ``a:effectLst`` under the shape's ``p:spPr``.

All numeric values follow PowerPoint conventions:
    - Brightness/Contrast: -100 to 100 (percentage shift)
    - Saturation: 0 to 100 (percentage)
    - Colour temperature: 0 to 100 (arbitrary scale mapped to hue shift)
    - Blur radius: EMU (English Metric Units, 12700 EMU = 1 point)
"""

from __future__ import annotations

import re
from typing import Any

from lxml import etree
from pptx.oxml.ns import qn


# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------

_EMU_PER_PT = 12700

# Shadow type → OOXML element name
_SHADOW_ELEMENTS: dict[str, str] = {
    "outer":      "outerShdw",
    "inner":      "innerShdw",
    "perspective": "prstShdw",
}

# Effect type → blip child element local names for removal/query
_BLIP_TRANSFORM_TAGS: dict[str, list[str]] = {
    "brightness": ["lum"],
    "contrast":   ["lum"],
    "color_temperature": ["hsl"],
    "saturation": ["hsl"],
    "blur":       ["blur"],
    "sharpen":    ["sharpen"],
    "duotone":    ["duotone"],
    "grayscale":  ["grayscl"],
    "invert":     ["inv"],
    "bilevel":    ["biLevel"],
    "sepia":      ["sepia"],
}

# All possible blip transform tag names (local)
_ALL_BLIP_TRANSFORM_LOCALS: set[str] = {
    "alphaBiLevel", "alphaFloor", "alphaInv", "alphaMod", "alphaModFix",
    "alphaRepl", "biLevel", "blur", "clrChange", "clrRepl", "duotone",
    "fillOverlay", "grayscl", "hsl", "inv", "lum", "tint", "sharpen",
}


# ---------------------------------------------------------------------------
# Internal XML helpers
# ---------------------------------------------------------------------------

def _mk(name: str, **attribs) -> etree._Element:
    """Create an lxml element with optional attributes."""
    el = etree.Element(qn(name))
    for k, v in attribs.items():
        el.set(k, str(v))
    return el


def _mk_text(name: str, text: str) -> etree._Element:
    """Create an lxml element with text content."""
    el = etree.Element(qn(name))
    el.text = text
    return el


def _hex_color_to_srgb(hex_color: str) -> etree._Element:
    """Build ``a:srgbClr`` element from a hex colour string."""
    s = hex_color.strip().lstrip("#").upper()
    return _mk("a:srgbClr", val=s)


def _pct_to_ooxml(pct: float) -> int:
    """Convert 0.0-1.0 to OOXML 0-100 000."""
    return int(round(pct * 100000))


def _pt_to_emu(pt: float) -> int:
    """Convert points to EMU."""
    return int(round(pt * _EMU_PER_PT))


def _deg_to_ooxml(deg: float) -> int:
    """Convert degrees to OOXML angle (60 000ths of a degree)."""
    return int(deg * 60000)


def _emu_to_pt(emu: int) -> float:
    """Convert EMU to points."""
    return emu / _EMU_PER_PT if emu else 0.0


def _ooxml_to_pct(val: int) -> float:
    """Convert OOXML 0-100 000 to 0.0-1.0."""
    return val / 100000.0 if val else 0.0


def _local_name(tag: str) -> str:
    """Extract the local name from an lxml tag string."""
    if isinstance(tag, str) and "}" in tag:
        return tag.split("}")[-1]
    return tag


# ---------------------------------------------------------------------------
# PictureEffectsHelper
# ---------------------------------------------------------------------------

class PictureEffectsHelper:
    """Picture adjustment and effect operations.

    Parameters
    ----------
    prs :
        A ``python-pptx`` :class:`~pptx.presentation.Presentation`.
    slides :
        ``prs.slides`` – kept as a separate reference.
    """

    def __init__(self, prs, slides) -> None:
        self._prs = prs
        self._slides = list(slides)

    # ------------------------------------------------------------------
    # Path resolution
    # ------------------------------------------------------------------

    def _resolve_slide(self, slide_path: str):
        """Parse ``/slide[N]`` and return the python-pptx slide object."""
        m = re.match(r"^/slide\[(\d+)\]$", slide_path.strip())
        if not m:
            raise ValueError(
                f"Invalid slide path: {slide_path!r}. "
                "Expected format: /slide[N]"
            )
        idx = int(m.group(1)) - 1
        if idx < 0 or idx >= len(self._slides):
            raise IndexError(
                f"Slide index out of range: {idx + 1} "
                f"(1-{len(self._slides)})"
            )
        return self._slides[idx]

    def _resolve_shape_element(self, shape_path: str) -> etree._Element:
        """Parse ``/slide[N]/shape[M]`` and return the shape's XML element."""
        m = re.match(
            r"^/slide\[(\d+)\]/(?:shape|table|chart|picture|group|connector)"
            r"\[(\d+)\]$",
            shape_path.strip(),
        )
        if not m:
            raise ValueError(
                f"Invalid shape path: {shape_path!r}. "
                "Expected format: /slide[N]/shape[M]"
            )
        slide_idx = int(m.group(1)) - 1
        shape_idx = int(m.group(2)) - 1
        if slide_idx < 0 or slide_idx >= len(self._slides):
            raise IndexError(f"Slide {slide_idx + 1} out of range")
        slide = self._slides[slide_idx]
        shapes = list(slide.shapes)
        if shape_idx < 0 or shape_idx >= len(shapes):
            raise IndexError(
                f"Shape {shape_idx + 1} out of range on slide "
                f"{slide_idx + 1} (1-{len(shapes)})"
            )
        return shapes[shape_idx]._element

    # ------------------------------------------------------------------
    # Blip access helpers
    # ------------------------------------------------------------------

    def _get_or_create_blip(self, sp_elem: etree._Element) -> etree._Element | None:
        """Find or create the ``a:blip`` element for a picture.

        For ``p:pic`` shapes the blip is under ``p:blipFill/a:blip``.
        For other shapes with ``a:blipFill`` it's under
        ``p:spPr/a:blipFill/a:blip``.

        Returns *None* if the shape has no image reference (cannot
        apply picture effects to a non-picture shape).
        """
        # Try p:blipFill (standard for p:pic)
        blip_fill = sp_elem.find(qn("p:blipFill"))
        if blip_fill is None:
            # Try p:spPr > a:blipFill
            sp_pr = sp_elem.find(qn("p:spPr"))
            if sp_pr is not None:
                blip_fill = sp_pr.find(qn("a:blipFill"))

        if blip_fill is None:
            return None

        blip = blip_fill.find(qn("a:blip"))
        if blip is None:
            return None

        return blip

    def _get_or_create_effect_lst(
        self, sp_elem: etree._Element
    ) -> etree._Element:
        """Get or create ``a:effectLst`` under the shape's ``p:spPr``."""
        sp_pr = sp_elem.find(qn("p:spPr"))
        if sp_pr is None:
            sp_pr = sp_elem.find(qn("p:grpSpPr"))
        if sp_pr is None:
            sp_pr = _mk("p:spPr")
            nv = sp_elem.find(qn("p:nvSpPr"))
            if nv is None:
                nv = sp_elem.find(qn("p:nvPicPr"))
            if nv is not None:
                nv.addnext(sp_pr)
            else:
                sp_elem.insert(0, sp_pr)

        effect_lst = sp_pr.find(qn("a:effectLst"))
        if effect_lst is None:
            effect_lst = _mk("a:effectLst")
            sp_pr.append(effect_lst)

        return effect_lst

    # ------------------------------------------------------------------
    # Remove blip transforms
    # ------------------------------------------------------------------

    @staticmethod
    def _remove_blip_transform(
        blip: etree._Element,
        transform_type: str | None = None,
    ) -> int:
        """Remove colour transform elements from ``a:blip``.

        Parameters
        ----------
        blip :
            The ``a:blip`` element.
        transform_type :
            Logical name like ``"brightness"``, ``"contrast"``,
            ``"blur"``, etc.  If *None*, remove *all* transforms
            (except ``a:effectLst``).

        Returns
        -------
        int
            Number of elements removed.
        """
        if transform_type is None:
            # Remove all colour transform children (keep effectLst)
            removed = 0
            for child in list(blip):
                local = _local_name(child.tag)
                if local != "effectLst":
                    blip.remove(child)
                    removed += 1
            return removed

        tags = _BLIP_TRANSFORM_TAGS.get(transform_type, [])
        removed = 0
        for tag in tags:
            for child in list(blip):
                if _local_name(child.tag) == tag:
                    blip.remove(child)
                    removed += 1
        return removed

    # ------------------------------------------------------------------
    # Public API: Brightness
    # ------------------------------------------------------------------

    def set_brightness(
        self,
        slide_path: str,
        shape_path: str,
        value: float,
    ) -> None:
        """Set picture brightness.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        shape_path :
            Path like ``/slide[1]/shape[2]``.
        value :
            Brightness adjustment from -100 (black) to 100 (white).
            0 = no change.
        """
        if not -100 <= value <= 100:
            raise ValueError(
                f"Brightness must be between -100 and 100, got {value}"
            )

        sp_elem = self._resolve_shape_element(shape_path)
        blip = self._get_or_create_blip(sp_elem)
        if blip is None:
            raise ValueError(
                f"Shape at {shape_path} has no picture fill. "
                "Picture effects require a picture (p:pic) or blipFill."
            )

        # Preserve existing contrast BEFORE removing lum
        existing_contrast = 0
        for child in blip:
            if _local_name(child.tag) == "lum":
                try:
                    existing_contrast = int(child.get("contrast", "0"))
                except (ValueError, TypeError):
                    pass
                break

        # Remove existing lum transform
        self._remove_blip_transform(blip, "brightness")

        # Create a:lum element
        # bright: thousandths of percent (-100000 to 100000)
        bright_ooxml = int(value * 1000)
        lum = _mk("a:lum", bright=str(bright_ooxml))
        lum.set("contrast", str(existing_contrast))

        # Insert before effectLst (if present) or at end
        effect_lst = blip.find(qn("a:effectLst"))
        if effect_lst is not None:
            effect_lst.addprevious(lum)
        else:
            blip.append(lum)

    # ------------------------------------------------------------------
    # Public API: Contrast
    # ------------------------------------------------------------------

    def set_contrast(
        self,
        slide_path: str,
        shape_path: str,
        value: float,
    ) -> None:
        """Set picture contrast.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        shape_path :
            Path like ``/slide[1]/shape[2]``.
        value :
            Contrast adjustment from -100 (washed out) to 100
            (maximum contrast).  0 = no change.
        """
        if not -100 <= value <= 100:
            raise ValueError(
                f"Contrast must be between -100 and 100, got {value}"
            )

        sp_elem = self._resolve_shape_element(shape_path)
        blip = self._get_or_create_blip(sp_elem)
        if blip is None:
            raise ValueError(
                f"Shape at {shape_path} has no picture fill. "
                "Picture effects require a picture (p:pic) or blipFill."
            )

        # Preserve existing brightness BEFORE removing lum
        existing_bright = 0
        for child in blip:
            if _local_name(child.tag) == "lum":
                try:
                    existing_bright = int(child.get("bright", "0"))
                except (ValueError, TypeError):
                    pass
                break

        # Remove existing lum transform
        self._remove_blip_transform(blip, "contrast")

        # a:lum shares bright AND contrast in one element
        contrast_ooxml = int(value * 1000)
        lum = _mk("a:lum", bright=str(existing_bright),
                  contrast=str(contrast_ooxml))

        effect_lst = blip.find(qn("a:effectLst"))
        if effect_lst is not None:
            effect_lst.addprevious(lum)
        else:
            blip.append(lum)

    # ------------------------------------------------------------------
    # Public API: Colour temperature
    # ------------------------------------------------------------------

    def set_color_temperature(
        self,
        slide_path: str,
        shape_path: str,
        value: float,
    ) -> None:
        """Set picture colour temperature.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        shape_path :
            Path like ``/slide[1]/shape[2]``.
        value :
            Colour temperature from 0 (cool/blue) to 100
            (warm/orange-red).  50 = neutral (no shift).
        """
        if not 0 <= value <= 100:
            raise ValueError(
                f"Color temperature must be between 0 and 100, "
                f"got {value}"
            )

        sp_elem = self._resolve_shape_element(shape_path)
        blip = self._get_or_create_blip(sp_elem)
        if blip is None:
            raise ValueError(
                f"Shape at {shape_path} has no picture fill. "
                "Picture effects require a picture (p:pic) or blipFill."
            )

        # Preserve existing sat/lum BEFORE removing hsl
        existing_sat = 100000  # default 100%
        existing_lum = 0
        for child in blip:
            if _local_name(child.tag) == "hsl":
                try:
                    existing_sat = int(child.get("sat", "100000"))
                    existing_lum = int(child.get("lum", "0"))
                except (ValueError, TypeError):
                    pass
                break

        self._remove_blip_transform(blip, "color_temperature")

        # Map 0-100 temperature to hue shift:
        # 50 = no shift (hue=0)
        # 0  = cool (shift toward blue, hue=240)
        # 100 = warm (shift toward orange, hue=30)
        if value < 50:
            # Cool: map 0-50 → hue 2400000-0 (in 60k-of-degree units)
            hue_shift = int((50 - value) / 50 * 240 * 60000)
        elif value > 50:
            # Warm: map 50-100 → hue 0 to 30 degrees
            hue_shift = -int((value - 50) / 50 * 30 * 60000)
        else:
            hue_shift = 0

        hsl = _mk(
            "a:hsl",
            hue=str(hue_shift),
            sat=str(existing_sat),
            lum=str(existing_lum),
        )

        effect_lst = blip.find(qn("a:effectLst"))
        if effect_lst is not None:
            effect_lst.addprevious(hsl)
        else:
            blip.append(hsl)

    # ------------------------------------------------------------------
    # Public API: Saturation
    # ------------------------------------------------------------------

    def set_saturation(
        self,
        slide_path: str,
        shape_path: str,
        value: float,
    ) -> None:
        """Set picture saturation.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        shape_path :
            Path like ``/slide[1]/shape[2]``.
        value :
            Saturation from 0 (grayscale) to 100 (full saturation).
            100 = no change.
        """
        if not 0 <= value <= 100:
            raise ValueError(
                f"Saturation must be between 0 and 100, got {value}"
            )

        sp_elem = self._resolve_shape_element(shape_path)
        blip = self._get_or_create_blip(sp_elem)
        if blip is None:
            raise ValueError(
                f"Shape at {shape_path} has no picture fill. "
                "Picture effects require a picture (p:pic) or blipFill."
            )

        # Preserve existing hue/lum BEFORE removing hsl
        existing_hue = 0
        existing_lum = 0
        for child in blip:
            if _local_name(child.tag) == "hsl":
                try:
                    existing_hue = int(child.get("hue", "0"))
                    existing_lum = int(child.get("lum", "0"))
                except (ValueError, TypeError):
                    pass
                break

        self._remove_blip_transform(blip, "saturation")

        sat_ooxml = int(value * 1000)  # thousandths of percent

        hsl = _mk(
            "a:hsl",
            hue=str(existing_hue),
            sat=str(sat_ooxml),
            lum=str(existing_lum),
        )

        effect_lst = blip.find(qn("a:effectLst"))
        if effect_lst is not None:
            effect_lst.addprevious(hsl)
        else:
            blip.append(hsl)

    # ------------------------------------------------------------------
    # Public API: Blur
    # ------------------------------------------------------------------

    def set_blur(
        self,
        slide_path: str,
        shape_path: str,
        radius: int,
    ) -> None:
        """Set a blur effect on a picture.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        shape_path :
            Path like ``/slide[1]/shape[2]``.
        radius :
            Blur radius in EMU.  Common values:
            50 800 EMU ≈ 4 pt, 127 000 EMU ≈ 10 pt,
            254 000 EMU ≈ 20 pt.
        """
        if radius < 0:
            raise ValueError(f"Blur radius must be non-negative, got {radius}")

        sp_elem = self._resolve_shape_element(shape_path)
        blip = self._get_or_create_blip(sp_elem)
        if blip is None:
            raise ValueError(
                f"Shape at {shape_path} has no picture fill. "
                "Picture effects require a picture (p:pic) or blipFill."
            )

        self._remove_blip_transform(blip, "blur")

        blur = _mk("a:blur", rad=str(radius))

        effect_lst = blip.find(qn("a:effectLst"))
        if effect_lst is not None:
            effect_lst.addprevious(blur)
        else:
            blip.append(blur)

    # ------------------------------------------------------------------
    # Public API: Sharpen
    # ------------------------------------------------------------------

    def set_sharpen(
        self,
        slide_path: str,
        shape_path: str,
        amount: float,
    ) -> None:
        """Apply a sharpen effect to a picture.

        OOXML does not have a native sharpen element.  This
        implementation applies an ``a:sharpen`` element which is
        recognised by some PowerPoint versions.  For maximum
        compatibility, ``amount`` should be between 0 and 100.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        shape_path :
            Path like ``/slide[1]/shape[2]``.
        amount :
            Sharpen amount (0.0 to 1.0, where 0 = none,
            1.0 = maximum).  Stored as a percentage value.
        """
        if not 0 <= amount <= 1:
            raise ValueError(
                f"Sharpen amount must be between 0 and 1, got {amount}"
            )

        sp_elem = self._resolve_shape_element(shape_path)
        blip = self._get_or_create_blip(sp_elem)
        if blip is None:
            raise ValueError(
                f"Shape at {shape_path} has no picture fill. "
                "Picture effects require a picture (p:pic) or blipFill."
            )

        self._remove_blip_transform(blip, "sharpen")

        # Use an artistic effect approach: apply as a pseudo-sharpen
        # by storing the amount for renderers that support it.
        pct_val = _pct_to_ooxml(amount)
        sharpen = _mk("a:sharpen", amount=str(pct_val))

        effect_lst = blip.find(qn("a:effectLst"))
        if effect_lst is not None:
            effect_lst.addprevious(sharpen)
        else:
            blip.append(sharpen)

    # ------------------------------------------------------------------
    # Public API: Picture shadow
    # ------------------------------------------------------------------

    def add_picture_shadow(
        self,
        slide_path: str,
        shape_path: str,
        shadow_type: str = "outer",
        blur: float = 6.0,
        distance: float = 3.0,
        direction: float = 45.0,
        color: str = "000000",
        alpha: float = 0.5,
        rotate_with_shape: bool = True,
    ) -> None:
        """Add a shadow effect to a picture.

        The shadow is applied via ``a:effectLst`` under the shape's
        ``p:spPr`` (shape-level shadow, visible on the picture
        element).

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        shape_path :
            Path like ``/slide[1]/shape[2]``.
        shadow_type :
            ``"outer"``, ``"inner"``, or ``"perspective"``.
        blur :
            Shadow blur radius in points.
        distance :
            Shadow offset distance in points.
        direction :
            Shadow direction angle in degrees (0-360).
        color :
            Hex colour string (e.g. ``"000000"``).
        alpha :
            Shadow opacity (0.0 – 1.0).
        rotate_with_shape :
            Whether the shadow rotates with the shape.
        """
        sp_elem = self._resolve_shape_element(shape_path)
        effect_lst = self._get_or_create_effect_lst(sp_elem)

        # Remove existing shadows
        for tag_name in ("outerShdw", "innerShdw", "prstShdw"):
            old = effect_lst.find(qn(f"a:{tag_name}"))
            if old is not None:
                effect_lst.remove(old)

        # Build shadow element
        tag = _SHADOW_ELEMENTS.get(shadow_type.lower(), "outerShdw")
        shdw = _mk(
            f"a:{tag}",
            blurRad=str(_pt_to_emu(blur)),
            dist=str(_pt_to_emu(distance)),
            dir=str(_deg_to_ooxml(direction)),
            rotWithShape="1" if rotate_with_shape else "0",
        )

        if shadow_type.lower() == "perspective":
            shdw.set("prst", "orthoOff")

        # Colour
        color_el = _hex_color_to_srgb(color)
        alpha_el = _mk("a:alpha", val=str(_pct_to_ooxml(alpha)))
        color_el.append(alpha_el)
        shdw.append(color_el)

        effect_lst.append(shdw)

    # ------------------------------------------------------------------
    # Public API: Remove picture effects
    # ------------------------------------------------------------------

    def remove_picture_effects(
        self,
        slide_path: str,
        shape_path: str,
        effect_type: str | None = None,
    ) -> None:
        """Remove picture effects from a shape.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        shape_path :
            Path like ``/slide[1]/shape[2]``.
        effect_type :
            Specific effect to remove: ``"brightness"``,
            ``"contrast"``, ``"color_temperature"``, ``"saturation"``,
            ``"blur"``, ``"sharpen"``, ``"shadow"``, ``"duotone"``.
            If *None*, all picture effects are removed.
        """
        sp_elem = self._resolve_shape_element(shape_path)

        if effect_type == "shadow":
            # Remove from effectLst (shape-level shadow)
            sp_pr = sp_elem.find(qn("p:spPr"))
            if sp_pr is not None:
                effect_lst = sp_pr.find(qn("a:effectLst"))
                if effect_lst is not None:
                    for tag_name in ("outerShdw", "innerShdw", "prstShdw"):
                        el = effect_lst.find(qn(f"a:{tag_name}"))
                        if el is not None:
                            effect_lst.remove(el)
                    # Clean up empty effectLst
                    if len(effect_lst) == 0:
                        sp_pr.remove(effect_lst)
            return

        # Remove from blip transforms
        blip = self._get_or_create_blip(sp_elem)
        if blip is not None:
            self._remove_blip_transform(blip, effect_type)

        # If effect_type is None, also remove shape-level effectLst
        if effect_type is None:
            sp_pr = sp_elem.find(qn("p:spPr"))
            if sp_pr is None:
                sp_pr = sp_elem.find(qn("p:grpSpPr"))
            if sp_pr is not None:
                effect_lst = sp_pr.find(qn("a:effectLst"))
                if effect_lst is not None:
                    sp_pr.remove(effect_lst)

    # ------------------------------------------------------------------
    # Public API: Get picture effects
    # ------------------------------------------------------------------

    def get_picture_effects(self, slide_path: str, shape_path: str) -> dict:
        """Get all picture effects applied to a shape.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        shape_path :
            Path like ``/slide[1]/shape[2]``.

        Returns
        -------
        dict
            Keys: ``brightness``, ``contrast``, ``color_temperature``,
            ``saturation``, ``blur``, ``sharpen``, ``shadow``,
            ``duotone``, ``other_transforms``.  Each value is *None*
            if the effect is not applied, or a dict of properties.
        """
        sp_elem = self._resolve_shape_element(shape_path)

        result: dict[str, Any] = {
            "brightness": None,
            "contrast": None,
            "color_temperature": None,
            "saturation": None,
            "blur": None,
            "sharpen": None,
            "shadow": None,
            "duotone": None,
            "other_transforms": [],
        }

        # Parse blip transforms
        blip = self._get_or_create_blip(sp_elem)
        if blip is not None:
            self._parse_blip_transforms(blip, result)

        # Parse shape-level shadow
        sp_pr = sp_elem.find(qn("p:spPr"))
        if sp_pr is None:
            sp_pr = sp_elem.find(qn("p:grpSpPr"))
        if sp_pr is not None:
            effect_lst = sp_pr.find(qn("a:effectLst"))
            if effect_lst is not None:
                self._parse_shadow_from_effect_lst(effect_lst, result)

        return result

    # ------------------------------------------------------------------
    # Blip transform parsing
    # ------------------------------------------------------------------

    def _parse_blip_transforms(
        self, blip: etree._Element, result: dict
    ) -> None:
        """Parse all colour transform children of an ``a:blip`` element."""
        for child in blip:
            local = _local_name(child.tag)

            if local == "lum":
                # a:lum has bright and contrast
                try:
                    bright = int(child.get("bright", "0"))
                    result["brightness"] = bright / 1000.0
                except (ValueError, TypeError):
                    pass
                try:
                    contrast = int(child.get("contrast", "0"))
                    result["contrast"] = contrast / 1000.0
                except (ValueError, TypeError):
                    pass

            elif local == "hsl":
                # a:hsl has hue, sat, lum
                try:
                    hue_val = int(child.get("hue", "0"))
                    # Map hue back to temperature (0-100 scale)
                    # 50 = neutral, <50 = cool, >50 = warm
                    if hue_val > 0:
                        # Cool shift
                        temp = 50 - (hue_val / 60000.0 / 240.0 * 50)
                        result["color_temperature"] = max(0.0, min(100.0, temp))
                    elif hue_val < 0:
                        # Warm shift
                        temp = 50 + (-hue_val / 60000.0 / 30.0 * 50)
                        result["color_temperature"] = max(0.0, min(100.0, temp))
                    else:
                        result["color_temperature"] = 50.0
                except (ValueError, TypeError):
                    pass
                try:
                    sat_val = int(child.get("sat", "100000"))
                    result["saturation"] = sat_val / 1000.0
                except (ValueError, TypeError):
                    pass

            elif local == "blur":
                try:
                    rad = int(child.get("rad", "0"))
                    result["blur"] = {"radius_emu": rad, "radius_pt": _emu_to_pt(rad)}
                except (ValueError, TypeError):
                    pass

            elif local == "sharpen":
                try:
                    amt = int(child.get("amount", "0"))
                    result["sharpen"] = {"amount": _ooxml_to_pct(amt)}
                except (ValueError, TypeError):
                    pass

            elif local == "duotone":
                result["duotone"] = self._parse_duotone(child)

            elif local != "effectLst":
                if local in _ALL_BLIP_TRANSFORM_LOCALS:
                    result["other_transforms"].append(local)

    @staticmethod
    def _parse_duotone(duotone_el: etree._Element) -> dict:
        """Parse an ``a:duotone`` element."""
        info: dict[str, Any] = {}
        clr1 = duotone_el.find(qn("a:clr1"))
        if clr1 is not None:
            srgb = clr1.find(qn("a:srgbClr"))
            if srgb is not None:
                info["color1"] = srgb.get("val", "")
        clr2 = duotone_el.find(qn("a:clr2"))
        if clr2 is not None:
            srgb = clr2.find(qn("a:srgbClr"))
            if srgb is not None:
                info["color2"] = srgb.get("val", "")
        return info

    @staticmethod
    def _parse_shadow_from_effect_lst(
        effect_lst: etree._Element, result: dict
    ) -> None:
        """Parse shadow elements from an ``a:effectLst``."""
        for el in effect_lst:
            local = _local_name(el.tag)
            if local in ("outerShdw", "innerShdw", "prstShdw"):
                shadow_info: dict[str, Any] = {
                    "type": local,
                }
                try:
                    shadow_info["blur_pt"] = _emu_to_pt(int(el.get("blurRad", "0")))
                except (ValueError, TypeError):
                    shadow_info["blur_pt"] = 0.0
                try:
                    shadow_info["distance_pt"] = _emu_to_pt(int(el.get("dist", "0")))
                except (ValueError, TypeError):
                    shadow_info["distance_pt"] = 0.0
                try:
                    shadow_info["direction_deg"] = int(el.get("dir", "0")) / 60000.0
                except (ValueError, TypeError):
                    shadow_info["direction_deg"] = 0.0
                shadow_info["rotate_with_shape"] = el.get("rotWithShape", "1") == "1"

                # Colour
                srgb = el.find(qn("a:srgbClr"))
                if srgb is not None:
                    shadow_info["color"] = srgb.get("val", "")
                    alpha_el = srgb.find(qn("a:alpha"))
                    if alpha_el is not None:
                        try:
                            shadow_info["alpha"] = _ooxml_to_pct(
                                int(alpha_el.get("val", "100000"))
                            )
                        except (ValueError, TypeError):
                            shadow_info["alpha"] = 1.0

                result["shadow"] = shadow_info
