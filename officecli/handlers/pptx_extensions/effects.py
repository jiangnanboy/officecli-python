"""
EffectsHelper - Shape visual effects for PowerPoint.

Provides methods to add, query, and remove shape effects (shadow,
reflection, glow, soft edges, 3D rotation, bevel) by manipulating the
OOXML ``a:effectLst`` element via lxml.

All numeric parameters follow PowerPoint conventions:
    - Angles: degrees (converted to 60 000ths of a degree for OOXML)
    - Distances: points (converted to EMU for OOXML)
    - Percentages: 0.0–1.0 (converted to 0–100 000 for OOXML)
"""

from __future__ import annotations

import re
from typing import Any, Optional

from lxml import etree
from pptx.oxml.ns import qn
from pptx.util import Pt


# ---------------------------------------------------------------------------
# Constants and mappings
# ---------------------------------------------------------------------------

# EMU per point
_EMU_PER_PT = 12700

# Bevel type names for OOXML prst
_BEVEL_TYPES = {
    "circle":       "circle",
    "relaxedInset": "relaxedInset",
    "slope":        "slope",
    "angle":        "angle",
    "softRound":    "softRound",
    "convex":       "convex",
    "coolSlant":    "coolSlant",
    "divot":        "divot",
    "riblet":       "riblet",
    "hardEdge":     "hardEdge",
    "artDeco":      "artDeco",
}

# Shadow type → OOXML element name
_SHADOW_ELEMENTS = {
    "outer":      "outerShdw",
    "inner":      "innerShdw",
    "perspective": "prstShdw",
}

# Effect element → user-friendly name mapping (reverse)
_EFFECT_NAMES: dict[str, str] = {
    "outerShdw": "shadow",
    "innerShdw": "shadow",
    "prstShdw":  "shadow",
    "reflection": "reflection",
    "glow":       "glow",
    "softEdge":   "softEdges",
    "scene3d":    "3dRotation",
}


# ---------------------------------------------------------------------------
# Internal helpers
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


def _pt_to_emu(pt: float) -> int:
    """Convert points to EMU."""
    return int(round(pt * _EMU_PER_PT))


def _deg_to_ooxml(deg: float) -> int:
    """Convert degrees to OOXML angle units (60 000ths of a degree)."""
    return int(deg * 60000)


def _pct_to_ooxml(pct: float) -> int:
    """Convert 0.0–1.0 percentage to OOXML 0–100 000."""
    return int(round(pct * 100000))


def _hex_color_to_srgb(hex_color: str) -> etree._Element:
    """Build ``a:srgbClr`` element from a hex colour string."""
    s = hex_color.strip().lstrip("#")
    el = _mk("a:srgbClr", val=s.upper())
    return el


def _add_alpha_to_color(color_el: etree._Element, alpha: float) -> None:
    """Add ``a:alpha`` child to a colour element."""
    alpha_el = _mk("a:alpha", val=str(_pct_to_ooxml(alpha)))
    color_el.append(alpha_el)


# ---------------------------------------------------------------------------
# EffectsHelper
# ---------------------------------------------------------------------------

class EffectsHelper:
    """Shape visual effects.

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

    def _resolve_shape_element(self, shape_path: str):
        """Parse ``/slide[N]/shape[M]`` and return the shape's spPr element."""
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

    def _get_or_create_effect_lst(self, sp_elem: etree._Element) -> etree._Element:
        """Get or create the ``a:effectLst`` under ``p:spPr``."""
        sp_pr = sp_elem.find(qn("p:spPr"))
        if sp_pr is None:
            # Some shapes use p:txBody → a:bodyPr → a:effectLst
            # But typically spPr is always present for shapes
            sp_pr = sp_elem.find(qn("p:grpSpPr"))
        if sp_pr is None:
            # Last resort: create spPr
            sp_pr = _mk("p:spPr")
            sp_elem.insert(0, sp_pr)

        effect_lst = sp_pr.find(qn("a:effectLst"))
        if effect_lst is None:
            effect_lst = _mk("a:effectLst")
            sp_pr.append(effect_lst)

        return effect_lst

    def _remove_effect_by_type(
        self, effect_lst: etree._Element, effect_type: str | None
    ) -> int:
        """Remove effect elements matching *effect_type*. Returns count removed."""
        if effect_type is None:
            # Remove all effects
            removed = len(list(effect_lst))
            effect_lst.clear()
            return removed

        removed = 0
        tag_map: dict[str, list[str]] = {
            "shadow": [qn("a:outerShdw"), qn("a:innerShdw"),
                       qn("a:prstShdw")],
            "reflection": [qn("a:reflection")],
            "glow": [qn("a:glow")],
            "softEdges": [qn("a:softEdge")],
            "3dRotation": [qn("a:scene3d")],
            "bevel": [qn("a:scene3d")],  # bevel is part of scene3d
        }

        tags = tag_map.get(effect_type, [])
        for tag in tags:
            for el in effect_lst.findall(tag):
                effect_lst.remove(el)
                removed += 1

        return removed

    # ------------------------------------------------------------------
    # Shadow
    # ------------------------------------------------------------------

    def add_shadow(
        self,
        shape_path: str,
        shadow_type: str = "outer",
        blur: float = 6.0,
        distance: float = 3.0,
        direction: float = 45.0,
        color: str = "000000",
        alpha: float = 0.5,
        rotate_with_shape: bool = True,
    ) -> None:
        """Add shadow effect to a shape.

        Parameters
        ----------
        shape_path :
            Path like ``/slide[1]/shape[2]``.
        shadow_type :
            ``"outer"``, ``"inner"``, or ``"perspective"``.
        blur :
            Shadow blur radius in points.
        distance :
            Shadow offset distance in points.
        direction :
            Shadow direction angle in degrees (0–360).
        color :
            Hex colour string (e.g. ``"000000"``, ``"FF0000"``).
        alpha :
            Shadow opacity (0.0 – 1.0).
        rotate_with_shape :
            Whether the shadow rotates with the shape.
        """
        sp_elem = self._resolve_shape_element(shape_path)
        effect_lst = self._get_or_create_effect_lst(sp_elem)

        # Remove existing shadows
        self._remove_effect_by_type(effect_lst, "shadow")

        # Build shadow element
        tag = _SHADOW_ELEMENTS.get(shadow_type.lower(), "outerShdw")
        shdw = _mk(
            f"a:{tag}",
            blurRad=str(_pt_to_emu(blur)),
            dist=str(_pt_to_emu(distance)),
            dir=str(_deg_to_ooxml(direction)),
            rotWithShape="1" if rotate_with_shape else "0",
        )

        # Add perspective shadow-specific attributes
        if shadow_type.lower() == "perspective":
            shdw.set("prst", "orthoOff")

        # Color
        color_el = _hex_color_to_srgb(color)
        _add_alpha_to_color(color_el, alpha)
        shdw.append(color_el)

        effect_lst.append(shdw)

    # ------------------------------------------------------------------
    # Reflection
    # ------------------------------------------------------------------

    def add_reflection(
        self,
        shape_path: str,
        blur: float = 4.0,
        distance: float = 2.0,
        direction: float = 90.0,
        fade_start: float = 0.5,
        fade_end: float = 0.0,
        rect_size: float = 100.0,
    ) -> None:
        """Add reflection effect to a shape.

        Parameters
        ----------
        shape_path :
            Path like ``/slide[1]/shape[2]``.
        blur :
            Reflection blur radius in points.
        distance :
            Reflection offset distance in points.
        direction :
            Reflection direction angle in degrees.
        fade_start :
            Opacity at the start of the reflection (0.0 – 1.0).
        fade_end :
            Opacity at the end of the reflection (0.0 – 1.0).
        rect_size :
            Reflection size as a percentage of the shape (0.0 – 100.0).
        """
        sp_elem = self._resolve_shape_element(shape_path)
        effect_lst = self._get_or_create_effect_lst(sp_elem)

        # Remove existing reflection
        self._remove_effect_by_type(effect_lst, "reflection")

        refl = _mk(
            "a:reflection",
            blurRad=str(_pt_to_emu(blur)),
            stDist=str(_pt_to_emu(distance)),
            stDir=str(_deg_to_ooxml(direction)),
            fadeStart=str(_pct_to_ooxml(fade_start / 100.0)),
            fadeEnd=str(_pct_to_ooxml(fade_end / 100.0)),
            dist=str(_pct_to_ooxml(rect_size / 100.0)),
        )

        # OOXML reflection uses endSq and startSq for the rect
        # Actually OOXML uses "endSq" and "startSq" as attributes
        # Let me correct the attribute names
        refl.attrib.pop("dist", None)
        refl.set("endSq", str(int(rect_size * 100)))

        effect_lst.append(refl)

    # ------------------------------------------------------------------
    # Glow
    # ------------------------------------------------------------------

    def add_glow(
        self,
        shape_path: str,
        color: str = "4472C4",
        radius: float = 10.0,
        alpha: float = 0.6,
    ) -> None:
        """Add glow effect to a shape.

        Parameters
        ----------
        shape_path :
            Path like ``/slide[1]/shape[2]``.
        color :
            Hex colour string for the glow (e.g. ``"4472C4"``).
        radius :
            Glow radius in points.
        alpha :
            Glow opacity (0.0 – 1.0).
        """
        sp_elem = self._resolve_shape_element(shape_path)
        effect_lst = self._get_or_create_effect_lst(sp_elem)

        # Remove existing glow
        self._remove_effect_by_type(effect_lst, "glow")

        glow = _mk("a:glow", rad=str(_pt_to_emu(radius)))
        color_el = _hex_color_to_srgb(color)
        _add_alpha_to_color(color_el, alpha)
        glow.append(color_el)

        effect_lst.append(glow)

    # ------------------------------------------------------------------
    # Soft edges
    # ------------------------------------------------------------------

    def add_soft_edges(
        self,
        shape_path: str,
        radius: float = 5.0,
    ) -> None:
        """Add soft edges effect to a shape.

        Parameters
        ----------
        shape_path :
            Path like ``/slide[1]/shape[2]``.
        radius :
            Soft edge radius in points.
        """
        sp_elem = self._resolve_shape_element(shape_path)
        effect_lst = self._get_or_create_effect_lst(sp_elem)

        # Remove existing soft edges
        self._remove_effect_by_type(effect_lst, "softEdges")

        soft_edge = _mk("a:softEdge", rad=str(_pt_to_emu(radius)))
        effect_lst.append(soft_edge)

    # ------------------------------------------------------------------
    # 3D rotation
    # ------------------------------------------------------------------

    def set_3d_rotation(
        self,
        shape_path: str,
        rotation_x: float = 0,
        rotation_y: float = 0,
        rotation_z: float = 0,
        perspective: float = 0,
    ) -> None:
        """Set 3D rotation for a shape.

        Parameters
        ----------
        shape_path :
            Path like ``/slide[1]/shape[2]``.
        rotation_x :
            X-axis rotation in degrees (-180 to 180).
        rotation_y :
            Y-axis rotation in degrees (-180 to 180).
        rotation_z :
            Z-axis rotation in degrees (-180 to 180).
        perspective :
            Perspective distance in degrees (0 = parallel, larger = more perspective).
        """
        sp_elem = self._resolve_shape_element(shape_path)
        effect_lst = self._get_or_create_effect_lst(sp_elem)

        # Remove existing 3D rotation
        for old in effect_lst.findall(qn("a:scene3d")):
            effect_lst.remove(old)

        scene3d = _mk("a:scene3d")

        # camera (rotation)
        camera = _mk("a:camera", prst="orthographicFront")
        rot = _mk("a:rot")
        rot.set("lat", str(_deg_to_ooxml(-rotation_x)))  # latitude = negative X
        rot.set("lon", str(_deg_to_ooxml(rotation_y)))    # longitude = Y
        rot.set("rev", str(_deg_to_ooxml(rotation_z)))    # revolution = Z
        camera.append(rot)
        scene3d.append(camera)

        # light rig
        light_rig = _mk("a:lightRig", rig="threePt", dir="t")
        scene3d.append(light_rig)

        effect_lst.append(scene3d)

    # ------------------------------------------------------------------
    # Bevel
    # ------------------------------------------------------------------

    def add_bevel(
        self,
        shape_path: str,
        top_type: str = "circle",
        top_width: float = 6.0,
        top_height: float = 6.0,
        bottom_type: str = "circle",
        bottom_width: float = 6.0,
        bottom_height: float = 6.0,
        depth: float = 0,
    ) -> None:
        """Add 3D bevel effect to a shape.

        Parameters
        ----------
        shape_path :
            Path like ``/slide[1]/shape[2]``.
        top_type :
            Top bevel type (e.g. ``"circle"``, ``"convex"``,
            ``"slope"``, ``"angle"``).
        top_width / top_height :
            Top bevel dimensions in points.
        bottom_type :
            Bottom bevel type.
        bottom_width / bottom_height :
            Bottom bevel dimensions in points.
        depth :
            3D depth in points (0 = no depth).
        """
        sp_elem = self._resolve_shape_element(shape_path)
        effect_lst = self._get_or_create_effect_lst(sp_elem)

        # Remove existing scene3d (which contains bevels)
        for old in effect_lst.findall(qn("a:scene3d")):
            effect_lst.remove(old)

        scene3d = _mk("a:scene3d")

        # Camera
        camera = _mk("a:camera", prst="orthographicFront")
        rot = _mk("a:rot", lat="0", lon="0", rev="0")
        camera.append(rot)
        scene3d.append(camera)

        # Light rig
        light_rig = _mk("a:lightRig", rig="threePt", dir="t")
        scene3d.append(light_rig)

        effect_lst.append(scene3d)

        # Bevel is part of sp3d, which is a sibling of effectLst
        # Actually bevel info goes in a:sp3d under p:spPr
        sp_pr = sp_elem.find(qn("p:spPr"))
        if sp_pr is None:
            sp_pr = sp_elem.find(qn("p:grpSpPr"))
        if sp_pr is None:
            sp_pr = _mk("p:spPr")
            sp_elem.insert(0, sp_pr)

        # Remove existing sp3d
        for old in sp_pr.findall(qn("a:sp3d")):
            sp_pr.remove(old)

        if depth > 0 or top_width > 0 or top_height > 0:
            sp3d = _mk("a:sp3d")

            if depth > 0:
                sp3d.set("depth", str(_pt_to_emu(depth)))

            # Bevel top
            top_prst = _BEVEL_TYPES.get(top_type.lower(), "circle")
            bevel_top = _mk("a:bevelT", prst=top_prst)
            bevel_top.set("w", str(_pt_to_emu(top_width)))
            bevel_top.set("h", str(_pt_to_emu(top_height)))
            sp3d.append(bevel_top)

            # Bevel bottom
            bot_prst = _BEVEL_TYPES.get(bottom_type.lower(), "circle")
            bevel_bot = _mk("a:bevelB", prst=bot_prst)
            bevel_bot.set("w", str(_pt_to_emu(bottom_width)))
            bevel_bot.set("h", str(_pt_to_emu(bottom_height)))
            sp3d.append(bevel_bot)

            # Contour colour (default: no contour)
            # We add a basic contour prstClr
            contour = _mk("a:contour")
            contour_clr = _mk("a:prstClr", val="lt2")
            contour.append(contour_clr)
            sp3d.append(contour)

            # Extrusion colour
            extrusion = _mk("a:extrusion")
            extrusion_clr = _mk("a:prstClr", val="dk2")
            extrusion.append(extrusion_clr)
            sp3d.append(extrusion)

            sp_pr.append(sp3d)

    # ------------------------------------------------------------------
    # Remove / get effects
    # ------------------------------------------------------------------

    def remove_effects(
        self,
        shape_path: str,
        effect_type: str | None = None,
    ) -> None:
        """Remove effects from a shape.

        Parameters
        ----------
        shape_path :
            Path like ``/slide[1]/shape[2]``.
        effect_type :
            Specific effect to remove: ``"shadow"``,
            ``"reflection"``, ``"glow"``, ``"softEdges"``,
            ``"3dRotation"``, ``"bevel"``.
            If *None*, all effects are removed.
        """
        sp_elem = self._resolve_shape_element(shape_path)

        if effect_type is None:
            # Remove effectLst entirely
            sp_pr = sp_elem.find(qn("p:spPr"))
            if sp_pr is None:
                sp_pr = sp_elem.find(qn("p:grpSpPr"))
            if sp_pr is not None:
                effect_lst = sp_pr.find(qn("a:effectLst"))
                if effect_lst is not None:
                    sp_pr.remove(effect_lst)
            return

        effect_lst = self._get_or_create_effect_lst(sp_elem)
        self._remove_effect_by_type(effect_lst, effect_type)

        # Also handle bevel (in sp3d, not effectLst)
        if effect_type == "bevel":
            sp_pr = sp_elem.find(qn("p:spPr"))
            if sp_pr is None:
                sp_pr = sp_elem.find(qn("p:grpSpPr"))
            if sp_pr is not None:
                sp3d = sp_pr.find(qn("a:sp3d"))
                if sp3d is not None:
                    sp_pr.remove(sp3d)

        # Clean up empty effectLst
        if len(effect_lst) == 0:
            parent = effect_lst.getparent()
            if parent is not None:
                parent.remove(effect_lst)

    def get_effects(self, shape_path: str) -> dict:
        """Get all effects applied to a shape.

        Parameters
        ----------
        shape_path :
            Path like ``/slide[1]/shape[2]``.

        Returns
        -------
        dict
            Keys: ``shadow``, ``reflection``, ``glow``,
            ``softEdges``, ``3dRotation``, ``bevel``.  Each value
            is *None* if the effect is not applied, or a dict of
            effect properties.
        """
        sp_elem = self._resolve_shape_element(shape_path)
        result: dict[str, Any] = {
            "shadow": None,
            "reflection": None,
            "glow": None,
            "softEdges": None,
            "3dRotation": None,
            "bevel": None,
        }

        sp_pr = sp_elem.find(qn("p:spPr"))
        if sp_pr is None:
            sp_pr = sp_elem.find(qn("p:grpSpPr"))

        if sp_pr is None:
            return result

        effect_lst = sp_pr.find(qn("a:effectLst"))
        if effect_lst is None:
            return result

        # Parse each effect type
        for el in effect_lst:
            tag = etree.QName(el.tag).localname if isinstance(el.tag, str) else ""
            if tag == "outerShdw" or tag == "innerShdw":
                result["shadow"] = self._parse_shadow(el, tag)
            elif tag == "prstShdw":
                result["shadow"] = self._parse_shadow(el, tag)
            elif tag == "reflection":
                result["reflection"] = self._parse_reflection(el)
            elif tag == "glow":
                result["glow"] = self._parse_glow(el)
            elif tag == "softEdge":
                result["softEdges"] = self._parse_soft_edge(el)
            elif tag == "scene3d":
                result["3dRotation"] = self._parse_scene3d(el)

        # Parse bevel from sp3d
        sp3d = sp_pr.find(qn("a:sp3d"))
        if sp3d is not None:
            result["bevel"] = self._parse_bevel(sp3d)

        return result

    # ------------------------------------------------------------------
    # Effect parsers
    # ------------------------------------------------------------------

    def _parse_shadow(self, el: etree._Element, tag: str) -> dict:
        info: dict[str, Any] = {
            "type": tag,
            "blur_pt": _emu_to_pt(int(el.get("blurRad", "0"))),
            "distance_pt": _emu_to_pt(int(el.get("dist", "0"))),
            "direction_deg": _ooxml_to_deg(int(el.get("dir", "0"))),
            "rotate_with_shape": el.get("rotWithShape", "1") == "1",
        }
        if tag == "prstShdw":
            info["preset"] = el.get("prst", "")
        color_info = self._parse_color_element(el)
        if color_info:
            info.update(color_info)
        return info

    def _parse_reflection(self, el: etree._Element) -> dict:
        return {
            "blur_pt": _emu_to_pt(int(el.get("blurRad", "0"))),
            "distance_pt": _emu_to_pt(int(el.get("stDist", "0"))),
            "direction_deg": _ooxml_to_deg(int(el.get("stDir", "0"))),
            "fade_start_pct": _ooxml_to_pct(int(el.get("fadeStart", "50000"))),
            "fade_end_pct": _ooxml_to_pct(int(el.get("fadeEnd", "0"))),
            "end_sq": int(el.get("endSq", "0")),
        }

    def _parse_glow(self, el: etree._Element) -> dict:
        info: dict[str, Any] = {
            "radius_pt": _emu_to_pt(int(el.get("rad", "0"))),
        }
        color_info = self._parse_color_element(el)
        if color_info:
            info.update(color_info)
        return info

    def _parse_soft_edge(self, el: etree._Element) -> dict:
        return {
            "radius_pt": _emu_to_pt(int(el.get("rad", "0"))),
        }

    def _parse_scene3d(self, el: etree._Element) -> dict:
        info: dict[str, Any] = {}
        camera = el.find(qn("a:camera"))
        if camera is not None:
            info["camera_preset"] = camera.get("prst", "")
            rot = camera.find(qn("a:rot"))
            if rot is not None:
                info["rotation_x"] = -_ooxml_to_deg(
                    int(rot.get("lat", "0"))
                )
                info["rotation_y"] = _ooxml_to_deg(
                    int(rot.get("lon", "0"))
                )
                info["rotation_z"] = _ooxml_to_deg(
                    int(rot.get("rev", "0"))
                )
        return info

    def _parse_bevel(self, el: etree._Element) -> dict:
        info: dict[str, Any] = {}
        depth = el.get("depth")
        if depth:
            info["depth_pt"] = _emu_to_pt(int(depth))

        bevel_t = el.find(qn("a:bevelT"))
        if bevel_t is not None:
            info["top_type"] = bevel_t.get("prst", "circle")
            info["top_width_pt"] = _emu_to_pt(
                int(bevel_t.get("w", "0"))
            )
            info["top_height_pt"] = _emu_to_pt(
                int(bevel_t.get("h", "0"))
            )

        bevel_b = el.find(qn("a:bevelB"))
        if bevel_b is not None:
            info["bottom_type"] = bevel_b.get("prst", "circle")
            info["bottom_width_pt"] = _emu_to_pt(
                int(bevel_b.get("w", "0"))
            )
            info["bottom_height_pt"] = _emu_to_pt(
                int(bevel_b.get("h", "0"))
            )

        return info

    def _parse_color_element(self, parent: etree._Element) -> dict | None:
        """Parse the first colour element (srgbClr, schemeClr, etc.)."""
        srgb = parent.find(qn("a:srgbClr"))
        if srgb is not None:
            info: dict[str, Any] = {"color": srgb.get("val", "")}
            alpha = srgb.find(qn("a:alpha"))
            if alpha is not None:
                info["alpha"] = _ooxml_to_pct(int(alpha.get("val", "100000")))
            return info
        scheme = parent.find(qn("a:schemeClr"))
        if scheme is not None:
            info = {"color_scheme": scheme.get("val", "")}
            alpha = scheme.find(qn("a:alpha"))
            if alpha is not None:
                info["alpha"] = _ooxml_to_pct(int(alpha.get("val", "100000")))
            return info
        return None


# ---------------------------------------------------------------------------
# Conversion helpers (module-level)
# ---------------------------------------------------------------------------

def _emu_to_pt(emu: int) -> float:
    """Convert EMU to points."""
    return emu / _EMU_PER_PT if emu else 0.0


def _ooxml_to_deg(angle_60000: int) -> float:
    """Convert OOXML angle (60 000ths of a degree) to degrees."""
    return angle_60000 / 60000.0 if angle_60000 else 0.0


def _ooxml_to_pct(val: int) -> float:
    """Convert OOXML 0–100 000 to 0.0–1.0."""
    return val / 100000.0 if val else 0.0
