"""
TransitionHelper - Slide transition operations for PowerPoint.

Provides methods to set, query, and remove slide transitions by
manipulating the OOXML ``p:transition`` element via lxml.

Supports standard transitions (fade, push, wipe, etc.) and morph
transitions (PowerPoint 2019+).
"""

from __future__ import annotations

import re
from typing import Any, Optional

from lxml import etree
from pptx.oxml.ns import qn


# ---------------------------------------------------------------------------
# Transition presets
# ---------------------------------------------------------------------------

# Maps user-friendly names to OOXML transition element tag names
# The OOXML uses different element names under p:transition for each type.

PRESET_TRANSITIONS: dict[str, Optional[str]] = {
    "none":     None,
    "fade":     "fade",
    "push":     "push",
    "wipe":     "wipe",
    "split":    "split",
    "reveal":   "reveal",
    "wheel":    "wheel",
    "random":   "random",
    "cover":    "cover",
    "pull":     "pull",
    "strips":   "strips",
    "blinds":   "blinds",
    "diamond":  "diamond",
    "circle":   "circle",
    "plus":     "plus",
    "comb":     "comb",
    "rotate":   "rotate",
    "zoom":     "zoom",
    "dissolve": "dissolve",
    "newsflash": "newsflash",
    "checker":  "checker",
    "doors":    "doors",
    "box":      "box",
    "pyramid":  "pyramid",
    "mosaic":   "mosaic",
    # Aliases
    "shred":    "strips",
    "replace":  "push",
}

# Transition element → OOXML child element name mapping
# Each transition type uses a specific child element with optional
# "thruBlk" attribute and optional "dir" (direction) attribute.
_TRANSITION_ELEMENTS: dict[str, str] = {
    "fade":     "fade",
    "push":     "push",
    "wipe":     "wipe",
    "split":    "split",
    "reveal":   "strips",
    "wheel":    "wheel",
    "random":   "random",
    "cover":    "cover",
    "pull":     "pull",
    "strips":   "strips",
    "blinds":   "blinds",
    "diamond":  "diamond",
    "circle":   "circle",
    "plus":     "plus",
    "comb":     "comb",
    "rotate":   "wheel",
    "zoom":     "zoom",
    "dissolve": "dissolve",
    "newsflash": "newsflash",
    "checker":  "checker",
    "doors":    "doors",
    "box":      "box",
    "pyramid":  "prism",
    "mosaic":   "mosaic",
}

# Default speeds for each transition type
_TRANSITION_DEFAULT_DIRS: dict[str, str] = {
    "push":     "r",
    "wipe":     "r",
    "split":    "out",
    "cover":    "r",
    "pull":     "l",
    "strips":   "ld",
    "blinds":   "vert",
    "diamond":  "lu",
    "circle":   "out",
    "plus":     "out",
    "comb":     "horz",
    "wheel":    "1",
    "zoom":     "in",
    "checker":  "dwn",
    "doors":    "vert",
    "box":      "out",
    "pyramid":  "up",
    "mosaic":   "tl",
}


# ---------------------------------------------------------------------------
# Internal helpers
# ---------------------------------------------------------------------------

def _mk(name: str, **attribs) -> etree._Element:
    el = etree.Element(qn(name))
    for k, v in attribs.items():
        el.set(k, str(v))
    return el


def _mk_text(name: str, text: str) -> etree._Element:
    el = etree.Element(qn(name))
    el.text = text
    return el


def _speed_to_ooxml(duration: float) -> str:
    """Convert a duration in seconds to an OOXML speed value.

    OOXML uses: ``slow`` (~2s), ``med`` (~1s), ``fast`` (~0.5s),
    or a custom value like ``500`` (ms).
    For custom durations we write the ms value directly.
    """
    if duration <= 0.3:
        return "fast"
    elif duration <= 0.8:
        return "med"
    elif duration <= 1.5:
        return "slow"
    else:
        return str(int(duration * 1000))


def _ooxml_speed_to_seconds(spd: str) -> float:
    """Convert OOXML speed value to seconds."""
    if spd == "fast":
        return 0.5
    elif spd == "med":
        return 1.0
    elif spd == "slow":
        return 2.0
    else:
        try:
            return int(spd) / 1000.0
        except ValueError:
            return 1.0


# ---------------------------------------------------------------------------
# TransitionHelper
# ---------------------------------------------------------------------------

class TransitionHelper:
    """Slide transition operations.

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

    def _slide_index(self, slide) -> int:
        for i, s in enumerate(self._slides):
            if s is slide:
                return i + 1
        return len(self._slides)

    # ------------------------------------------------------------------
    # Set transition
    # ------------------------------------------------------------------

    def set_transition(
        self,
        slide_path: str,
        transition_type: str = "fade",
        duration: float = 0.5,
        advance_on_click: bool = True,
        advance_after: float | None = None,
        advance_on_time: bool = False,
        sound: str | None = None,
    ) -> None:
        """Set slide transition.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        transition_type :
            Transition name (e.g. ``"fade"``, ``"push"``, ``"wipe"``,
            ``"split"``, ``"cover"``, ``"dissolve"``, etc.).
            Use ``"none"`` to remove the transition.
        duration :
            Transition duration in seconds.
        advance_on_click :
            Advance to next slide on mouse click.
        advance_after :
            Automatically advance after this many seconds.
        advance_on_time :
            Whether the ``advance_after`` timeout is active.
        sound :
            Path to a sound file (embedded WAV) for the transition.
            Currently only accepts a bare filename string.
        """
        slide = self._resolve_slide(slide_path)
        sld = slide._element

        # Remove existing transition
        existing = sld.find(qn("p:transition"))
        if existing is not None:
            sld.remove(existing)

        if transition_type == "none" or transition_type is None:
            return

        # Resolve transition name
        trans_key = PRESET_TRANSITIONS.get(transition_type.lower())
        if trans_key is None:
            available = ", ".join(
                sorted(k for k, v in PRESET_TRANSITIONS.items() if v)
            )
            raise ValueError(
                f"Unknown transition type: {transition_type!r}. "
                f"Available: {available}"
            )

        # Build the p:transition element
        spd = _speed_to_ooxml(duration)
        trans = _mk("p:transition", spd=spd,
                      advClick=advClick_attr(advance_on_click))

        # Add advance timing
        if advance_after is not None:
            trans.set("advTm", str(int(advance_after * 1000)))

        # Add the child transition element
        child_tag = _TRANSITION_ELEMENTS.get(trans_key, "fade")
        child_el = _mk(f"p:{child_tag}")
        # Add default direction
        default_dir = _TRANSITION_DEFAULT_DIRS.get(trans_key, "")
        if default_dir:
            child_el.set("dir", default_dir)
        trans.append(child_el)

        # Add sound if specified
        if sound:
            snd_el = _mk("p:snd", name=sound)
            trans.append(snd_el)

        # Insert before p:timing if present, else before p:extLst,
        # else append
        timing = sld.find(qn("p:timing"))
        ext_lst = sld.find(qn("p:extLst"))
        if timing is not None:
            timing.addprevious(trans)
        elif ext_lst is not None:
            ext_lst.addprevious(trans)
        else:
            sld.append(trans)

    def set_morph_transition(
        self,
        slide_path: str,
        object_id: int | None = None,
        duration: float = 0.75,
    ) -> None:
        """Set morph transition (PowerPoint 2019+).

        Parameters
        ----------
        slide_path :
            Path like ``/slide[2]`` (must have a previous slide to
            morph from).
        object_id :
            Optional shape ID to use as the morph origin.
        duration :
            Transition duration in seconds.
        """
        slide = self._resolve_slide(slide_path)
        sld = slide._element

        # Remove existing transition
        existing = sld.find(qn("p:transition"))
        if existing is not None:
            sld.remove(existing)

        spd = _speed_to_ooxml(duration)
        trans = _mk("p:transition", spd=spd, advClick="1")

        # Morph uses p:fade with morph attribute or a custom p14:morph
        # The standard way in newer PPTX is to set p:transition with
        # specific attributes. However, morph is officially p14:morph
        # (extended namespace).

        # Create the morph element using p14 namespace
        # xmlns:p14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
        nsmap = {"p14": "http://schemas.microsoft.com/office/powerpoint/2010/main"}
        morph = etree.SubElement(
            trans,
            "{http://schemas.microsoft.com/office/powerpoint/2010/main}morph",
            nsmap=nsmap,
        )

        if object_id is not None:
            morph.set("objId", str(object_id))

        # Insert into slide
        timing = sld.find(qn("p:timing"))
        ext_lst = sld.find(qn("p:extLst"))
        if timing is not None:
            timing.addprevious(trans)
        elif ext_lst is not None:
            ext_lst.addprevious(trans)
        else:
            sld.append(trans)

    def is_morph_possible(self, slide_path: str) -> dict:
        """Check if morph transition is possible for this slide.

        Compares shapes on this slide with shapes on the previous slide
        to determine potential morph targets.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[2]``.

        Returns
        -------
        dict
            ``possible`` (bool), ``previous_slide_index`` (int|None),
            ``matching_shapes`` (list of dicts with shape info).
        """
        slide = self._resolve_slide(slide_path)
        idx = self._slide_index(slide)

        result: dict[str, Any] = {
            "possible": False,
            "slide_index": idx,
            "previous_slide_index": None,
            "matching_shapes": [],
            "reason": "",
        }

        if idx <= 1:
            result["reason"] = "No previous slide to morph from"
            return result

        prev_slide = self._slides[idx - 2]  # 0-based

        # Compare shapes by name and type
        current_shapes = list(slide.shapes)
        prev_shapes = list(prev_slide.shapes)

        prev_by_name: dict[str, Any] = {}
        for ps in prev_shapes:
            prev_by_name[ps.name.lower()] = ps

        matches: list[dict] = []
        for cs in current_shapes:
            ps = prev_by_name.get(cs.name.lower())
            match_info: dict[str, Any] = {
                "name": cs.name,
                "matched": ps is not None,
            }
            if ps is not None:
                try:
                    cs_elem = cs._element.find(qn("p:nvSpPr"))
                    ps_elem = ps._element.find(qn("p:nvSpPr"))
                    if cs_elem is not None:
                        c_cnv = cs_elem.find(qn("p:cNvPr"))
                        if c_cnv is not None:
                            match_info["id"] = c_cnv.get("id", "")
                    if ps_elem is not None:
                        p_cnv = ps_elem.find(qn("p:cNvPr"))
                        if p_cnv is not None:
                            match_info["previous_id"] = p_cnv.get("id", "")
                except Exception:
                    pass
                matches.append(match_info)
            else:
                matches.append(match_info)

        has_matches = any(m["matched"] for m in matches)
        result["possible"] = has_matches or len(prev_shapes) > 0
        result["previous_slide_index"] = idx - 1
        result["matching_shapes"] = matches

        if not has_matches:
            result["reason"] = "No shape names match between slides"
        else:
            result["reason"] = "Shapes with matching names found"

        return result

    def get_transition(self, slide_path: str) -> dict:
        """Get the current transition settings for a slide.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.

        Returns
        -------
        dict
            Transition info with keys: ``type``, ``duration``,
            ``speed``, ``advance_on_click``, ``advance_after``,
            ``sound``, and raw ``attributes``.
        """
        slide = self._resolve_slide(slide_path)
        sld = slide._element
        trans = sld.find(qn("p:transition"))

        if trans is None:
            return {
                "type": "none",
                "duration": 0,
                "speed": "",
                "advance_on_click": True,
                "advance_after": None,
                "sound": None,
                "attributes": {},
            }

        info: dict[str, Any] = {
            "advance_on_click": trans.get("advClick", "1") == "1",
            "attributes": dict(trans.attrib),
        }

        # Duration / speed
        spd = trans.get("spd", "med")
        info["speed"] = spd
        info["duration"] = _ooxml_speed_to_seconds(spd)

        # Advance after
        adv_tm = trans.get("advTm")
        if adv_tm:
            try:
                info["advance_after"] = int(adv_tm) / 1000.0
            except ValueError:
                info["advance_after"] = None
        else:
            info["advance_after"] = None

        # Determine transition type from child elements
        trans_type = "none"
        for child in trans:
            tag = etree.QName(child.tag).localname if isinstance(child.tag, str) else ""
            # Check for morph (p14 namespace)
            if "morph" in tag:
                trans_type = "morph"
                obj_id = child.get("objId")
                if obj_id:
                    info["morph_object_id"] = int(obj_id)
                break
            # Standard transitions
            for friendly, element_name in _TRANSITION_ELEMENTS.items():
                if tag == element_name:
                    trans_type = friendly
                    info["direction"] = child.get("dir", "")
                    info["thru_blk"] = child.get("thruBlk", "")
                    break
            if trans_type != "none":
                break

        info["type"] = trans_type

        # Sound
        snd = trans.find(qn("p:snd"))
        if snd is not None:
            info["sound"] = snd.get("name", snd.get("embed", ""))

        return info

    def remove_transition(self, slide_path: str) -> None:
        """Remove the transition from a slide.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        """
        slide = self._resolve_slide(slide_path)
        sld = slide._element
        trans = sld.find(qn("p:transition"))
        if trans is not None:
            sld.remove(trans)


# ---------------------------------------------------------------------------
# Module-level helpers (avoid circular import issues)
# ---------------------------------------------------------------------------

def advClick_attr(val: bool) -> str:
    return "1" if val else "0"
