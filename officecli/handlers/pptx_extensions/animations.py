"""
AnimationHelper - Slide animation operations for PowerPoint.

Provides methods to add, configure, query, and remove slide animations
(entrance, emphasis, exit, motion paths) by directly manipulating the
OOXML ``p:timing`` element via lxml.

Animation effect names follow PowerPoint preset naming conventions.
The helper auto-generates unique ``cTn`` IDs within each slide's timing
tree to maintain XML validity.
"""

from __future__ import annotations

import re
from typing import Any, Optional

from lxml import etree
from pptx.oxml.ns import qn

# ---------------------------------------------------------------------------
# Preset ID mappings  (OOXML p14/p15 namespace preset IDs)
# ---------------------------------------------------------------------------

# presetClass = "entr"
_ENTRANCE_PRESETS: dict[str, tuple[int, int]] = {
    "appear":       (1, 0),
    "fade":         (10, 0),
    "fly":          (2, 1),
    "float":        (12, 0),
    "zoom":         (10, 4),
    "wipe":         (17, 0),
    "split":        (14, 0),
    "wheel":        (23, 0),
    "randomBars":   (22, 0),
    "growShrink":   (10, 0),
    "swivel":       (25, 0),
    "bounce":       (26, 0),
    "cube":         (16, 0),
    "blinds":       (19, 0),
    "diamond":      (18, 0),
    "slide":        (24, 0),
    "circle":       (20, 0),
    "plus":         (21, 0),
    "wedge":        (27, 0),
    "checker":      (22, 1),
    "peelOff":      (29, 0),
    "collapse":     (30, 0),
    "stretch":      (31, 0),
    "strips":       (32, 0),
    "fadeSmoothly":  (10, 0),
    "riseUp":       (33, 0),
    "sink":         (34, 0),
}

# presetClass = "emph"
_EMPHASIS_PRESETS: dict[str, tuple[int, int]] = {
    "spin":         (1, 0),
    "growShrink":   (2, 0),
    "pulse":        (3, 0),
    "teeter":       (19, 0),
    "colorChange":  (4, 0),
    "transparency": (6, 0),
    "lineColor":    (7, 0),
    "fill":         (8, 0),
    "fontColor":    (9, 0),
    "objectColor":  (10, 0),
}

# presetClass = "exit"
_EXIT_PRESETS: dict[str, tuple[int, int]] = {
    "disappear":    (10, 0),
    "fade":         (10, 0),
    "fly":          (2, 0),
    "float":        (12, 0),
    "zoom":         (10, 4),
    "wipe":         (17, 0),
    "split":        (14, 0),
    "wheel":        (23, 0),
    "randomBars":   (22, 0),
    "shrinkAndTurn":(28, 0),
    "collapse":     (30, 0),
    "stretch":      (31, 0),
    "strips":       (32, 0),
    "peelOff":      (29, 0),
    "fadeSmoothly":  (10, 0),
    "sink":         (34, 0),
}

_PRESET_MAPS: dict[str, dict[str, tuple[int, int]]] = {
    "entr": _ENTRANCE_PRESETS,
    "emph": _EMPHASIS_PRESETS,
    "exit": _EXIT_PRESETS,
}

# Well-known preset attribute names for behaviour elements
_ATTR_VISIBILITY = "style.visibility"
_ATTR_FILL       = "fill.on"
_ATTR_STROKE     = "stroke.on"
_ATTR_LINE_COLOR = "stroke.color"
_ATTR_FILL_COLOR = "fill.color"
_ATTR_FONT_COLOR = "style.fontColor"
_ATTR_X          = "ppt_x"
_ATTR_Y          = "ppt_y"
_ATTR_ROTATION   = "r"
_ATTR_SCALE_X    = "ppt_w"
_ATTR_SCALE_Y    = "ppt_h"


# ---------------------------------------------------------------------------
# Internal XML helpers
# ---------------------------------------------------------------------------

def _next_id(root: etree._Element) -> int:
    """Scan all ``id`` attributes on ``cTn`` elements and return max + 1."""
    max_id = 0
    for el in root.iter():
        tag = el.tag
        if tag == qn("p:cTn") or tag.endswith("}cTn"):
            try:
                val = int(el.get("id", "0"))
                if val > max_id:
                    max_id = val
            except (ValueError, TypeError):
                pass
    return max_id + 1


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


def _pt_to_ms(pt: float) -> int:
    """Convert seconds to milliseconds (duration in OOXML is in ms)."""
    return int(pt * 1000)


def _angle_deg_to_ooxml(deg: float) -> int:
    """Convert degrees to OOXML angle units (60 000ths of a degree)."""
    return int(deg * 60000)


# ---------------------------------------------------------------------------
# AnimationHelper
# ---------------------------------------------------------------------------

class AnimationHelper:
    """Slide animation operations.

    Each public method operates on *slide paths* or *shape paths* that
    are 1-based indices following the ``/slide[N]`` convention used
    by :class:`PptxHandler`.

    The helper maintains a reference to the underlying ``Presentation``
    object and the list of slides so that it can resolve paths.

    Parameters
    ----------
    prs :
        A ``python-pptx`` :class:`~pptx.presentation.Presentation`.
    slides :
        ``prs.slides`` – kept as a separate reference for convenience.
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

    def _resolve_shape_id(self, shape_path: str) -> int:
        """Parse ``/slide[N]/shape[M]`` and return the shape's XML spid."""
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
        # Get the shape's XML element and extract spid
        sp_elem = shapes[shape_idx]._element
        nv_sp_pr = sp_elem.find(qn("p:nvSpPr"))
        if nv_sp_pr is None:
            raise ValueError(
                f"Shape at {shape_path!r} has no nvSpPr element"
            )
        c_nv_pr = nv_sp_pr.find(qn("p:cNvPr"))
        if c_nv_pr is None:
            raise ValueError(
                f"Shape at {shape_path!r} has no cNvPr element"
            )
        spid = c_nv_pr.get("id")
        if spid is None:
            raise ValueError(
                f"Shape at {shape_path!r} has no id attribute"
            )
        return int(spid)

    def _extract_slide_and_shape(self, shape_path: str):
        """Return (slide, spid) from a shape path."""
        m = re.match(
            r"^/slide\[(\d+)\]",
            shape_path.strip(),
        )
        slide_num = int(m.group(1))
        slide = self._resolve_slide(f"/slide[{slide_num}]")
        spid = self._resolve_shape_id(shape_path)
        return slide, spid

    # ------------------------------------------------------------------
    # Ensure / get timing tree
    # ------------------------------------------------------------------

    def _ensure_timing(self, slide) -> etree._Element:
        """Get or create the ``p:timing`` element for a slide."""
        sld = slide._element
        timing = sld.find(qn("p:timing"))
        if timing is None:
            timing = _mk("p:timing")
            # Insert before p:extLst if present, else append
            ext_lst = sld.find(qn("p:extLst"))
            if ext_lst is not None:
                ext_lst.addprevious(timing)
            else:
                sld.append(timing)
        return timing

    def _get_or_create_seq(self, slide):
        """Get or create the main animation ``p:seq`` element."""
        timing = self._ensure_timing(slide)
        tn_lst = timing.find(qn("p:tnLst"))
        if tn_lst is None:
            tn_lst = _mk("p:tnLst")
            timing.insert(0, tn_lst)

        # Root par
        root_par = tn_lst.find(qn("p:par"))
        if root_par is None:
            root_par = _mk("p:par")
            tn_lst.append(root_par)
        root_ctn = root_par.find(qn("p:cTn"))
        if root_ctn is None:
            root_ctn = _mk("p:cTn", id="1", dur="indefinite",
                            restart="never", nodeType="tmRoot")
            root_par.append(root_ctn)

        child_tn_lst = root_ctn.find(qn("p:childTnLst"))
        if child_tn_lst is None:
            child_tn_lst = _mk("p:childTnLst")
            root_ctn.append(child_tn_lst)

        seq = child_tn_lst.find(qn("p:seq"))
        if seq is None:
            seq_id = _next_id(timing)
            seq = _mk("p:seq", concurrent="1", nextAc="seek")
            seq_ctn = _mk("p:cTn", id=str(seq_id), dur="indefinite",
                          nodeType="mainSeq")
            seq.append(seq_ctn)

            # prevCondLst and nextCondLst
            prev_cond = _mk("p:prevCondLst")
            pc = _mk("p:cond", evt="onPrev", delay="0")
            tgt = _mk("p:tgtEl")
            tgt.append(_mk("p:sldTgt"))
            pc.append(tgt)
            prev_cond.append(pc)
            seq.append(prev_cond)

            next_cond = _mk("p:nextCondLst")
            nc = _mk("p:cond", evt="onNext", delay="0")
            tgt2 = _mk("p:tgtEl")
            tgt2.append(_mk("p:sldTgt"))
            nc.append(tgt2)
            next_cond.append(nc)
            seq.append(next_cond)

            child_tn_lst.append(seq)
        return seq

    # ------------------------------------------------------------------
    # Add animation methods
    # ------------------------------------------------------------------

    def _add_animation(
        self,
        shape_path: str,
        preset_class: str,
        effect: str,
        delay: float,
        duration: float,
        trigger: str = "onPage",
        trigger_delay: float = 0,
    ) -> str:
        """Internal: add any animation and return the animation path."""
        slide, spid = self._extract_slide_and_shape(shape_path)

        # Resolve preset ID
        preset_map = _PRESET_MAPS.get(preset_class, {})
        if effect not in preset_map:
            available = ", ".join(sorted(preset_map.keys()))
            raise ValueError(
                f"Unknown {preset_class} effect: {effect!r}. "
                f"Available: {available}"
            )
        preset_id, preset_subtype = preset_map[effect]

        seq = self._get_or_create_seq(slide)
        timing = self._ensure_timing(slide)

        # Get the mainSeq cTn
        seq_ctn = seq.find(qn("p:cTn"))
        seq_child_tn_lst = seq_ctn.find(qn("p:childTnLst"))
        if seq_child_tn_lst is None:
            seq_child_tn_lst = _mk("p:childTnLst")
            seq_ctn.append(seq_child_tn_lst)

        # Determine nodeType based on trigger
        node_type = "clickEffect"
        if trigger == "withPrevious":
            node_type = "afterEffect"
        elif trigger == "afterPrevious":
            node_type = "afterEffect"

        # --- Outer par wrapper ---
        outer_par = _mk("p:par")
        nid1 = _next_id(timing)
        outer_ctn = _mk("p:cTn", id=str(nid1), fill="hold")
        st_cond = _mk("p:stCondLst")
        st_cond.append(_mk("p:cond", delay=str(_pt_to_ms(trigger_delay))))
        outer_ctn.append(st_cond)
        outer_par_ctn_lst = _mk("p:childTnLst")
        outer_ctn.append(outer_par_ctn_lst)
        outer_par.append(outer_ctn)

        # --- Inner par (the actual animation) ---
        inner_par = _mk("p:par")
        nid2 = _next_id(timing)
        inner_ctn = _mk(
            "p:cTn",
            id=str(nid2),
            presetID=str(preset_id),
            presetClass=preset_class,
            presetSubtype=str(preset_subtype),
            fill="hold",
            nodeType=node_type,
        )
        inner_st_cond = _mk("p:stCondLst")
        inner_st_cond.append(_mk("p:cond", delay="0"))
        inner_ctn.append(inner_st_cond)

        inner_child_tn_lst = _mk("p:childTnLst")

        # For entrance effects: add a set to make shape visible
        if preset_class == "entr":
            set_el = _mk("p:set")
            c_bhvr_set = _mk("p:cBhvr")
            nid3 = _next_id(timing)
            ctn_set = _mk("p:cTn", id=str(nid3), dur="1", fill="hold")
            ctn_st_cond = _mk("p:stCondLst")
            ctn_st_cond.append(_mk("p:cond", delay="0"))
            ctn_set.append(ctn_st_cond)
            c_bhvr_set.append(ctn_set)

            tgt_set = _mk("p:tgtEl")
            tgt_set.append(_mk("p:spTgt", spid=str(spid)))
            c_bhvr_set.append(tgt_set)

            attr_name_lst = _mk("p:attrNameLst")
            attr_name_lst.append(_mk_text("p:attrName", _ATTR_VISIBILITY))
            c_bhvr_set.append(attr_name_lst)

            to_el = _mk("p:to")
            to_el.append(_mk("p:strVal", val="visible"))
            set_el.append(c_bhvr_set)
            set_el.append(to_el)
            inner_child_tn_lst.append(set_el)

        # Add the animation effect element
        anim = _mk("p:anim", calcmode="lin", valueType="num")
        c_bhvr = _mk("p:cBhvr", additive="base")
        nid4 = _next_id(timing)
        anim_ctn = _mk("p:cTn", id=str(nid4),
                        dur=str(_pt_to_ms(duration)), fill="hold")
        c_bhvr.append(anim_ctn)

        tgt_el = _mk("p:tgtEl")
        tgt_el.append(_mk("p:spTgt", spid=str(spid)))
        c_bhvr.append(tgt_el)

        attr_name_lst2 = _mk("p:attrNameLst")
        attr_name_lst2.append(_mk_text("p:attrName", _ATTR_X))
        c_bhvr.append(attr_name_lst2)

        anim.append(c_bhvr)

        # tavLst: start value and end value
        tav_lst = _mk("p:tavLst")
        tav1 = _mk("p:tav", tm="0")
        val1 = _mk("p:val")
        val1.append(_mk("p:strVal", val=f"#{_ATTR_X}"))
        tav1.append(val1)
        tav_lst.append(tav1)

        tav2 = _mk("p:tav", tm="100000")
        val2 = _mk("p:val")
        val2.append(_mk("p:strVal", val=f"#{_ATTR_X}+0"))
        tav2.append(val2)
        tav_lst.append(tav2)

        anim.append(tav_lst)
        inner_child_tn_lst.append(anim)

        # For exit effects: add a set to make shape invisible at end
        if preset_class == "exit":
            set_exit = _mk("p:set")
            c_bhvr_exit = _mk("p:cBhvr")
            nid5 = _next_id(timing)
            ctn_exit = _mk("p:cTn", id=str(nid5), dur="1", fill="hold")
            ctn_st_cond_e = _mk("p:stCondLst")
            ctn_st_cond_e.append(_mk("p:cond", delay="0"))
            ctn_exit.append(ctn_st_cond_e)
            c_bhvr_exit.append(ctn_exit)

            tgt_exit = _mk("p:tgtEl")
            tgt_exit.append(_mk("p:spTgt", spid=str(spid)))
            c_bhvr_exit.append(tgt_exit)

            attr_name_lst_e = _mk("p:attrNameLst")
            attr_name_lst_e.append(
                _mk_text("p:attrName", _ATTR_VISIBILITY)
            )
            c_bhvr_exit.append(attr_name_lst_e)

            to_exit = _mk("p:to")
            to_exit.append(_mk("p:strVal", val="hidden"))
            set_exit.append(c_bhvr_exit)
            set_exit.append(to_exit)
            inner_child_tn_lst.append(set_exit)

        inner_ctn.append(inner_child_tn_lst)
        inner_par.append(inner_ctn)
        outer_par_ctn_lst.append(inner_par)

        seq_child_tn_lst.append(outer_par)

        # Count animations to generate a path
        anim_index = len(self._list_anim_elements(slide))
        return f"/slide[{self._slide_index(slide)}]/animation[{anim_index}]"

    def add_entrance_animation(
        self,
        shape_path: str,
        effect: str = "fade",
        delay: float = 0,
        duration: float = 0.5,
        trigger: str = "onPage",
        trigger_delay: float = 0,
    ) -> str:
        """Add entrance animation to shape.

        Parameters
        ----------
        shape_path :
            Path like ``/slide[1]/shape[2]``.
        effect :
            Entrance effect name (e.g. ``"fade"``, ``"fly"``,
            ``"zoom"``, ``"wipe"``, etc.).
        delay :
            Delay before animation starts (seconds).
        duration :
            Animation duration (seconds).
        trigger :
            ``"onPage"`` (click), ``"withPrevious"``, or
            ``"afterPrevious"``.
        trigger_delay :
            Delay for the trigger condition (seconds).

        Returns
        -------
        str
            Animation path, e.g. ``/slide[1]/animation[1]``.
        """
        return self._add_animation(
            shape_path, "entr", effect, delay, duration,
            trigger, trigger_delay,
        )

    def add_emphasis_animation(
        self,
        shape_path: str,
        effect: str = "pulse",
        delay: float = 0,
        duration: float = 0.5,
    ) -> str:
        """Add emphasis animation to shape.

        Parameters
        ----------
        shape_path :
            Path like ``/slide[1]/shape[2]``.
        effect :
            Emphasis effect name (e.g. ``"spin"``, ``"growShrink"``,
            ``"pulse"``, ``"teeter"``, ``"colorChange"``).
        delay :
            Delay before animation starts (seconds).
        duration :
            Animation duration (seconds).

        Returns
        -------
        str
            Animation path.
        """
        return self._add_animation(
            shape_path, "emph", effect, delay, duration,
        )

    def add_exit_animation(
        self,
        shape_path: str,
        effect: str = "fade",
        delay: float = 0,
        duration: float = 0.5,
    ) -> str:
        """Add exit animation to shape.

        Parameters
        ----------
        shape_path :
            Path like ``/slide[1]/shape[2]``.
        effect :
            Exit effect name (e.g. ``"fade"``, ``"fly"``, ``"zoom"``).
        delay :
            Delay before animation starts (seconds).
        duration :
            Animation duration (seconds).

        Returns
        -------
        str
            Animation path.
        """
        return self._add_animation(
            shape_path, "exit", effect, delay, duration,
        )

    def add_motion_path(
        self,
        shape_path: str,
        path_type: str = "line",
        points: list[dict] | None = None,
        duration: float = 1.0,
    ) -> str:
        """Add motion path animation.

        Parameters
        ----------
        shape_path :
            Path like ``/slide[1]/shape[2]``.
        path_type :
            ``"line"``, ``"arc"``, ``"curve"``, ``"polygon"``,
            or ``"freeform"``.
        points :
            List of ``{x, y}`` dicts in EMU coordinates.  If *None*
            a default horizontal line of 200 000 EMU is used.
        duration :
            Animation duration (seconds).

        Returns
        -------
        str
            Animation path.
        """
        slide, spid = self._extract_slide_and_shape(shape_path)

        if points is None:
            points = [{"x": 0, "y": 0}, {"x": 200000, "y": 0}]

        seq = self._get_or_create_seq(slide)
        timing = self._ensure_timing(slide)

        seq_ctn = seq.find(qn("p:cTn"))
        seq_child_tn_lst = seq_ctn.find(qn("p:childTnLst"))
        if seq_child_tn_lst is None:
            seq_child_tn_lst = _mk("p:childTnLst")
            seq_ctn.append(seq_child_tn_lst)

        # Motion path preset IDs
        # 11 = line, others mapped by path_type
        _MP_PRESETS = {
            "line": (11, 0),
            "arc": (12, 0),
            "curve": (13, 0),
            "polygon": (14, 0),
            "freeform": (15, 0),
        }
        preset_id, preset_subtype = _MP_PRESETS.get(
            path_type, (11, 0)
        )

        # Build outer par
        outer_par = _mk("p:par")
        nid1 = _next_id(timing)
        outer_ctn = _mk("p:cTn", id=str(nid1), fill="hold")
        st_cond = _mk("p:stCondLst")
        st_cond.append(_mk("p:cond", delay="0"))
        outer_ctn.append(st_cond)
        outer_par_child = _mk("p:childTnLst")
        outer_ctn.append(outer_par_child)
        outer_par.append(outer_ctn)

        # Build inner par (motion effect)
        inner_par = _mk("p:par")
        nid2 = _next_id(timing)
        inner_ctn = _mk(
            "p:cTn",
            id=str(nid2),
            presetID=str(preset_id),
            presetClass="path",
            presetSubtype=str(preset_subtype),
            fill="hold",
            nodeType="clickEffect",
        )
        inner_st = _mk("p:stCondLst")
        inner_st.append(_mk("p:cond", delay="0"))
        inner_ctn.append(inner_st)
        inner_child = _mk("p:childTnLst")
        inner_ctn.append(inner_child)
        inner_par.append(inner_ctn)

        # animMotion element
        anim_motion = _mk("p:animMotion", path="",
                          pathEditMode="relative",
                          rAccel="0", rDecel="0",
                          autoReverse="0")
        c_bhvr = _mk("p:cBhvr")
        nid3 = _next_id(timing)
        ctn_bhvr = _mk("p:cTn", id=str(nid3),
                        dur=str(_pt_to_ms(duration)), fill="hold")
        c_bhvr.append(ctn_bhvr)

        tgt = _mk("p:tgtEl")
        tgt.append(_mk("p:spTgt", spid=str(spid)))
        c_bhvr.append(tgt)

        attr_name = _mk("p:attrNameLst")
        attr_name.append(_mk_text("p:attrName", "ppt_x"))
        c_bhvr.append(attr_name)

        anim_motion.append(c_bhvr)

        # Build path string from points
        if len(points) >= 2:
            start_x, start_y = points[0]["x"], points[0]["y"]
            # Normalise to 1/1000th of slide width for path syntax
            # PPTX motion paths use percentages-ish
            parts = []
            for i, pt in enumerate(points):
                px = pt["x"] - start_x
                py = pt["y"] - start_y
                # Scale to reasonable path values (divide by 1000)
                px_s = px / 1000.0
                py_s = py / 1000.0
                if i == 0:
                    parts.append(f"M {px_s:.1f} {py_s:.1f}")
                else:
                    if path_type == "curve" and i > 1:
                        parts.append(f"C {px_s:.1f} {py_s:.1f}")
                    else:
                        parts.append(f"L {px_s:.1f} {py_s:.1f}")
            anim_motion.set("path", " ".join(parts))

        # Add points as p:pts if available (alternative)
        pts_lst = _mk("p:pts")
        for i, pt in enumerate(points):
            pt_el = _mk("p:pt", x=str(pt.get("x", 0)),
                         y=str(pt.get("y", 0)))
            pts_lst.append(pt_el)
        anim_motion.append(pts_lst)

        inner_child.append(anim_motion)
        outer_par_child.append(inner_par)
        seq_child_tn_lst.append(outer_par)

        anim_index = len(self._list_anim_elements(slide))
        return f"/slide[{self._slide_index(slide)}]/animation[{anim_index}]"

    # ------------------------------------------------------------------
    # Timing / configuration
    # ------------------------------------------------------------------

    def set_animation_timing(
        self,
        animation_path: str,
        delay: float | None = None,
        duration: float | None = None,
        repeat: int | str | None = None,
        reverse: bool = False,
        accelerate: float = 0,
        decelerate: float = 0,
        auto_reverse: bool = False,
    ) -> None:
        """Modify timing properties of an animation.

        Parameters
        ----------
        animation_path :
            Path like ``/slide[1]/animation[1]``.
        delay :
            New delay (seconds), or *None* to keep current.
        duration :
            New duration (seconds), or *None* to keep current.
        repeat :
            Repeat count (``int``), ``"untilEndOfSlide"``, or *None*.
        reverse :
            Play in reverse after forward playback.
        accelerate :
            Acceleration factor (0.0 – 1.0).
        decelerate :
            Deceleration factor (0.0 – 1.0).
        auto_reverse :
            Auto-reverse the animation.
        """
        slide = self._resolve_slide(animation_path.replace("/animation[", "/slide["))
        # Actually resolve the slide index from the animation path
        m = re.match(r"^/slide\[(\d+)\]", animation_path)
        if not m:
            raise ValueError(f"Invalid animation path: {animation_path!r}")
        slide = self._resolve_slide(f"/slide[{m.group(1)}]")

        m2 = re.search(r"/animation\[(\d+)\]", animation_path)
        if not m2:
            raise ValueError(f"Invalid animation path: {animation_path!r}")
        anim_idx = int(m2.group(1)) - 1

        anims = self._list_anim_elements(slide)
        if anim_idx < 0 or anim_idx >= len(anims):
            raise IndexError(
                f"Animation index {anim_idx + 1} out of range "
                f"(1-{len(anims)})"
            )

        anim_el = anims[anim_idx]

        # Find the innermost cTn with dur
        # Walk down to find the cTn that has dur
        for ctn in anim_el.iter(qn("p:cTn")):
            if duration is not None and ctn.get("dur"):
                ctn.set("dur", str(_pt_to_ms(duration)))
            if delay is not None:
                for cond in ctn.iter(qn("p:cond")):
                    parent = cond.getparent()
                    if parent is not None and parent.tag == qn("p:stCondLst"):
                        cond.set("delay", str(_pt_to_ms(delay)))

        # Repeat
        if repeat is not None:
            repeat_cnt = _mk("p:cnt", val=str(repeat) if isinstance(repeat, int) else "0")
            # Find the cTn and set repeat
            for ctn in anim_el.iter(qn("p:cTn")):
                if ctn.get("nodeType") in ("clickEffect", "withEffect", "afterEffect"):
                    # Remove existing repeat
                    for old in ctn.findall(qn("p:repeatCnt")):
                        ctn.remove(old)
                    if isinstance(repeat, str):
                        ctn.set("repeatCount", repeat)
                    else:
                        repeat_el = _mk("p:repeatCnt")
                        repeat_el.append(repeat_cnt)
                        ctn.append(repeat_el)

        # Accelerate / decelerate
        if accelerate > 0 or decelerate > 0:
            for anim_node in anim_el.iter(qn("p:anim")):
                if accelerate > 0:
                    anim_node.set("accel", str(int(accelerate * 100000)))
                if decelerate > 0:
                    anim_node.set("decel", str(int(decelerate * 100000)))

        if auto_reverse:
            for anim_node in anim_el.iter(qn("p:anim")):
                anim_node.set("autoReverse", "1")
            for anim_node in anim_el.iter(qn("p:animMotion")):
                anim_node.set("autoReverse", "1")

        if reverse:
            for anim_node in anim_el.iter(qn("p:anim")):
                anim_node.set("reverse", "1")

    # ------------------------------------------------------------------
    # List / remove / clear
    # ------------------------------------------------------------------

    def _list_anim_elements(self, slide) -> list[etree._Element]:
        """Return list of animation ``p:par`` elements inside mainSeq."""
        sld = slide._element
        timing = sld.find(qn("p:timing"))
        if timing is None:
            return []

        # Find the main sequence: look for p:seq elements and check
        # if their direct p:cTn child has nodeType='mainSeq'
        seq = None
        for candidate in timing.iter(qn("p:seq")):
            ctn = candidate.find(qn("p:cTn"))
            if ctn is not None and ctn.get("nodeType") == "mainSeq":
                seq = candidate
                break
        if seq is None:
            # Fallback: use first p:seq
            seqs = list(timing.iter(qn("p:seq")))
            seq = seqs[0] if seqs else None
        if seq is None:
            return []

        ctn = seq.find(qn("p:cTn"))
        if ctn is None:
            return []
        child_tn_lst = ctn.find(qn("p:childTnLst"))
        if child_tn_lst is None:
            return []

        result = []
        for par in child_tn_lst.findall(qn("p:par")):
            # Check if this par contains an animation effect
            inner = par.find(
                ".//" + qn("p:cTn") + "[@presetID]"
            )
            if inner is not None:
                result.append(par)
        return result

    def list_animations(self, slide_path: str) -> list[dict]:
        """List all animations on a slide.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.

        Returns
        -------
        list[dict]
            Each dict contains ``index``, ``preset_id``,
            ``preset_class``, ``preset_subtype``, ``effect_name``,
            ``target_spid``, ``duration``, and ``node_type``.
        """
        slide = self._resolve_slide(slide_path)
        anims = self._list_anim_elements(slide)
        results: list[dict] = []

        preset_name_map: dict[str, dict[int, str]] = {}
        for cls_name, cls_map in _PRESET_MAPS.items():
            name_map: dict[int, str] = {}
            for name, (pid, _) in cls_map.items():
                name_map[pid] = name
            preset_name_map[cls_name] = name_map

        for i, anim_el in enumerate(anims, start=1):
            info: dict[str, Any] = {"index": i}

            # Find the cTn with presetID
            ctn = anim_el.find(".//" + qn("p:cTn") + "[@presetID]")
            if ctn is not None:
                pid = int(ctn.get("presetID", "0"))
                pclass = ctn.get("presetClass", "")
                psubtype = int(ctn.get("presetSubtype", "0"))
                info["preset_id"] = pid
                info["preset_class"] = pclass
                info["preset_subtype"] = psubtype
                info["node_type"] = ctn.get("nodeType", "")

                # Look up human-readable name
                cls_names = _PRESET_MAPS.get(pclass, {})
                for ename, (epid, esub) in cls_names.items():
                    if epid == pid and esub == psubtype:
                        info["effect_name"] = ename
                        break

                # Find target shape
                sp_tgt = anim_el.find(".//" + qn("p:spTgt"))
                if sp_tgt is not None:
                    info["target_spid"] = int(sp_tgt.get("spid", "0"))

                # Duration
                dur = ctn.get("dur", "")
                if dur and dur not in ("indefinite", ""):
                    try:
                        info["duration"] = int(dur) / 1000.0
                    except ValueError:
                        info["duration"] = dur

            results.append(info)
        return results

    def remove_animation(self, animation_path: str) -> None:
        """Remove a specific animation from a slide.

        Parameters
        ----------
        animation_path :
            Path like ``/slide[1]/animation[1]``.
        """
        m = re.match(r"^/slide\[(\d+)\]", animation_path)
        if not m:
            raise ValueError(f"Invalid animation path: {animation_path!r}")
        slide = self._resolve_slide(f"/slide[{m.group(1)}]")

        m2 = re.search(r"/animation\[(\d+)\]", animation_path)
        if not m2:
            raise ValueError(f"Invalid animation path: {animation_path!r}")
        anim_idx = int(m2.group(1)) - 1

        anims = self._list_anim_elements(slide)
        if anim_idx < 0 or anim_idx >= len(anims):
            raise IndexError(
                f"Animation index {anim_idx + 1} out of range "
                f"(1-{len(anims)})"
            )

        anim_el = anims[anim_idx]
        parent = anim_el.getparent()
        if parent is not None:
            parent.remove(anim_el)

    def clear_animations(self, slide_path: str) -> None:
        """Remove all animations from a slide.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        """
        slide = self._resolve_slide(slide_path)
        sld = slide._element
        timing = sld.find(qn("p:timing"))
        if timing is not None:
            sld.remove(timing)

    def set_click_sequence(
        self,
        slide_path: str,
        shape_paths: list[str],
    ) -> None:
        """Set the order shapes appear on click (rebuilds animation tree).

        This clears all existing animations on the slide and rebuilds
        them with a simple fade entrance for each shape in the given
        order.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        shape_paths :
            Ordered list of shape paths, e.g.
            ``["/slide[1]/shape[1]", "/slide[1]/shape[3]"]``.
        """
        slide = self._resolve_slide(slide_path)

        # Clear existing animations
        self.clear_animations(slide_path)

        # Add entrance animations in order
        for sp in shape_paths:
            self.add_entrance_animation(
                sp, effect="appear", delay=0, duration=0,
            )

    # ------------------------------------------------------------------
    # Internal utilities
    # ------------------------------------------------------------------

    def _slide_index(self, slide) -> int:
        for i, s in enumerate(self._slides):
            if s is slide:
                return i + 1
        return len(self._slides)
