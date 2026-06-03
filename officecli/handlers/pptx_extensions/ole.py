"""
PptxOleHelper - OLE (Object Linking and Embedding) operations for PowerPoint.

Provides methods to add, list, and remove embedded OLE objects by
manipulating OOXML ``p:oleObj`` elements (within ``p:graphicFrame``)
and their OPC relationships via lxml.

OLE objects allow embedding content from other applications (Excel
worksheets, Word documents, etc.) inside a PowerPoint slide.
"""

from __future__ import annotations

import os
import re
from typing import Any, Optional

from lxml import etree
from pptx.oxml.ns import qn
from pptx.util import Emu


# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------

_OLE_REL_TYPE = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
    "oleObject"
)
_IMAGE_REL_TYPE = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
    "image"
)

# Common ProgIDs
_PROG_ID_MAP: dict[str, str] = {
    ".xlsx": "Excel.Sheet.12",
    ".xlsm": "Excel.Sheet.12",
    ".xls":  "Excel.Sheet.8",
    ".docx": "Word.Document.12",
    ".doc":  "Word.Document.8",
    ".pptx": "PowerPoint.Show.12",
    ".ppt":  "PowerPoint.Show.8",
    ".pdf":  "AcroExch.Document.7",
    ".csv":  "Excel.CSV",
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


# ---------------------------------------------------------------------------
# PptxOleHelper
# ---------------------------------------------------------------------------

class PptxOleHelper:
    """OLE object operations for PowerPoint slides.

    Parameters
    ----------
    prs :
        A ``python-pptx`` :class:`~pptx.presentation.Presentation`.
    file_path :
        Path to the ``.pptx`` file (used as reference directory when
        resolving relative OLE file paths).
    """

    def __init__(self, prs, file_path: str) -> None:
        self._prs = prs
        self._file_path = file_path
        self._slides = list(prs.slides)
        self._next_ole_id: int = 1000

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
        """Return the 1-based index of *slide*."""
        for i, s in enumerate(self._slides):
            if s is slide:
                return i + 1
        return len(self._slides)

    def _get_unique_id(self) -> int:
        """Get a unique OLE object ID."""
        oid = self._next_ole_id
        self._next_ole_id += 1
        return oid

    # ------------------------------------------------------------------
    # ProgID / file helpers
    # ------------------------------------------------------------------

    @staticmethod
    def _detect_prog_id(path_or_prog_id: str) -> str:
        """Detect ProgID from a file extension or return as-is."""
        lower = path_or_prog_id.lower()
        # If it looks like a ProgID (contains a dot and known names)
        if "." in lower and not os.path.splitext(lower)[1]:
            return path_or_prog_id
        # Try to match file extension
        _, ext = os.path.splitext(lower)
        if ext in _PROG_ID_MAP:
            return _PROG_ID_MAP[ext]
        # Default: treat as ProgID
        return path_or_prog_id

    @staticmethod
    def _is_file_path(path_or_prog_id: str) -> bool:
        """Check if the input looks like a file path."""
        return (
            os.path.sep in path_or_prog_id
            or "/" in path_or_prog_id
            or path_or_prog_id.lower().endswith(
                tuple(_PROG_ID_MAP.keys())
            )
        )

    # ------------------------------------------------------------------
    # add_ole_object
    # ------------------------------------------------------------------

    def add_ole_object(
        self,
        slide_path: str,
        ole_path_or_prog_id: str,
        x: int,
        y: int,
        width: int,
        height: int,
        display_as_icon: bool = False,
        icon_program: str | None = None,
    ) -> str:
        """Add an OLE object to a slide.

        Creates a ``p:graphicFrame`` element containing an OLE object
        reference with appropriate OPC relationships.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        ole_path_or_prog_id :
            Either a file path to an OLE-embeddable file (e.g.
            ``"data/workbook.xlsx"``) or a ProgID string (e.g.
            ``"Excel.Sheet.12"``).
        x, y :
            Position in EMU (English Metric Units).
        width, height :
            Size in EMU.
        display_as_icon :
            If *True*, the OLE object is displayed as an icon instead
            of content preview.
        icon_program :
            Program name for the icon (e.g. ``"Excel"``).  Only used
            when *display_as_icon* is *True*.

        Returns
        -------
        str
            OLE object path like ``/slide[1]/oleObject[1]``.

        Notes
        -----
        When a file path is provided the relationship is created
        pointing to the file.  For full OLE binary embedding, the file
        must already be packaged as an OLE compound document.  This
        method creates the XML scaffolding; actual binary packaging
        requires additional processing by PowerPoint or a COM bridge.
        """
        slide = self._resolve_slide(slide_path)
        sld = slide._element
        c_sld = sld.find(qn("p:cSld"))
        if c_sld is None:
            raise RuntimeError("Slide has no cSld element")
        sp_tree = c_sld.find(qn("p:spTree"))
        if sp_tree is None:
            raise RuntimeError("Slide has no spTree element")

        # Determine ProgID and relationship target
        is_file = self._is_file_path(ole_path_or_prog_id)
        if is_file:
            prog_id = self._detect_prog_id(ole_path_or_prog_id)
            rel_target = ole_path_or_prog_id
        else:
            prog_id = ole_path_or_prog_id
            rel_target = f"oleObject/{prog_id}.bin"

        # Create OLE relationship
        ole_rel = slide.part.relate_to(
            rel_target, _OLE_REL_TYPE, is_external=is_file,
        )

        # Create a placeholder image relationship (for the preview /
        # icon image)
        img_rel = slide.part.relate_to(
            "../media/olePlaceholder.emf", _IMAGE_REL_TYPE,
            is_external=False,
        )

        ole_id = self._next_ole_id
        self._next_ole_id += 1
        gf_id = ole_id + 1

        # Build p:graphicFrame
        gf = _mk("p:graphicFrame")

        # nvGraphicFramePr
        nv_gf_pr = _mk("p:nvGraphicFramePr")
        c_nv_pr = _mk("p:cNvPr", id=str(gf_id), name=f"Object {gf_id}")
        nv_gf_pr.append(c_nv_pr)

        c_nv_gf_pr = _mk("p:cNvGraphicFramePr")
        # Lock aspect ratio and grouping
        gf_locks = _mk("a:graphicFrameLocks")
        gf_locks.set("noGrp", "1")
        c_nv_gf_pr.append(gf_locks)
        nv_gf_pr.append(c_nv_gf_pr)

        # nvPr with extLst containing oleObj
        nv_pr = _mk("p:nvPr")
        ext_lst = _mk("p:extLst")

        # OLE object extension (using p:ext with draw ml namespace)
        ole_ext = _mk("p:ext")
        ole_ext.set(
            "{http://schemas.openxmlformats.org/markup-compatibility/"
            "2006}xmlns",
            "http://schemas.microsoft.com/office/powerpoint/2010/main",
        )
        ole_ext.set("uri",
                    "{D8C0DE3F-BCB2-4F71-9E51-647513DFD48B}")

        ole_obj = _mk("p:oleObj")
        ole_obj.set(qn("r:id"), ole_rel.rId)
        ole_obj.set("progId", prog_id)
        ole_obj.set("spid", f"_x0000_s{ole_id}")
        ole_obj.set("name", f"Object {ole_id}")
        ole_obj.set("showAsIcon", "1" if display_as_icon else "0")
        if display_as_icon and icon_program:
            ole_obj.set("drawAspect", "icon")

        embed = _mk("p:embed")
        embed.set(qn("r:id"), ole_rel.rId)
        ole_obj.append(embed)

        # Picture reference (preview or icon)
        ole_pic = _mk("p:pic")
        ole_pic.set(qn("r:id"), img_rel.rId)
        ole_obj.append(ole_pic)

        ole_ext.append(ole_obj)
        ext_lst.append(ole_ext)
        nv_pr.append(ext_lst)
        nv_gf_pr.append(nv_pr)

        gf.append(nv_gf_pr)

        # Transform (position and size)
        xfrm = _mk("p:xfrm")
        xfrm.append(_mk("a:off", x=str(x), y=str(y)))
        xfrm.append(_mk("a:ext", cx=str(width), cy=str(height)))
        gf.append(xfrm)

        # Graphic element with placeholder data
        graphic = _mk("a:graphic")
        graphic_data = _mk("a:graphicData")
        graphic_data.set(
            "uri",
            "http://schemas.openxmlformats.org/drawingml/2006/chart",
        )
        # Add a placeholder to keep XML valid
        graphic_data.append(_mk("c:chart"))
        graphic.append(graphic_data)
        gf.append(graphic)

        sp_tree.append(gf)

        # Count OLE objects on this slide to generate path
        ole_count = self._count_ole_objects(slide)
        return f"/slide[{self._slide_index(slide)}]/oleObject[{ole_count}]"

    # ------------------------------------------------------------------
    # list_ole_objects
    # ------------------------------------------------------------------

    def list_ole_objects(self, slide_path: str) -> list[dict]:
        """List all OLE objects on a slide.

        Scans ``p:graphicFrame`` elements for ``p:oleObj`` extensions
        and returns metadata for each.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.

        Returns
        -------
        list[dict]
            Each dict contains ``index``, ``id``, ``name``,
            ``prog_id``, ``r_id``, ``show_as_icon``, ``draw_aspect``,
            and ``spid``.
        """
        slide = self._resolve_slide(slide_path)
        sld = slide._element
        c_sld = sld.find(qn("p:cSld"))
        if c_sld is None:
            return []
        sp_tree = c_sld.find(qn("p:spTree"))
        if sp_tree is None:
            return []

        results: list[dict] = []
        for gf in sp_tree.findall(qn("p:graphicFrame")):
            info = self._parse_ole_from_graphic_frame(gf, slide)
            if info is not None:
                results.append(info)

        return results

    # ------------------------------------------------------------------
    # remove_ole_object
    # ------------------------------------------------------------------

    def remove_ole_object(
        self, slide_path: str, index: int,
    ) -> None:
        """Remove an OLE object from a slide.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        index :
            1-based OLE object index on the slide (matches the index
            returned by ``list_ole_objects``).
        """
        slide = self._resolve_slide(slide_path)
        sld = slide._element
        c_sld = sld.find(qn("p:cSld"))
        if c_sld is None:
            raise IndexError("No OLE objects found on slide")
        sp_tree = c_sld.find(qn("p:spTree"))
        if sp_tree is None:
            raise IndexError("No OLE objects found on slide")

        # Collect all graphicFrames that contain OLE objects
        ole_frames: list[etree._Element] = []
        for gf in sp_tree.findall(qn("p:graphicFrame")):
            if self._has_ole_obj(gf):
                ole_frames.append(gf)

        if index < 1 or index > len(ole_frames):
            raise IndexError(
                f"OLE object index {index} out of range "
                f"(1-{len(ole_frames)})"
            )

        sp_tree.remove(ole_frames[index - 1])

    # ------------------------------------------------------------------
    # Internal helpers
    # ------------------------------------------------------------------

    @staticmethod
    def _has_ole_obj(gf: etree._Element) -> bool:
        """Check if a ``p:graphicFrame`` contains an OLE object."""
        nv_gf_pr = gf.find(qn("p:nvGraphicFramePr"))
        if nv_gf_pr is None:
            return False
        nv_pr = nv_gf_pr.find(qn("p:nvPr"))
        if nv_pr is None:
            return False
        # Check extLst for oleObj in any extension
        ext_lst = nv_pr.find(qn("p:extLst"))
        if ext_lst is None:
            return False
        # OLE object can appear as p:oleObj in various namespaces
        for el in ext_lst.iter():
            local = etree.QName(el.tag).localname if isinstance(el.tag, str) else ""
            if local == "oleObj":
                return True
        return False

    def _parse_ole_from_graphic_frame(
        self, gf: etree._Element, slide,
    ) -> dict | None:
        """Parse OLE metadata from a ``p:graphicFrame``."""
        nv_gf_pr = gf.find(qn("p:nvGraphicFramePr"))
        if nv_gf_pr is None:
            return None

        c_nv_pr = nv_gf_pr.find(qn("p:cNvPr"))
        gf_id = c_nv_pr.get("id", "?") if c_nv_pr is not None else "?"
        gf_name = (c_nv_pr.get("name", "?")
                   if c_nv_pr is not None else "?")

        nv_pr = nv_gf_pr.find(qn("p:nvPr"))
        if nv_pr is None:
            return None

        ext_lst = nv_pr.find(qn("p:extLst"))
        if ext_lst is None:
            return None

        # Find oleObj element
        ole_obj = None
        for el in ext_lst.iter():
            local = (etree.QName(el.tag).localname
                     if isinstance(el.tag, str) else "")
            if local == "oleObj":
                ole_obj = el
                break

        if ole_obj is None:
            return None

        r_id = ole_obj.get(qn("r:id"), "")
        info: dict[str, Any] = {
            "id": gf_id,
            "name": gf_name,
            "prog_id": ole_obj.get("progId", ""),
            "r_id": r_id,
            "show_as_icon": ole_obj.get("showAsIcon", "0") == "1",
            "draw_aspect": ole_obj.get("drawAspect", "content"),
            "spid": ole_obj.get("spid", ""),
        }

        # Resolve target from relationship
        if r_id:
            try:
                rel = slide.part.rels[r_id]
                info["target"] = rel.target_ref
            except (KeyError, AttributeError):
                info["target"] = ""

        # Position and size
        xfrm = gf.find(qn("p:xfrm"))
        if xfrm is None:
            xfrm = gf.find(qn("a:xfrm"))
        if xfrm is not None:
            off = xfrm.find(qn("a:off"))
            ext = xfrm.find(qn("a:ext"))
            if off is not None:
                info["x"] = int(off.get("x", "0"))
                info["y"] = int(off.get("y", "0"))
            if ext is not None:
                info["width"] = int(ext.get("cx", "0"))
                info["height"] = int(ext.get("cy", "0"))

        return info

    def _count_ole_objects(self, slide) -> int:
        """Count OLE objects on a slide."""
        sld = slide._element
        c_sld = sld.find(qn("p:cSld"))
        if c_sld is None:
            return 0
        sp_tree = c_sld.find(qn("p:spTree"))
        if sp_tree is None:
            return 0
        count = 0
        for gf in sp_tree.findall(qn("p:graphicFrame")):
            if self._has_ole_obj(gf):
                count += 1
        return count
