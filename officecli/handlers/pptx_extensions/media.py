"""
MediaHelper - Video, audio, and 3D model operations for PowerPoint.

Provides methods to add, list, and remove media elements (videos, audio,
3D models) on slides by manipulating OOXML ``p:pic`` elements with
appropriate media relationships via lxml.
"""

from __future__ import annotations

import os
import re
import uuid
from typing import Any, Optional

from lxml import etree
from pptx.oxml.ns import qn
from pptx.util import Emu


# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------

# Relationship content types
_CONTENT_TYPES: dict[str, str] = {
    ".mp4":  "video/mp4",
    ".avi":  "video/avi",
    ".wmv":  "video/x-ms-wmv",
    ".mov":  "video/quicktime",
    ".mkv":  "video/x-matroska",
    ".mp3":  "audio/mpeg",
    ".wav":  "audio/wav",
    ".wma":  "audio/x-ms-wma",
    ".aac":  "audio/aac",
    ".ogg":  "audio/ogg",
    ".m4a":  "audio/mp4",
    ".flac": "audio/flac",
    ".glb":  "model/gltf-binary",
    ".gltf": "model/gltf+json",
    ".fbx":  "model/fbx",
}

_MEDIA_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/video"
_AUDIO_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/audio"
_IMAGE_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
_MODEL_REL_TYPE = "http://schemas.microsoft.com/office/powerpoint/2010/07/model3d"

_P14_NS = "http://schemas.microsoft.com/office/powerpoint/2010/main"
_P14_PREFIX = "{http://schemas.microsoft.com/office/powerpoint/2010/main}"

_CONTENT_TYPE_NS = "http://schemas.openxmlformats.org/package/2006/content-types"


# ---------------------------------------------------------------------------
# Internal helpers
# ---------------------------------------------------------------------------

def _mk(tag_name: str, **attribs) -> etree._Element:
    """Create an lxml element with optional attributes."""
    el = etree.Element(qn(tag_name))
    for k, v in attribs.items():
        el.set(k, str(v))
    return el


def _mk_text(name: str, text: str) -> etree._Element:
    """Create an lxml element with text content."""
    el = etree.Element(qn(name))
    el.text = text
    return el


def _content_type(ext: str) -> str:
    """Get MIME type for a file extension."""
    return _CONTENT_TYPES.get(ext.lower(), "application/octet-stream")


def _ensure_media_part(
    slide, media_path: str, media_type: str
) -> tuple[str, str]:
    """Add a media file to the package and return (media_rId, video_rId).

    Uses python-pptx's internal ``MediaPart`` / ``Video`` infrastructure
    to properly embed the file, handle content types, and avoid duplicates.

    For audio, the same ``Video`` class is used (python-pptx does not
    distinguish audio from video at the media-part level).

    Returns
    -------
    tuple[str, str]
        ``(media_rId, video_rId)`` – two rIds because PowerPoint
        creates two relationships to the same media part.
    """
    ext = os.path.splitext(media_path)[1].lower()
    ct = _content_type(ext)

    from pptx.media import Video
    from pptx.opc.constants import RELATIONSHIP_TYPE as RT

    video_obj = Video.from_path_or_file_like(media_path, ct)
    slide_part = slide.part
    pkg = slide_part._package

    # Re-use or create media part
    media_part = pkg.get_or_add_media_part(video_obj)

    media_rId = slide_part.relate_to(media_part, RT.MEDIA)
    video_rId = slide_part.relate_to(media_part, RT.VIDEO)

    return media_rId, video_rId


def _ensure_image_part(slide, image_path: str | None) -> str:
    """Add a poster-frame image and return its rId.

    If *image_path* is ``None``, returns an empty string (no poster).
    """
    if image_path is None:
        return ""
    slide_part = slide.part
    _, rId = slide_part.get_or_add_image_part(image_path)
    return rId


def _get_sp_tree(slide) -> etree._Element:
    """Get the ``p:spTree`` element of a slide."""
    sld = slide._element
    c_sld = sld.find(qn("p:cSld"))
    if c_sld is None:
        raise RuntimeError("Slide has no cSld element")
    sp_tree = c_sld.find(qn("p:spTree"))
    if sp_tree is None:
        raise RuntimeError("Slide has no spTree element")
    return sp_tree


def _next_shape_id(slide) -> int:
    """Find the maximum shape ID on the slide and return max + 1."""
    max_id = 0
    sld = slide._element
    for el in sld.iter():
        tag = etree.QName(el.tag).localname if isinstance(el.tag, str) else ""
        if tag == "cNvPr":
            try:
                val = int(el.get("id", "0"))
                if val > max_id:
                    max_id = val
            except (ValueError, TypeError):
                pass
    return max_id + 1


def _hex_color_el(hex_color: str) -> etree._Element:
    """Create an ``a:srgbClr`` element from a hex colour string."""
    s = hex_color.strip().lstrip("#").upper()
    return _mk("a:srgbClr", val=s)


# ---------------------------------------------------------------------------
# MediaHelper
# ---------------------------------------------------------------------------

class MediaHelper:
    """Media operations (video, audio, 3D models) for PowerPoint.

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
    # Add video
    # ------------------------------------------------------------------

    def add_video(
        self,
        slide_path: str,
        video_path: str,
        x: int,
        y: int,
        width: int,
        height: int,
        poster_frame: str | None = None,
        autoplay: bool = True,
        loop: bool = False,
        start_time: float = 0,
    ) -> str:
        """Add a video to a slide.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        video_path :
            Path to the video file on disk (mp4, avi, wmv, mov, mkv).
        x, y :
            Position in EMU (English Metric Units).
        width, height :
            Dimensions in EMU.
        poster_frame :
            Optional path to an image file used as the poster frame.
            If *None*, the first frame of the video is used.
        autoplay :
            Start playback automatically when the slide appears.
        loop :
            Loop the video playback.
        start_time :
            Start playback at this offset (seconds).

        Returns
        -------
        str
            Media path, e.g. ``/slide[1]/media[1]``.
        """
        slide = self._resolve_slide(slide_path)
        sp_tree = _get_sp_tree(slide)

        # Embed the video and get relationship IDs
        media_rId, video_rId = _ensure_media_part(slide, video_path, "video")
        r_id = video_rId  # Use video rId for the p:pic element

        # Poster frame
        poster_r_id = ""
        if poster_frame and os.path.isfile(poster_frame):
            poster_r_id = _ensure_image_part(self._prs, poster_frame)

        shape_id = _next_shape_id(slide)

        # --- Build p:pic element ---
        pic = _mk("p:pic")

        # p:nvPicPr
        nv_pic_pr = _mk("p:nvPicPr")
        c_nv_pr = _mk("p:cNvPr", id=str(shape_id),
                       name=f"Video {shape_id}")
        nv_pic_pr.append(c_nv_pr)

        c_nv_pic_pr = _mk("p:cNvPicPr")
        # Prefer relative resize
        c_nv_pic_pr.append(_mk("a:picLocks", noChangeAspect="1"))
        nv_pic_pr.append(c_nv_pic_pr)

        # p:nvPr with video reference
        nv_pr = _mk("p:nvPr")
        video_file_el = _mk("a:videoFile")
        video_file_el.set(qn("r:embed"), r_id)
        nv_pr.append(video_file_el)

        # Add media clipping / playback settings
        if start_time > 0 or loop:
            ext_lst = _mk("p:extLst")
            # Use mc:AlternateContent for playback settings
            mc_ns = "http://schemas.openxmlformats.org/markup-compatibility/2006"
            p14_ns = "http://schemas.microsoft.com/office/powerpoint/2010/main"

            mc_ac = etree.SubElement(
                ext_lst,
                f"{{{mc_ns}}}AlternateContent",
                nsmap={"mc": mc_ns, "p14": p14_ns},
            )

            mc_choice = etree.SubElement(mc_ac, f"{{{mc_ns}}}Choice")
            mc_choice.set("Requires", "p14")
            mc_choice.set(f"{{{mc_ns}}}Requires", "p14")

            media_el = etree.SubElement(
                mc_choice,
                f"{{{p14_ns}}}media",
            )
            media_el.set(qn("r:embed"), r_id)

            if loop:
                media_el.append(etree.Element(f"{{{p14_ns}}}trim"))
                trim = media_el.find(f"{{{p14_ns}}}trim")
                if trim is not None:
                    trim.set("start", "0")

            nv_pr.append(ext_lst)

        nv_pic_pr.append(nv_pr)
        pic.append(nv_pic_pr)

        # p:blipFill
        blip_fill = _mk("p:blipFill")
        blip = _mk("a:blip", embed=r_id)
        blip_fill.append(blip)
        blip_fill.append(_mk("a:stretch").append(_mk("a:fillRect")) or _mk("a:stretch"))
        # Re-build stretch properly
        blip_fill.remove(blip_fill[-1])
        stretch = _mk("a:stretch")
        stretch.append(_mk("a:fillRect"))
        blip_fill.append(stretch)
        pic.append(blip_fill)

        # p:spPr
        sp_pr = _mk("p:spPr")
        xfrm = _mk("a:xfrm")
        xfrm.append(_mk("a:off", x=str(x), y=str(y)))
        xfrm.append(_mk("a:ext", cx=str(width), cy=str(height)))
        sp_pr.append(xfrm)
        prst_geom = _mk("a:prstGeom", prst="rect")
        prst_geom.append(_mk("a:avLst"))
        sp_pr.append(prst_geom)
        pic.append(sp_pr)

        # Add to slide
        sp_tree.append(pic)

        media_count = self._count_media(slide)
        return f"/slide[{self._slide_index(slide)}]/media[{media_count}]"

    # ------------------------------------------------------------------
    # Add audio
    # ------------------------------------------------------------------

    def add_audio(
        self,
        slide_path: str,
        audio_path: str,
        x: int = 0,
        y: int = 0,
        width: int | None = None,
        height: int | None = None,
        autoplay: bool = False,
        loop: bool = False,
        fade_in: float = 0,
    ) -> str:
        """Add audio to a slide.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        audio_path :
            Path to the audio file on disk (mp3, wav, wma, aac, etc.).
        x, y :
            Position in EMU. Defaults to (0, 0) for off-slide audio.
        width :
            Width of the audio icon in EMU. Default: 50800 (2 pt).
        height :
            Height of the audio icon in EMU. Default: 50800 (2 pt).
        autoplay :
            Start playback automatically when slide appears.
        loop :
            Loop the audio playback.
        fade_in :
            Fade-in duration in seconds.

        Returns
        -------
        str
            Media path, e.g. ``/slide[1]/media[1]``.
        """
        slide = self._resolve_slide(slide_path)
        sp_tree = _get_sp_tree(slide)

        # Defaults for audio icon size (small icon)
        if width is None:
            width = Emu(50800)  # 2 pt
        if height is None:
            height = Emu(50800)

        # Embed audio (uses same media part infrastructure)
        media_rId, audio_rId = _ensure_media_part(slide, audio_path, "audio")
        r_id = audio_rId

        shape_id = _next_shape_id(slide)

        # Build p:pic for audio
        pic = _mk("p:pic")

        # p:nvPicPr
        nv_pic_pr = _mk("p:nvPicPr")
        c_nv_pr = _mk("p:cNvPr", id=str(shape_id),
                       name=f"Audio {shape_id}",
                       descr=os.path.basename(audio_path))
        nv_pic_pr.append(c_nv_pr)

        c_nv_pic_pr = _mk("p:cNvPicPr")
        c_nv_pic_pr.append(_mk("a:picLocks", noChangeAspect="1"))
        nv_pic_pr.append(c_nv_pic_pr)

        # p:nvPr with audio reference
        nv_pr = _mk("p:nvPr")
        audio_file_el = _mk("a:audioFile")
        audio_file_el.set(qn("r:embed"), r_id)
        nv_pr.append(audio_file_el)

        # Add fade-in and loop via extension
        if fade_in > 0 or loop or autoplay:
            ext_lst = _mk("p:extLst")
            mc_ns = "http://schemas.openxmlformats.org/markup-compatibility/2006"
            p14_ns = "http://schemas.microsoft.com/office/powerpoint/2010/main"

            mc_ac = etree.SubElement(
                ext_lst,
                f"{{{mc_ns}}}AlternateContent",
                nsmap={"mc": mc_ns, "p14": p14_ns},
            )

            mc_choice = etree.SubElement(mc_ac, f"{{{mc_ns}}}Choice")
            mc_choice.set("Requires", "p14")

            media_el = etree.SubElement(
                mc_choice,
                f"{{{p14_ns}}}media",
            )
            media_el.set(qn("r:embed"), r_id)

            if autoplay:
                media_el.set("st", "" if autoplay else None)
                # PowerPoint 2010+ uses empty string for autoplay

            nv_pr.append(ext_lst)

        nv_pic_pr.append(nv_pr)
        pic.append(nv_pic_pr)

        # p:blipFill – use a built-in speaker icon via scheme color
        blip_fill = _mk("p:blipFill")
        blip = _mk("a:blip", embed=r_id)
        blip_fill.append(blip)
        stretch = _mk("a:stretch")
        stretch.append(_mk("a:fillRect"))
        blip_fill.append(stretch)
        pic.append(blip_fill)

        # p:spPr
        sp_pr = _mk("p:spPr")
        xfrm = _mk("a:xfrm")
        xfrm.append(_mk("a:off", x=str(x), y=str(y)))
        xfrm.append(_mk("a:ext", cx=str(int(width)), cy=str(int(height))))
        sp_pr.append(xfrm)
        prst_geom = _mk("a:prstGeom", prst="rect")
        prst_geom.append(_mk("a:avLst"))
        sp_pr.append(prst_geom)
        pic.append(sp_pr)

        sp_tree.append(pic)

        media_count = self._count_media(slide)
        return f"/slide[{self._slide_index(slide)}]/media[{media_count}]"

    # ------------------------------------------------------------------
    # Add 3D model
    # ------------------------------------------------------------------

    def add_3d_model(
        self,
        slide_path: str,
        model_path: str,
        x: int,
        y: int,
        width: int,
        height: int,
        rotation_x: float = 0,
        rotation_y: float = 0,
    ) -> str:
        """Add a 3D model to a slide (PowerPoint 2019+).

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        model_path :
            Path to the 3D model file (glb, gltf, fbx).
        x, y :
            Position in EMU.
        width, height :
            Dimensions in EMU.
        rotation_x :
            X-axis rotation in degrees (-180 to 180).
        rotation_y :
            Y-axis rotation in degrees (-180 to 180).

        Returns
        -------
        str
            Media path, e.g. ``/slide[1]/media[1]``.
        """
        slide = self._resolve_slide(slide_path)
        sp_tree = _get_sp_tree(slide)

        ext = os.path.splitext(model_path)[1].lower()
        if ext not in (".glb", ".gltf", ".fbx"):
            raise ValueError(
                f"Unsupported 3D model format: {ext}. "
                f"Supported: .glb, .gltf, .fbx"
            )

        # Embed 3D model using the same media infrastructure
        # (python-pptx does not have native 3D model support)
        media_rId, model_rId = _ensure_media_part(slide, model_path, "model3d")
        r_id = model_rId

        shape_id = _next_shape_id(slide)
        filename = os.path.basename(model_path)

        # Build p:pic with 3D model extension
        pic = _mk("p:pic")

        # p:nvPicPr
        nv_pic_pr = _mk("p:nvPicPr")
        c_nv_pr = _mk("p:cNvPr", id=str(shape_id),
                       name=f"3D Model {shape_id}",
                       descr=filename)
        nv_pic_pr.append(c_nv_pr)

        c_nv_pic_pr = _mk("p:cNvPicPr")
        c_nv_pic_pr.append(_mk("a:picLocks", noChangeAspect="1"))
        nv_pic_pr.append(c_nv_pic_pr)

        # p:nvPr with 3D model extension
        nv_pr = _mk("p:nvPr")
        ext_lst = _mk("p:extLst")

        # 3D model extension using p14 namespace
        p14_ns = "http://schemas.microsoft.com/office/powerpoint/2010/main"
        model3d_el = etree.SubElement(
            ext_lst,
            f"{{{p14_ns}}}model3d",
        )
        model3d_el.set(qn("r:embed"), r_id)

        nv_pr.append(ext_lst)
        nv_pic_pr.append(nv_pr)
        pic.append(nv_pic_pr)

        # p:blipFill
        blip_fill = _mk("p:blipFill")
        stretch = _mk("a:stretch")
        stretch.append(_mk("a:fillRect"))
        blip_fill.append(stretch)
        pic.append(blip_fill)

        # p:spPr
        sp_pr = _mk("p:spPr")
        xfrm = _mk("a:xfrm")
        xfrm.append(_mk("a:off", x=str(x), y=str(y)))
        xfrm.append(_mk("a:ext", cx=str(width), cy=str(height)))
        if rotation_x != 0 or rotation_y != 0:
            xfrm.set("rot", str(int(rotation_y * 60000)))
        sp_pr.append(xfrm)
        prst_geom = _mk("a:prstGeom", prst="rect")
        prst_geom.append(_mk("a:avLst"))
        sp_pr.append(prst_geom)
        pic.append(sp_pr)

        sp_tree.append(pic)

        media_count = self._count_media(slide)
        return f"/slide[{self._slide_index(slide)}]/media[{media_count}]"

    # ------------------------------------------------------------------
    # List media
    # ------------------------------------------------------------------

    def list_media(self, slide_path: str) -> list[dict]:
        """List all media elements on a slide.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.

        Returns
        -------
        list[dict]
            Each dict contains ``index``, ``id``, ``name``, ``media_type``
            (``"video"``, ``"audio"``, ``"3d_model"``, or ``"unknown"``),
            ``relationship_id``, ``x``, ``y``, ``width``, ``height``.
        """
        slide = self._resolve_slide(slide_path)
        sp_tree = _get_sp_tree(slide)

        results: list[dict] = []
        for pic in sp_tree.findall(qn("p:pic")):
            info = self._parse_media_pic(pic)
            if info is not None:
                results.append(info)

        # Re-index
        for i, info in enumerate(results, 1):
            info["index"] = i

        return results

    def _parse_media_pic(self, pic: etree._Element) -> dict | None:
        """Parse a ``p:pic`` element to extract media information."""
        nv_pic_pr = pic.find(qn("p:nvPicPr"))
        if nv_pic_pr is None:
            return None

        # Get id and name
        c_nv_pr = nv_pic_pr.find(qn("p:cNvPr"))
        if c_nv_pr is None:
            return None
        shape_id = c_nv_pr.get("id", "?")
        shape_name = c_nv_pr.get("name", "?")
        shape_descr = c_nv_pr.get("descr", "")

        # Detect media type from nvPr
        nv_pr = nv_pic_pr.find(qn("p:nvPr"))
        if nv_pr is None:
            return None

        media_type = "unknown"
        rel_id = ""

        # Check for video reference
        video_file = nv_pr.find(qn("a:audioFile"))
        audio_file = nv_pr.find(qn("a:videoFile"))

        # Search in all child elements for media references
        for el in nv_pr.iter():
            tag = etree.QName(el.tag).localname if isinstance(el.tag, str) else ""
            if tag == "videoFile":
                media_type = "video"
                rel_id = el.get(qn("r:embed"), "")
                break
            elif tag == "audioFile":
                media_type = "audio"
                rel_id = el.get(qn("r:embed"), "")
                break
            elif tag == "model3d":
                media_type = "3d_model"
                rel_id = el.get(qn("r:embed"), "")
                break

        # Also check for audioFile directly
        audio_el = nv_pr.find(qn("a:audioFile"))
        if audio_el is not None and media_type == "unknown":
            media_type = "audio"
            rel_id = audio_el.get(qn("r:embed"), "")

        video_el = nv_pr.find(qn("a:videoFile"))
        if video_el is not None and media_type == "unknown":
            media_type = "video"
            rel_id = video_el.get(qn("r:embed"), "")

        # Extract position and size from spPr
        info: dict[str, Any] = {
            "id": shape_id,
            "name": shape_name,
            "media_type": media_type,
            "relationship_id": rel_id,
        }

        if shape_descr:
            info["description"] = shape_descr

        sp_pr = pic.find(qn("p:spPr"))
        if sp_pr is not None:
            xfrm = sp_pr.find(qn("a:xfrm"))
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

    # ------------------------------------------------------------------
    # Remove media
    # ------------------------------------------------------------------

    def remove_media(self, slide_path: str, index: int) -> None:
        """Remove a media element from a slide.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        index :
            1-based media index on the slide (as returned by
            :meth:`list_media`).
        """
        slide = self._resolve_slide(slide_path)
        sp_tree = _get_sp_tree(slide)

        media_pics = []
        for pic in sp_tree.findall(qn("p:pic")):
            info = self._parse_media_pic(pic)
            if info is not None:
                media_pics.append(pic)

        if index < 1 or index > len(media_pics):
            raise IndexError(
                f"Media index {index} out of range "
                f"(1-{len(media_pics)})"
            )

        sp_tree.remove(media_pics[index - 1])

    # ------------------------------------------------------------------
    # Internal utilities
    # ------------------------------------------------------------------

    def _count_media(self, slide) -> int:
        """Count media elements on a slide."""
        sp_tree = _get_sp_tree(slide)
        count = 0
        for pic in sp_tree.findall(qn("p:pic")):
            if self._parse_media_pic(pic) is not None:
                count += 1
        return count
