"""
PictureFillHelper - Picture fill operations for PowerPoint.

Provides methods to set, remove, and list picture fills on shapes and
slide backgrounds by manipulating OOXML ``a:blipFill`` elements via lxml.

Supports fill modes: ``stretch``, ``contain``, ``cover``, and ``tile``,
each rendered using the appropriate OOXML sub-elements (``a:stretch``,
``a:srcRect``, ``a:tile``).

All image embedding uses python-pptx's relationship machinery so that
images are properly packaged inside the ``.pptx`` archive.
"""

from __future__ import annotations

import os
import re
from typing import Any

from lxml import etree
from pptx.oxml.ns import qn
from pptx.opc.constants import RELATIONSHIP_TYPE as RT


# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------

_VALID_FILL_MODES = {"stretch", "contain", "cover", "tile"}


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
# PictureFillHelper
# ---------------------------------------------------------------------------

class PictureFillHelper:
    """Picture fill operations for shapes and slide backgrounds.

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
    # Image embedding
    # ------------------------------------------------------------------

    def _embed_image(self, slide, image_path: str) -> tuple:
        """Embed an image file and return ``(image_part, rId)``.

        Reuses python-pptx's package-level image part cache so that
        duplicate images are only embedded once.
        """
        if not os.path.isfile(image_path):
            raise FileNotFoundError(
                f"Image file not found: {image_path}"
            )
        slide_part = slide.part
        image_part, rId = slide_part.get_or_add_image_part(image_path)
        return image_part, rId

    # ------------------------------------------------------------------
    # Fill mode helpers
    # ------------------------------------------------------------------

    def _build_blip_fill(
        self,
        rId: str,
        fill_mode: str,
        shape_cx: int | None = None,
        shape_cy: int | None = None,
        img_cx: int | None = None,
        img_cy: int | None = None,
    ) -> etree._Element:
        """Build an ``a:blipFill`` element with the appropriate sub-element
        for the given *fill_mode*.

        Parameters
        ----------
        rId :
            Relationship ID for the embedded image.
        fill_mode :
            One of ``"stretch"``, ``"contain"``, ``"cover"``, ``"tile"``.
        shape_cx, shape_cy :
            Shape dimensions in EMU (for contain/cover calculations).
        img_cx, img_cy :
            Image dimensions in EMU (for contain/cover calculations).
        """
        blip_fill = _mk("a:blipFill")
        blip_fill.append(_mk("a:blip", **{qn("r:embed"): rId}))

        if fill_mode == "stretch":
            stretch = _mk("a:stretch")
            stretch.append(_mk("a:fillRect"))
            blip_fill.append(stretch)

        elif fill_mode in ("contain", "cover"):
            stretch = _mk("a:stretch")
            fill_rect = _mk("a:fillRect")
            if shape_cx and shape_cy and img_cx and img_cy:
                # Compute source rectangle to simulate contain/cover
                l, t, r, b = self._compute_src_rect(
                    fill_mode, shape_cx, shape_cy, img_cx, img_cy
                )
                src_rect = _mk("a:srcRect", l=l, t=t, r=r, b=b)
                blip_fill.append(src_rect)
            stretch.append(fill_rect)
            blip_fill.append(stretch)

        elif fill_mode == "tile":
            tile = _mk("a:tile", tx="0", ty="0", sx="100000", sy="100000")
            blip_fill.append(tile)

        else:
            # Default to stretch
            stretch = _mk("a:stretch")
            stretch.append(_mk("a:fillRect"))
            blip_fill.append(stretch)

        return blip_fill

    @staticmethod
    def _compute_src_rect(
        mode: str,
        shape_cx: int,
        shape_cy: int,
        img_cx: int,
        img_cy: int,
    ) -> tuple[str, str, str, str]:
        """Compute ``a:srcRect`` attributes for contain/cover modes.

        Returns ``(l, t, r, b)`` as string percentages (0-100000).

        ``contain`` shows the entire image inside the shape (may letterbox).
        ``cover`` fills the shape entirely (may crop the image).
        """
        # Aspect ratios
        shape_ar = shape_cx / shape_cy
        img_ar = img_cx / img_cy

        # OOXML srcRect uses percentages where:
        # l=0, t=0, r=100000, b=100000 means full image
        if mode == "cover":
            if img_ar > shape_ar:
                # Image is wider than shape; crop sides
                crop_pct = int((1 - shape_ar / img_ar) * 50000)
                half = crop_pct
                return (
                    str(half),
                    "0",
                    str(100000 - half),
                    "100000",
                )
            else:
                # Image is taller; crop top/bottom
                crop_pct = int((1 - img_ar / shape_ar) * 50000)
                half = crop_pct
                return (
                    "0",
                    str(half),
                    "100000",
                    str(100000 - half),
                )
        else:
            # contain
            if img_ar > shape_ar:
                # Image is wider; show full width, letterbox top/bottom
                crop_pct = int((1 - shape_ar / img_ar) * 50000)
                half = crop_pct
                return (
                    "0",
                    str(half),
                    "100000",
                    str(100000 - half),
                )
            else:
                # Image is taller; show full height, letterbox sides
                crop_pct = int((1 - img_ar / shape_ar) * 50000)
                half = crop_pct
                return (
                    str(half),
                    "0",
                    str(100000 - half),
                    "100000",
                )

    # ------------------------------------------------------------------
    # Get shape dimensions
    # ------------------------------------------------------------------

    @staticmethod
    def _get_shape_ext(sp_elem: etree._Element) -> tuple[int, int]:
        """Return ``(cx, cy)`` in EMU from a shape element's xfrm."""
        sp_pr = sp_elem.find(qn("p:spPr"))
        if sp_pr is None:
            sp_pr = sp_elem.find(qn("p:grpSpPr"))
        if sp_pr is None:
            return (0, 0)
        xfrm = sp_pr.find(qn("a:xfrm"))
        if xfrm is None:
            return (0, 0)
        ext = xfrm.find(qn("a:ext"))
        if ext is None:
            return (0, 0)
        cx = int(ext.get("cx", "0"))
        cy = int(ext.get("cy", "0"))
        return (cx, cy)

    @staticmethod
    def _get_image_ext(rId: str, slide) -> tuple[int, int]:
        """Try to get the natural dimensions of the embedded image."""
        try:
            rel = slide.part.rels[rId]
            image_part = rel.target_part
            blob = image_part.blob
            from PIL import Image as PILImage
            from io import BytesIO
            img = PILImage.open(BytesIO(blob))
            return (img.width, img.height)
        except Exception:
            return (0, 0)

    # ------------------------------------------------------------------
    # Public API: Shape picture fills
    # ------------------------------------------------------------------

    def set_picture_fill(
        self,
        slide_path: str,
        shape_path: str,
        image_path: str,
        fill_mode: str = "stretch",
    ) -> None:
        """Set a picture fill on a shape.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        shape_path :
            Path like ``/slide[1]/shape[2]``.
        image_path :
            Path to the image file (PNG, JPG, etc.).
        fill_mode :
            One of ``"stretch"``, ``"contain"``, ``"cover"``, ``"tile"``.
            Defaults to ``"stretch"``.
        """
        if fill_mode not in _VALID_FILL_MODES:
            raise ValueError(
                f"Invalid fill_mode: {fill_mode!r}. "
                f"Expected one of: {', '.join(sorted(_VALID_FILL_MODES))}"
            )

        slide = self._resolve_slide(slide_path)
        sp_elem = self._resolve_shape_element(shape_path)
        image_part, rId = self._embed_image(slide, image_path)

        # Get dimensions for contain/cover calculations
        shape_cx, shape_cy = self._get_shape_ext(sp_elem)
        img_w, img_h = self._get_image_ext(rId, slide)

        # Determine which spPr to use (p:spPr for shapes, p:spPr for
        # pictures, etc.)
        sp_pr = sp_elem.find(qn("p:spPr"))
        if sp_pr is None:
            sp_pr = sp_elem.find(qn("p:grpSpPr"))
        if sp_pr is None:
            sp_pr = _mk("p:spPr")
            # Insert spPr as first child of the shape element
            sp_elem.insert(0, sp_pr)

        # Remove existing fill elements
        for tag in ("a:solidFill", "a:gradFill", "a:pattFill",
                     "a:noFill", "a:blipFill", "a:grpFill"):
            old = sp_pr.find(qn(tag))
            if old is not None:
                sp_pr.remove(old)

        # Build and insert the blipFill
        blip_fill = self._build_blip_fill(
            rId, fill_mode,
            shape_cx=shape_cx, shape_cy=shape_cy,
            img_cx=img_w, img_cy=img_h,
        )

        # Insert after xfrm (or at the beginning)
        xfrm = sp_pr.find(qn("a:xfrm"))
        if xfrm is not None:
            xfrm.addnext(blip_fill)
        else:
            sp_pr.insert(0, blip_fill)

    # ------------------------------------------------------------------
    # Public API: Slide background image
    # ------------------------------------------------------------------

    def set_background_image(
        self,
        slide_path: str,
        image_path: str,
        fill_mode: str = "cover",
    ) -> None:
        """Set a slide background image.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        image_path :
            Path to the image file.
        fill_mode :
            One of ``"stretch"``, ``"contain"``, ``"cover"``, ``"tile"``.
            Defaults to ``"cover"``.
        """
        if fill_mode not in _VALID_FILL_MODES:
            raise ValueError(
                f"Invalid fill_mode: {fill_mode!r}. "
                f"Expected one of: {', '.join(sorted(_VALID_FILL_MODES))}"
            )

        slide = self._resolve_slide(slide_path)
        sld = slide._element
        image_part, rId = self._embed_image(slide, image_path)

        # Get slide dimensions for contain/cover
        slide_cx = int(sld.get("sldW", "0") or self._prs.slide_width)
        slide_cy = int(sld.get("sldH", "0") or self._prs.slide_height)

        img_w, img_h = self._get_image_ext(rId, slide)

        # Find or create p:bg
        bg = sld.find(qn("p:bg"))
        if bg is None:
            bg = _mk("p:bg")
            c_sld = sld.find(qn("p:cSld"))
            if c_sld is not None:
                c_sld.addnext(bg)
            else:
                sld.append(bg)

        # Clear existing bg children
        for child in list(bg):
            bg.remove(child)

        # Build p:bgPr with a:blipFill
        bg_pr = _mk("p:bgPr")

        blip_fill = self._build_blip_fill(
            rId, fill_mode,
            shape_cx=slide_cx, shape_cy=slide_cy,
            img_cx=img_w, img_cy=img_h,
        )
        bg_pr.append(blip_fill)

        # Add empty effectLst (required by schema)
        bg_pr.append(_mk("a:effectLst"))

        bg.append(bg_pr)

    # ------------------------------------------------------------------
    # Public API: Remove picture fill
    # ------------------------------------------------------------------

    def remove_picture_fill(
        self,
        slide_path: str,
        shape_path: str,
    ) -> None:
        """Remove any picture fill from a shape.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.
        shape_path :
            Path like ``/slide[1]/shape[2]``.
        """
        sp_elem = self._resolve_shape_element(shape_path)

        # Check both p:spPr and p:blipFill (for p:pic elements)
        sp_pr = sp_elem.find(qn("p:spPr"))
        if sp_pr is not None:
            blip_fill = sp_pr.find(qn("a:blipFill"))
            if blip_fill is not None:
                sp_pr.remove(blip_fill)

        # For p:pic elements, blipFill may be a direct child
        blip_fill = sp_elem.find(qn("p:blipFill"))
        if blip_fill is not None:
            sp_elem.remove(blip_fill)

    # ------------------------------------------------------------------
    # Public API: List picture fills
    # ------------------------------------------------------------------

    def list_picture_fills(self, slide_path: str) -> list[dict]:
        """List all shapes with picture fills on a slide.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.

        Returns
        -------
        list[dict]
            Each dict contains ``shape_index``, ``shape_name``,
            ``shape_id``, ``fill_type``, ``has_blip``, ``r_embed``,
            and ``tile_mode`` (``"stretch"``, ``"contain"``,
            ``"cover"``, ``"tile"``, or *None*).
        """
        slide = self._resolve_slide(slide_path)
        sld = slide._element
        results: list[dict] = []

        c_sld = sld.find(qn("p:cSld"))
        if c_sld is None:
            return results

        sp_tree = c_sld.find(qn("p:spTree"))
        if sp_tree is None:
            return results

        # Check slide background first
        bg = sld.find(qn("p:bg"))
        if bg is not None:
            bg_pr = bg.find(qn("p:bgPr"))
            if bg_pr is not None:
                blip = bg_pr.find(qn("a:blipFill"))
                if blip is not None:
                    info = self._parse_blip_fill(blip)
                    info["shape_index"] = 0
                    info["shape_name"] = "Slide Background"
                    info["shape_id"] = "bg"
                    info["location"] = "background"
                    results.append(info)

        # Iterate all shapes
        for idx, sp_or_pic in enumerate(
            sp_tree.findall(qn("p:sp")) +
            sp_tree.findall(qn("p:pic")) +
            sp_tree.findall(qn("p:cxnSp")) +
            sp_tree.findall(qn("p:grpSp")),
            start=1,
        ):
            info = self._extract_picture_fill_info(sp_or_pic, idx)
            if info is not None:
                results.append(info)

        return results

    def _extract_picture_fill_info(
        self, sp_elem: etree._Element, index: int
    ) -> dict | None:
        """Extract picture fill info from a shape element."""
        # Check p:spPr > a:blipFill
        sp_pr = sp_elem.find(qn("p:spPr"))
        if sp_pr is not None:
            blip_fill = sp_pr.find(qn("a:blipFill"))
            if blip_fill is not None:
                info = self._parse_blip_fill(blip_fill)
                info["shape_index"] = index
                info["location"] = "spPr"
                self._add_shape_identity(sp_elem, info)
                return info

        # Check p:blipFill (for p:pic)
        blip_fill = sp_elem.find(qn("p:blipFill"))
        if blip_fill is not None:
            info = self._parse_blip_fill(blip_fill)
            info["shape_index"] = index
            info["location"] = "pic"
            self._add_shape_identity(sp_elem, info)
            return info

        # Check p:grpSpPr > a:blipFill (for group shapes)
        grp_pr = sp_elem.find(qn("p:grpSpPr"))
        if grp_pr is not None:
            blip_fill = grp_pr.find(qn("a:blipFill"))
            if blip_fill is not None:
                info = self._parse_blip_fill(blip_fill)
                info["shape_index"] = index
                info["location"] = "grpSpPr"
                self._add_shape_identity(sp_elem, info)
                return info

        return None

    def _parse_blip_fill(self, blip_fill: etree._Element) -> dict:
        """Parse an ``a:blipFill`` element into a dict."""
        info: dict[str, Any] = {
            "fill_type": "blipFill",
            "has_blip": False,
            "r_embed": None,
            "tile_mode": None,
        }

        blip = blip_fill.find(qn("a:blip"))
        if blip is not None:
            info["has_blip"] = True
            info["r_embed"] = blip.get(qn("r:embed"))
            info["link"] = blip.get(qn("r:link"))

            # Check for color transforms on the blip
            transforms = []
            for child in blip:
                tag = etree.QName(child.tag).localname if isinstance(child.tag, str) else ""
                transforms.append(tag)
            info["color_transforms"] = transforms

        # Determine tile mode
        if blip_fill.find(qn("a:stretch")) is not None:
            stretch = blip_fill.find(qn("a:stretch"))
            src_rect = stretch.find(qn("a:srcRect"))
            if src_rect is not None:
                info["tile_mode"] = "crop"
            else:
                info["tile_mode"] = "stretch"

        if blip_fill.find(qn("a:tile")) is not None:
            info["tile_mode"] = "tile"
            tile = blip_fill.find(qn("a:tile"))
            info["tile_sx"] = tile.get("sx")
            info["tile_sy"] = tile.get("sy")

        return info

    @staticmethod
    def _add_shape_identity(
        sp_elem: etree._Element, info: dict
    ) -> None:
        """Extract shape ID and name from a shape element."""
        nv_pr = sp_elem.find(qn("p:nvSpPr"))
        if nv_pr is None:
            nv_pr = sp_elem.find(qn("p:nvGrpSpPr"))
        if nv_pr is None:
            nv_pr = sp_elem.find(qn("p:nvPicPr"))
        if nv_pr is None:
            nv_pr = sp_elem.find(qn("p:nvCxnSpPr"))

        if nv_pr is not None:
            c_nv_pr = nv_pr.find(qn("p:cNvPr"))
            if c_nv_pr is not None:
                info["shape_id"] = c_nv_pr.get("id", "?")
                info["shape_name"] = c_nv_pr.get("name", "?")
            else:
                info["shape_id"] = "?"
                info["shape_name"] = "?"
        else:
            info["shape_id"] = "?"
            info["shape_name"] = "?"
