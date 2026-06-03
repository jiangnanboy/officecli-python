"""Word document image operations.

Provides :class:`WordImageHelper` for adding, removing, replacing, resizing,
and listing images in a Word (.docx) document.  Supports PNG, JPEG, GIF, and
SVG (via optional cairosvg conversion) image formats.
"""

from __future__ import annotations

import os
import re
from io import BytesIO
from typing import TYPE_CHECKING

from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml
from docx.shared import Inches, Pt, Cm, Emu
from lxml import etree

from ...core.exceptions import CliException, NotFoundException, InvalidValueException
from ...core.units import parse_dimension

if TYPE_CHECKING:
    from docx.document import Document

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------

_WNS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_WPNS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
_RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
_PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture"

_SUPPORTED_IMAGE_EXTENSIONS = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff", ".svg"}


class WordImageHelper:
    """Handles image operations in Word documents.

    Parameters
    ----------
    doc :
        The python-docx ``Document`` object to operate on.
    file_path :
        Path of the .docx file on disk (used for resolving relative image
        paths and for error messages).
    """

    def __init__(self, doc: Document, file_path: str) -> None:
        self._doc = doc
        self._file_path = file_path

    # ------------------------------------------------------------------
    # Internal helpers
    # ------------------------------------------------------------------

    @staticmethod
    def _parse_dimension_to_emu(value: int | str | None) -> int | None:
        """Convert a dimension value to EMU.

        Accepts an ``int`` (already EMU), a string like ``"5cm"``, ``"3in"``,
        ``"200px"``, or ``None`` (meaning *auto*).
        """
        if value is None:
            return None
        if isinstance(value, int):
            return value
        try:
            return parse_dimension(str(value))
        except (ValueError, TypeError) as exc:
            raise InvalidValueException(
                value, reason=f"cannot parse dimension: {exc}"
            ) from exc

    @staticmethod
    def _resolve_image_path(image_path: str, doc_path: str) -> str:
        """Resolve *image_path* relative to *doc_path* if needed."""
        if os.path.isabs(image_path):
            return image_path
        doc_dir = os.path.dirname(os.path.abspath(doc_path))
        return os.path.join(doc_dir, image_path)

    @staticmethod
    def _image_extension(image_path: str) -> str:
        """Return lower-cased file extension (including the dot)."""
        _, ext = os.path.splitext(image_path)
        return ext.lower()

    @staticmethod
    def _convert_svg_to_png(svg_path: str) -> tuple[BytesIO, str]:
        """Try to convert an SVG file to PNG bytes using cairosvg.

        Returns a ``(BytesIO, "png")`` tuple.

        Raises :class:`CliException` if cairosvg is not available.
        """
        try:
            import cairosvg  # type: ignore[import-untyped]
        except ImportError as exc:
            raise CliException(
                "SVG support requires the 'cairosvg' package. "
                "Install it with: pip install cairosvg",
                code="missing_dependency",
                suggestion="pip install cairosvg",
            ) from exc
        png_bytes = cairosvg.svg2png(url=svg_path)
        return BytesIO(png_bytes), "png"

    def _get_element_text(self, element) -> str:
        """Extract all ``w:t`` text from an lxml element tree."""
        parts: list[str] = []
        stack = [element]
        while stack:
            el = stack.pop()
            local = el.tag.split("}")[-1] if "}" in el.tag else el.tag
            if local == "t" and el.tag.startswith("{"):
                if el.text:
                    parts.append(el.text)
            elif local in ("instrText", "delText"):
                if el.text:
                    parts.append(el.text)
            for child in reversed(list(el)):
                stack.append(child)
        return "".join(parts).strip()

    def _find_paragraph_by_path(self, paragraph_path: str):
        """Navigate to a paragraph element using the ``/body/p[N]`` path."""
        if not paragraph_path.startswith("/body/p["):
            raise NotFoundException(
                paragraph_path,
                message=f"Invalid paragraph path: {paragraph_path}. Expected /body/p[N].",
            )
        m = re.search(r"p\[(\d+)\]", paragraph_path)
        if not m:
            raise NotFoundException(
                paragraph_path,
                message=f"Cannot parse paragraph index from path: {paragraph_path}",
            )
        idx = int(m.group(1))
        paras = [c for c in self._doc.element.body if c.tag == qn("w:p")]
        if idx < 1 or idx > len(paras):
            raise NotFoundException(
                paragraph_path,
                message=f"Paragraph index {idx} out of range (1-{len(paras)})",
            )
        return paras[idx - 1]

    # ------------------------------------------------------------------
    # Public API
    # ------------------------------------------------------------------

    def add_image(
        self,
        paragraph_index: int | None,
        image_path: str,
        width: int | str | None = None,
        height: int | str | None = None,
        position: str | None = None,
    ) -> str:
        """Add an image to the document.

        Parameters
        ----------
        paragraph_index :
            0-based paragraph index to insert the image into.  If ``None``,
            the image is appended at the end of the document in a new
            paragraph.
        image_path :
            Path to the image file (PNG, JPG, GIF, BMP, TIF, SVG).
        width :
            Desired width in EMU or as a string like ``"5cm"``, ``"3in"``.
            If ``None`` the image keeps its natural width.
        height :
            Desired height in EMU or as a string like ``"3cm"``.
        position :
            ``"inline"`` (default) or ``"block"`` for text-wrapping behaviour.

        Returns
        -------
        str
            Path of the paragraph containing the new image, e.g.
            ``"/body/p[3]"``.
        """
        # --- Resolve & validate image path ---
        resolved = self._resolve_image_path(image_path, self._file_path)
        if not os.path.isfile(resolved):
            raise NotFoundException(
                resolved, message=f"Image file not found: {resolved}"
            )

        ext = self._image_extension(resolved)
        if ext not in _SUPPORTED_IMAGE_EXTENSIONS:
            raise CliException(
                f"Unsupported image format: {ext}",
                code="unsupported_type",
                suggestion="Use PNG, JPG, GIF, BMP, TIF, or SVG images.",
            )

        # --- Handle SVG conversion ---
        stream_or_path = resolved
        if ext == ".svg":
            stream_or_path, _ = self._convert_svg_to_png(resolved)

        # --- Parse dimensions ---
        emu_width = self._parse_dimension_to_emu(width)
        emu_height = self._parse_dimension_to_emu(height)

        # --- Determine target paragraph ---
        if paragraph_index is not None:
            if paragraph_index < 0:
                raise InvalidValueException(
                    paragraph_index, reason="paragraph_index must be >= 0"
                )
            paras = [c for c in self._doc.element.body if c.tag == qn("w:p")]
            if paragraph_index >= len(paras):
                raise NotFoundException(
                    f"/body/p[{paragraph_index + 1}]",
                    message=(
                        f"Paragraph index {paragraph_index} out of range "
                        f"(0-{len(paras) - 1})"
                    ),
                )
            para = paras[paragraph_index]
            para_idx = paragraph_index + 1
        else:
            para = self._doc.add_paragraph()
            para_idx = sum(
                1 for c in self._doc.element.body if c.tag == qn("w:p")
            )

        # --- Add picture ---
        kwargs: dict = {}
        if emu_width is not None:
            kwargs["width"] = Emu(emu_width)
        if emu_height is not None:
            kwargs["height"] = Emu(emu_height)

        run = para.add_run()
        run.add_picture(stream_or_path, **kwargs)

        # --- Block positioning (simple text wrapping) ---
        if position == "block":
            self._set_block_positioning(run)

        return f"/body/p[{para_idx}]"

    @staticmethod
    def _set_block_positioning(run) -> None:
        """Apply simple 'in front of text' positioning to a run's drawing."""
        drawings = run._element.findall(qn("w:drawing"))
        for drawing in drawings:
            inline_elements = drawing.findall(qn("wp:inline"))
            anchor_elements = drawing.findall(qn("wp:anchor"))
            if inline_elements:
                inline_el = inline_elements[0]
                # Convert inline to anchor for block positioning
                anchor = etree.SubElement(
                    drawing, qn("wp:anchor"),
                )
                # Copy key attributes from inline
                for attr in ("distT", "distB", "distL", "distR"):
                    val = inline_el.get(attr)
                    if val is not None:
                        anchor.set(attr, val)

                # simplePos
                simple_pos = etree.SubElement(anchor, qn("wp:simplePos"))
                simple_pos.set("x", "0")
                simple_pos.set("y", "0")

                # positionH / positionV
                pos_h = etree.SubElement(anchor, qn("wp:positionH"))
                pos_h.set("relativeFrom", "column")
                align = etree.SubElement(pos_h, qn("wp:align"))
                align.text = "center"

                pos_v = etree.SubElement(anchor, qn("wp:positionV"))
                pos_v.set("relativeFrom", "paragraph")
                top = etree.SubElement(pos_v, qn("wp:posOffset"))
                top.text = "0"

                # effectExtent
                effect_extent = inline_el.find(qn("wp:effectExtent"))
                if effect_extent is not None:
                    anchor.append(copy := etree.Element(qn("wp:effectExtent")))
                    for a in effect_extent.attrib:
                        copy.set(a, effect_extent.get(a))

                # wrapNone
                etree.SubElement(anchor, qn("wp:wrapNone"))

                # docPr
                doc_pr = inline_el.find(qn("wp:docPr"))
                if doc_pr is not None:
                    anchor.append(doc_pr)

                # graphic
                graphic = inline_el.find(qn("a:graphic"))
                if graphic is not None:
                    anchor.append(graphic)

                # Remove the inline element
                drawing.remove(inline_el)

    def remove_image(self, path: str) -> None:
        """Remove the image found in the paragraph at *path*.

        Parameters
        ----------
        path :
            A paragraph path like ``/body/p[3]`` that contains the image
            run.  The entire paragraph is removed.
        """
        para = self._find_paragraph_by_path(path)
        parent = para.getparent()
        if parent is not None:
            parent.remove(para)
        else:
            raise CliException(
                f"Cannot remove paragraph at {path}: no parent element",
                code="invalid_path",
            )

    def get_image(self, path: str) -> dict:
        """Get information about the image in the paragraph at *path*.

        Returns
        -------
        dict
            Dictionary with keys ``path``, ``width``, ``height``, ``name``,
            ``description``, and ``image_type`` (or ``None`` if no image).
        """
        para = self._find_paragraph_by_path(path)
        info: dict = {
            "path": path,
            "width": None,
            "height": None,
            "name": None,
            "description": None,
            "image_type": None,
        }

        # Look for drawings
        drawings = para.findall(".//" + qn("w:drawing"))
        if not drawings:
            raise NotFoundException(
                path, message=f"No image found in paragraph at {path}"
            )

        drawing = drawings[0]
        doc_pr = drawing.find(".//" + qn("wp:docPr"))
        if doc_pr is not None:
            info["name"] = doc_pr.get("name")
            info["description"] = doc_pr.get("descr")

        # Size from extent element
        extent = drawing.find(".//" + qn("wp:extent"))
        if extent is not None:
            cx = extent.get("cx")
            cy = extent.get("cy")
            if cx:
                info["width"] = int(cx)
            if cy:
                info["height"] = int(cy)

        # Determine image type from relationship
        blip = drawing.find(".//" + qn("a:blip"))
        if blip is not None:
            embed = blip.get(qn("r:embed"))
            if embed:
                try:
                    rel = self._doc.part.rels[embed]
                    info["image_type"] = (
                        os.path.splitext(rel.target_ref)[1].lstrip(".").lower()
                    )
                except (KeyError, AttributeError):
                    pass

        return info

    def replace_image(self, path: str, new_image_path: str) -> None:
        """Replace the image at *path* with a new image.

        The existing image run is replaced in-place so that document
        layout is preserved.
        """
        para = self._find_paragraph_by_path(path)

        # Find the first run containing a drawing
        image_run = None
        for run_el in para.findall(qn("w:r")):
            if run_el.find(qn("w:drawing")) is not None:
                image_run = run_el
                break

        if image_run is None:
            raise NotFoundException(
                path, message=f"No image found in paragraph at {path}"
            )

        # Remove the old run
        para.remove(image_run)

        # Insert new image
        resolved = self._resolve_image_path(new_image_path, self._file_path)
        if not os.path.isfile(resolved):
            raise NotFoundException(
                resolved, message=f"Image file not found: {resolved}"
            )

        ext = self._image_extension(resolved)
        stream_or_path = resolved
        if ext == ".svg":
            stream_or_path, _ = self._convert_svg_to_png(resolved)

        new_run = para.add_run()
        new_run.add_picture(stream_or_path)

    def resize_image(
        self,
        path: str,
        width: int | str | None = None,
        height: int | str | None = None,
    ) -> None:
        """Resize the image at *path*.

        Provide at least one of *width* or *height*.  If only one is given
        the other is scaled proportionally.
        """
        if width is None and height is None:
            raise CliException(
                "At least one of width or height must be provided",
                code="missing_property",
            )

        para = self._find_paragraph_by_path(path)
        drawing = para.find(".//" + qn("w:drawing"))
        if drawing is None:
            raise NotFoundException(
                path, message=f"No image found in paragraph at {path}"
            )

        emu_w = self._parse_dimension_to_emu(width)
        emu_h = self._parse_dimension_to_emu(height)

        # Find existing extent
        extent = drawing.find(".//" + qn("wp:extent"))
        if extent is None:
            raise CliException(
                f"Image at {path} has no size information",
                code="not_found",
            )

        current_cx = int(extent.get("cx", 0))
        current_cy = int(extent.get("cy", 0))

        if current_cx == 0 or current_cy == 0:
            raise CliException(
                f"Image at {path} has zero size",
                code="invalid_value",
            )

        # Calculate proportional dimensions if only one is specified
        aspect = current_cy / current_cx
        if emu_w is not None and emu_h is None:
            emu_h = int(round(emu_w * aspect))
        elif emu_h is not None and emu_w is None:
            emu_w = int(round(emu_h / aspect))

        if emu_w is not None:
            extent.set("cx", str(emu_w))
        if emu_h is not None:
            extent.set("cy", str(emu_h))

    def extract_image(self, index: int) -> tuple[bytes, str, str]:
        """Extract the raw image bytes for the *index*-th image (1-based).

        Returns a ``(image_bytes, image_type, para_path)`` tuple.

        Raises :class:`NotFoundException` when the index is out of range.
        """
        images = self.list_images()
        if index < 1 or index > len(images):
            raise NotFoundException(
                f"/picture[{index}]",
                message=f"Image index {index} out of range (1-{len(images)})",
            )

        img_info = images[index - 1]
        para_path = img_info["path"]

        # Resolve paragraph and find the blip relationship
        para = self._find_paragraph_by_path(para_path)
        drawings = para.findall(".//" + qn("w:drawing"))
        if not drawings:
            raise NotFoundException(
                para_path, message=f"No drawing found in {para_path}"
            )

        drawing = drawings[0]
        blip = drawing.find(".//" + qn("a:blip"))
        if blip is None:
            raise NotFoundException(
                para_path, message=f"No image reference (blip) in {para_path}"
            )

        embed = blip.get(qn("r:embed"))
        if not embed:
            raise NotFoundException(
                para_path, message=f"No embedded relationship in {para_path}"
            )

        try:
            rel = self._doc.part.rels[embed]
            image_part = rel.target_part
            image_bytes = image_part.blob
            image_type = img_info.get("image_type") or "png"
        except (KeyError, AttributeError) as exc:
            raise NotFoundException(
                para_path,
                message=f"Cannot read image data: {exc}",
            ) from exc

        return image_bytes, image_type, para_path

    def list_images(self) -> list[dict]:
        """List all images in the document.

        Returns
        -------
        list[dict]
            Each dict contains ``path``, ``width``, ``height``, ``name``,
            ``description``, and ``image_type``.
        """
        images: list[dict] = []
        para_idx = 0

        for element in self._doc.element.body:
            if element.tag != qn("w:p"):
                continue
            para_idx += 1
            path = f"/body/p[{para_idx}]"

            drawings = element.findall(".//" + qn("w:drawing"))
            if not drawings:
                continue

            for drawing in drawings:
                info: dict = {"path": path}

                doc_pr = drawing.find(".//" + qn("wp:docPr"))
                if doc_pr is not None:
                    info["name"] = doc_pr.get("name")
                    info["description"] = doc_pr.get("descr")

                extent = drawing.find(".//" + qn("wp:extent"))
                if extent is not None:
                    cx = extent.get("cx")
                    cy = extent.get("cy")
                    info["width"] = int(cx) if cx else None
                    info["height"] = int(cy) if cy else None
                else:
                    info["width"] = None
                    info["height"] = None

                blip = drawing.find(".//" + qn("a:blip"))
                if blip is not None:
                    embed = blip.get(qn("r:embed"))
                    if embed:
                        try:
                            rel = self._doc.part.rels[embed]
                            info["image_type"] = (
                                os.path.splitext(rel.target_ref)[1]
                                .lstrip(".")
                                .lower()
                            )
                        except (KeyError, AttributeError):
                            info["image_type"] = None
                    else:
                        info["image_type"] = None
                else:
                    info["image_type"] = None

                images.append(info)

        return images
