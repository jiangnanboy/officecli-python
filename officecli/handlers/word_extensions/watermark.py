"""
Word watermark extension.

Adds text or image watermarks to Word documents by injecting VML shape
elements into the default header's XML.  Supports opacity, rotation, colour,
font, and sizing.
"""

from __future__ import annotations

import os
import re
import uuid
from typing import TYPE_CHECKING, Any

from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml
from lxml import etree

from ...core.exceptions import (
    CliException,
    FileNotFoundException,
    InvalidValueException,
)

if TYPE_CHECKING:
    from docx.document import Document

# OOXML namespace constants used in watermark VML shapes
_V_NS = "urn:schemas-microsoft-com:vml"
_MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
_W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_WP_NS = ("http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing")
_R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
_PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture"


class WordWatermarkHelper:
    """Manage Word document watermarks.

    Watermarks are implemented as VML/DrawingML shapes placed in the
    default header's first paragraph.

    Parameters
    ----------
    doc :
        The python-docx ``Document`` object to operate on.
    file_path :
        Path of the .docx file on disk.
    """

    def __init__(self, doc: Document, file_path: str) -> None:
        self._doc = doc
        self._file_path = file_path

    def _get_default_header(self) -> Any:
        """Get the default header of the first section."""
        section = self._doc.sections[0]
        return section.header

    # ------------------------------------------------------------------
    # Public API
    # ------------------------------------------------------------------

    def add_text_watermark(
        self,
        text: str,
        font: str = "Arial",
        size: int = 48,
        color: str = "D0D0D0",
        opacity: float = 0.5,
        rotation: int = -45,
        semitransparent: bool = True,
    ) -> None:
        """Add a text watermark to all pages.

        Parameters
        ----------
        text :
            The watermark text.
        font :
            Font family name (default ``"Arial"``).
        size :
            Font size in points (default ``48``).
        color :
            Fill colour as hex (default ``"D0D0D0"``).
        opacity :
            Opacity from 0.0 (transparent) to 1.0 (opaque).
        rotation :
            Rotation in degrees (negative = counter-clockwise, default ``-45``).
        semitransparent :
            Whether the watermark is semi-transparent.
        """
        if not text:
            raise InvalidValueException(text, reason="watermark text cannot be empty")

        opacity = max(0.0, min(1.0, opacity))
        color = color.lstrip("#")
        if not re.fullmatch(r"[0-9a-fA-F]{6}", color):
            raise InvalidValueException(color, reason="must be 6-digit hex color")

        page_w = self._doc.sections[0].page_width   # in EMU
        page_h = self._doc.sections[0].page_height   # in EMU
        # Convert EMU to points (1 pt = 12700 EMU)
        cx_pt = int(page_w * 0.6 / 12700)
        cy_pt = int(page_h * 0.3 / 12700)

        alpha_pct = int(opacity * 100)
        fill_opacity = f"{alpha_pct}%" if semitransparent else "100%"

        shape_id = str(uuid.uuid4().int)[:8]

        watermark_xml = (
            f'<w:p {nsdecls("w")}>'
            f'<w:r>'
            f'<w:rPr/>'
            f'<mc:AlternateContent '
            f'xmlns:mc="{_MC_NS}" '
            f'xmlns:o="urn:schemas-microsoft-com:office:office" '
            f'xmlns:v="{_V_NS}" '
            f'xmlns:w10="urn:schemas-microsoft-com:office:word" '
            f'xmlns:w="{_W_NS}">'
            f'<mc:Choice Requires="v">'
            f'<w:pict>'
            f'<v:shapetype id="_x0000_t136" coordsize="21600,21600" '
            f'o:spt="136" adj="10800" path="m@7,l@8,m,21600l@8,21600e">'
            f'<v:formulas>'
            f'<v:f eqn="sum #0 0 10800"/>'
            f'<v:f eqn="prod #0 2 1"/>'
            f'<v:f eqn="sum 21600 0 @1"/>'
            f'<v:f eqn="sum 0 0 @2"/>'
            f'<v:f eqn="prod #0 2 1"/>'
            f'<v:f eqn="sum 21600 0 @5"/>'
            f'<v:f eqn="if @0 @3 0"/>'
            f'<v:f eqn="if @0 21600 @1"/>'
            f'<v:f eqn="if @0 0 @5"/>'
            f'<v:f eqn="if @0 @6 21600"/>'
            f'<v:f eqn="sum @6 0 @3"/>'
            f'<v:f eqn="sum 0 0 @7"/>'
            f'</v:formulas>'
            f'<v:path textpathok="t" o:connecttype="rect"/>'
            f'<v:textpath on="t" fitshape="t"/>'
            f'<v:handles>'
            f'<v:h position="#0,bottomRight" xrange="6629,14971"/>'
            f'</v:handles>'
            f'<o:lock v:ext="edit" text="t" shapetype="t"/>'
            f'</v:shapetype>'
            f'<v:shape id="PowerPlusWaterMarkObject{shape_id}" '
            f'o:spid="_x0000_s2049" type="#_x0000_t136" '
            f'style="position:absolute;margin-left:0;margin-top:0;'
            f'width:{cx_pt}pt;height:{cy_pt}pt;z-index:-251657216;'
            f'mso-position-horizontal:center;'
            f'mso-position-vertical:center;" '
            f'o:allowincell="f">'
            f'<v:fill color2="{color}" opacity="{fill_opacity}" '
            f'rotatetext="t"/>'
            f'<v:textpath style="font-family:&quot;{font}&quot;;'
            f'font-size:{size}pt;v-text-kern:t" '
            f'string="{text}"/>'
            f'</v:shape>'
            f'</w:pict>'
            f'</mc:Choice>'
            f'<mc:Fallback>'
            f'<w:r><w:t/></w:r>'
            f'</mc:Fallback>'
            f'</mc:AlternateContent>'
            f'</w:r>'
            f'</w:p>'
        )

        header = self._get_default_header()
        header_el = header._element

        self._remove_existing_watermarks(header_el)

        wm_para = parse_xml(watermark_xml)
        header_el.append(wm_para)

    def add_image_watermark(
        self,
        image_path: str,
        width: int | None = None,
        height: int | None = None,
        opacity: float = 0.5,
    ) -> None:
        """Add an image watermark to all pages.

        Parameters
        ----------
        image_path :
            Path to the image file (PNG, JPEG, etc.).
        width :
            Width in EMU. If *None*, uses 60% of page width.
        height :
            Height in EMU. If *None*, uses 40% of page height.
        opacity :
            Opacity from 0.0 to 1.0.
        """
        if not os.path.isfile(image_path):
            raise FileNotFoundException(image_path)

        image_part, rId = self._doc.part.get_or_add_image_part(image_path)

        if width is None or height is None:
            page_w = self._doc.sections[0].page_width
            page_h = self._doc.sections[0].page_height
            if width is None:
                width = int(page_w * 0.6)
            if height is None:
                height = int(page_h * 0.4)

        opacity = max(0.0, min(1.0, opacity))
        alpha_pct = int(opacity * 100)

        shape_id = str(uuid.uuid4().int)[:8]

        watermark_xml = (
            f'<w:p {nsdecls("w")}>'
            f'<w:r>'
            f'<mc:AlternateContent '
            f'xmlns:mc="{_MC_NS}" '
            f'xmlns:o="urn:schemas-microsoft-com:office:office" '
            f'xmlns:v="{_V_NS}" '
            f'xmlns:r="{_R_NS}" '
            f'xmlns:wp="{_WP_NS}" '
            f'xmlns:a="{_A_NS}" '
            f'xmlns:pic="{_PIC_NS}">'
            f'<mc:Choice Requires="wps">'
            f'<w:drawing>'
            f'<wp:anchor behindDoc="true" distT="0" distB="0" '
            f'distL="0" distR="0" simplePos="false" relativeHeight="-251657216" '
            f'locked="false" layoutInCell="true" allowOverlap="true">'
            f'<wp:simplePos x="0" y="0"/>'
            f'<wp:positionH relativeFrom="page">'
            f'<wp:align>center</wp:align>'
            f'</wp:positionH>'
            f'<wp:positionV relativeFrom="page">'
            f'<wp:align>center</wp:align>'
            f'</wp:positionV>'
            f'<wp:extent cx="{width}" cy="{height}"/>'
            f'<wp:effectExtent l="0" t="0" r="0" b="0"/>'
            f'<wp:wrapNone/>'
            f'<wp:docPr id="{shape_id}" name="Picture Watermark"/>'
            f'<a:graphic>'
            f'<a:graphicData uri="{_PIC_NS}">'
            f'<pic:pic>'
            f'<pic:nvPicPr>'
            f'<pic:cNvPr id="{shape_id}" name="watermark.png"/>'
            f'<pic:cNvPicPr/>'
            f'</pic:nvPicPr>'
            f'<pic:blipFill>'
            f'<a:blip r:embed="{rId}">'
            f'<a:alphaLst><a:alpha val="{alpha_pct}000"/></a:alphaLst>'
            f'</a:blip>'
            f'<a:stretch><a:fillRect/></a:stretch>'
            f'</pic:blipFill>'
            f'<pic:spPr>'
            f'<a:xfrm>'
            f'<a:off x="0" y="0"/>'
            f'<a:ext cx="{width}" cy="{height}"/>'
            f'</a:xfrm>'
            f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
            f'</pic:spPr>'
            f'</pic:pic>'
            f'</a:graphicData>'
            f'</a:graphic>'
            f'</wp:anchor>'
            f'</w:drawing>'
            f'</mc:Choice>'
            f'<mc:Fallback>'
            f'<w:r><w:t/></w:r>'
            f'</mc:Fallback>'
            f'</mc:AlternateContent>'
            f'</w:r>'
            f'</w:p>'
        )

        header = self._get_default_header()
        header_el = header._element

        self._remove_existing_watermarks(header_el)

        wm_para = parse_xml(watermark_xml)
        header_el.append(wm_para)

    def remove_watermark(self) -> None:
        """Remove all watermarks from the document."""
        for section in self._doc.sections:
            header = section.header
            header_el = header._element
            self._remove_existing_watermarks(header_el)
            for header_type in ("first", "even"):
                try:
                    hdr = getattr(section, f"{header_type}_page_header")
                    if hdr:
                        self._remove_existing_watermarks(hdr._element)
                except AttributeError:
                    pass

    def list_watermarks(self) -> list[dict]:
        """List all watermarks in the document.

        Returns a list of dicts with *type*, *text*, *section*, *header_type*.
        """
        result: list[dict] = []
        for si, section in enumerate(self._doc.sections, 1):
            header_configs = [(section.header, "default")]
            for header, htype in header_configs:
                header_el = header._element
                for para in header_el.findall(qn("w:p")):
                    wm = self._detect_watermark(para)
                    if wm:
                        wm["section"] = si
                        wm["header_type"] = htype
                        result.append(wm)
        return result

    # ------------------------------------------------------------------
    # Internal helpers
    # ------------------------------------------------------------------

    def _remove_existing_watermarks(self, header_el: etree._Element) -> None:
        """Remove watermark shapes from a header element."""
        to_remove: list[etree._Element] = []
        for para in header_el.findall(qn("w:p")):
            if self._detect_watermark(para) is not None:
                to_remove.append(para)
        for para in to_remove:
            header_el.remove(para)

    @staticmethod
    def _detect_watermark(para: etree._Element) -> dict | None:
        """Detect if a paragraph contains a watermark."""
        textpaths = para.findall(f".//{{{_V_NS}}}textpath")
        if textpaths:
            for tp in textpaths:
                text = tp.get("string", "")
                if text:
                    return {"type": "text", "text": text}
            return {"type": "text", "text": ""}

        pictures = para.findall(f".//{{{_PIC_NS}}}pic")
        if pictures:
            return {"type": "image", "text": ""}

        return None
