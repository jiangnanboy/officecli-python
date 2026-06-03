"""
PPTX Extension Helpers for OfficeCLI.

Provides specialized helpers for PowerPoint operations beyond basic CRUD:
    - AnimationHelper:    Slide animations (entrance, emphasis, exit, motion paths)
    - TransitionHelper:   Slide transitions (fade, push, wipe, morph, etc.)
    - EffectsHelper:      Shape visual effects (shadow, reflection, glow, 3D)
    - ThemeHelper:        Presentation themes, colours, fonts, layouts
    - ConnectorHelper:    Connectors between shapes (straight, elbow, curved)
    - PptxHyperlinkHelper: Hyperlinks, slide links, and section links (a:hlinkClick, a:action)
    - PptxOleHelper:     OLE object embedding (p:oleObj in p:graphicFrame)
    - NotesRtlHelper:     Speaker notes with RTL and language support (p:notesSlide)
    - CommentsRtlHelper:  Slide comments with replies and resolution (p:cm, p:cmLst)
    - SlideHeaderFooterHelper: Slide headers, footers, dates, slide numbers (p:ph placeholders)
    - MediaHelper:        Video, audio, and 3D model embedding
    - EquationHelper:     Math equations (LaTeX → OMML conversion)
    - ZoomHelper:         Slide/section/summary zoom navigation (PowerPoint 2019+)
    - PlaceholderHelper:  Placeholder shapes (title, body, subtitle, etc.)
    - PictureFillHelper:  Picture fills on shapes and slide backgrounds
    - ShapeFillHelper:    Extended shape fills (solid, gradient, pattern, texture, line)
    - PictureEffectsHelper: Picture adjustments (brightness, contrast, blur, etc.)

Each helper is designed to be instantiated with a ``python-pptx``
``Presentation`` object and operates directly on the underlying OOXML
via *lxml* elements, using proper namespaces (``p:``, ``a:``, ``r:``).
"""

from .animations import AnimationHelper
from .comments_rtl import CommentsRtlHelper
from .connectors import ConnectorHelper
from .effects import EffectsHelper
from .equations import EquationHelper
from .hyperlinks import PptxHyperlinkHelper
from .media import MediaHelper
from .notes_rtl import NotesRtlHelper
from .ole import PptxOleHelper
from .picture_effects import PictureEffectsHelper
from .picture_fill import PictureFillHelper
from .placeholders import PlaceholderHelper
from .shape_fill import ShapeFillHelper
from .slide_header_footer import SlideHeaderFooterHelper
from .themes import ThemeHelper
from .transitions import TransitionHelper
from .zoom import ZoomHelper

__all__ = [
    "AnimationHelper",
    "CommentsRtlHelper",
    "ConnectorHelper",
    "EffectsHelper",
    "EquationHelper",
    "MediaHelper",
    "NotesRtlHelper",
    "PictureEffectsHelper",
    "PictureFillHelper",
    "PlaceholderHelper",
    "PptxHyperlinkHelper",
    "PptxOleHelper",
    "ShapeFillHelper",
    "SlideHeaderFooterHelper",
    "ThemeHelper",
    "TransitionHelper",
    "ZoomHelper",
]
