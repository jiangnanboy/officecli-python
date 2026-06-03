"""Word document extension helpers.

Re-exports all helper classes for image, hyperlink, bookmark, comment,
footnote/endnote, header/footer, style, section, field, watermark,
TOC, equation, form field, SDT, i18n operations.

Usage::

    from officecli.handlers.word_extensions import (
        WordImageHelper,
        WordHyperlinkHelper,
        WordBookmarkHelper,
        WordCommentHelper,
        WordFootnoteHelper,
        WordHeaderFooterHelper,
        WordStyleHelper,
        WordSectionHelper,
        WordFieldHelper,
        WordWatermarkHelper,
        WordTocHelper,
        WordEquationHelper,
        WordFormFieldHelper,
        WordSdtHelper,
    )
"""

from .images import WordImageHelper
from .hyperlinks import WordHyperlinkHelper
from .bookmarks import WordBookmarkHelper
from .comments import WordCommentHelper
from .footnotes import WordFootnoteHelper
from .headers_footers import WordHeaderFooterHelper
from .styles import WordStyleHelper
from .sections import WordSectionHelper
from .fields import WordFieldHelper
from .watermark import WordWatermarkHelper
from .toc import WordTocHelper
from .equations import WordEquationHelper
from .form_fields import WordFormFieldHelper
from .sdt import WordSdtHelper
from .i18n import WordI18nHelper, Bcp47Tag

__all__ = [
    "WordImageHelper",
    "WordHyperlinkHelper",
    "WordBookmarkHelper",
    "WordCommentHelper",
    "WordFootnoteHelper",
    "WordHeaderFooterHelper",
    "WordStyleHelper",
    "WordSectionHelper",
    "WordFieldHelper",
    "WordWatermarkHelper",
    "WordTocHelper",
    "WordEquationHelper",
    "WordFormFieldHelper",
    "WordSdtHelper",
    "WordI18nHelper",
    "Bcp47Tag",
]
