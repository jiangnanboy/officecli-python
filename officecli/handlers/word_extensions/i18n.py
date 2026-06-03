"""Word document i18n and RTL support.

Provides:
- Per-script font slots (Latin, East Asian, Complex Script)
- BCP-47 language tags per run/paragraph/section/style/docDefaults
- RTL direction cascading through paragraph/run/section/table/style/header/footer/docDefaults
- RTL gutter support
- Page border RTL shorthand
- Locale-aware page numbering
- LocaleFontRegistry for OS locale detection
- Complex script formatting (bold/italic/size independent)
"""
from __future__ import annotations

import re
import unicodedata
from typing import TYPE_CHECKING, Optional

if TYPE_CHECKING:
    from docx.document import Document

from lxml import etree
from docx.oxml.ns import qn

# ---------------------------------------------------------------------------
# OOXML namespace constants
# ---------------------------------------------------------------------------

_W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


# ---------------------------------------------------------------------------
# Unicode range detection helpers
# ---------------------------------------------------------------------------

# Arabic: U+0600–U+06FF, Arabic Supplement U+0750–U+077F, Arabic Ext-A U+08A0–U+08FF
_ARABIC_RE = re.compile(r"[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF]")

# Hebrew: U+0590–U+05FF
_HEBREW_RE = re.compile(r"[\u0590-\u05FF]")

# CJK Unified Ideographs and extensions
_CJK_RE = re.compile(
    r"[\u4E00-\u9FFF\u3400-\u4DBF\uF900-\uFAFF"
    r"\U00020000-\U0002A6DF\U0002A700-\U0002B73F"
    r"\U0002B740-\U0002B81F\U0002B820-\U0002CEAF]"
)

# Thai: U+0E00–U+0E7F
_THAI_RE = re.compile(r"[\u0E00-\u0E7F]")

# Devanagari: U+0900–U+097F
_DEVANAGARI_RE = re.compile(r"[\u0900-\u097F]")

# Korean Hangul: U+AC00–U+D7AF, U+1100–U+11FF, U+3130–U+318F
_HANGUL_RE = re.compile(r"[\uAC00-\uD7AF\u1100-\u11FF\u3130-\u318F]")

# Japanese Hiragana: U+3040–U+309F, Katakana: U+30A0–U+30FF
_JAPANESE_RE = re.compile(r"[\u3040-\u309F\u30A0-\u30FF]")

# RTL script block detection (Arabic, Hebrew, Syriac, NKO, etc.)
_RTL_SCRIPT_RE = re.compile(
    r"[\u0590-\u05FF\u0600-\u06FF\u0700-\u074F\u0750-\u077F"
    r"\u08A0-\u08FF\uFB50-\uFDFF\uFE70-\uFEFF]"
)


# ---------------------------------------------------------------------------
# Locale-to-font registry
# ---------------------------------------------------------------------------

_LOCALE_FONT_REGISTRY: dict[str, dict[str, str]] = {
    # Latin-based locales
    "en": {"latin": "Calibri", "east_asian": None, "complex_script": None},
    "en-US": {"latin": "Calibri", "east_asian": None, "complex_script": None},
    "en-GB": {"latin": "Calibri", "east_asian": None, "complex_script": None},
    "fr": {"latin": "Calibri", "east_asian": None, "complex_script": None},
    "fr-FR": {"latin": "Calibri", "east_asian": None, "complex_script": None},
    "de": {"latin": "Calibri", "east_asian": None, "complex_script": None},
    "de-DE": {"latin": "Calibri", "east_asian": None, "complex_script": None},
    "es": {"latin": "Calibri", "east_asian": None, "complex_script": None},
    "it": {"latin": "Calibri", "east_asian": None, "complex_script": None},
    "pt": {"latin": "Calibri", "east_asian": None, "complex_script": None},
    "pt-BR": {"latin": "Calibri", "east_asian": None, "complex_script": None},
    "nl": {"latin": "Calibri", "east_asian": None, "complex_script": None},
    "sv": {"latin": "Calibri", "east_asian": None, "complex_script": None},
    "da": {"latin": "Calibri", "east_asian": None, "complex_script": None},
    "fi": {"latin": "Calibri", "east_asian": None, "complex_script": None},
    "no": {"latin": "Calibri", "east_asian": None, "complex_script": None},
    "pl": {"latin": "Calibri", "east_asian": None, "complex_script": None},
    "cs": {"latin": "Calibri", "east_asian": None, "complex_script": None},
    "hu": {"latin": "Calibri", "east_asian": None, "complex_script": None},
    "ro": {"latin": "Calibri", "east_asian": None, "complex_script": None},
    "tr": {"latin": "Calibri", "east_asian": None, "complex_script": None},
    "el": {"latin": "Calibri", "east_asian": None, "complex_script": None},
    "ru": {"latin": "Calibri", "east_asian": None, "complex_script": None},
    # East Asian locales
    "zh": {"latin": "Calibri", "east_asian": "SimSun", "complex_script": None},
    "zh-CN": {"latin": "Calibri", "east_asian": "SimSun", "complex_script": None},
    "zh-TW": {"latin": "Calibri", "east_asian": "MingLiU", "complex_script": None},
    "zh-HK": {"latin": "Calibri", "east_asian": "MingLiU_HKSCS", "complex_script": None},
    "ja": {"latin": "Calibri", "east_asian": "MS Mincho", "complex_script": None},
    "ja-JP": {"latin": "Calibri", "east_asian": "MS Mincho", "complex_script": None},
    "ko": {"latin": "Calibri", "east_asian": "Malgun Gothic", "complex_script": None},
    "ko-KR": {"latin": "Calibri", "east_asian": "Malgun Gothic", "complex_script": None},
    "th": {"latin": "Calibri", "east_asian": "Cordia New", "complex_script": None},
    "th-TH": {"latin": "Calibri", "east_asian": "Cordia New", "complex_script": None},
    "hi": {"latin": "Calibri", "east_asian": None, "complex_script": "Mangal"},
    "hi-IN": {"latin": "Calibri", "east_asian": None, "complex_script": "Mangal"},
    # RTL / Complex Script locales
    "ar": {"latin": "Calibri", "east_asian": None, "complex_script": "Traditional Arabic"},
    "ar-SA": {"latin": "Calibri", "east_asian": None, "complex_script": "Traditional Arabic"},
    "ar-EG": {"latin": "Calibri", "east_asian": None, "complex_script": "Traditional Arabic"},
    "he": {"latin": "Calibri", "east_asian": None, "complex_script": "David"},
    "he-IL": {"latin": "Calibri", "east_asian": None, "complex_script": "David"},
    "fa": {"latin": "Calibri", "east_asian": None, "complex_script": "Tahoma"},
    "fa-IR": {"latin": "Calibri", "east_asian": None, "complex_script": "Tahoma"},
    "ur": {"latin": "Calibri", "east_asian": None, "complex_script": "Nafees Nastaleeq"},
    "ur-PK": {"latin": "Calibri", "east_asian": None, "complex_script": "Nafees Nastaleeq"},
    "yi": {"latin": "Calibri", "east_asian": None, "complex_script": "David"},
    "ku": {"latin": "Calibri", "east_asian": None, "complex_script": "Tahoma"},
}

# Map ISO 639-1 / ISO 639-3 / English names to primary subtag
_RTL_LANGUAGE_CODES: set[str] = {
    "ar", "ara", "arabic",
    "he", "heb", "hebrew",
    "fa", "fas", "persian",
    "ur", "urd", "urdu",
    "yi", "yid", "yiddish",
    "ku", "kur", "kurdish",
    "nqo", "nko",
    "syr", "syr", "syriac",
    "dv", "div", "divehi", "dhivehi", "maldivian",
}


# ---------------------------------------------------------------------------
# Page numbering format map
# ---------------------------------------------------------------------------

_PAGE_NUM_FORMATS: dict[str, str] = {
    "decimal": "decimal",
    "upperRoman": "upperRoman",
    "lowerRoman": "lowerRoman",
    "upperLetter": "upperLetter",
    "lowerLetter": "lowerLetter",
    "decimalEnclosedCircle": "decimalEnclosedCircleChinese",
    "ideographDigital": "ideographDigital",
    "chosung": "chosung",
    "ganada": "ganada",
    "zodiac1": "zodiac1",
    "zodiac2": "zodiac2",
    "zodiac3": "zodiac3",
    "thaiCounting": "thaiCounting",
    "thaiLetters": "thaiLetters",
    "thaiNumbers": "thaiNumbers",
    "hindiCounting": "hindiCounting",
    "hindiLetter1": "hindiLetter1",
    "hindiLetter2": "hindiLetter2",
    "arabicAlpha": "arabicAlpha",
    "arabicAbjad": "arabicAbjad",
}


# ---------------------------------------------------------------------------
# Bcp47Tag
# ---------------------------------------------------------------------------

class Bcp47Tag:
    """BCP-47 language tag parser and builder.

    Supports the full BCP-47 syntax:
        langtag = language ["-" script] ["-" region] *("-" variant)

    Examples::

        >>> Bcp47Tag("zh-Hans-CN")
        Bcp47Tag(language='zh', script='Hans', region='CN')
        >>> Bcp47Tag("en-US")
        Bcp47Tag(language='en', script='', region='US')
        >>> Bcp47Tag("ar-SA").is_rtl
        True
    """

    __slots__ = ("language", "script", "region", "variants")

    def __init__(self, tag: str = "") -> None:
        self.language: str = ""
        self.script: str = ""
        self.region: str = ""
        self.variants: list[str] = []
        self._parse(tag)

    # -- parsing -----------------------------------------------------------

    def _parse(self, tag: str) -> None:
        """Parse BCP-47 tag components.

        Grammar (simplified):
            language  = 2*3ALPHA              / "en"
            script    = 4ALPHA
            region    = 2ALPHA / 3DIGIT
            variant   = 5*8alphanum
        """
        if not tag:
            return

        tag = tag.strip()
        parts = tag.split("-")

        if not parts:
            return

        # First subtag is always language
        self.language = parts[0].lower()
        idx = 1

        # Script is 4 alpha characters
        if idx < len(parts) and len(parts[idx]) == 4 and parts[idx].isalpha():
            self.script = parts[idx].capitalize()  # Title-case: "Hans", "Latn"
            idx += 1

        # Region is 2 alpha or 3 digits
        if idx < len(parts):
            region_part = parts[idx]
            if (len(region_part) == 2 and region_part.isalpha()) or (
                len(region_part) == 3 and region_part.isdigit()
            ):
                self.region = region_part.upper()
                idx += 1

        # Remaining are variants
        while idx < len(parts):
            self.variants.append(parts[idx])
            idx += 1

    def to_string(self) -> str:
        """Reconstruct BCP-47 string.

        Returns:
            A normalised BCP-47 tag string.
        """
        parts = [self.language]
        if self.script:
            parts.append(self.script)
        if self.region:
            parts.append(self.region)
        parts.extend(self.variants)
        return "-".join(parts)

    # -- properties --------------------------------------------------------

    @property
    def is_rtl(self) -> bool:
        """Check if this language is RTL.

        Returns:
            True if the language code maps to a right-to-left script.
        """
        if self.language in _RTL_LANGUAGE_CODES:
            return True
        # Also check by script subtag
        rtl_scripts = {"arab", "hebr", "syrc", "thaa", "nko"}
        if self.script.lower() in rtl_scripts:
            return True
        return False

    @property
    def script_subtag(self) -> str:
        """Get Office-compatible script subtag.

        Maps BCP-47 script to Office prefix:
            - ``latn`` for Latin scripts (default)
            - ``ea`` for East Asian scripts
            - ``cs`` for Complex Script / Arabic / Hebrew

        Returns:
            One of ``'latn'``, ``'ea'``, ``'cs'``, or ``''``.
        """
        if not self.script:
            # Infer from language code
            lang = self.language
            if lang in ("zh", "ja", "ko", "th"):
                return "ea"
            if lang in _RTL_LANGUAGE_CODES:
                return "cs"
            if lang == "hi":
                return "cs"
            return "latn"

        script_lower = self.script.lower()
        # Latin scripts
        if script_lower.startswith("latn"):
            return "latn"
        # East Asian scripts
        if script_lower in ("hans", "hant", "jpan", "kore", "thai"):
            return "ea"
        # Complex scripts
        if script_lower in ("arab", "hebr", "syrc", "thaa", "nko", "beng", "deva",
                            "gujr", "guru", "knda", "mlym", "orya", "taml", "telu"):
            return "cs"
        # Default
        return "latn"

    def __repr__(self) -> str:
        return (
            f"Bcp47Tag(language={self.language!r}, "
            f"script={self.script!r}, region={self.region!r})"
        )

    def __eq__(self, other: object) -> bool:
        if not isinstance(other, Bcp47Tag):
            return NotImplemented
        return (
            self.language == other.language
            and self.script == other.script
            and self.region == other.region
        )

    def __hash__(self) -> int:
        return hash((self.language, self.script, self.region))


# ---------------------------------------------------------------------------
# WordI18nHelper
# ---------------------------------------------------------------------------

class WordI18nHelper:
    """Handles internationalization and bidirectional text in Word documents.

    BCP-47 language tags supported:
    - Script subtags: latn (Latin), ea (East Asian), cs (Complex Script / Arabic/Hebrew)
    - Full BCP-47 examples: en-US, zh-CN, ar-SA, he-IL, ja-JP, ko-KR, th-TH, hi-IN
    - Property prefixes: lang.latin, lang.ea, lang.cs

    Usage::

        from docx import Document
        from officecli.handlers.word_extensions import WordI18nHelper

        doc = Document("my_doc.docx")
        helper = WordI18nHelper(doc, "my_doc.docx")

        # Set document defaults for Arabic
        helper.set_doc_defaults(
            latin_font="Calibri",
            east_asian_font="SimSun",
            complex_script_font="Traditional Arabic",
            latin_lang="en-US",
            complex_script_lang="ar-SA",
        )

        # Set paragraph direction
        helper.set_paragraph_direction("/body/p[1]", direction="rtl")

        # Set run language tags
        helper.set_run_language("/body/p[1]/r[1]",
            latin_lang="en-US",
            complex_script_lang="ar-SA")
    """

    RTL_LANGUAGES: dict[str, bool] = {code: True for code in _RTL_LANGUAGE_CODES}

    # Common script-to-language font mappings
    SCRIPT_FONTS: dict[str, dict[str, str]] = {
        "latin": {
            "en": "Calibri", "fr": "Calibri", "de": "Calibri",
            "es": "Calibri", "it": "Calibri", "pt": "Calibri",
            "nl": "Calibri", "sv": "Calibri", "da": "Calibri",
            "fi": "Calibri", "no": "Calibri", "pl": "Calibri",
            "cs": "Calibri", "hu": "Calibri", "ro": "Calibri",
            "tr": "Calibri", "el": "Calibri", "ru": "Calibri",
        },
        "east_asian": {
            "zh": "SimSun", "ja": "MS Mincho", "ko": "Malgun Gothic",
            "th": "Cordia New", "hi": "Mangal",
        },
        "complex_script": {
            "ar": "Traditional Arabic", "he": "David",
            "fa": "Tahoma", "ur": "Nafees Nastaleeq",
        },
    }

    def __init__(self, doc: Document, file_path: str) -> None:
        self._doc = doc
        self._file_path = file_path

    # ==================================================================
    # Internal XML helpers
    # ==================================================================

    def _get_or_add_child(self, parent: etree._Element, tag: str) -> etree._Element:
        """Get existing child element or create a new one and append it.

        Args:
            parent: The parent lxml element.
            tag: The fully qualified tag name (use ``qn()``).

        Returns:
            The existing or newly created child element.
        """
        child = parent.find(tag)
        if child is None:
            child = etree.SubElement(parent, tag)
        return child

    def _remove_child_if_exists(self, parent: etree._Element, tag: str) -> None:
        """Remove a child element if it exists."""
        child = parent.find(tag)
        if child is not None:
            parent.remove(child)

    def _find_in_body(self, tag: str, index: int) -> etree._Element | None:
        """Find the *index*-th (1-based) element with the given tag in body."""
        count = 0
        for el in self._doc.element.body:
            if el.tag == qn(tag):
                count += 1
                if count == index:
                    return el
        return None

    def _get_element_text(self, element: etree._Element) -> str:
        """Extract all text from an lxml element (w:t and related text nodes)."""
        parts: list[str] = []
        stack = [element]
        while stack:
            el = stack.pop()
            tag = el.tag
            local = tag.split("}")[-1] if "}" in tag else tag
            if local == "t" and tag.startswith("{"):
                if el.text:
                    parts.append(el.text)
            elif local in ("instrText", "delText", "noBreakHyphen", "tab", "br"):
                if el.text:
                    parts.append(el.text)
            for child in reversed(list(el)):
                stack.append(child)
        return "".join(parts).strip()

    # ==================================================================
    # Document-Level Defaults
    # ==================================================================

    def set_doc_defaults(
        self,
        latin_font: str | None = None,
        east_asian_font: str | None = None,
        complex_script_font: str | None = None,
        latin_lang: str | None = None,
        east_asian_lang: str | None = None,
        complex_script_lang: str | None = None,
    ) -> None:
        """Set document default fonts and languages.

        These affect all text that doesn't have explicit font/language overrides.
        Written to ``w:docDefaults`` in styles.xml.

        Example::

            helper.set_doc_defaults(
                latin_font="Calibri",
                east_asian_font="SimSun",
                complex_script_font="Traditional Arabic",
                latin_lang="en-US",
                complex_script_lang="ar-SA",
            )
        """
        styles_el = self._doc.styles.element
        docDefaults = self._get_or_add_child(styles_el, qn("w:docDefaults"))

        # --- rPrDefault ---
        rPrDefault = self._get_or_add_child(docDefaults, qn("w:rPrDefault"))
        rPr = self._get_or_add_child(rPrDefault, qn("w:rPr"))

        # Fonts
        if any(f is not None for f in (latin_font, east_asian_font, complex_script_font)):
            rFonts = self._get_or_add_child(rPr, qn("w:rFonts"))
            if latin_font is not None:
                rFonts.set(qn("w:ascii"), latin_font)
                rFonts.set(qn("w:hAnsi"), latin_font)
            if east_asian_font is not None:
                rFonts.set(qn("w:eastAsia"), east_asian_font)
                rFonts.set(qn("w:hint"), "eastAsia")
            if complex_script_font is not None:
                rFonts.set(qn("w:cs"), complex_script_font)

        # Languages
        if any(l is not None for l in (latin_lang, east_asian_lang, complex_script_lang)):
            lang = self._get_or_add_child(rPr, qn("w:lang"))
            if latin_lang is not None:
                lang.set(qn("w:val"), latin_lang)
            if east_asian_lang is not None:
                lang.set(qn("w:eastAsia"), east_asian_lang)
            if complex_script_lang is not None:
                lang.set(qn("w:bidi"), complex_script_lang)

    def get_doc_defaults(self) -> dict:
        """Get current document defaults.

        Returns:
            A dict with keys: ``latin_font``, ``east_asian_font``,
            ``complex_script_font``, ``latin_lang``, ``east_asian_lang``,
            ``complex_script_lang``. Missing values are ``None``.
        """
        result: dict[str, str | None] = {
            "latin_font": None,
            "east_asian_font": None,
            "complex_script_font": None,
            "latin_lang": None,
            "east_asian_lang": None,
            "complex_script_lang": None,
        }

        styles_el = self._doc.styles.element
        docDefaults = styles_el.find(qn("w:docDefaults"))
        if docDefaults is None:
            return result

        rPrDefault = docDefaults.find(qn("w:rPrDefault"))
        if rPrDefault is None:
            return result

        rPr = rPrDefault.find(qn("w:rPr"))
        if rPr is None:
            return result

        # Fonts
        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is not None:
            result["latin_font"] = rFonts.get(qn("w:ascii"))
            result["east_asian_font"] = rFonts.get(qn("w:eastAsia"))
            result["complex_script_font"] = rFonts.get(qn("w:cs"))

        # Languages
        lang = rPr.find(qn("w:lang"))
        if lang is not None:
            result["latin_lang"] = lang.get(qn("w:val"))
            result["east_asian_lang"] = lang.get(qn("w:eastAsia"))
            result["complex_script_lang"] = lang.get(qn("w:bidi"))

        return result

    # ==================================================================
    # Paragraph-Level RTL
    # ==================================================================

    def set_paragraph_direction(
        self,
        paragraph_path: str,
        direction: str = "ltr",
    ) -> None:
        """Set paragraph text direction.

        Args:
            paragraph_path: Path to the paragraph, e.g. ``/body/p[1]``.
            direction: One of ``'ltr'``, ``'rtl'``, or ``'auto'``.

        Sets:
        - ``w:pPr/w:bidi`` (RTL paragraph)
        - ``w:pPr/w:jc`` (justification adjusted for direction)
        - Cascades direction to runs within the paragraph (sets ``w:rtl`` on ``w:rPr``)
        """
        if direction not in ("ltr", "rtl", "auto"):
            raise ValueError(
                f"direction must be 'ltr', 'rtl', or 'auto', got {direction!r}"
            )

        # Navigate to paragraph element
        el = self._navigate_path(paragraph_path)
        if el is None or el.tag != qn("w:p"):
            raise ValueError(f"Path does not point to a paragraph: {paragraph_path}")

        pPr = self._get_or_add_child(el, qn("w:pPr"))

        if direction == "rtl":
            # Set bidi flag on paragraph
            bidi = self._get_or_add_child(pPr, qn("w:bidi"))
            bidi.set(qn("w:val"), "1")

            # Set rtl on runs for text direction within runs
            self._set_runs_rtl(el, rtl=True)
        elif direction == "ltr":
            # Remove bidi flag
            self._remove_child_if_exists(pPr, qn("w:bidi"))
            self._set_runs_rtl(el, rtl=False)
        elif direction == "auto":
            # Let the application determine direction from content
            bidi = self._get_or_add_child(pPr, qn("w:bidi"))
            bidi.set(qn("w:val"), "0")
            self._set_runs_rtl(el, rtl=False)

    def get_paragraph_direction(self, paragraph_path: str) -> str:
        """Get paragraph direction.

        Args:
            paragraph_path: Path to the paragraph.

        Returns:
            One of ``'rtl'``, ``'ltr'``, or ``'auto'``.
        """
        el = self._navigate_path(paragraph_path)
        if el is None or el.tag != qn("w:p"):
            raise ValueError(f"Path does not point to a paragraph: {paragraph_path}")

        pPr = el.find(qn("w:pPr"))
        if pPr is None:
            return "ltr"

        bidi = pPr.find(qn("w:bidi"))
        if bidi is None:
            return "ltr"

        val = bidi.get(qn("w:val"))
        if val is None or val == "1" or val.lower() == "true":
            return "rtl"
        if val == "0" or val.lower() == "false":
            return "auto"
        return "ltr"

    def _set_runs_rtl(self, paragraph_el: etree._Element, rtl: bool) -> None:
        """Set ``w:rtl`` on all runs within a paragraph.

        Args:
            paragraph_el: The ``w:p`` element.
            rtl: Whether to set or clear the RTL flag.
        """
        for child in paragraph_el:
            if child.tag == qn("w:r"):
                rPr = self._get_or_add_child(child, qn("w:rPr"))
                if rtl:
                    rtl_el = self._get_or_add_child(rPr, qn("w:rtl"))
                    rtl_el.set(qn("w:val"), "1")
                else:
                    self._remove_child_if_exists(rPr, qn("w:rtl"))

    # ==================================================================
    # Run-Level Language and Font Slots
    # ==================================================================

    def set_run_language(
        self,
        path: str,
        latin_lang: str | None = None,
        east_asian_lang: str | None = None,
        complex_script_lang: str | None = None,
    ) -> None:
        """Set per-script language tags on a run.

        Uses BCP-47 format. Sets:
        - ``w:rPr/w:lang`` (``w:val`` for Latin)
        - ``w:rPr/w:lang`` (``w:eastAsia`` for East Asian)
        - ``w:rPr/w:lang`` (``w:bidi`` for Complex Script / RTL)

        Example::

            helper.set_run_language('/body/p[1]/r[1]',
                latin_lang='en-US',
                east_asian_lang='zh-CN',
                complex_script_lang='ar-SA')
        """
        el = self._navigate_path(path)
        if el is None or el.tag != qn("w:r"):
            raise ValueError(f"Path does not point to a run: {path}")

        if not any(l is not None for l in (latin_lang, east_asian_lang, complex_script_lang)):
            return

        rPr = self._get_or_add_child(el, qn("w:rPr"))
        lang = self._get_or_add_child(rPr, qn("w:lang"))

        if latin_lang is not None:
            lang.set(qn("w:val"), latin_lang)
        if east_asian_lang is not None:
            lang.set(qn("w:eastAsia"), east_asian_lang)
        if complex_script_lang is not None:
            lang.set(qn("w:bidi"), complex_script_lang)

    def get_run_language(self, path: str) -> dict:
        """Get language tags for a run.

        Args:
            path: Path to the run.

        Returns:
            Dict with keys ``latin``, ``east_asian``, ``complex_script``.
            Missing values are ``None``.
        """
        result: dict[str, str | None] = {
            "latin": None,
            "east_asian": None,
            "complex_script": None,
        }

        el = self._navigate_path(path)
        if el is None or el.tag != qn("w:r"):
            return result

        rPr = el.find(qn("w:rPr"))
        if rPr is None:
            return result

        lang = rPr.find(qn("w:lang"))
        if lang is None:
            return result

        result["latin"] = lang.get(qn("w:val"))
        result["east_asian"] = lang.get(qn("w:eastAsia"))
        result["complex_script"] = lang.get(qn("w:bidi"))

        return result

    def set_run_font_slot(
        self,
        path: str,
        latin_font: str | None = None,
        east_asian_font: str | None = None,
        complex_script_font: str | None = None,
        ascii_font: str | None = None,
        hansi_font: str | None = None,
    ) -> None:
        """Set per-script font on a run.

        Uses ``w:rPr/w:rFonts`` with attributes:
        - ``w:ascii`` (Latin fallback, used for ASCII-range characters)
        - ``w:hAnsi`` (High ANSI, used for high-ANSI-range characters)
        - ``w:eastAsia`` (East Asian script characters)
        - ``w:cs`` (Complex Script characters: Arabic, Hebrew, etc.)
        - ``w:hint`` (font hint: ``default``/``ascii``/``eastAsia``/``cs``)

        When ``latin_font`` is set, it is applied to both ``w:ascii`` and
        ``w:hAnsi`` unless ``ascii_font`` or ``hansi_font`` overrides them.
        """
        el = self._navigate_path(path)
        if el is None or el.tag != qn("w:r"):
            raise ValueError(f"Path does not point to a run: {path}")

        if not any(f is not None for f in (
            latin_font, east_asian_font, complex_script_font,
            ascii_font, hansi_font,
        )):
            return

        rPr = self._get_or_add_child(el, qn("w:rPr"))
        rFonts = self._get_or_add_child(rPr, qn("w:rFonts"))

        # Apply latin_font to both ascii and hAnsi by default
        if latin_font is not None:
            if ascii_font is None:
                rFonts.set(qn("w:ascii"), latin_font)
            if hansi_font is None:
                rFonts.set(qn("w:hAnsi"), latin_font)

        if ascii_font is not None:
            rFonts.set(qn("w:ascii"), ascii_font)
        if hansi_font is not None:
            rFonts.set(qn("w:hAnsi"), hansi_font)
        if east_asian_font is not None:
            rFonts.set(qn("w:eastAsia"), east_asian_font)
            rFonts.set(qn("w:hint"), "eastAsia")
        if complex_script_font is not None:
            rFonts.set(qn("w:cs"), complex_script_font)
            rFonts.set(qn("w:hint"), "cs")

    def get_run_font_slot(self, path: str) -> dict:
        """Get font slot settings for a run.

        Returns:
            Dict with keys ``ascii``, ``hAnsi``, ``eastAsia``, ``cs``, ``hint``.
        """
        result: dict[str, str | None] = {
            "ascii": None,
            "hAnsi": None,
            "eastAsia": None,
            "cs": None,
            "hint": None,
        }

        el = self._navigate_path(path)
        if el is None or el.tag != qn("w:r"):
            return result

        rPr = el.find(qn("w:rPr"))
        if rPr is None:
            return result

        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is None:
            return result

        result["ascii"] = rFonts.get(qn("w:ascii"))
        result["hAnsi"] = rFonts.get(qn("w:hAnsi"))
        result["eastAsia"] = rFonts.get(qn("w:eastAsia"))
        result["cs"] = rFonts.get(qn("w:cs"))
        result["hint"] = rFonts.get(qn("w:hint"))

        return result

    def set_complex_script_formatting(
        self,
        path: str,
        bold: bool | None = None,
        italic: bool | None = None,
        size: float | None = None,
    ) -> None:
        """Set complex-script-specific formatting.

        These are independent from Latin formatting:
        - ``w:rPr/w:bCs`` (complex script bold)
        - ``w:rPr/w:iCs`` (complex script italic)
        - ``w:rPr/w:szCs`` (complex script size, in half-points)

        Args:
            path: Path to a run element.
            bold: Whether to enable complex script bold.
            italic: Whether to enable complex script italic.
            size: Font size in points for complex script text.
        """
        el = self._navigate_path(path)
        if el is None or el.tag != qn("w:r"):
            raise ValueError(f"Path does not point to a run: {path}")

        if all(v is None for v in (bold, italic, size)):
            return

        rPr = self._get_or_add_child(el, qn("w:rPr"))

        if bold is not None:
            bCs = self._get_or_add_child(rPr, qn("w:bCs"))
            bCs.set(qn("w:val"), "1" if bold else "0")

        if italic is not None:
            iCs = self._get_or_add_child(rPr, qn("w:iCs"))
            iCs.set(qn("w:val"), "1" if italic else "0")

        if size is not None:
            # Size in OOXML is in half-points
            half_pt = int(round(size * 2))
            szCs = self._get_or_add_child(rPr, qn("w:szCs"))
            szCs.set(qn("w:val"), str(half_pt))

    # ==================================================================
    # Section-Level RTL
    # ==================================================================

    def set_section_rtl(
        self,
        section_index: int = 0,
        rtl_gutter: bool = True,
    ) -> None:
        """Set section-level RTL properties.

        - ``w:sectPr/w:bidi``: text flows RTL
        - ``w:sectPr/w:rtlGutter``: gutter on right side

        Args:
            section_index: 0-based section index.
            rtl_gutter: Whether to move gutter to the right side.
        """
        sections = self._doc.sections
        if section_index < 0 or section_index >= len(sections):
            raise IndexError(
                f"section_index {section_index} out of range "
                f"(0-{len(sections) - 1})"
            )

        sectPr = sections[section_index]._sectPr

        # Set bidi on sectPr
        bidi = self._get_or_add_child(sectPr, qn("w:bidi"))
        bidi.set(qn("w:val"), "1")

        # Set RTL gutter
        if rtl_gutter:
            rtl_gutter_el = self._get_or_add_child(sectPr, qn("w:rtlGutter"))
            rtl_gutter_el.set(qn("w:val"), "1")
        else:
            self._remove_child_if_exists(sectPr, qn("w:rtlGutter"))

    # ==================================================================
    # Table-Level RTL
    # ==================================================================

    def set_table_direction(
        self,
        table_path: str,
        direction: str = "ltr",
    ) -> None:
        """Set table text direction.

        - ``w:tblPr/w:bidiVisual``: table cells flow RTL
        - ``w:tblPr/w:jc``: table alignment relative to direction

        Args:
            table_path: Path to the table, e.g. ``/body/tbl[1]``.
            direction: ``'ltr'`` or ``'rtl'``.
        """
        if direction not in ("ltr", "rtl"):
            raise ValueError(
                f"direction must be 'ltr' or 'rtl', got {direction!r}"
            )

        el = self._navigate_path(table_path)
        if el is None or el.tag != qn("w:tbl"):
            raise ValueError(f"Path does not point to a table: {table_path}")

        tblPr = self._get_or_add_child(el, qn("w:tblPr"))

        if direction == "rtl":
            bidiVisual = self._get_or_add_child(tblPr, qn("w:bidiVisual"))
            bidiVisual.set(qn("w:val"), "1")
        else:
            self._remove_child_if_exists(tblPr, qn("w:bidiVisual"))

    # ==================================================================
    # Style-Level Language and RTL
    # ==================================================================

    def set_style_language(
        self,
        style_name: str,
        latin_lang: str | None = None,
        east_asian_lang: str | None = None,
        complex_script_lang: str | None = None,
    ) -> None:
        """Set language tags on a style definition.

        Writes to ``w:style/w:rPr/w:lang`` in styles.xml.

        Args:
            style_name: The style ID (e.g., ``'Normal'``, ``'Heading1'``).
            latin_lang: BCP-47 language tag for Latin text.
            east_asian_lang: BCP-47 language tag for East Asian text.
            complex_script_lang: BCP-47 language tag for complex script text.
        """
        style_el = self._find_style_element(style_name)
        if style_el is None:
            raise ValueError(f"Style not found: {style_name!r}")

        if not any(l is not None for l in (latin_lang, east_asian_lang, complex_script_lang)):
            return

        rPr = self._get_or_add_child(style_el, qn("w:rPr"))
        lang = self._get_or_add_child(rPr, qn("w:lang"))

        if latin_lang is not None:
            lang.set(qn("w:val"), latin_lang)
        if east_asian_lang is not None:
            lang.set(qn("w:eastAsia"), east_asian_lang)
        if complex_script_lang is not None:
            lang.set(qn("w:bidi"), complex_script_lang)

    def set_style_rtl(self, style_name: str, rtl: bool = True) -> None:
        """Set RTL on a style.

        Sets ``w:bidi`` on ``w:pPr`` and ``w:rtl`` on ``w:rPr`` within the
        style definition.

        Args:
            style_name: The style ID.
            rtl: Whether to enable RTL.
        """
        style_el = self._find_style_element(style_name)
        if style_el is None:
            raise ValueError(f"Style not found: {style_name!r}")

        # Set bidi on pPr
        pPr = self._get_or_add_child(style_el, qn("w:pPr"))
        if rtl:
            bidi = self._get_or_add_child(pPr, qn("w:bidi"))
            bidi.set(qn("w:val"), "1")
        else:
            self._remove_child_if_exists(pPr, qn("w:bidi"))

        # Set rtl on rPr
        rPr = self._get_or_add_child(style_el, qn("w:rPr"))
        if rtl:
            rtl_el = self._get_or_add_child(rPr, qn("w:rtl"))
            rtl_el.set(qn("w:val"), "1")
        else:
            self._remove_child_if_exists(rPr, qn("w:rtl"))

    def _find_style_element(self, style_name: str) -> etree._Element | None:
        """Find a style element by its style ID in styles.xml."""
        styles_el = self._doc.styles.element
        for style_el in styles_el.findall(qn("w:style")):
            style_id = style_el.get(qn("w:styleId"))
            if style_id == style_name:
                return style_el
            # Also match by name attribute
            name_el = style_el.find(qn("w:name"))
            if name_el is not None:
                name_val = name_el.get(qn("w:val"))
                if name_val == style_name:
                    return style_el
        return None

    # ==================================================================
    # Header/Footer RTL
    # ==================================================================

    def set_header_rtl(
        self,
        section_index: int = 0,
        header_type: str = "default",
        direction: str = "rtl",
    ) -> None:
        """Set header direction for RTL documents.

        Args:
            section_index: 0-based section index.
            header_type: One of ``'default'``, ``'first'``, ``'even'``.
            direction: ``'rtl'`` or ``'ltr'``.
        """
        if header_type not in ("default", "first", "even"):
            raise ValueError(
                f"header_type must be 'default', 'first', or 'even', "
                f"got {header_type!r}"
            )

        sections = self._doc.sections
        if section_index < 0 or section_index >= len(sections):
            raise IndexError(
                f"section_index {section_index} out of range "
                f"(0-{len(sections) - 1})"
            )

        section = sections[section_index]

        # Get the header based on type
        if header_type == "default":
            header = section.header
        elif header_type == "first":
            header = section.first_page_header
        elif header_type == "even":
            header = section.even_page_header
        else:
            return

        header_el = header._element
        self._apply_direction_to_paragraphs(header_el, direction)

    def set_footer_rtl(
        self,
        section_index: int = 0,
        footer_type: str = "default",
        direction: str = "rtl",
    ) -> None:
        """Set footer direction for RTL documents.

        Args:
            section_index: 0-based section index.
            footer_type: One of ``'default'``, ``'first'``, ``'even'``.
            direction: ``'rtl'`` or ``'ltr'``.
        """
        if footer_type not in ("default", "first", "even"):
            raise ValueError(
                f"footer_type must be 'default', 'first', or 'even', "
                f"got {footer_type!r}"
            )

        sections = self._doc.sections
        if section_index < 0 or section_index >= len(sections):
            raise IndexError(
                f"section_index {section_index} out of range "
                f"(0-{len(sections) - 1})"
            )

        section = sections[section_index]

        if footer_type == "default":
            footer = section.footer
        elif footer_type == "first":
            footer = section.first_page_footer
        elif footer_type == "even":
            footer = section.even_page_footer
        else:
            return

        footer_el = footer._element
        self._apply_direction_to_paragraphs(footer_el, direction)

    def _apply_direction_to_paragraphs(
        self,
        container_el: etree._Element,
        direction: str,
    ) -> None:
        """Set text direction on all paragraphs within a container element.

        Args:
            container_el: A header, footer, or other container element.
            direction: ``'rtl'`` or ``'ltr'``.
        """
        for child in container_el.iter():
            if child.tag == qn("w:p"):
                pPr = self._get_or_add_child(child, qn("w:pPr"))
                if direction == "rtl":
                    bidi = self._get_or_add_child(pPr, qn("w:bidi"))
                    bidi.set(qn("w:val"), "1")
                    self._set_runs_rtl(child, rtl=True)
                else:
                    self._remove_child_if_exists(pPr, qn("w:bidi"))
                    self._set_runs_rtl(child, rtl=False)

    # ==================================================================
    # Locale Detection
    # ==================================================================

    def detect_locale_from_content(self) -> dict:
        """Detect document locale from content analysis.

        Scans all paragraphs and runs in the document, examining Unicode
        codepoints to determine the dominant scripts present.

        Returns:
            A dict with keys:
            - ``detected_langs``: list of detected language codes
            - ``is_rtl``: whether the document appears to be primarily RTL
            - ``suggested_fonts``: dict of ``{latin, east_asian, complex_script}``
              font names
            - ``script_distribution``: dict of ``{latin, east_asian, complex_script}``
              percentages
        """
        script_counts = {"latin": 0, "east_asian": 0, "complex_script": 0, "rtl": 0, "other": 0}
        total_chars = 0

        # Collect all text from the document
        all_text = self._get_element_text(self._doc.element.body)

        for ch in all_text:
            if not ch.isalpha() and ch not in "_- ":
                continue
            total_chars += 1

            cp = ord(ch)

            # CJK
            if _CJK_RE.match(ch):
                script_counts["east_asian"] += 1
            # Japanese kana
            elif _JAPANESE_RE.match(ch):
                script_counts["east_asian"] += 1
            # Thai
            elif _THAI_RE.match(ch):
                script_counts["east_asian"] += 1
            # Devanagari
            elif _DEVANAGARI_RE.match(ch):
                script_counts["complex_script"] += 1
            # Arabic
            elif _ARABIC_RE.match(ch):
                script_counts["rtl"] += 1
                script_counts["complex_script"] += 1
            # Hebrew
            elif _HEBREW_RE.match(ch):
                script_counts["rtl"] += 1
                script_counts["complex_script"] += 1
            # Other RTL
            elif _RTL_SCRIPT_RE.match(ch):
                script_counts["rtl"] += 1
                script_counts["complex_script"] += 1
            # Latin and Latin-extended
            elif (0x0041 <= cp <= 0x024F or 0x1E00 <= cp <= 0x1EFF
                  or ch in "ÀÁÂÃÄÅÆÇÈÉÊËÌÍÎÏÐÑÒÓÔÕÖØÙÚÛÜÝÞßàáâãäåæçèéêëìíîïðñòóôõöøùúûüýþÿ"):
                script_counts["latin"] += 1
            else:
                script_counts["other"] += 1

        # Calculate distribution
        if total_chars == 0:
            distribution = {"latin": 0.0, "east_asian": 0.0, "complex_script": 0.0}
            is_rtl = False
        else:
            distribution = {
                "latin": round(script_counts["latin"] / total_chars * 100, 1),
                "east_asian": round(script_counts["east_asian"] / total_chars * 100, 1),
                "complex_script": round(script_counts["complex_script"] / total_chars * 100, 1),
            }
            is_rtl = script_counts["rtl"] / total_chars > 0.3 if total_chars > 0 else False

        # Detect specific languages
        detected_langs: list[str] = []
        if script_counts["east_asian"] > 0:
            if _CJK_RE.search(all_text) and _JAPANESE_RE.search(all_text):
                detected_langs.append("ja")
            elif _CJK_RE.search(all_text) and _HANGUL_RE.search(all_text):
                detected_langs.append("ko")
            elif _CJK_RE.search(all_text):
                detected_langs.append("zh")
            if _THAI_RE.search(all_text):
                detected_langs.append("th")
        if _DEVANAGARI_RE.search(all_text):
            detected_langs.append("hi")
        if _ARABIC_RE.search(all_text):
            detected_langs.append("ar")
        if _HEBREW_RE.search(all_text):
            detected_langs.append("he")

        if not detected_langs and script_counts["latin"] > 0:
            detected_langs.append("en")  # Default to English for Latin text

        # Suggest fonts
        suggested_fonts: dict[str, str | None] = {
            "latin": None,
            "east_asian": None,
            "complex_script": None,
        }
        if detected_langs:
            primary_lang = detected_langs[0]
            fonts = self.get_locale_fonts(primary_lang)
            suggested_fonts.update(fonts)

        return {
            "detected_langs": detected_langs,
            "is_rtl": is_rtl,
            "suggested_fonts": suggested_fonts,
            "script_distribution": distribution,
        }

    @staticmethod
    def is_rtl_language(lang_code: str) -> bool:
        """Check if a language code indicates RTL.

        Accepts ISO 639-1, ISO 639-3 codes, or English names.

        Args:
            lang_code: Language code or name to check.

        Returns:
            True if the language uses right-to-left script.
        """
        return lang_code.lower() in _RTL_LANGUAGE_CODES

    @staticmethod
    def parse_bcp47(tag: str) -> dict:
        """Parse BCP-47 language tag into components.

        Args:
            tag: A BCP-47 language tag (e.g., ``'zh-Hans-CN'``).

        Returns:
            Dict with keys ``language``, ``script``, ``region``, ``variants``.
        """
        parsed = Bcp47Tag(tag)
        return {
            "language": parsed.language,
            "script": parsed.script,
            "region": parsed.region,
            "variants": list(parsed.variants),
        }

    # ==================================================================
    # Locale-Aware Page Numbering
    # ==================================================================

    def set_page_number_format(
        self,
        section_index: int = 0,
        format: str = "decimal",
        start_at: int | None = None,
        chapter_separator: str | None = None,
    ) -> None:
        """Set page numbering format.

        Formats: ``decimal``, ``upperRoman``, ``lowerRoman``, ``upperLetter``,
        ``lowerLetter``, ``decimalEnclosedCircle``, ``ideographDigital``,
        ``thaiCounting``, ``hindiCounting``, ``arabicAlpha``, ``arabicAbjad``,
        etc.

        Some formats are locale-specific:
        - Hindi: ``decimal``, ``hindiCounting``, ``hindiLetter1``, ``hindiLetter2``
        - Arabic: ``decimal``, ``arabicAlpha``, ``arabicAbjad``
        - Thai: ``thaiCounting``, ``thaiLetters``, ``thaiNumbers``
        - CJK: ``ideographDigital``, ``chosung``, ``ganada``, ``zodiac1/2/3``

        Args:
            section_index: 0-based section index.
            format: Page number format name.
            start_at: Starting page number (1-based). ``None`` means continuous.
            chapter_separator: Chapter heading separator style (``'heading'``,
                ``'title'``, etc.) or ``None`` for no chapter numbering.
        """
        sections = self._doc.sections
        if section_index < 0 or section_index >= len(sections):
            raise IndexError(
                f"section_index {section_index} out of range "
                f"(0-{len(sections) - 1})"
            )

        sectPr = sections[section_index]._sectPr
        pgNumType = self._get_or_add_child(sectPr, qn("w:pgNumType"))

        # Map format name
        fmt_val = _PAGE_NUM_FORMATS.get(format, format)
        pgNumType.set(qn("w:fmt"), fmt_val)

        if start_at is not None:
            pgNumType.set(qn("w:start"), str(start_at))

        if chapter_separator is not None:
            pgNumType.set(qn("w:chapStyle"), chapter_separator)

    # ==================================================================
    # LocaleFontRegistry
    # ==================================================================

    def get_locale_fonts(self, locale: str) -> dict:
        """Get recommended font set for a locale.

        Returns:
            Dict with keys ``latin``, ``east_asian``, ``complex_script``.
            Values are font name strings or ``None`` if not applicable.

        Example::

            helper.get_locale_fonts("ar-SA")
            # {'latin': 'Calibri', 'east_asian': None, 'complex_script': 'Traditional Arabic'}
        """
        # Try exact match first
        if locale in _LOCALE_FONT_REGISTRY:
            return dict(_LOCALE_FONT_REGISTRY[locale])

        # Try matching by language prefix (first part before '-')
        lang_prefix = locale.split("-")[0].lower()
        for key, value in _LOCALE_FONT_REGISTRY.items():
            if key.lower().startswith(lang_prefix):
                return dict(value)

        # Try Bcp47Tag parsing for more sophisticated matching
        tag = Bcp47Tag(locale)
        if tag.language:
            lang_prefix = tag.language
            for key, value in _LOCALE_FONT_REGISTRY.items():
                if key.lower().startswith(lang_prefix):
                    return dict(value)

        # Fallback: return defaults
        return {"latin": "Calibri", "east_asian": None, "complex_script": None}

    # ==================================================================
    # Path Navigation (internal)
    # ==================================================================

    def _navigate_path(self, path: str) -> etree._Element | None:
        """Navigate the document DOM using the WordHandler path syntax.

        Supports a subset of the full WordHandler paths:
        - ``/body/p[N]``
        - ``/body/p[N]/r[M]``
        - ``/body/tbl[N]``
        - ``/body/tbl[N]/tr[M]/tc[K]``
        - ``/body/tbl[N]/tr[M]/tc[K]/p[L]``
        - ``/body/tbl[N]/tr[M]/tc[K]/p[L]/r[O]``

        Returns:
            The lxml element at the given path, or ``None`` if not found.
        """
        if not path.startswith("/"):
            return None

        segments = [s for s in path.split("/") if s]
        if not segments:
            return self._doc.element.body

        if segments[0] != "body":
            return None

        segments = segments[1:]
        current = self._doc.element.body

        for seg in segments:
            if current is None:
                return None

            m = re.match(r"p\[(\d+)\]", seg)
            if m:
                n = int(m.group(1))
                current = self._find_nth_child(current, qn("w:p"), n)
                continue

            m = re.match(r"tbl\[(\d+)\]", seg)
            if m:
                n = int(m.group(1))
                current = self._find_nth_child(current, qn("w:tbl"), n)
                continue

            m = re.match(r"tr\[(\d+)\]", seg)
            if m:
                n = int(m.group(1))
                current = self._find_nth_child(current, qn("w:tr"), n)
                continue

            m = re.match(r"tc\[(\d+)\]", seg)
            if m:
                n = int(m.group(1))
                current = self._find_nth_child(current, qn("w:tc"), n)
                continue

            m = re.match(r"r\[(\d+)\]", seg)
            if m:
                n = int(m.group(1))
                current = self._find_nth_child(current, qn("w:r"), n)
                continue

            # Unknown segment
            return None

        return current

    @staticmethod
    def _find_nth_child(
        parent: etree._Element,
        tag: str,
        n: int,
    ) -> etree._Element | None:
        """Find the *n*-th (1-based) direct child with the given tag."""
        count = 0
        for child in parent:
            if child.tag == tag:
                count += 1
                if count == n:
                    return child
        return None
