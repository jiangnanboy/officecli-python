"""
EquationHelper - Math equation operations for PowerPoint.

Provides methods to add and list equations (Office Math Markup Language /
OMML) on slide shapes by converting a LaTeX-like notation to OMML and
inserting it into shape text bodies.

Supports fractions, superscripts, subscripts, radicals, summation,
integrals, product operators, Greek letters, and common math symbols.
"""

from __future__ import annotations

import re
from typing import Any, Optional

from lxml import etree
from pptx.oxml.ns import qn


# ---------------------------------------------------------------------------
# OMML namespace
# ---------------------------------------------------------------------------

_M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"


def _m_qn(tag: str) -> str:
    """Create a namespace-qualified name for an OMML element."""
    return f"{{{_M_NS}}}{tag}"


# ---------------------------------------------------------------------------
# Greek / operator maps
# ---------------------------------------------------------------------------

_GREEK_MAP: dict[str, str] = {
    # Lowercase
    r"\alpha": "α", r"\beta": "β", r"\gamma": "γ", r"\delta": "δ",
    r"\epsilon": "ε", r"\varepsilon": "ε", r"\zeta": "ζ",
    r"\eta": "η", r"\theta": "θ", r"\vartheta": "ϑ",
    r"\iota": "ι", r"\kappa": "κ", r"\lambda": "λ",
    r"\mu": "μ", r"\nu": "ν", r"\xi": "ξ",
    r"\pi": "π", r"\varpi": "ϖ", r"\rho": "ρ",
    r"\sigma": "σ", r"\varsigma": "ς", r"\tau": "τ",
    r"\upsilon": "υ", r"\phi": "φ", r"\varphi": "ϕ",
    r"\chi": "χ", r"\psi": "ψ", r"\omega": "ω",
    # Uppercase
    r"\Gamma": "Γ", r"\Delta": "Δ", r"\Theta": "Θ",
    r"\Lambda": "Λ", r"\Xi": "Ξ", r"\Pi": "Π",
    r"\Sigma": "Σ", r"\Upsilon": "Υ", r"\Phi": "Φ",
    r"\Psi": "Ψ", r"\Omega": "Ω",
}

_OPERATOR_MAP: dict[str, str] = {
    r"\pm": "±", r"\mp": "∓", r"\times": "×", r"\div": "÷",
    r"\cdot": "·", r"\leq": "≤", r"\geq": "≥",
    r"\neq": "≠", r"\approx": "≈", r"\equiv": "≡",
    r"\infty": "∞", r"\partial": "∂", r"\nabla": "∇",
    r"\in": "∈", r"\notin": "∉", r"\subset": "⊂",
    r"\supset": "⊃", r"\subseteq": "⊆", r"\supseteq": "⊇",
    r"\cup": "∪", r"\cap": "∩",
    r"\forall": "∀", r"\exists": "∃",
    r"\rightarrow": "→", r"\leftarrow": "←",
    r"\Rightarrow": "⇒", r"\Leftarrow": "⇐",
    r"\leftrightarrow": "↔",
    r"\to": "→", r"\gets": "←",
    r"\mapsto": "↦",
    r"\ldots": "…", r"\cdots": "⋯",
    r"\hat": "^", r"\bar": "̄", r"\vec": "→", r"\dot": "·",
    r"\ddot": "̈", r"\overline": "¯",
    r"\quad": "    ", r"\qquad": "        ",
    r"\,": " ", r"\;": "  ", r"\ ": " ",
    r"\text": "",
}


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


def _m_mk(tag: str, **attribs) -> etree._Element:
    """Create an OMML element with optional attributes."""
    el = etree.Element(_m_qn(tag))
    for k, v in attribs.items():
        el.set(k, str(v))
    return el


def _m_mk_text(tag: str, text: str) -> etree._Element:
    """Create an OMML element with text content."""
    el = etree.Element(_m_qn(tag))
    el.text = text
    return el


def _escape_xml(text: str) -> str:
    """Escape text for embedding in XML string fragments."""
    return (
        text.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )


def _ensure_txBody(shape_elem: etree._Element) -> etree._Element:
    """Get or create the ``p:txBody`` element of a shape."""
    tx_body = shape_elem.find(qn("p:txBody"))
    if tx_body is None:
        tx_body = _mk("p:txBody")
        body_pr = _mk("a:bodyPr")
        tx_body.append(body_pr)
        # Insert after p:spPr
        sp_pr = shape_elem.find(qn("p:spPr"))
        if sp_pr is not None:
            sp_pr.addnext(tx_body)
        else:
            nv_sp_pr = shape_elem.find(qn("p:nvSpPr"))
            if nv_sp_pr is not None:
                nv_sp_pr.addnext(tx_body)
            else:
                shape_elem.insert(0, tx_body)
    return tx_body


# ---------------------------------------------------------------------------
# LaTeX tokenizer
# ---------------------------------------------------------------------------

def _tokenize_latex(s: str) -> list[str]:
    """Tokenize a LaTeX-like equation string."""
    tokens: list[str] = []
    i = 0
    n = len(s)

    while i < n:
        c = s[i]

        if c == '\\':
            # Read command
            j = i + 1
            while j < n and s[j].isalpha():
                j += 1
            tokens.append(s[i:j])
            i = j
        elif c in '{}_^&':
            tokens.append(c)
            i += 1
        elif c == ' ':
            tokens.append(' ')
            i += 1
        elif c == '[':
            tokens.append('[')
            i += 1
        elif c == ']':
            tokens.append(']')
            i += 1
        elif s[i:i+2] == '\\\\':
            tokens.append('\\\\')
            i += 2
        else:
            # Collect regular characters
            j = i
            while j < n and s[j] not in '\\{}_^& []':
                if s[j:j+2] == '\\\\':
                    break
                j += 1
            if j > i:
                tokens.append(s[i:j])
            i = j

    return tokens


def _read_braced_arg(
    tokens: list[str], start: int
) -> tuple[str, int]:
    """Read a ``{...}`` argument starting at *start*.

    Returns the inner content (joined tokens) and the index after
    the closing brace.
    """
    if start >= len(tokens) or tokens[start] != "{":
        if start < len(tokens):
            return tokens[start], start + 1
        return "", start

    depth = 0
    content_parts: list[str] = []
    i = start

    while i < len(tokens):
        tok = tokens[i]
        if tok == "{":
            depth += 1
            if depth > 1:
                content_parts.append(tok)
        elif tok == "}":
            depth -= 1
            if depth == 0:
                return " ".join(content_parts), i + 1
            else:
                content_parts.append(tok)
        else:
            content_parts.append(tok)
        i += 1

    return " ".join(content_parts), i


def _read_bracket_arg(
    tokens: list[str], start: int
) -> tuple[str, int]:
    """Read a ``[...]`` argument starting at *start*."""
    if start >= len(tokens) or tokens[start] != "[":
        return "", start

    content_parts: list[str] = []
    i = start + 1

    while i < len(tokens):
        tok = tokens[i]
        if tok == "]":
            return " ".join(content_parts), i + 1
        content_parts.append(tok)
        i += 1

    return " ".join(content_parts), i


# ---------------------------------------------------------------------------
# LaTeX → OMML XML fragment converter
# ---------------------------------------------------------------------------

def _latex_to_omml_xml(latex: str) -> str:
    """Convert a LaTeX-like equation string to an OMML XML fragment.

    Returns a string of OMML elements (without the root ``<m:oMath>``
    wrapper).
    """
    s = latex.strip()
    tokens = _tokenize_latex(s)
    parts: list[str] = []

    i = 0
    while i < len(tokens):
        tok = tokens[i]

        if tok == r"\frac":
            # \frac{num}{den}
            num, i = _read_braced_arg(tokens, i + 1)
            den, i = _read_braced_arg(tokens, i)
            parts.append(
                f'<m:f><m:fPr><m:numPr><m:chr m:val="/"/></m:numPr></m:fPr>'
                f'<m:num>{_latex_to_omml_xml(num)}</m:num>'
                f'<m:den>{_latex_to_omml_xml(den)}</m:den></m:f>'
            )

        elif tok == r"\sqrt":
            if i + 1 < len(tokens) and tokens[i + 1] == "[":
                # \sqrt[n]{x}
                i += 1
                deg_str, i = _read_bracket_arg(tokens, i)
                base, i = _read_braced_arg(tokens, i)
                parts.append(
                    f'<m:rad><m:radPr><m:degHide m:val="0"/></m:radPr>'
                    f'<m:deg>{_latex_to_omml_xml(deg_str)}</m:deg>'
                    f'<m:e>{_latex_to_omml_xml(base)}</m:e></m:rad>'
                )
            else:
                base, i = _read_braced_arg(tokens, i + 1)
                parts.append(
                    f'<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr>'
                    f'<m:deg><m:r><m:t> </m:t></m:r></m:deg>'
                    f'<m:e>{_latex_to_omml_xml(base)}</m:e></m:rad>'
                )

        elif tok in (r"\sum", r"\prod", r"\int", r"\iint", r"\iiint",
                      r"\oint", r"\bigcup", r"\bigcap", r"\bigotimes",
                      r"\bigoplus", r"\bigvee", r"\bigwedge"):
            cmd = tok

            # Check for subscript (lower limit)
            lower = ""
            if i + 1 < len(tokens) and tokens[i + 1] == "_":
                i += 2
                if i < len(tokens) and tokens[i] == "{":
                    lower, i = _read_braced_arg(tokens, i)
                elif i < len(tokens):
                    lower = tokens[i]
                    i += 1

            # Check for superscript (upper limit)
            upper = ""
            if i < len(tokens) and tokens[i] == "^":
                i += 1
                if i < len(tokens) and tokens[i] == "{":
                    upper, i = _read_braced_arg(tokens, i)
                elif i < len(tokens):
                    upper = tokens[i]
                    i += 1

            # Map to OMML symbol
            _NARY_SYMBOLS: dict[str, str] = {
                r"\sum": "∑", r"\prod": "∏", r"\int": "∫",
                r"\iint": "∬", r"\iiint": "∭", r"\oint": "∮",
                r"\bigcup": "⋃", r"\bigcap": "⋂",
                r"\bigotimes": "⊗", r"\bigoplus": "⊕",
                r"\bigvee": "⋁", r"\bigwedge": "⋀",
            }
            symbol = _NARY_SYMBOLS.get(cmd, "∑")

            nary_xml = (
                f'<m:nary><m:naryPr>'
                f'<m:chr m:val="{symbol}"/>'
                f'<m:limLoc m:val="subSup"/>'
                f'</m:naryPr>'
                f'<m:sub>{_latex_to_omml_xml(lower)}</m:sub>'
                f'<m:sup>{_latex_to_omml_xml(upper)}</m:sup>'
                f'<m:e>'
            )

            # Body: next argument
            if i < len(tokens) and tokens[i] == "{":
                body, i = _read_braced_arg(tokens, i)
            elif i < len(tokens):
                body = tokens[i]
                i += 1
            else:
                body = ""

            nary_xml += f'{_latex_to_omml_xml(body)}</m:e></m:nary>'
            parts.append(nary_xml)

        elif tok == "_":
            # Subscript
            i += 1
            if i < len(tokens) and tokens[i] == "{":
                sub, i = _read_braced_arg(tokens, i)
            elif i < len(tokens):
                sub = tokens[i]
                i += 1
            else:
                sub = ""

            # Check for ^ following
            sup = ""
            if i < len(tokens) and tokens[i] == "^":
                i += 1
                if i < len(tokens) and tokens[i] == "{":
                    sup, i = _read_braced_arg(tokens, i)
                elif i < len(tokens):
                    sup = tokens[i]
                    i += 1

            base_text = parts.pop() if parts else ""
            if sup:
                parts.append(
                    f'<m:sSubSup><m:sSubSupPr>'
                    f'<m:ctrlPr/></m:sSubSupPr>'
                    f'<m:e>{base_text}</m:e>'
                    f'<m:sub>{_latex_to_omml_xml(sub)}</m:sub>'
                    f'<m:sup>{_latex_to_omml_xml(sup)}</m:sup>'
                    f'</m:sSubSup>'
                )
            else:
                parts.append(
                    f'<m:sSub><m:sSubPr>'
                    f'<m:ctrlPr/></m:sSubPr>'
                    f'<m:e>{base_text}</m:e>'
                    f'<m:sub>{_latex_to_omml_xml(sub)}</m:sub>'
                    f'</m:sSub>'
                )

        elif tok == "^":
            # Superscript only
            i += 1
            if i < len(tokens) and tokens[i] == "{":
                sup, i = _read_braced_arg(tokens, i)
            elif i < len(tokens):
                sup = tokens[i]
                i += 1
            else:
                sup = ""

            base_text = parts.pop() if parts else ""
            parts.append(
                f'<m:sSup><m:sSupPr><m:ctrlPr/></m:sSupPr>'
                f'<m:e>{base_text}</m:e>'
                f'<m:sup>{_latex_to_omml_xml(sup)}</m:sup>'
                f'</m:sSup>'
            )

        elif tok == r"\begin":
            # Environment: matrix, cases, etc.
            i += 1
            if i < len(tokens) and tokens[i] == "{":
                env_name, i = _read_braced_arg(tokens, i)
                # Read contents until \end{env_name}
                inner_tokens: list[str] = []
                depth = 0
                while i < len(tokens):
                    if tokens[i] == r"\begin":
                        depth += 1
                    elif tokens[i] == r"\end":
                        if depth == 0:
                            # Skip \end{env_name}
                            i += 1
                            if i < len(tokens) and tokens[i] == "{":
                                _, i = _read_braced_arg(tokens, i)
                            break
                        else:
                            depth -= 1
                    inner_tokens.append(tokens[i])
                    i += 1

                inner_text = " ".join(inner_tokens)
                parts.append(
                    _build_matrix_omml(inner_text, env_name)
                )
            else:
                i += 1

        elif tok == r"\left" or tok == r"\right":
            # Delimiter commands – skip the next delimiter token
            i += 1
            if i < len(tokens) and tokens[i] in ("(", ")", "[", "]", "{",
                                                     "}", "|", r"\|",
                                                     r"\langle", r"\rangle"):
                i += 1

        elif tok.startswith("\\"):
            # LaTeX command: Greek letter, operator, etc.
            char = _GREEK_MAP.get(tok)
            if char is not None:
                parts.append(
                    f'<m:r><m:t>{_escape_xml(char)}</m:t></m:r>'
                )
            else:
                char = _OPERATOR_MAP.get(tok)
                if char is not None:
                    if char:  # non-empty
                        parts.append(
                            f'<m:r><m:t>{_escape_xml(char)}</m:t></m:r>'
                        )
                    # empty string means spacing-only command; skip
                elif tok in (r"\overline", r"\hat", r"\bar", r"\vec",
                              r"\dot", r"\ddot"):
                    # Accent command
                    i += 1
                    if i < len(tokens) and tokens[i] == "{":
                        accent_arg, i = _read_braced_arg(tokens, i)
                    elif i < len(tokens):
                        accent_arg = tokens[i]
                        i += 1
                    else:
                        accent_arg = ""

                    _ACCENT_MAP = {
                        r"\hat": "̂", r"\bar": "̄", r"\vec": "⃗",
                        r"\dot": "̇", r"\ddot": "̈",
                        r"\overline": "¯",
                    }
                    accent_char = _ACCENT_MAP.get(tok, "")
                    parts.append(
                        f'<m:acc><m:accPr>'
                        f'<m:chr m:val="{_escape_xml(accent_char)}"/>'
                        f'</m:accPr>'
                        f'<m:e>{_latex_to_omml_xml(accent_arg)}</m:e>'
                        f'</m:acc>'
                    )
                    continue
                elif tok == r"\text":
                    # Text command: \text{...}
                    i += 1
                    if i < len(tokens) and tokens[i] == "{":
                        text_arg, i = _read_braced_arg(tokens, i)
                        parts.append(
                            f'<m:r><m:t xml:space="preserve">'
                            f'{_escape_xml(text_arg)}</m:t></m:r>'
                        )
                    continue
                elif tok == r"\underline":
                    # Underbar
                    i += 1
                    if i < len(tokens) and tokens[i] == "{":
                        arg, i = _read_braced_arg(tokens, i)
                    elif i < len(tokens):
                        arg = tokens[i]
                        i += 1
                    else:
                        arg = ""
                    parts.append(
                        f'<m:bar><m:barPr><m:pos m:val="bot"/></m:barPr>'
                        f'<m:e>{_latex_to_omml_xml(arg)}</m:e></m:bar>'
                    )
                    continue
                else:
                    # Unknown command – emit as text
                    parts.append(
                        f'<m:r><m:t>{_escape_xml(tok)}</m:t></m:r>'
                    )
            i += 1

        elif tok == "{":
            # Standalone braces → delimiters
            inner, i = _read_braced_arg(tokens, i)
            parts.append(
                f'<m:d><m:dPr><m:begChr m:val="("/>'
                f'<m:endChr m:val=")"/></m:dPr>'
                f'<m:e>{_latex_to_omml_xml(inner)}</m:e></m:d>'
            )

        elif tok == "&":
            # Column separator (matrix) – skip
            i += 1

        elif tok == "\\\\":
            # Row separator (matrix) – skip
            i += 1

        elif tok == " " or tok == "":
            i += 1

        else:
            escaped = _escape_xml(tok)
            parts.append(
                f'<m:r><m:t xml:space="preserve">{escaped}</m:t></m:r>'
            )
            i += 1

    return "".join(parts)


def _build_matrix_omml(inner_text: str, env_name: str) -> str:
    """Build OMML for a matrix / cases environment.

    The *inner_text* contains the body between ``\\begin{...}`` and
    ``\\end{...}``, already tokenised as a string.
    """
    rows_text = inner_text.split("\\\\")
    mr = "<m:m><m:mPr>"
    if env_name == "cases":
        mr += '<m:mcs><m:mc><m:mcPr><m:count m:val="2"/><m:mcJc m:val="left"/></m:mcPr></m:mc></m:mcs>'
        mr += '<m:mcs><m:mc><m:mcPr><m:count m:val="1"/></m:mcPr></m:mc></m:mcs>'
    else:
        # Count columns from first row
        first_row = rows_text[0] if rows_text else ""
        num_cols = max(first_row.count("&") + 1, 1)
        mr += f'<m:mcs><m:mc><m:mcPr><m:count m:val="{num_cols}"/></m:mcPr></m:mc></m:mcs>'
    mr += "</m:mPr>"

    for row_text in rows_text:
        row_text = row_text.strip()
        if not row_text:
            continue
        cols = row_text.split("&")
        mr += "<m:mr>"
        for col_text in cols:
            mr += f"<m:e>{_latex_to_omml_xml(col_text.strip())}</m:e>"
        mr += "</m:mr>"

    mr += "</m:m>"
    return mr


def _latex_to_omml_element(latex: str) -> etree._Element:
    """Convert LaTeX to an OMML ``<m:oMath>`` lxml element."""
    omml_xml_str = _latex_to_omml_xml(latex)
    full_xml = (
        f'<m:oMath xmlns:m="{_M_NS}">'
        f'{omml_xml_str}'
        f'</m:oMath>'
    )
    return etree.fromstring(full_xml.encode("utf-8"))


def _extract_equation_text(omath_el: etree._Element) -> str:
    """Extract plain text from an OMML element."""
    parts: list[str] = []
    for t in omath_el.iter(_m_qn("t")):
        if t.text:
            parts.append(t.text)
    return "".join(parts).strip()


# ---------------------------------------------------------------------------
# EquationHelper
# ---------------------------------------------------------------------------

class EquationHelper:
    """Math equation operations for PowerPoint.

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

    def _resolve_shape_element(self, shape_path: str):
        """Parse ``/slide[N]/shape[M]`` and return the shape's sp element."""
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

        # Use spTree directly to find shapes (avoids python-pptx issues
        # with raw XML elements that don't have python-pptx wrappers)
        sld = slide._element
        c_sld = sld.find(qn("p:cSld"))
        if c_sld is None:
            raise RuntimeError(f"Slide {slide_idx + 1} has no cSld")
        sp_tree = c_sld.find(qn("p:spTree"))
        if sp_tree is None:
            raise RuntimeError(f"Slide {slide_idx + 1} has no spTree")

        # Collect all shape-type elements in document order
        _SHAPE_TAGS = {
            qn("p:sp"), qn("p:pic"), qn("p:cxnSp"),
            qn("p:grpSp"), qn("p:graphicFrame"),
        }
        all_shapes: list[etree._Element] = []
        for child in sp_tree:
            if child.tag in _SHAPE_TAGS:
                all_shapes.append(child)

        if shape_idx < 0 or shape_idx >= len(all_shapes):
            raise IndexError(
                f"Shape {shape_idx + 1} out of range on slide "
                f"{slide_idx + 1} (1-{len(all_shapes)})"
            )
        return all_shapes[shape_idx]

    # ------------------------------------------------------------------
    # Add equation
    # ------------------------------------------------------------------

    def add_equation(
        self,
        slide_path: str,
        shape_path: str,
        equation_text: str,
        font_size: int = 18,
    ) -> str:
        """Add an equation to a shape's text body.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]`` (for context and validation).
        shape_path :
            Path like ``/slide[1]/shape[2]``. The equation is appended
            to the shape's text body.
        equation_text :
            LaTeX-like equation notation.  Supported constructs:

            * Simple: ``"x = a + b"``, ``"E = mc^2"``
            * Fractions: ``"\\frac{a}{b}"``
            * Square root: ``"\\sqrt{x}"``, ``"\\sqrt[3]{x}"``
            * N-ary: ``"\\sum_{i=1}^{n} x_i"``, ``"\\int_{0}^{1} f(x) dx"``
            * Sub/superscript: ``"x_{i}^{2}"``, ``"a^n"``
            * Greek: ``"\\alpha"``, ``"\\beta"``, ``"\\pi"``, etc.
            * Operators: ``"\\pm"``, ``"\\times"``, ``"\\neq"``, etc.
            * Matrix: ``"\\begin{matrix} a & b \\\\ c & d \\end{matrix}"``
            * Accents: ``"\\hat{x}"``, ``"\\vec{v}"``, ``"\\dot{x}"``
        font_size :
            Font size in points for the equation text.

        Returns
        -------
        str
            The shape path where the equation was added.
        """
        if not equation_text or not equation_text.strip():
            raise ValueError("equation_text cannot be empty")

        shape_elem = self._resolve_shape_element(shape_path)
        tx_body = _ensure_txBody(shape_elem)

        # Convert LaTeX to OMML element
        omath = _latex_to_omml_element(equation_text)

        # Set font size on all runs in the equation
        size_val = str(font_size * 100)  # hundredths of a point
        for r_pr in omath.iter(_m_qn("rPr")):
            r_pr.set("sz", size_val)
        # Ensure every m:r has an rPr with font size
        for run in omath.iter(_m_qn("r")):
            r_pr = run.find(_m_qn("rPr"))
            if r_pr is None:
                r_pr = _m_mk("rPr")
                r_pr.set("sz", size_val)
                run.insert(0, r_pr)
            else:
                r_pr.set("sz", size_val)

        # Build a paragraph element to hold the equation
        p = _mk("a:p")
        # Add a:pPr for centering
        p_pr = _mk("a:pPr", algn="ctr")
        p.append(p_pr)

        # Add end para run if needed
        end_run = _mk("a:r")
        end_r_pr = _mk("a:rPr", lang="en-US", sz=size_val)
        end_run.append(end_r_pr)
        end_t = _mk_text("a:t", "")
        end_run.append(end_t)

        p.append(omath)
        p.append(end_run)

        tx_body.append(p)

        return shape_path

    # ------------------------------------------------------------------
    # List equations
    # ------------------------------------------------------------------

    def list_equations(self, slide_path: str) -> list[dict]:
        """List all equations on a slide.

        Parameters
        ----------
        slide_path :
            Path like ``/slide[1]``.

        Returns
        -------
        list[dict]
            Each dict contains ``index``, ``shape_index``, ``shape_name``,
            ``shape_path``, ``text`` (plain text extracted from the
            equation), and the ``omml_element`` reference.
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
        shapes = list(slide.shapes)

        for shape_idx, shape in enumerate(shapes, 1):
            sp_elem = shape._element
            tx_body = sp_elem.find(qn("p:txBody"))
            if tx_body is None:
                continue

            for para in tx_body.findall(qn("a:p")):
                for omath in para.findall(_m_qn("oMath")):
                    text = _extract_equation_text(omath)
                    # Also check for oMathPara wrapper
                    is_display = omath.getparent() is not None

                    results.append({
                        "shape_index": shape_idx,
                        "shape_name": shape.name,
                        "shape_path": f"/slide[{self._slide_index(slide)}]"
                                     f"/shape[{shape_idx}]",
                        "text": text,
                        "display_mode": False,
                    })

        # Re-index globally
        for i, info in enumerate(results, 1):
            info["index"] = i

        return results
