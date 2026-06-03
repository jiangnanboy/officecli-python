"""
Word equations (OMML) extension.

Adds Office Math ML equations to Word documents. Supports a LaTeX-like
syntax that is converted to OOXML Office Math Markup Language (OMML).
"""

from __future__ import annotations

import re
from typing import TYPE_CHECKING, Any

from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml
from lxml import etree

from ...core.exceptions import (
    CliException,
    InvalidValueException,
    NotFoundException,
)

if TYPE_CHECKING:
    from docx.document import Document

# OMML namespace
_M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"


def _m_qn(tag: str) -> str:
    """Create a namespace-qualified name for an OMML element."""
    return f"{{{_M_NS}}}{tag}"


class WordEquationHelper:
    """Manage Word equations (Office Math ML).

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

    # ------------------------------------------------------------------
    # Public API
    # ------------------------------------------------------------------

    def add_equation(
        self,
        paragraph_path: str,
        equation_text: str,
        display_mode: bool = False,
    ) -> str:
        """Add an OMML equation to a paragraph.

        Parameters
        ----------
        paragraph_path :
            Path to the target paragraph (equation is appended).
        equation_text :
            LaTeX-like notation.  Supported constructs:

            * Simple: ``"x = a + b"``, ``"x^2 + y^2 = z^2"``
            * Fractions: ``"\\frac{a}{b}"``
            * Square root: ``"\\sqrt{x}"``, ``"\\sqrt[3]{x}"``
            * Sum/Integral/Product: ``"\\sum_{i=1}^{n} x_i"``
            * Subscript/superscript: ``"x_{i}^{2}"``, ``"a^n"``
            * Greek letters: ``"\\alpha"``, ``"\\beta"``, ``"\\pi"``, etc.
            * Operators: ``"\\pm"``, ``"\\times"``, ``"\\neq"`` etc.
        display_mode :
            If *True*, creates a display (block) equation using
            ``<m:oMathPara>``.  Default creates an inline equation.

        Returns the path of the containing paragraph.
        """
        if not equation_text or not equation_text.strip():
            raise InvalidValueException(
                equation_text, reason="equation text cannot be empty"
            )

        omml_xml = self._latex_to_omml(equation_text)

        if display_mode:
            full_xml = (
                f'<m:oMathPara '
                f'xmlns:m="{_M_NS}" '
                f'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                f'<m:oMathParaPr><m:jc m:val="center"/></m:oMathParaPr>'
                f'{omml_xml}'
                f'</m:oMathPara>'
            )
        else:
            full_xml = (
                f'<m:oMath '
                f'xmlns:m="{_M_NS}" '
                f'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                f'{omml_xml}'
                f'</m:oMath>'
            )

        para = self._navigate_paragraph(paragraph_path)
        run = parse_xml(f'<w:r {nsdecls("w")}></w:r>')
        omml_element = etree.fromstring(full_xml)
        run.append(omml_element)
        para.append(run)

        return paragraph_path

    def remove_equation(self, path: str) -> None:
        """Remove an equation at the specified path.

        ``"/body/p[N]"`` removes all equations from paragraph N.
        ``"/body/p[N]/eq[M]"`` removes the M-th equation (1-based).
        """
        eq_idx: int | None = None
        m = re.search(r"/eq\[(\d+)\]$", path)
        if m:
            eq_idx = int(m.group(1))
            para_path = path[: m.start()]
        else:
            para_path = path

        para = self._navigate_paragraph(para_path)
        equations = self._find_equations_in_paragraph(para)

        if eq_idx is not None:
            if eq_idx < 1 or eq_idx > len(equations):
                raise NotFoundException(
                    path,
                    f"Equation index {eq_idx} out of range "
                    f"(1-{len(equations)})",
                )
            target = equations[eq_idx - 1]
        elif equations:
            target = equations[0]
        else:
            raise NotFoundException(path, "No equations found")

        parent = target.getparent()
        if parent is not None:
            grandparent = parent.getparent()
            if grandparent is not None:
                grandparent.remove(parent)

    def list_equations(self) -> list[dict]:
        """List all equations in the document.

        Returns a list of dicts with *path*, *display_mode*, *text*.
        """
        result: list[dict] = []
        para_idx = 0

        for element in self._doc.element.body:
            if element.tag != qn("w:p"):
                continue
            para_idx += 1
            equations = self._find_equations_in_paragraph(element)

            for ei, eq in enumerate(equations, 1):
                text = self._extract_equation_text(eq)
                parent = eq.getparent()
                display = False
                if parent is not None:
                    gp = parent.getparent()
                    if gp is not None and gp.tag == _m_qn("oMathPara"):
                        display = True

                result.append({
                    "path": f"/body/p[{para_idx}]/eq[{ei}]",
                    "paragraph_path": f"/body/p[{para_idx}]",
                    "display_mode": display,
                    "text": text,
                })

        return result

    # ------------------------------------------------------------------
    # LaTeX -> OMML conversion
    # ------------------------------------------------------------------

    def _latex_to_omml(self, latex: str) -> str:
        """Convert LaTeX-like equation text to OMML XML fragment."""
        s = latex.strip()
        tokens = self._tokenize_latex(s)
        omml_parts: list[str] = []

        i = 0
        while i < len(tokens):
            tok = tokens[i]

            if tok == r"\frac":
                num, i = self._read_braced_arg(tokens, i + 1)
                den, i = self._read_braced_arg(tokens, i)
                omml_parts.append(
                    f'<m:f><m:fPr><m:numPr><m:chr m:val="/"/></m:numPr></m:fPr>'
                    f'<m:num>{self._latex_to_omml(num)}</m:num>'
                    f'<m:den>{self._latex_to_omml(den)}</m:den></m:f>'
                )

            elif tok == r"\sqrt":
                if i + 1 < len(tokens) and tokens[i + 1] == "[":
                    i += 1
                    deg_str, i = self._read_bracket_arg(tokens, i)
                    base, i = self._read_braced_arg(tokens, i)
                    omml_parts.append(
                        f'<m:rad><m:radPr><m:degHide m:val="0"/></m:radPr>'
                        f'<m:deg>{self._latex_to_omml(deg_str)}</m:deg>'
                        f'<m:e>{self._latex_to_omml(base)}</m:e></m:rad>'
                    )
                else:
                    base, i = self._read_braced_arg(tokens, i + 1)
                    omml_parts.append(
                        f'<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr>'
                        f'<m:deg><m:r><m:t> </m:t></m:r></m:deg>'
                        f'<m:e>{self._latex_to_omml(base)}</m:e></m:rad>'
                    )

            elif tok in (r"\sum", r"\prod", r"\int"):
                cmd = tok
                has_limits = False
                lower = ""
                if i + 1 < len(tokens) and tokens[i + 1] == "_":
                    has_limits = True
                    i += 2
                    if i < len(tokens) and tokens[i] == "{":
                        lower, i = self._read_braced_arg(tokens, i)
                    elif i < len(tokens):
                        lower = tokens[i]
                        i += 1

                upper = ""
                if i < len(tokens) and tokens[i] == "^":
                    i += 1
                    if i < len(tokens) and tokens[i] == "{":
                        upper, i = self._read_braced_arg(tokens, i)
                    elif i < len(tokens):
                        upper = tokens[i]
                        i += 1

                op_map = {
                    r"\sum": ("∑", "sum"),
                    r"\prod": ("∏", "prod"),
                    r"\int": ("∫", "int"),
                }
                symbol, _ = op_map.get(cmd, ("∑", "nary"))

                nary_xml = (
                    f'<m:nary><m:naryPr>'
                    f'<m:chr m:val="{symbol}"/>'
                    f'<m:limLoc m:val="subSup"/>'
                    f'</m:naryPr>'
                    f'<m:sub>{self._latex_to_omml(lower)}</m:sub>'
                    f'<m:sup>{self._latex_to_omml(upper)}</m:sup>'
                    f'<m:e>'
                )

                if i < len(tokens) and tokens[i] == "{":
                    body, i = self._read_braced_arg(tokens, i)
                elif i < len(tokens):
                    body = tokens[i]
                    i += 1
                else:
                    body = ""

                nary_xml += f'{self._latex_to_omml(body)}</m:e></m:nary>'
                omml_parts.append(nary_xml)

            elif tok == "_":
                i += 1
                if i < len(tokens) and tokens[i] == "{":
                    sub, i = self._read_braced_arg(tokens, i)
                elif i < len(tokens):
                    sub = tokens[i]
                    i += 1
                else:
                    sub = ""
                sup = ""
                if i < len(tokens) and tokens[i] == "^":
                    i += 1
                    if i < len(tokens) and tokens[i] == "{":
                        sup, i = self._read_braced_arg(tokens, i)
                    elif i < len(tokens):
                        sup = tokens[i]
                        i += 1

                base_text = omml_parts.pop() if omml_parts else ""
                omml_parts.append(
                    f'<m:sSubSup><m:sSubSupPr>'
                    f'<m:ctrlPr/></m:sSubSupPr>'
                    f'<m:e>{base_text}</m:e>'
                    f'<m:sub>{self._latex_to_omml(sub)}</m:sub>'
                    f'<m:sup>{self._latex_to_omml(sup) if sup else "<m:r><m:t/></m:r>"}</m:sup>'
                    f'</m:sSubSup>'
                )

            elif tok == "^":
                i += 1
                if i < len(tokens) and tokens[i] == "{":
                    sup, i = self._read_braced_arg(tokens, i)
                elif i < len(tokens):
                    sup = tokens[i]
                    i += 1
                else:
                    sup = ""

                base_text = omml_parts.pop() if omml_parts else ""
                omml_parts.append(
                    f'<m:sSup><m:sSupPr><m:ctrlPr/></m:sSupPr>'
                    f'<m:e>{base_text}</m:e>'
                    f'<m:sup>{self._latex_to_omml(sup)}</m:sup>'
                    f'</m:sSup>'
                )

            elif tok.startswith("\\"):
                result = self._handle_latex_command(tok)
                if result is not None:
                    omml_parts.append(result)
                else:
                    omml_parts.append(
                        f'<m:r><m:t>{tok}</m:t></m:r>'
                    )
                i += 1

            elif tok == "{":
                inner, i = self._read_braced_arg(tokens, i)
                omml_parts.append(
                    f'<m:d><m:dPr><m:begChr m:val="("/>'
                    f'<m:endChr m:val=")"/></m:dPr>'
                    f'<m:e>{self._latex_to_omml(inner)}</m:e></m:d>'
                )

            elif tok in ("&", "\\\\", " ", ""):
                i += 1

            else:
                escaped = tok.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
                omml_parts.append(
                    f'<m:r><m:t xml:space="preserve">{escaped}</m:t></m:r>'
                )
                i += 1

        return "".join(omml_parts)

    def _handle_latex_command(self, cmd: str) -> str | None:
        """Handle a single LaTeX command -> OMML XML or None."""
        greek_map = {
            r"\alpha": "α", r"\beta": "β", r"\gamma": "γ", r"\delta": "δ",
            r"\epsilon": "ε", r"\varepsilon": "ε", r"\zeta": "ζ",
            r"\eta": "η", r"\theta": "θ", r"\vartheta": "ϑ",
            r"\iota": "ι", r"\kappa": "κ", r"\lambda": "λ",
            r"\mu": "μ", r"\nu": "ν", r"\xi": "ξ",
            r"\pi": "π", r"\varpi": "ϖ", r"\rho": "ρ",
            r"\sigma": "σ", r"\varsigma": "ς", r"\tau": "τ",
            r"\upsilon": "υ", r"\phi": "φ", r"\varphi": "ϕ",
            r"\chi": "χ", r"\psi": "ψ", r"\omega": "ω",
            r"\Gamma": "Γ", r"\Delta": "Δ", r"\Theta": "Θ",
            r"\Lambda": "Λ", r"\Xi": "Ξ", r"\Pi": "Π",
            r"\Sigma": "Σ", r"\Upsilon": "Υ", r"\Phi": "Φ",
            r"\Psi": "Ψ", r"\Omega": "Ω",
            r"\pm": "±", r"\mp": "∓", r"\times": "×", r"\div": "÷",
            r"\cdot": "·", r"\leq": "≤", r"\geq": "≥",
            r"\neq": "≠", r"\approx": "≈", r"\equiv": "≡",
            r"\infty": "∞", r"\partial": "∂", r"\nabla": "∇",
            r"\in": "∈", r"\notin": "∉", r"\subset": "⊂",
            r"\supset": "⊃", r"\cup": "∪", r"\cap": "∩",
            r"\forall": "∀", r"\exists": "∃", r"\rightarrow": "→",
            r"\leftarrow": "←", r"\Rightarrow": "⇒", r"\Leftarrow": "⇐",
            r"\leftrightarrow": "↔", r"\to": "→", r"\gets": "←",
            r"\quad": "    ", r"\qquad": "        ", r"\,": " ", r"\;": "  ",
        }

        if cmd in greek_map:
            char = greek_map[cmd]
            return f'<m:r><m:t>{char}</m:t></m:r>'
        return None

    @staticmethod
    def _tokenize_latex(s: str) -> list[str]:
        """Tokenize a LaTeX-like equation string."""
        tokens: list[str] = []
        i = 0
        n = len(s)

        while i < n:
            c = s[i]

            if c == '\\':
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
                j = i
                while j < n and s[j] not in '\\{}_^& []':
                    if s[j:j+2] == '\\\\':
                        break
                    j += 1
                if j > i:
                    tokens.append(s[i:j])
                i = j

        return tokens

    def _read_braced_arg(self, tokens: list[str], start: int) -> tuple[str, int]:
        """Read a ``{...}`` argument starting at *start*."""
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

    def _read_bracket_arg(self, tokens: list[str], start: int) -> tuple[str, int]:
        """Read a ``[...]`` argument starting at *start*."""
        if start >= len(tokens) or tokens[start] != "[":
            return "", start

        content_parts: list[str] = []
        i = start + 1

        while i < len(tokens):
            if tokens[i] == "]":
                return " ".join(content_parts), i + 1
            content_parts.append(tokens[i])
            i += 1

        return " ".join(content_parts), i

    # ------------------------------------------------------------------
    # Equation detection and extraction
    # ------------------------------------------------------------------

    def _find_equations_in_paragraph(
        self, para: etree._Element
    ) -> list[etree._Element]:
        """Find all ``<m:oMath>`` elements in a paragraph."""
        return list(para.iter(_m_qn("oMath")))

    @staticmethod
    def _extract_equation_text(element: etree._Element) -> str:
        """Extract text content from an OMML element."""
        parts: list[str] = []
        for t in element.iter(_m_qn("t")):
            if t.text:
                parts.append(t.text)
        return "".join(parts).strip()

    # ------------------------------------------------------------------
    # Path navigation
    # ------------------------------------------------------------------

    def _navigate_paragraph(self, path: str) -> etree._Element:
        """Navigate to a paragraph element by path string."""
        parts = [p for p in path.split("/") if p]
        if not parts:
            raise InvalidValueException(path, "empty path")

        current: etree._Element | None = None

        if parts[0] == "body":
            current = self._doc.element.body
            parts = parts[1:]
        else:
            current = self._doc.element.body

        for seg in parts:
            if current is None:
                raise NotFoundException(path)

            m = re.match(r"tbl\[(\d+)\]", seg)
            if m:
                idx = int(m.group(1))
                children = [c for c in current if c.tag == qn("w:tbl")]
                if not children or idx < 1 or idx > len(children):
                    raise NotFoundException(path)
                current = children[idx - 1]
                continue

            m = re.match(r"tr\[(\d+)\]", seg)
            if m:
                idx = int(m.group(1))
                children = [c for c in current if c.tag == qn("w:tr")]
                if not children or idx < 1 or idx > len(children):
                    raise NotFoundException(path)
                current = children[idx - 1]
                continue

            m = re.match(r"tc\[(\d+)\]", seg)
            if m:
                idx = int(m.group(1))
                children = [c for c in current if c.tag == qn("w:tc")]
                if not children or idx < 1 or idx > len(children):
                    raise NotFoundException(path)
                current = children[idx - 1]
                continue

            m = re.match(r"p\[(\d+)\]", seg)
            if m:
                idx = int(m.group(1))
                children = [c for c in current if c.tag == qn("w:p")]
                if not children or idx < 1 or idx > len(children):
                    raise NotFoundException(path)
                return children[idx - 1]

            raise InvalidValueException(path, f"bad segment: {seg}")

        raise NotFoundException(path)
