"""
Excel formula evaluator for OfficeCLI.

Provides a comprehensive evaluator that supports 130+ Excel functions
including arithmetic, string, date/time, logical, lookup, statistical,
financial, and information functions.  Cell references (``A1``, ``$B$2``)
are resolved from a caller-supplied ``cell_refs`` dictionary.

The evaluator uses a recursive-descent parser with proper operator precedence
and is self-contained (no external formula parsing library required).
"""

from __future__ import annotations

import datetime as _dt
import math
import re
from enum import Enum, auto
from typing import Any, Callable, Dict, List, Optional, Sequence, Tuple, Union

from .exceptions import InvalidValueException

# ---------------------------------------------------------------------------
# Token types
# ---------------------------------------------------------------------------

class _TokType(Enum):
    NUMBER = auto()
    STRING = auto()
    BOOL = auto()
    CELL_REF = auto()     # e.g. A1, $B$2
    RANGE_REF = auto()    # e.g. A1:B5
    NAME = auto()         # identifier / function name
    OP = auto()           # operator: +, -, *, /, ^, &, =, <, >, <=, >=, <>
    LPAREN = auto()
    RPAREN = auto()
    COMMA = auto()
    COLON = auto()
    SEMICOLON = auto()
    PERCENT = auto()      # trailing %
    EOF = auto()


class _Token:
    __slots__ = ("type", "value")

    def __init__(self, type_: _TokType, value: Any = None) -> None:
        self.type = type_
        self.value = value

    def __repr__(self) -> str:
        return f"Token({self.type}, {self.value!r})"


# ---------------------------------------------------------------------------
# Tokeniser
# ---------------------------------------------------------------------------

_CELL_RE = re.compile(r"^(\$?[A-Za-z]+\$?\d+)$")
_RANGE_RE = re.compile(r"^(\$?[A-Za-z]+\$?\d+):(\$?[A-Za-z]+\$?\d+)$")


def _tokenise(formula: str) -> List[_Token]:
    """Break an Excel formula string into a list of tokens."""
    tokens: List[_Token] = []
    i = 0
    n = len(formula)

    while i < n:
        ch = formula[i]

        # Whitespace
        if ch in " \t\r\n":
            i += 1
            continue

        # Number
        if ch.isdigit() or (ch == "." and i + 1 < n and formula[i + 1].isdigit()):
            start = i
            has_dot = False
            while i < n and (formula[i].isdigit() or (formula[i] == "." and not has_dot)):
                if formula[i] == ".":
                    has_dot = True
                i += 1
            # Scientific notation
            if i < n and formula[i] in ("e", "E"):
                i += 1
                if i < n and formula[i] in ("+", "-"):
                    i += 1
                while i < n and formula[i].isdigit():
                    i += 1
            text = formula[start:i]
            tokens.append(_Token(_TokType.NUMBER, float(text) if ("." in text or "e" in text.lower()) else int(text)))
            continue

        # String literal "..."
        if ch == '"':
            i += 1
            start = i
            parts: List[str] = []
            while i < n:
                if formula[i] == '"':
                    if i + 1 < n and formula[i + 1] == '"':
                        parts.append(formula[start:i])
                        i += 2
                        start = i
                        continue
                    break
                i += 1
            parts.append(formula[start:i])
            tokens.append(_Token(_TokType.STRING, "".join(parts)))
            i += 1  # skip closing "
            continue

        # Identifier / function name / cell ref / boolean
        if ch.isalpha() or ch == "_":
            start = i
            while i < n and (formula[i].isalnum() or formula[i] in ("_", "$")):
                i += 1
            word = formula[start:i]

            # Check for range A1:B2
            if i < n and formula[i] == ":":
                range_rest_start = i + 1
                j = range_rest_start
                while j < n and (formula[j].isalnum() or formula[j] == "$"):
                    j += 1
                range_text = formula[start:j]
                if _RANGE_RE.match(range_text):
                    tokens.append(_Token(_TokType.RANGE_REF, range_text))
                    i = j
                    continue

            # Boolean
            if word.upper() in ("TRUE", "FALSE"):
                tokens.append(_Token(_TokType.BOOL, word.upper() == "TRUE"))
                continue

            # Cell reference
            if _CELL_RE.match(word):
                tokens.append(_Token(_TokType.CELL_REF, word.upper()))
                continue

            # Name / function
            tokens.append(_Token(_TokType.NAME, word.upper()))
            continue

        # Two-character operators
        if i + 1 < n:
            two = formula[i : i + 2]
            if two in ("<=", ">=", "<>"):
                tokens.append(_Token(_TokType.OP, two))
                i += 2
                continue

        # Single-character operators and punctuation
        if ch == "+":
            tokens.append(_Token(_TokType.OP, "+"))
            i += 1
        elif ch == "-":
            # Unary minus is handled by the parser
            tokens.append(_Token(_TokType.OP, "-"))
            i += 1
        elif ch == "*":
            tokens.append(_Token(_TokType.OP, "*"))
            i += 1
        elif ch == "/":
            tokens.append(_Token(_TokType.OP, "/"))
            i += 1
        elif ch == "^":
            tokens.append(_Token(_TokType.OP, "^"))
            i += 1
        elif ch == "&":
            tokens.append(_Token(_TokType.OP, "&"))
            i += 1
        elif ch == "=":
            tokens.append(_Token(_TokType.OP, "="))
            i += 1
        elif ch == "<":
            tokens.append(_Token(_TokType.OP, "<"))
            i += 1
        elif ch == ">":
            tokens.append(_Token(_TokType.OP, ">"))
            i += 1
        elif ch == "%":
            tokens.append(_Token(_TokType.PERCENT))
            i += 1
        elif ch == "(":
            tokens.append(_Token(_TokType.LPAREN))
            i += 1
        elif ch == ")":
            tokens.append(_Token(_TokType.RPAREN))
            i += 1
        elif ch == ",":
            tokens.append(_Token(_TokType.COMMA))
            i += 1
        elif ch == ";":
            tokens.append(_Token(_TokType.SEMICOLON))
            i += 1
        elif ch == ":":
            tokens.append(_Token(_TokType.COLON))
            i += 1
        else:
            raise InvalidValueException(formula, reason=f"Unexpected character at position {i}: {ch!r}")
            i += 1

    tokens.append(_Token(_TokType.EOF))
    return tokens


# ---------------------------------------------------------------------------
# Parser / evaluator
# ---------------------------------------------------------------------------

class _Parser:
    """Recursive-descent parser for Excel formula expressions."""

    def __init__(self, tokens: List[_Token], cell_refs: Dict[str, Any]) -> None:
        self.tokens = tokens
        self.pos = 0
        self.cell_refs = cell_refs

    # -- helpers --

    def _peek(self) -> _Token:
        return self.tokens[self.pos]

    def _advance(self) -> _Token:
        tok = self.tokens[self.pos]
        if tok.type != _TokType.EOF:
            self.pos += 1
        return tok

    def _expect(self, type_: _TokType) -> _Token:
        tok = self._advance()
        if tok.type != type_:
            raise InvalidValueException(
                "",
                reason=f"Expected {type_}, got {tok.type} ({tok.value!r})",
            )
        return tok

    # -- reference helpers --

    def _resolve_ref(self, ref: str) -> Any:
        """Look up a cell reference in the provided cell_refs dict."""
        # Strip $ signs for lookup
        key = ref.replace("$", "")
        return self.cell_refs.get(key, 0)

    def _resolve_range(self, range_str: str) -> List[Any]:
        """Expand a range like 'A1:B3' into a flat list of cell values."""
        # For simplicity, we look for matching keys in cell_refs
        # A more complete implementation would compute all cells in the range.
        parts = range_str.split(":")
        if len(parts) != 2:
            return [self._resolve_ref(range_str)]

        start_col = re.sub(r"\d", "", parts[0].replace("$", "")).upper()
        start_row = int(re.sub(r"[A-Za-z]", "", parts[0].replace("$", "")))
        end_col = re.sub(r"\d", "", parts[1].replace("$", "")).upper()
        end_row = int(re.sub(r"[A-Za-z]", "", parts[1].replace("$", "")))

        def _col_index(col: str) -> int:
            idx = 0
            for ch in col:
                idx = idx * 26 + (ord(ch) - ord("A") + 1)
            return idx

        def _col_letter(idx: int) -> str:
            result = ""
            while idx > 0:
                idx -= 1
                result = chr(idx % 26 + ord("A")) + result
                idx //= 26
            return result

        values: List[Any] = []
        for r in range(start_row, end_row + 1):
            for c in range(_col_index(start_col), _col_index(end_col) + 1):
                key = f"{_col_letter(c)}{r}"
                val = self.cell_refs.get(key, 0)
                values.append(val)
        return values

    # -- grammar rules (precedence from low to high) --

    def parse(self) -> Any:
        result = self._expr()
        if self._peek().type != _TokType.EOF:
            raise InvalidValueException(
                "",
                reason=f"Unexpected token after expression: {self._peek()}",
            )
        return result

    def _expr(self) -> Any:
        """expr = comparison ((= | < | > | <= | >= | <>) comparison)*"""
        left = self._comparison()
        while self._peek().type == _TokType.OP and self._peek().value in ("=", "<", ">", "<=", "<>"):
            op = self._advance().value
            right = self._comparison()
            left = _apply_binop(op, left, right)
        return left

    def _comparison(self) -> Any:
        """comparison = concat (& concat)*"""
        left = self._concat()
        while self._peek().type == _TokType.OP and self._peek().value == "&":
            self._advance()
            right = self._concat()
            left = str(left) + str(right)
        return left

    def _concat(self) -> Any:
        """concat = addition ((+ | -) addition)*"""
        left = self._addition()
        while self._peek().type == _TokType.OP and self._peek().value in ("+", "-"):
            op = self._advance().value
            right = self._addition()
            left = _apply_binop(op, left, right)
        return left

    def _addition(self) -> Any:
        """addition = multiplication ((* | /) multiplication)*"""
        left = self._multiplication()
        while self._peek().type == _TokType.OP and self._peek().value in ("*", "/"):
            op = self._advance().value
            right = self._multiplication()
            left = _apply_binop(op, left, right)
        return left

    def _multiplication(self) -> Any:
        """multiplication = power (^ power)*"""
        left = self._power()
        while self._peek().type == _TokType.OP and self._peek().value == "^":
            self._advance()
            right = self._power()
            left = _apply_binop("^", left, right)
        return left

    def _power(self) -> Any:
        """power = unary (%)?"""
        val = self._unary()
        while self._peek().type == _TokType.PERCENT:
            self._advance()
            val = _to_num(val) / 100.0
        return val

    def _unary(self) -> Any:
        """unary = (+ | -) unary | primary"""
        if self._peek().type == _TokType.OP and self._peek().value == "-":
            self._advance()
            return -_to_num(self._unary())
        if self._peek().type == _TokType.OP and self._peek().value == "+":
            self._advance()
            return _to_num(self._unary())
        return self._primary()

    def _primary(self) -> Any:
        """primary = NUMBER | STRING | BOOL | cell_ref | range_ref | NAME(args) | ( expr )"""
        tok = self._peek()

        if tok.type == _TokType.NUMBER:
            self._advance()
            return tok.value

        if tok.type == _TokType.STRING:
            self._advance()
            return tok.value

        if tok.type == _TokType.BOOL:
            self._advance()
            return tok.value

        if tok.type == _TokType.CELL_REF:
            self._advance()
            return self._resolve_ref(tok.value)

        if tok.type == _TokType.RANGE_REF:
            self._advance()
            return self._resolve_range(tok.value)

        if tok.type == _TokType.NAME:
            self._advance()
            name = tok.value

            # Function call?
            if self._peek().type == _TokType.LPAREN:
                self._advance()  # consume (
                args = self._arg_list()
                self._expect(_TokType.RPAREN)
                return _dispatch_function(name, args, self.cell_refs)

            # Named range / constant
            # Check if it's a known named constant
            constants: Dict[str, Any] = {"PI": math.pi, "TRUE": True, "FALSE": False}
            if name in constants:
                return constants[name]
            # Try as cell reference (e.g. named range without $)
            return self._resolve_ref(name)

        if tok.type == _TokType.LPAREN:
            self._advance()
            val = self._expr()
            self._expect(_TokType.RPAREN)
            return val

        raise InvalidValueException(
            "",
            reason=f"Unexpected token: {tok}",
        )

    def _arg_list(self) -> List[Any]:
        """Parse a comma-separated list of arguments."""
        args: List[Any] = []
        if self._peek().type == _TokType.RPAREN:
            return args

        args.append(self._expr())
        while self._peek().type in (_TokType.COMMA, _TokType.SEMICOLON):
            self._advance()
            args.append(self._expr())

        return args


# ---------------------------------------------------------------------------
# Helper functions
# ---------------------------------------------------------------------------

def _to_num(val: Any) -> float:
    """Convert a value to a number.  Booleans -> 1/0, strings -> attempt float."""
    if isinstance(val, bool):
        return 1.0 if val else 0.0
    if isinstance(val, (int, float)):
        return float(val)
    if isinstance(val, str):
        val = val.strip().replace(",", "").replace(" ", "")
        if val.endswith("%"):
            try:
                return float(val[:-1]) / 100.0
            except ValueError:
                return 0.0
        try:
            return float(val)
        except ValueError:
            return 0.0
    return 0.0


def _to_str(val: Any) -> str:
    if isinstance(val, bool):
        return "TRUE" if val else "FALSE"
    if isinstance(val, float):
        if val == int(val) and not math.isinf(val):
            return str(int(val))
        return str(val)
    return str(val)


def _flatten(args: List[Any]) -> List[Any]:
    """Flatten args that may contain nested lists (from range refs)."""
    result: List[Any] = []
    for a in args:
        if isinstance(a, (list, tuple)):
            result.extend(_flatten(list(a)))
        else:
            result.append(a)
    return result


def _apply_binop(op: str, left: Any, right: Any) -> Any:
    """Apply a binary operator.

    When one operand is a list and the other is a scalar, the operation
    is applied element-wise, returning a list of results (needed for
    dynamic-array functions like FILTER).
    """
    # Element-wise broadcasting for list vs scalar (or list vs list)
    left_is_list = isinstance(left, list)
    right_is_list = isinstance(right, list)

    if left_is_list or right_is_list:
        # Normalise to two lists of equal length
        ll = left if isinstance(left, list) else [left]
        rl = right if isinstance(right, list) else [right]
        length = max(len(ll), len(rl))
        # Pad shorter list by repeating the last element
        if len(ll) < length:
            ll = ll + [ll[-1]] * (length - len(ll))
        if len(rl) < length:
            rl = rl + [rl[-1]] * (length - len(rl))
        return [_apply_binop(op, l, r) for l, r in zip(ll, rl)]

    if op == "&":
        return str(left) + str(right)

    if op in ("=", "<", ">", "<=", "<>"):
        # Comparison with type coercion
        if isinstance(left, str) or isinstance(right, str):
            ls, rs = _to_str(left), _to_str(right)
            if op == "=":
                return ls.upper() == rs.upper()
            if op == "<>":
                return ls.upper() != rs.upper()
            if op == "<":
                return ls.upper() < rs.upper()
            if op == ">":
                return ls.upper() > rs.upper()
            if op == "<=":
                return ls.upper() <= rs.upper()
            # >=
            return ls.upper() >= rs.upper()

        ln, rn = _to_num(left), _to_num(right)
        if op == "=":
            return ln == rn
        if op == "<>":
            return ln != rn
        if op == "<":
            return ln < rn
        if op == ">":
            return ln > rn
        if op == "<=":
            return ln <= rn
        return ln >= rn

    # Arithmetic
    ln, rn = _to_num(left), _to_num(right)
    if op == "+":
        return ln + rn
    if op == "-":
        return ln - rn
    if op == "*":
        return ln * rn
    if op == "/":
        return 0.0 if rn == 0 else (ln / rn)
    if op == "^":
        return ln ** rn
    raise InvalidValueException(op, reason=f"Unknown operator: {op}")


# ---------------------------------------------------------------------------
# Functions
# ---------------------------------------------------------------------------

def _dispatch_function(name: str, args: List[Any], cell_refs: Dict[str, Any]) -> Any:
    """Dispatch a function call to its implementation."""
    fn = _FUNCTIONS.get(name)
    if fn is None:
        raise InvalidValueException(
            name,
            reason=f"Unknown function: {name}",
        )
    return fn(args, cell_refs)


def _register(name: str):
    """Decorator to register a formula function."""
    def decorator(fn):
        _FUNCTIONS[name] = fn
        return fn
    return decorator


_FUNCTIONS: Dict[str, Callable[[List[Any], Dict[str, Any]], Any]] = {}


# ---- Math / Statistical (core aggregation) ----

@_register("SUM")
def _fn_sum(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return sum(_to_num(v) for v in _flatten(args))

@_register("AVERAGE")
@_register("AVG")
def _fn_average(args: List[Any], _cr: Dict[str, Any]) -> Any:
    nums = [_to_num(v) for v in _flatten(args)]
    return sum(nums) / len(nums) if nums else 0.0

@_register("COUNT")
def _fn_count(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return sum(1 for v in _flatten(args) if isinstance(v, (int, float)) and not isinstance(v, bool))

@_register("COUNTA")
def _fn_counta(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return sum(1 for v in _flatten(args) if v is not None and v != "")

@_register("COUNTBLANK")
def _fn_countblank(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return sum(1 for v in _flatten(args) if v is None or v == "" or v == 0)

@_register("MIN")
def _fn_min(args: List[Any], _cr: Dict[str, Any]) -> Any:
    nums = [_to_num(v) for v in _flatten(args)]
    return min(nums) if nums else 0

@_register("MAX")
def _fn_max(args: List[Any], _cr: Dict[str, Any]) -> Any:
    nums = [_to_num(v) for v in _flatten(args)]
    return max(nums) if nums else 0

@_register("MEDIAN")
def _fn_median(args: List[Any], _cr: Dict[str, Any]) -> Any:
    nums = sorted(_to_num(v) for v in _flatten(args))
    if not nums:
        return 0
    n = len(nums)
    mid = n // 2
    if n % 2 == 0:
        return (nums[mid - 1] + nums[mid]) / 2
    return nums[mid]

@_register("STDEV")
@_register("STDEV.S")
def _fn_stdev(args: List[Any], _cr: Dict[str, Any]) -> Any:
    nums = [_to_num(v) for v in _flatten(args)]
    n = len(nums)
    if n < 2:
        return 0.0
    mean = sum(nums) / n
    variance = sum((x - mean) ** 2 for x in nums) / (n - 1)
    return math.sqrt(variance)

@_register("STDEVP")
@_register("STDEV.P")
def _fn_stdevp(args: List[Any], _cr: Dict[str, Any]) -> Any:
    nums = [_to_num(v) for v in _flatten(args)]
    n = len(nums)
    if n < 1:
        return 0.0
    mean = sum(nums) / n
    variance = sum((x - mean) ** 2 for x in nums) / n
    return math.sqrt(variance)

@_register("VAR")
@_register("VAR.S")
def _fn_var(args: List[Any], _cr: Dict[str, Any]) -> Any:
    nums = [_to_num(v) for v in _flatten(args)]
    n = len(nums)
    if n < 2:
        return 0.0
    mean = sum(nums) / n
    return sum((x - mean) ** 2 for x in nums) / (n - 1)

@_register("VARP")
@_register("VAR.P")
def _fn_varp(args: List[Any], _cr: Dict[str, Any]) -> Any:
    nums = [_to_num(v) for v in _flatten(args)]
    n = len(nums)
    if n < 1:
        return 0.0
    mean = sum(nums) / n
    return sum((x - mean) ** 2 for x in nums) / n

@_register("MODE")
@_register("MODE.SNGL")
def _fn_mode(args: List[Any], _cr: Dict[str, Any]) -> Any:
    nums = [_to_num(v) for v in _flatten(args) if isinstance(v, (int, float)) and not isinstance(v, bool)]
    if not nums:
        return 0.0
    freq: Dict[float, int] = {}
    for n in nums:
        freq[n] = freq.get(n, 0) + 1
    max_freq = max(freq.values())
    for n in nums:
        if freq[n] == max_freq:
            return n
    return nums[0]

@_register("LARGE")
def _fn_large(args: List[Any], _cr: Dict[str, Any]) -> Any:
    nums = sorted((_to_num(v) for v in _flatten(args)), reverse=True)
    k = int(_to_num(args[-1])) if len(args) > 1 else 1
    if k < 1 or k > len(nums):
        raise InvalidValueException("LARGE", reason="k out of range")
    return nums[k - 1]

@_register("SMALL")
def _fn_small(args: List[Any], _cr: Dict[str, Any]) -> Any:
    nums = sorted(_to_num(v) for v in _flatten(args))
    k = int(_to_num(args[-1])) if len(args) > 1 else 1
    if k < 1 or k > len(nums):
        raise InvalidValueException("SMALL", reason="k out of range")
    return nums[k - 1]

@_register("RANK")
@_register("RANK.EQ")
def _fn_rank(args: List[Any], _cr: Dict[str, Any]) -> Any:
    num = _to_num(args[0])
    ref = sorted(_to_num(v) for v in _flatten(args[1:]))
    order = int(_to_num(args[2])) if len(args) > 2 else 0  # 0=desc, 1=asc
    if order == 0:
        ref_sorted = sorted(ref, reverse=True)
    else:
        ref_sorted = sorted(ref)
    rank = 1
    for v in ref_sorted:
        if num == v:
            return rank
        rank += 1
    return len(ref) + 1

@_register("PERCENTILE")
@_register("PERCENTILE.INC")
def _fn_percentile(args: List[Any], _cr: Dict[str, Any]) -> Any:
    nums = sorted(_to_num(v) for v in _flatten(args))
    k = _to_num(args[-1]) if len(args) > 1 else _to_num(args[0])
    if not nums:
        return 0.0
    k = max(0.0, min(1.0, k))
    n = len(nums)
    if n == 1:
        return nums[0]
    idx = k * (n - 1)
    lo = int(math.floor(idx))
    hi = int(math.ceil(idx))
    if lo == hi:
        return nums[lo]
    frac = idx - lo
    return nums[lo] + (nums[hi] - nums[lo]) * frac

@_register("PERCENTRANK")
@_register("PERCENTRANK.INC")
def _fn_percentrank(args: List[Any], _cr: Dict[str, Any]) -> Any:
    nums = sorted(_to_num(v) for v in _flatten(args[1:]))
    x = _to_num(args[0])
    sig = int(_to_num(args[2])) if len(args) > 2 else 3
    if not nums:
        return 0.0
    n = len(nums)
    if x < nums[0]:
        return 0.0
    if x >= nums[-1]:
        return 1.0
    # Find position
    for i in range(n - 1):
        if nums[i] <= x < nums[i + 1]:
            return (i + (x - nums[i]) / (nums[i + 1] - nums[i])) / (n - 1)
    return 0.0

@_register("GEOMEAN")
def _fn_geomean(args: List[Any], _cr: Dict[str, Any]) -> Any:
    nums = [_to_num(v) for v in _flatten(args) if _to_num(v) > 0]
    if not nums:
        return 0.0
    product = 1.0
    for v in nums:
        product *= v
    return product ** (1.0 / len(nums))

@_register("HARMEAN")
def _fn_harmean(args: List[Any], _cr: Dict[str, Any]) -> Any:
    nums = [_to_num(v) for v in _flatten(args) if _to_num(v) > 0]
    if not nums:
        return 0.0
    return len(nums) / sum(1.0 / v for v in nums)


# ---- Math / Trigonometry ----

@_register("ABS")
def _fn_abs(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return abs(_to_num(args[0]))

@_register("SIGN")
def _fn_sign(args: List[Any], _cr: Dict[str, Any]) -> Any:
    n = _to_num(args[0])
    if n > 0:
        return 1
    if n < 0:
        return -1
    return 0

@_register("ROUND")
def _fn_round(args: List[Any], _cr: Dict[str, Any]) -> Any:
    num = _to_num(args[0])
    digits = int(_to_num(args[1])) if len(args) > 1 else 0
    return round(num, digits)

@_register("ROUNDUP")
def _fn_roundup(args: List[Any], _cr: Dict[str, Any]) -> Any:
    import decimal
    num = _to_num(args[0])
    digits = int(_to_num(args[1])) if len(args) > 1 else 0
    d = decimal.Decimal(str(num))
    if digits >= 0:
        result = float(d.quantize(decimal.Decimal(10) ** -digits, rounding=decimal.ROUND_UP))
    else:
        factor = 10 ** (-digits)
        result = math.ceil(num / factor) * factor
    return result

@_register("ROUNDDOWN")
def _fn_rounddown(args: List[Any], _cr: Dict[str, Any]) -> Any:
    import decimal
    num = _to_num(args[0])
    digits = int(_to_num(args[1])) if len(args) > 1 else 0
    d = decimal.Decimal(str(num))
    if digits >= 0:
        result = float(d.quantize(decimal.Decimal(10) ** -digits, rounding=decimal.ROUND_DOWN))
    else:
        factor = 10 ** (-digits)
        result = math.floor(num / factor) * factor
    return result

@_register("INT")
def _fn_int(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return math.floor(_to_num(args[0]))

@_register("TRUNC")
def _fn_trunc(args: List[Any], _cr: Dict[str, Any]) -> Any:
    num = _to_num(args[0])
    digits = int(_to_num(args[1])) if len(args) > 1 else 0
    return round(num, digits) if digits >= 0 else round(num / (10 ** -digits)) * (10 ** -digits)

@_register("MOD")
def _fn_mod(args: List[Any], _cr: Dict[str, Any]) -> Any:
    a, b = _to_num(args[0]), _to_num(args[1])
    if b == 0:
        raise InvalidValueException("MOD", reason="Division by zero")
    # Excel MOD: result has same sign as divisor
    return a - b * math.floor(a / b)

@_register("QUOTIENT")
def _fn_quotient(args: List[Any], _cr: Dict[str, Any]) -> Any:
    a, b = _to_num(args[0]), _to_num(args[1])
    if b == 0:
        raise InvalidValueException("QUOTIENT", reason="Division by zero")
    return int(a // b)

@_register("POWER")
def _fn_power(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return _to_num(args[0]) ** _to_num(args[1])

@_register("SQRT")
def _fn_sqrt(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return math.sqrt(_to_num(args[0]))

@_register("LOG")
def _fn_log(args: List[Any], _cr: Dict[str, Any]) -> Any:
    base = _to_num(args[1]) if len(args) > 1 else 10.0
    return math.log(_to_num(args[0]), base)

@_register("LN")
def _fn_ln(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return math.log(_to_num(args[0]))

@_register("EXP")
def _fn_exp(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return math.exp(_to_num(args[0]))

@_register("PI")
def _fn_pi(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return math.pi

@_register("RAND")
def _fn_rand(args: List[Any], _cr: Dict[str, Any]) -> Any:
    import random
    return random.random()

@_register("RANDBETWEEN")
def _fn_randbetween(args: List[Any], _cr: Dict[str, Any]) -> Any:
    import random
    lo, hi = int(_to_num(args[0])), int(_to_num(args[1]))
    return random.randint(lo, hi)

@_register("CEILING")
@_register("CEILING.MATH")
def _fn_ceiling(args: List[Any], _cr: Dict[str, Any]) -> Any:
    num = _to_num(args[0])
    sig = _to_num(args[1]) if len(args) > 1 else 1.0
    return math.ceil(num / sig) * sig

@_register("FLOOR")
@_register("FLOOR.MATH")
def _fn_floor(args: List[Any], _cr: Dict[str, Any]) -> Any:
    num = _to_num(args[0])
    sig = _to_num(args[1]) if len(args) > 1 else 1.0
    return math.floor(num / sig) * sig

@_register("PRODUCT")
def _fn_product(args: List[Any], _cr: Dict[str, Any]) -> Any:
    nums = [_to_num(v) for v in _flatten(args)]
    result = 1.0
    for n in nums:
        result *= n
    return result

@_register("SUMPRODUCT")
def _fn_sumproduct(args: List[Any], _cr: Dict[str, Any]) -> Any:
    # If multiple array args, element-wise multiply then sum
    if len(args) >= 2:
        arrays = [list(_flatten([a])) for a in args]
        length = max(len(a) for a in arrays)
        total = 0.0
        for i in range(length):
            prod = 1.0
            for arr in arrays:
                prod *= _to_num(arr[i]) if i < len(arr) else 0.0
            total += prod
        return total
    flat = _flatten(args)
    return sum(_to_num(v) for v in flat)

@_register("SUBTOTAL")
def _fn_subtotal(args: List[Any], _cr: Dict[str, Any]) -> Any:
    func_num = int(_to_num(args[0]))
    values = [_to_num(v) for v in _flatten(args[1:])]
    if func_num in (1, 101):
        return sum(values) / len(values) if values else 0
    if func_num in (2, 102):
        return len(values)
    if func_num in (3, 103):
        return len(values)
    if func_num in (4, 104):
        return max(values) if values else 0
    if func_num in (5, 105):
        return min(values) if values else 0
    if func_num in (9, 109):
        return sum(values)
    return 0

# ---- Math: Number theory ----

@_register("FACT")
def _fn_fact(args: List[Any], _cr: Dict[str, Any]) -> Any:
    n = int(_to_num(args[0]))
    if n < 0:
        raise InvalidValueException("FACT", reason="Negative number")
    return float(math.factorial(n))

@_register("COMBIN")
def _fn_combin(args: List[Any], _cr: Dict[str, Any]) -> Any:
    n = int(_to_num(args[0]))
    k = int(_to_num(args[1]))
    if n < 0 or k < 0 or k > n:
        return 0.0
    return float(math.comb(n, k))

@_register("PERMUT")
def _fn_permut(args: List[Any], _cr: Dict[str, Any]) -> Any:
    n = int(_to_num(args[0]))
    k = int(_to_num(args[1]))
    if n < 0 or k < 0 or k > n:
        return 0.0
    return float(math.perm(n, k))

@_register("GCD")
def _fn_gcd(args: List[Any], _cr: Dict[str, Any]) -> Any:
    nums = [int(abs(_to_num(v))) for v in _flatten(args)]
    if not nums:
        return 0
    result = nums[0]
    for n in nums[1:]:
        result = math.gcd(result, n)
    return result

@_register("LCM")
def _fn_lcm(args: List[Any], _cr: Dict[str, Any]) -> Any:
    nums = [int(abs(_to_num(v))) for v in _flatten(args)]
    if not nums:
        return 0
    result = nums[0]
    for n in nums[1:]:
        result = abs(result * n) // math.gcd(result, n) if result and n else 0
    return result

@_register("EVEN")
def _fn_even(args: List[Any], _cr: Dict[str, Any]) -> Any:
    n = _to_num(args[0])
    return math.ceil(n / 2) * 2

@_register("ODD")
def _fn_odd(args: List[Any], _cr: Dict[str, Any]) -> Any:
    n = _to_num(args[0])
    return math.ceil((n - 1) / 2) * 2 + 1 if n >= 0 else math.floor((n + 1) / 2) * 2 - 1

@_register("MROUND")
def _fn_mround(args: List[Any], _cr: Dict[str, Any]) -> Any:
    num = _to_num(args[0])
    mult = _to_num(args[1])
    if mult == 0:
        return 0.0
    return round(num / mult) * mult

# ---- Math: Roman / Arabic numerals ----

_ROMAN_MAP = [
    (1000, "M"), (900, "CM"), (500, "D"), (400, "CD"),
    (100, "C"), (90, "XC"), (50, "L"), (40, "XL"),
    (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I"),
]

@_register("ROMAN")
def _fn_roman(args: List[Any], _cr: Dict[str, Any]) -> Any:
    num = int(_to_num(args[0]))
    form = int(_to_num(args[1])) if len(args) > 1 else 0
    if num < 1 or num > 3999:
        raise InvalidValueException("ROMAN", reason="Number out of range (1-3999)")
    result = ""
    for val, sym in _ROMAN_MAP:
        while num >= val:
            result += sym
            num -= val
    return result

@_register("ARABIC")
def _fn_arabic(args: List[Any], _cr: Dict[str, Any]) -> Any:
    text = _to_str(args[0]).upper()
    roman_values = {"I": 1, "V": 5, "X": 10, "L": 50, "C": 100, "D": 500, "M": 1000}
    total = 0
    prev = 0
    for ch in reversed(text):
        val = roman_values.get(ch, 0)
        if val < prev:
            total -= val
        else:
            total += val
        prev = val
    return total

@_register("BASE")
def _fn_base(args: List[Any], _cr: Dict[str, Any]) -> Any:
    num = int(_to_num(args[0]))
    radix = int(_to_num(args[1]))
    places = int(_to_num(args[2])) if len(args) > 2 else 0
    if radix < 2 or radix > 36:
        raise InvalidValueException("BASE", reason="Radix must be between 2 and 36")
    digits = "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ"
    if num == 0:
        return "0" * max(1, places)
    negative = num < 0
    num = abs(num)
    result = ""
    while num > 0:
        result = digits[num % radix] + result
        num //= radix
    if negative:
        result = "-" + result
    if places > 0:
        result = result.zfill(places)
    return result

@_register("DECIMAL")
def _fn_decimal(args: List[Any], _cr: Dict[str, Any]) -> Any:
    text = _to_str(args[0]).upper()
    radix = int(_to_num(args[1]))
    digits = "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ"
    if radix < 2 or radix > 36:
        raise InvalidValueException("DECIMAL", reason="Radix must be between 2 and 36")
    result = 0
    for ch in text:
        idx = digits.find(ch)
        if idx < 0 or idx >= radix:
            raise InvalidValueException("DECIMAL", reason=f"Invalid digit: {ch}")
        result = result * radix + idx
    return result

# ---- Trigonometry ----

@_register("SIN")
def _fn_sin(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return math.sin(_to_num(args[0]))

@_register("COS")
def _fn_cos(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return math.cos(_to_num(args[0]))

@_register("TAN")
def _fn_tan(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return math.tan(_to_num(args[0]))

@_register("ASIN")
def _fn_asin(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return math.asin(_to_num(args[0]))

@_register("ACOS")
def _fn_acos(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return math.acos(_to_num(args[0]))

@_register("ATAN")
def _fn_atan(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return math.atan(_to_num(args[0]))

@_register("ATAN2")
def _fn_atan2(args: List[Any], _cr: Dict[str, Any]) -> Any:
    x = _to_num(args[0])
    y = _to_num(args[1])
    return math.atan2(y, x)

@_register("SINH")
def _fn_sinh(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return math.sinh(_to_num(args[0]))

@_register("COSH")
def _fn_cosh(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return math.cosh(_to_num(args[0]))

@_register("TANH")
def _fn_tanh(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return math.tanh(_to_num(args[0]))

@_register("ASINH")
def _fn_asinh(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return math.asinh(_to_num(args[0]))

@_register("ACOSH")
def _fn_acosh(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return math.acosh(_to_num(args[0]))

@_register("ATANH")
def _fn_atanh(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return math.atanh(_to_num(args[0]))

@_register("DEGREES")
def _fn_degrees(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return math.degrees(_to_num(args[0]))

@_register("RADIANS")
def _fn_radians(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return math.radians(_to_num(args[0]))


# ---- Conditional Aggregation ----

def _matches_criteria(value: Any, criteria: Any) -> bool:
    """Check if *value* matches an Excel-style criteria string."""
    if criteria is None:
        return value is None
    criteria = str(criteria)

    # Operators: >=, <=, <>
    for prefix in (">=", "<=", "<>"):
        if criteria.startswith(prefix):
            return _apply_binop(prefix, value, criteria[len(prefix):])
    if criteria.startswith(">") and not criteria.startswith(">="):
        return _apply_binop(">", value, criteria[1:])
    if criteria.startswith("<") and not criteria.startswith("<="):
        return _apply_binop("<", value, criteria[1:])
    if criteria.startswith("="):
        return _apply_binop("=", value, criteria[1:])

    # Wildcard matching
    if "*" in criteria or "?" in criteria:
        pattern = "^" + re.escape(criteria).replace(r"\*", ".*").replace(r"\?", ".") + "$"
        return bool(re.match(pattern, str(value), re.IGNORECASE))

    # Exact match
    return _apply_binop("=", value, criteria)


@_register("SUMIF")
def _fn_sumif(args: List[Any], _cr: Dict[str, Any]) -> Any:
    if len(args) >= 3:
        # SUMIF(range, criteria, sum_range)
        range_vals = _flatten([args[0]])
        criteria = args[1]
        sum_vals = _flatten([args[2]])
        total = 0.0
        for i, rv in enumerate(range_vals):
            if _matches_criteria(rv, criteria):
                if i < len(sum_vals):
                    total += _to_num(sum_vals[i])
        return total
    # Basic case: single list + criteria
    if len(args) == 2:
        values = _flatten([args[0]])
        criteria = args[1]
        return sum(_to_num(v) for v in values if _matches_criteria(v, criteria))
    return 0

@_register("SUMIFS")
def _fn_sumifs(args: List[Any], _cr: Dict[str, Any]) -> Any:
    # SUMIFS(sum_range, criteria_range1, criteria1, [criteria_range2, criteria2], ...)
    if len(args) < 3:
        return 0.0
    sum_vals = _flatten([args[0]])
    n_pairs = (len(args) - 1) // 2
    criteria_ranges = [_flatten([args[1 + i * 2]]) for i in range(n_pairs)]
    criteria_list = [args[2 + i * 2] for i in range(n_pairs)]
    total = 0.0
    for i in range(len(sum_vals)):
        match = True
        for cr_idx, crit in enumerate(criteria_list):
            if i >= len(criteria_ranges[cr_idx]) or not _matches_criteria(criteria_ranges[cr_idx][i], crit):
                match = False
                break
        if match:
            total += _to_num(sum_vals[i])
    return total

@_register("COUNTIF")
def _fn_countif(args: List[Any], _cr: Dict[str, Any]) -> Any:
    values = _flatten([args[0]])
    criteria = args[1] if len(args) > 1 else ""
    return sum(1 for v in values if _matches_criteria(v, criteria))

@_register("COUNTIFS")
def _fn_countifs(args: List[Any], _cr: Dict[str, Any]) -> Any:
    # COUNTIFS(criteria_range1, criteria1, [criteria_range2, criteria2], ...)
    if len(args) < 2:
        return 0
    n_pairs = len(args) // 2
    criteria_ranges = [_flatten([args[i * 2]]) for i in range(n_pairs)]
    criteria_list = [args[i * 2 + 1] for i in range(n_pairs)]
    min_len = min(len(cr) for cr in criteria_ranges) if criteria_ranges else 0
    count = 0
    for i in range(min_len):
        match = True
        for cr_idx, crit in enumerate(criteria_list):
            if not _matches_criteria(criteria_ranges[cr_idx][i], crit):
                match = False
                break
        if match:
            count += 1
    return count

@_register("AVERAGEIF")
def _fn_averageif(args: List[Any], _cr: Dict[str, Any]) -> Any:
    values = _flatten([args[0]])
    criteria = args[1] if len(args) > 1 else ""
    avg_values = _flatten([args[2]]) if len(args) > 2 else values
    matched_nums = []
    for i, v in enumerate(values):
        if _matches_criteria(v, criteria):
            if i < len(avg_values):
                matched_nums.append(_to_num(avg_values[i]))
    return sum(matched_nums) / len(matched_nums) if matched_nums else 0.0

@_register("AVERAGEIFS")
def _fn_averageifs(args: List[Any], _cr: Dict[str, Any]) -> Any:
    # AVERAGEIFS(average_range, criteria_range1, criteria1, ...)
    if len(args) < 3:
        return 0.0
    avg_vals = _flatten([args[0]])
    n_pairs = (len(args) - 1) // 2
    criteria_ranges = [_flatten([args[1 + i * 2]]) for i in range(n_pairs)]
    criteria_list = [args[2 + i * 2] for i in range(n_pairs)]
    matched_nums = []
    for i in range(len(avg_vals)):
        match = True
        for cr_idx, crit in enumerate(criteria_list):
            if i >= len(criteria_ranges[cr_idx]) or not _matches_criteria(criteria_ranges[cr_idx][i], crit):
                match = False
                break
        if match:
            matched_nums.append(_to_num(avg_vals[i]))
    return sum(matched_nums) / len(matched_nums) if matched_nums else 0.0

@_register("MAXIFS")
def _fn_maxifs(args: List[Any], _cr: Dict[str, Any]) -> Any:
    # MAXIFS(max_range, criteria_range1, criteria1, ...)
    if len(args) < 3:
        return 0.0
    max_vals = _flatten([args[0]])
    n_pairs = (len(args) - 1) // 2
    criteria_ranges = [_flatten([args[1 + i * 2]]) for i in range(n_pairs)]
    criteria_list = [args[2 + i * 2] for i in range(n_pairs)]
    matched = []
    for i in range(len(max_vals)):
        match = True
        for cr_idx, crit in enumerate(criteria_list):
            if i >= len(criteria_ranges[cr_idx]) or not _matches_criteria(criteria_ranges[cr_idx][i], crit):
                match = False
                break
        if match:
            matched.append(_to_num(max_vals[i]))
    return max(matched) if matched else 0.0

@_register("MINIFS")
def _fn_minifs(args: List[Any], _cr: Dict[str, Any]) -> Any:
    # MINIFS(min_range, criteria_range1, criteria1, ...)
    if len(args) < 3:
        return 0.0
    min_vals = _flatten([args[0]])
    n_pairs = (len(args) - 1) // 2
    criteria_ranges = [_flatten([args[1 + i * 2]]) for i in range(n_pairs)]
    criteria_list = [args[2 + i * 2] for i in range(n_pairs)]
    matched = []
    for i in range(len(min_vals)):
        match = True
        for cr_idx, crit in enumerate(criteria_list):
            if i >= len(criteria_ranges[cr_idx]) or not _matches_criteria(criteria_ranges[cr_idx][i], crit):
                match = False
                break
        if match:
            matched.append(_to_num(min_vals[i]))
    return min(matched) if matched else 0.0


# ---- String functions ----

@_register("CONCATENATE")
@_register("CONCAT")
def _fn_concatenate(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return "".join(_to_str(v) for v in _flatten(args))

@_register("TEXTJOIN")
def _fn_textjoin(args: List[Any], _cr: Dict[str, Any]) -> Any:
    delimiter = _to_str(args[0])
    ignore_empty = bool(args[1]) if len(args) > 1 else False
    texts = []
    for v in _flatten(args[2:]):
        s = _to_str(v)
        if ignore_empty and (s == "" or s is None):
            continue
        texts.append(s)
    return delimiter.join(texts)

@_register("LEFT")
def _fn_left(args: List[Any], _cr: Dict[str, Any]) -> Any:
    s = _to_str(args[0])
    n = int(_to_num(args[1])) if len(args) > 1 else 1
    return s[:n]

@_register("RIGHT")
def _fn_right(args: List[Any], _cr: Dict[str, Any]) -> Any:
    s = _to_str(args[0])
    n = int(_to_num(args[1])) if len(args) > 1 else 1
    return s[-n:] if n > 0 else ""

@_register("MID")
def _fn_mid(args: List[Any], _cr: Dict[str, Any]) -> Any:
    s = _to_str(args[0])
    start = int(_to_num(args[1])) - 1  # 1-based to 0-based
    length = int(_to_num(args[2])) if len(args) > 2 else len(s)
    if start < 0:
        start = 0
    return s[start:start + length]

@_register("LEN")
@_register("LENB")
def _fn_len(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return len(_to_str(args[0]))

@_register("UPPER")
def _fn_upper(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return _to_str(args[0]).upper()

@_register("LOWER")
def _fn_lower(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return _to_str(args[0]).lower()

@_register("TRIM")
def _fn_trim(args: List[Any], _cr: Dict[str, Any]) -> Any:
    # Excel TRIM removes extra spaces (collapse multiple spaces to single)
    return " ".join(_to_str(args[0]).split())

@_register("CLEAN")
def _fn_clean(args: List[Any], _cr: Dict[str, Any]) -> Any:
    # Remove non-printable characters (ASCII 0-31 except 10, 13)
    text = _to_str(args[0])
    return "".join(ch for ch in text if ord(ch) > 31 or ch in ("\n", "\r"))

@_register("PROPER")
def _fn_proper(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return _to_str(args[0]).title()

@_register("SUBSTITUTE")
def _fn_substitute(args: List[Any], _cr: Dict[str, Any]) -> Any:
    text = _to_str(args[0])
    old = _to_str(args[1])
    new = _to_str(args[2])
    if len(args) > 3:
        instance = int(_to_num(args[3]))
        count = 0
        result: List[str] = []
        i = 0
        while i < len(text):
            if text[i:i + len(old)] == old:
                count += 1
                if count == instance:
                    result.append(new)
                else:
                    result.append(old)
                i += len(old)
            else:
                result.append(text[i])
                i += 1
        return "".join(result)
    return text.replace(old, new)

@_register("REPLACE")
def _fn_replace(args: List[Any], _cr: Dict[str, Any]) -> Any:
    text = _to_str(args[0])
    start = int(_to_num(args[1])) - 1  # 1-based
    length = int(_to_num(args[2]))
    new_text = _to_str(args[3])
    if start < 0:
        start = 0
    return text[:start] + new_text + text[start + length:]

@_register("REPT")
def _fn_rept(args: List[Any], _cr: Dict[str, Any]) -> Any:
    text = _to_str(args[0])
    n = int(_to_num(args[1]))
    return text * max(0, n)

@_register("FIND")
def _fn_find(args: List[Any], _cr: Dict[str, Any]) -> Any:
    needle = _to_str(args[0])
    haystack = _to_str(args[1])
    start = int(_to_num(args[2])) - 1 if len(args) > 2 else 0
    result = haystack.upper().find(needle.upper(), start)
    if result == -1:
        raise InvalidValueException("FIND", reason=f"'{needle}' not found")
    return result + 1  # 1-based

@_register("SEARCH")
def _fn_search(args: List[Any], _cr: Dict[str, Any]) -> Any:
    pattern = _to_str(args[0])
    text = _to_str(args[1])
    start = int(_to_num(args[2])) - 1 if len(args) > 2 else 0
    # Convert Excel wildcards to regex
    regex = "^" + re.escape(pattern).replace(r"\*", ".*").replace(r"\?", ".") + "$"
    m = re.search(regex, text[start:], re.IGNORECASE)
    if m:
        return m.start() + start + 1
    raise InvalidValueException("SEARCH", reason="Pattern not found")

@_register("TEXT")
def _fn_text(args: List[Any], _cr: Dict[str, Any]) -> Any:
    value = args[0]
    fmt = _to_str(args[1]) if len(args) > 1 else ""
    if isinstance(value, (int, float)):
        if fmt == "0":
            return str(int(value))
        if "%" in fmt:
            return f"{value:.0%}" if isinstance(value, float) else f"{value/100:.0%}"
        if fmt.startswith("0."):
            decimals = len(fmt) - 2
            return f"{value:.{decimals}f}"
        if "#,##0" in fmt:
            return f"{value:,.0f}"
        if "#,##0.00" in fmt:
            return f"{value:,.2f}"
        return str(value)
    return _to_str(value)

@_register("VALUE")
def _fn_value(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return _to_num(args[0])

@_register("T")
def _fn_t(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return args[0] if isinstance(args[0], str) else ""

@_register("N")
def _fn_n(args: List[Any], _cr: Dict[str, Any]) -> Any:
    if isinstance(args[0], bool):
        return 1 if args[0] else 0
    if isinstance(args[0], (int, float)):
        return args[0]
    if isinstance(args[0], _dt.datetime):
        return args[0].toordinal()
    return 0

@_register("EXACT")
def _fn_exact(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return _to_str(args[0]) == _to_str(args[1])

@_register("FIXED")
def _fn_fixed(args: List[Any], _cr: Dict[str, Any]) -> Any:
    num = _to_num(args[0])
    decimals = int(_to_num(args[1])) if len(args) > 1 else 2
    no_commas = args[2] if len(args) > 2 else False
    fmt = f"{{:,.{decimals}f}}" if not no_commas else f"{{:.{decimals}f}}"
    return fmt.format(num)

@_register("CODE")
def _fn_code(args: List[Any], _cr: Dict[str, Any]) -> Any:
    s = _to_str(args[0])
    return ord(s[0]) if s else 0

@_register("CHAR")
def _fn_char(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return chr(int(_to_num(args[0])))

@_register("NUMBERVALUE")
def _fn_numbervalue(args: List[Any], _cr: Dict[str, Any]) -> Any:
    text = _to_str(args[0])
    decimal_sep = _to_str(args[1]) if len(args) > 1 else "."
    group_sep = _to_str(args[2]) if len(args) > 2 else ","
    cleaned = text.replace(group_sep, "").replace(decimal_sep, ".")
    try:
        return float(cleaned)
    except ValueError:
        return 0.0

@_register("DOLLAR")
def _fn_dollar(args: List[Any], _cr: Dict[str, Any]) -> Any:
    num = _to_num(args[0])
    decimals = int(_to_num(args[1])) if len(args) > 1 else 2
    return f"${num:,.{decimals}f}"


# ---- Logical functions ----

@_register("IF")
def _fn_if(args: List[Any], _cr: Dict[str, Any]) -> Any:
    condition = args[0] if len(args) > 0 else False
    true_val = args[1] if len(args) > 1 else True
    false_val = args[2] if len(args) > 2 else False
    return true_val if condition else false_val

@_register("AND")
def _fn_and(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return all(bool(v) for v in _flatten(args))

@_register("OR")
def _fn_or(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return any(bool(v) for v in _flatten(args))

@_register("XOR")
def _fn_xor(args: List[Any], _cr: Dict[str, Any]) -> Any:
    vals = [bool(v) for v in _flatten(args)]
    return sum(vals) % 2 == 1

@_register("NOT")
def _fn_not(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return not bool(args[0])

@_register("IFERROR")
def _fn_iferror(args: List[Any], _cr: Dict[str, Any]) -> Any:
    try:
        return args[0]
    except Exception:
        return args[1] if len(args) > 1 else ""

@_register("IFNA")
def _fn_ifna(args: List[Any], _cr: Dict[str, Any]) -> Any:
    val = args[0]
    if val is None:
        return args[1] if len(args) > 1 else ""
    return val

@_register("IFS")
def _fn_ifs(args: List[Any], _cr: Dict[str, Any]) -> Any:
    # IFS(cond1, val1, cond2, val2, ...)
    i = 0
    while i < len(args) - 1:
        if args[i]:
            return args[i + 1]
        i += 2
    return ""  # No match

@_register("SWITCH")
def _fn_switch(args: List[Any], _cr: Dict[str, Any]) -> Any:
    expr = args[0]
    i = 1
    while i < len(args) - 1:
        if expr == args[i]:
            return args[i + 1]
        i += 2
    # Default case (if odd number of remaining args)
    if i < len(args):
        return args[i]
    return ""

@_register("TRUE")
def _fn_true(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return True

@_register("FALSE")
def _fn_false(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return False


# ---- Lookup functions ----

@_register("INDEX")
def _fn_index(args: List[Any], _cr: Dict[str, Any]) -> Any:
    # INDEX(array, row_num, [col_num])
    array = list(_flatten([args[0]])) if not isinstance(args[0], list) else list(_flatten(args[0]))
    row_num = int(_to_num(args[1])) - 1  # 1-based
    col_num = int(_to_num(args[2])) - 1 if len(args) > 2 else 0

    # If the array looks 2D (original arg was list of lists)
    if isinstance(args[0], list) and args[0] and isinstance(args[0][0], list):
        matrix = args[0]
        if 0 <= row_num < len(matrix):
            row = matrix[row_num]
            flat_row = list(_flatten([row]))
            if 0 <= col_num < len(flat_row):
                return flat_row[col_num]
        return 0

    # 1D
    if 0 <= row_num < len(array):
        return array[row_num]
    return 0

@_register("MATCH")
def _fn_match(args: List[Any], _cr: Dict[str, Any]) -> Any:
    lookup_val = args[0]
    lookup_array = list(_flatten([args[1]]))
    match_type = int(_to_num(args[2])) if len(args) > 2 else 1

    for i, v in enumerate(lookup_array):
        if match_type == 0:
            # Exact match
            if _apply_binop("=", v, lookup_val):
                return i + 1  # 1-based
        elif match_type == 1:
            # Largest value <= lookup_val (sorted ascending)
            if _to_num(v) <= _to_num(lookup_val):
                return i + 1
        elif match_type == -1:
            # Smallest value >= lookup_val (sorted descending)
            if _to_num(v) >= _to_num(lookup_val):
                return i + 1

    return 0  # Not found

@_register("VLOOKUP")
def _fn_vlookup(args: List[Any], _cr: Dict[str, Any]) -> Any:
    # VLOOKUP(lookup_value, table_array, col_index_num, [range_lookup])
    lookup_val = args[0]
    table = args[1]

    # Normalise table to list of lists
    if isinstance(table, list):
        rows = table
    else:
        rows = [[table]]

    # If it's a flat list, treat as single-column
    if rows and not isinstance(rows[0], (list, tuple)):
        rows = [[r] for r in rows]

    col_idx = int(_to_num(args[2])) - 1 if len(args) > 2 else 0  # 0-based internally
    range_lookup = True
    if len(args) > 3:
        range_lookup = bool(args[3])

    if range_lookup:
        # Approximate match -- find largest value <= lookup_val in first column
        best_row = None
        for row in rows:
            if row and _to_num(row[0]) <= _to_num(lookup_val):
                best_row = row
        if best_row and 0 <= col_idx < len(best_row):
            return best_row[col_idx]
    else:
        # Exact match
        for row in rows:
            if row and _apply_binop("=", row[0], lookup_val):
                if 0 <= col_idx < len(row):
                    return row[col_idx]
                return 0

    return 0  # Not found

@_register("HLOOKUP")
def _fn_hlookup(args: List[Any], _cr: Dict[str, Any]) -> Any:
    lookup_val = args[0]
    table = args[1]
    row_idx = int(_to_num(args[2])) - 1 if len(args) > 2 else 0
    range_lookup = bool(args[3]) if len(args) > 3 else True

    if not isinstance(table, list) or not table:
        return 0

    first_row = table[0] if isinstance(table[0], (list, tuple)) else table

    if range_lookup:
        best_col = None
        for i, v in enumerate(first_row):
            if _to_num(v) <= _to_num(lookup_val):
                best_col = i
        if best_col is not None and 0 <= row_idx < len(table):
            row = table[row_idx]
            if isinstance(row, (list, tuple)) and best_col < len(row):
                return row[best_col]
    else:
        for i, v in enumerate(first_row):
            if _apply_binop("=", v, lookup_val):
                if 0 <= row_idx < len(table):
                    row = table[row_idx]
                    if isinstance(row, (list, tuple)) and i < len(row):
                        return row[i]
                break

    return 0

@_register("XLOOKUP")
def _fn_xlookup(args: List[Any], _cr: Dict[str, Any]) -> Any:
    lookup_val = args[0]
    lookup_array = list(_flatten([args[1]]))
    return_array = list(_flatten([args[2]])) if len(args) > 2 else lookup_array
    if_not_found = args[3] if len(args) > 3 else 0

    for i, v in enumerate(lookup_array):
        if _apply_binop("=", v, lookup_val):
            if i < len(return_array):
                return return_array[i]

    return if_not_found

@_register("LOOKUP")
def _fn_lookup(args: List[Any], _cr: Dict[str, Any]) -> Any:
    # LOOKUP(lookup_value, lookup_vector, [result_vector])
    lookup_val = args[0]
    lookup_vec = list(_flatten([args[1]]))
    result_vec = list(_flatten([args[2]])) if len(args) > 2 else lookup_vec

    # Approximate match: find largest value <= lookup_val
    best_idx = None
    for i, v in enumerate(lookup_vec):
        if _to_num(v) <= _to_num(lookup_val):
            best_idx = i

    if best_idx is not None and best_idx < len(result_vec):
        return result_vec[best_idx]
    return 0

@_register("CHOOSE")
def _fn_choose(args: List[Any], _cr: Dict[str, Any]) -> Any:
    index = int(_to_num(args[0])) - 1  # 1-based
    values = args[1:]
    if 0 <= index < len(values):
        return values[index]
    raise InvalidValueException("CHOOSE", reason=f"Index {index + 1} out of range")


# ---- Date / Time functions ----

@_register("TODAY")
def _fn_today(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return _dt.date.today()

@_register("NOW")
def _fn_now(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return _dt.datetime.now()

@_register("DATE")
def _fn_date(args: List[Any], _cr: Dict[str, Any]) -> Any:
    y = int(_to_num(args[0]))
    m = int(_to_num(args[1]))
    d = int(_to_num(args[2]))
    try:
        return _dt.date(y, m, d)
    except ValueError:
        return 0

@_register("TIME")
def _fn_time(args: List[Any], _cr: Dict[str, Any]) -> Any:
    h = int(_to_num(args[0]))
    m = int(_to_num(args[1]))
    s = int(_to_num(args[2]))
    try:
        return _dt.time(h, m, s)
    except ValueError:
        return 0

@_register("YEAR")
def _fn_year(args: List[Any], _cr: Dict[str, Any]) -> Any:
    val = args[0]
    if isinstance(val, (_dt.date, _dt.datetime)):
        return val.year
    return 0

@_register("MONTH")
def _fn_month(args: List[Any], _cr: Dict[str, Any]) -> Any:
    val = args[0]
    if isinstance(val, (_dt.date, _dt.datetime)):
        return val.month
    return 0

@_register("DAY")
def _fn_day(args: List[Any], _cr: Dict[str, Any]) -> Any:
    val = args[0]
    if isinstance(val, (_dt.date, _dt.datetime)):
        return val.day
    return 0

@_register("HOUR")
def _fn_hour(args: List[Any], _cr: Dict[str, Any]) -> Any:
    val = args[0]
    if isinstance(val, (_dt.datetime, _dt.time)):
        return val.hour
    return 0

@_register("MINUTE")
def _fn_minute(args: List[Any], _cr: Dict[str, Any]) -> Any:
    val = args[0]
    if isinstance(val, (_dt.datetime, _dt.time)):
        return val.minute
    return 0

@_register("SECOND")
def _fn_second(args: List[Any], _cr: Dict[str, Any]) -> Any:
    val = args[0]
    if isinstance(val, (_dt.datetime, _dt.time)):
        return val.second
    return 0

@_register("DATEDIF")
def _fn_datedif(args: List[Any], _cr: Dict[str, Any]) -> Any:
    start = args[0]
    end = args[1]
    unit = _to_str(args[2]).upper() if len(args) > 2 else "D"
    if not isinstance(start, (_dt.date, _dt.datetime)) or not isinstance(end, (_dt.date, _dt.datetime)):
        return 0
    delta = end - start
    if unit == "D":
        return delta.days
    if unit == "M":
        return (end.year - start.year) * 12 + end.month - start.month
    if unit == "Y":
        return end.year - start.year
    return delta.days

@_register("DAYS")
def _fn_days(args: List[Any], _cr: Dict[str, Any]) -> Any:
    end = args[0]
    start = args[1]
    if isinstance(end, (_dt.date, _dt.datetime)) and isinstance(start, (_dt.date, _dt.datetime)):
        return (end - start).days
    return 0

@_register("WEEKDAY")
def _fn_weekday(args: List[Any], _cr: Dict[str, Any]) -> Any:
    val = args[0]
    ret_type = int(_to_num(args[1])) if len(args) > 1 else 1
    if isinstance(val, (_dt.date, _dt.datetime)):
        wd = val.weekday()  # Mon=0 .. Sun=6
        if ret_type == 1:
            return wd + 1  # Sun=1 .. Sat=7
        if ret_type == 2:
            return wd if wd != 6 else 7  # Mon=1 .. Sun=7
        if ret_type == 3:
            return wd  # Mon=0 .. Sun=6
    return 0

@_register("EOMONTH")
def _fn_eomonth(args: List[Any], _cr: Dict[str, Any]) -> Any:
    start_date = args[0]
    months = int(_to_num(args[1])) if len(args) > 1 else 0
    if isinstance(start_date, (_dt.date, _dt.datetime)):
        y = start_date.year + (start_date.month + months - 1) // 12
        m = (start_date.month + months - 1) % 12 + 1
        if m > 12:
            y += m // 12
            m = m % 12
        # Last day of month
        import calendar
        return _dt.date(y, m, calendar.monthrange(y, m)[1])
    return 0

@_register("DATEVALUE")
def _fn_datevalue(args: List[Any], _cr: Dict[str, Any]) -> Any:
    text = _to_str(args[0]).strip()
    for fmt in ("%Y-%m-%d", "%m/%d/%Y", "%d/%m/%Y", "%Y/%m/%d", "%d-%m-%Y"):
        try:
            return _dt.datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    try:
        return _dt.datetime.fromisoformat(text).date()
    except ValueError:
        return 0

@_register("TIMEVALUE")
def _fn_timevalue(args: List[Any], _cr: Dict[str, Any]) -> Any:
    text = _to_str(args[0]).strip()
    for fmt in ("%H:%M:%S", "%H:%M", "%I:%M:%S %p", "%I:%M %p"):
        try:
            return _dt.datetime.strptime(text, fmt).time()
        except ValueError:
            continue
    return 0

@_register("EDATE")
def _fn_edate(args: List[Any], _cr: Dict[str, Any]) -> Any:
    start_date = args[0]
    months = int(_to_num(args[1])) if len(args) > 1 else 0
    if isinstance(start_date, (_dt.date, _dt.datetime)):
        y = start_date.year + (start_date.month + months - 1) // 12
        m = (start_date.month + months - 1) % 12 + 1
        if m > 12:
            y += m // 12
            m = m % 12
        d = min(start_date.day, 28)  # Safe default
        try:
            return _dt.date(y, m, start_date.day)
        except ValueError:
            import calendar
            return _dt.date(y, m, calendar.monthrange(y, m)[1])
    return 0

@_register("NETWORKDAYS")
def _fn_networkdays(args: List[Any], _cr: Dict[str, Any]) -> Any:
    start = args[0]
    end = args[1]
    holidays = list(_flatten([args[2]])) if len(args) > 2 else []
    if not isinstance(start, (_dt.date, _dt.datetime)) or not isinstance(end, (_dt.date, _dt.datetime)):
        return 0
    holiday_set = set()
    for h in holidays:
        if isinstance(h, (_dt.date, _dt.datetime)):
            holiday_set.add(h)
    count = 0
    current = start if isinstance(start, _dt.date) else start.date()
    end_date = end if isinstance(end, _dt.date) else end.date()
    step = 1 if end_date >= current else -1
    while True:
        if step > 0 and current > end_date:
            break
        if step < 0 and current < end_date:
            break
        if current.weekday() < 5 and current not in holiday_set:  # Mon-Fri
            count += 1
        current += _dt.timedelta(days=step)
    return count

@_register("WORKDAY")
def _fn_workday(args: List[Any], _cr: Dict[str, Any]) -> Any:
    start = args[0]
    days = int(_to_num(args[1]))
    holidays = list(_flatten([args[2]])) if len(args) > 2 else []
    if not isinstance(start, (_dt.date, _dt.datetime)):
        return 0
    holiday_set = set()
    for h in holidays:
        if isinstance(h, (_dt.date, _dt.datetime)):
            holiday_set.add(h)
    current = start if isinstance(start, _dt.date) else start.date()
    added = 0
    step = 1 if days > 0 else -1
    while added < abs(days):
        current += _dt.timedelta(days=step)
        if current.weekday() < 5 and current not in holiday_set:
            added += 1
    return current

@_register("ISOWEEKNUM")
def _fn_isoweeknum(args: List[Any], _cr: Dict[str, Any]) -> Any:
    val = args[0]
    if isinstance(val, (_dt.date, _dt.datetime)):
        return val.isocalendar()[1]
    return 0

@_register("YEARFRAC")
def _fn_yearfrac(args: List[Any], _cr: Dict[str, Any]) -> Any:
    start = args[0]
    end = args[1]
    basis = int(_to_num(args[2])) if len(args) > 2 else 0
    if not isinstance(start, (_dt.date, _dt.datetime)) or not isinstance(end, (_dt.date, _dt.datetime)):
        return 0.0
    delta = (end - start).days
    if basis == 0:  # US (NASD) 30/360
        y1, m1, d1 = start.year, start.month, start.day
        y2, m2, d2 = end.year, end.month, end.day
        d1 = min(d1, 30)
        d2 = min(d2, 30)
        if d1 == 30 and d2 == 31:
            d2 = 30
        days = (y2 - y1) * 360 + (m2 - m1) * 30 + (d2 - d1)
        return abs(days) / 360.0
    if basis == 1:  # Actual/Actual
        # Days in year that contains start and end
        days_in_year = 365
        if _dt.date(y1 := start.year, 12, 31) if (y1 := start.year) else 365:
            days_in_year = 366 if _is_leap(y1) else 365
        return abs(delta) / days_in_year
    if basis == 2:  # Actual/360
        return abs(delta) / 360.0
    if basis == 3:  # Actual/365
        return abs(delta) / 365.0
    if basis == 4:  # European 30/360
        y1, m1, d1 = start.year, start.month, start.day
        y2, m2, d2 = end.year, end.month, end.day
        d1 = min(d1, 30)
        d2 = min(d2, 30)
        days = (y2 - y1) * 360 + (m2 - m1) * 30 + (d2 - d1)
        return abs(days) / 360.0
    return abs(delta) / 365.0


def _is_leap(year: int) -> bool:
    return (year % 4 == 0 and year % 100 != 0) or (year % 400 == 0)


# ---- Dynamic array functions (basic) ----

@_register("FILTER")
def _fn_filter(args: List[Any], _cr: Dict[str, Any]) -> Any:
    array = list(_flatten([args[0]]))
    include = list(_flatten([args[1]])) if len(args) > 1 else [True] * len(array)
    result = [v for v, inc in zip(array, include) if inc]
    return result

@_register("UNIQUE")
def _fn_unique(args: List[Any], _cr: Dict[str, Any]) -> Any:
    values = list(_flatten([args[0]]))
    seen: list = []
    for v in values:
        # Use case-insensitive string comparison for strings
        if isinstance(v, str):
            if not any(isinstance(s, str) and s.upper() == v.upper() for s in seen):
                seen.append(v)
        elif v not in seen:
            seen.append(v)
    return seen

@_register("SORT")
def _fn_sort(args: List[Any], _cr: Dict[str, Any]) -> Any:
    values = list(_flatten([args[0]]))
    sort_index = int(_to_num(args[1])) - 1 if len(args) > 1 else 0
    sort_order = int(_to_num(args[2])) if len(args) > 2 else 1  # 1=asc, -1=desc
    by_col = bool(args[3]) if len(args) > 3 else False

    reverse = sort_order == -1

    # If all items are numbers, sort numerically
    if all(isinstance(v, (int, float)) and not isinstance(v, bool) for v in values):
        return sorted(values, reverse=reverse)

    # Default: sort as strings
    try:
        return sorted(values, key=lambda x: (_to_num(x), _to_str(x)), reverse=reverse)
    except TypeError:
        return sorted(values, key=_to_str, reverse=reverse)

@_register("SEQUENCE")
def _fn_sequence(args: List[Any], _cr: Dict[str, Any]) -> Any:
    rows = int(_to_num(args[0])) if len(args) > 0 else 1
    cols = int(_to_num(args[1])) if len(args) > 1 else 1
    start = _to_num(args[2]) if len(args) > 2 else 1
    step = _to_num(args[3]) if len(args) > 3 else 1
    result = []
    for i in range(rows * cols):
        result.append(start + i * step)
    # Return as list of lists (rows x cols)
    if cols == 1:
        return result
    return [result[i * cols:(i + 1) * cols] for i in range(rows)]


# ---- Information functions ----

@_register("ISBLANK")
def _fn_isblank(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return args[0] is None or args[0] == "" or args[0] == 0

@_register("ISNUMBER")
def _fn_isnumber(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return isinstance(args[0], (int, float)) and not isinstance(args[0], bool)

@_register("ISTEXT")
def _fn_istext(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return isinstance(args[0], str)

@_register("ISERROR")
def _fn_iserror(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return isinstance(args[0], str) and args[0].startswith("#")

@_register("ISERR")
def _fn_iserr(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return isinstance(args[0], str) and args[0].startswith("#") and args[0] != "#N/A"

@_register("ISNA")
def _fn_isna(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return args[0] is None or args[0] == "#N/A"

@_register("ISLOGICAL")
def _fn_islogical(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return isinstance(args[0], bool)

@_register("ISEVEN")
def _fn_iseven(args: List[Any], _cr: Dict[str, Any]) -> Any:
    n = int(_to_num(args[0]))
    return n % 2 == 0

@_register("ISODD")
def _fn_isodd(args: List[Any], _cr: Dict[str, Any]) -> Any:
    n = int(_to_num(args[0]))
    return n % 2 != 0

@_register("ISNONTEXT")
def _fn_isnontext(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return not isinstance(args[0], str)

@_register("TYPE")
def _fn_type(args: List[Any], _cr: Dict[str, Any]) -> Any:
    val = args[0]
    if val is None:
        return 1
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        return 1
    if isinstance(val, str):
        return 2
    if isinstance(val, bool):
        return 4
    if isinstance(val, _dt.datetime):
        return 1
    if isinstance(val, list):
        return 64
    return 16

@_register("NA")
def _fn_na(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return "#N/A"

@_register("ERROR.TYPE")
def _fn_error_type(args: List[Any], _cr: Dict[str, Any]) -> Any:
    val = args[0]
    if not isinstance(val, str) or not val.startswith("#"):
        return 3  # Not an error -> #N/A
    error_map = {
        "#NULL!": 1, "#DIV/0!": 2, "#VALUE!": 3,
        "#REF!": 4, "#NAME?": 5, "#NUM!": 6,
        "#N/A": 7, "#GETTING_DATA": 8,
    }
    return error_map.get(val, 7)

@_register("ROW")
def _fn_row(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return 1

@_register("COLUMN")
def _fn_column(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return 1

@_register("ROWS")
def _fn_rows(args: List[Any], _cr: Dict[str, Any]) -> Any:
    if isinstance(args[0], list):
        if args[0] and isinstance(args[0][0], list):
            return len(args[0])
        return 1
    return 1

@_register("COLUMNS")
def _fn_columns(args: List[Any], _cr: Dict[str, Any]) -> Any:
    if isinstance(args[0], list):
        if args[0] and isinstance(args[0][0], list):
            return len(args[0][0])
        return len(args[0])
    return 1


# ---- Conversion functions ----

@_register("DEC2BIN")
def _fn_dec2bin(args: List[Any], _cr: Dict[str, Any]) -> Any:
    n = int(_to_num(args[0]))
    places = int(_to_num(args[1])) if len(args) > 1 else 0
    if n < 0:
        n = (1 << 32) + n  # Two's complement
    result = bin(n)[2:]
    if places > 0:
        result = result.zfill(places)
    return result

@_register("BIN2DEC")
def _fn_bin2dec(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return int(_to_str(args[0]), 2)

@_register("HEX2DEC")
def _fn_hex2dec(args: List[Any], _cr: Dict[str, Any]) -> Any:
    return int(_to_str(args[0]), 16)


# ---- Misc / Reference ----

@_register("INDIRECT")
def _fn_indirect(args: List[Any], cell_refs: Dict[str, Any]) -> Any:
    ref = _to_str(args[0])
    return cell_refs.get(ref.replace("$", ""), 0)

@_register("ADDRESS")
def _fn_address(args: List[Any], _cr: Dict[str, Any]) -> Any:
    row = int(_to_num(args[0]))
    col = int(_to_num(args[1]))
    abs_type = int(_to_num(args[2])) if len(args) > 2 else 1
    style = int(_to_num(args[3])) if len(args) > 3 else 1

    def _col_letter(c: int) -> str:
        result = ""
        while c > 0:
            c -= 1
            result = chr(c % 26 + ord("A")) + result
            c //= 26
        return result

    dollar = "$" if abs_type in (1, 4) else ""
    if style == 1:
        return f"{dollar}{_col_letter(col)}${dollar}{row}"
    return f"R{dollar}{row}C{dollar}{col}"

@_register("OFFSET")
def _fn_offset(args: List[Any], cell_refs: Dict[str, Any]) -> Any:
    # OFFSET(reference, rows, cols, [height], [width])
    # Simplified: returns a scalar value since we don't have full sheet context
    rows_offset = int(_to_num(args[1])) if len(args) > 1 else 0
    cols_offset = int(_to_num(args[2])) if len(args) > 2 else 0
    # Try to resolve the base reference
    base_ref = _to_str(args[0]).replace("$", "")
    base_col = re.sub(r"\d", "", base_ref).upper()
    base_row = int(re.sub(r"[A-Za-z]", "", base_ref)) if re.sub(r"[A-Za-z]", "", base_ref) else 1

    def _col_index(col: str) -> int:
        idx = 0
        for ch in col:
            idx = idx * 26 + (ord(ch) - ord("A") + 1)
        return idx

    def _col_letter(idx: int) -> str:
        result = ""
        while idx > 0:
            idx -= 1
            result = chr(idx % 26 + ord("A")) + result
            idx //= 26
        return result

    new_row = base_row + rows_offset
    new_col_idx = _col_index(base_col) + cols_offset
    new_col = _col_letter(new_col_idx)
    key = f"{new_col}{new_row}"
    return cell_refs.get(key, 0)


# ---- Financial functions ----

@_register("PMT")
def _fn_pmt(args: List[Any], _cr: Dict[str, Any]) -> Any:
    """PMT(rate, nper, pv, [fv], [type])"""
    rate = _to_num(args[0])
    nper = _to_num(args[1])
    pv = _to_num(args[2])
    fv = _to_num(args[3]) if len(args) > 3 else 0.0
    ptype = int(_to_num(args[4])) if len(args) > 4 else 0
    if rate == 0:
        return -(pv + fv) / nper
    factor = (1 + rate) ** nper
    return -(pv * factor + fv) / ((1 + rate * ptype) * (factor - 1) / rate)

@_register("FV")
def _fn_fv(args: List[Any], _cr: Dict[str, Any]) -> Any:
    """FV(rate, nper, pmt, [pv], [type])"""
    rate = _to_num(args[0])
    nper = _to_num(args[1])
    pmt = _to_num(args[2])
    pv = _to_num(args[3]) if len(args) > 3 else 0.0
    ptype = int(_to_num(args[4])) if len(args) > 4 else 0
    if rate == 0:
        return -(pv + pmt * nper)
    factor = (1 + rate) ** nper
    return -(pv * factor) - pmt * (1 + rate * ptype) * (factor - 1) / rate

@_register("PV")
def _fn_pv(args: List[Any], _cr: Dict[str, Any]) -> Any:
    """PV(rate, nper, pmt, [fv], [type])"""
    rate = _to_num(args[0])
    nper = _to_num(args[1])
    pmt = _to_num(args[2])
    fv = _to_num(args[3]) if len(args) > 3 else 0.0
    ptype = int(_to_num(args[4])) if len(args) > 4 else 0
    if rate == 0:
        return -(fv + pmt * nper)
    factor = (1 + rate) ** nper
    return -(fv + pmt * (1 + rate * ptype) * (factor - 1) / rate) / factor

@_register("NPER")
def _fn_nper(args: List[Any], _cr: Dict[str, Any]) -> Any:
    """NPER(rate, pmt, pv, [fv], [type])"""
    rate = _to_num(args[0])
    pmt = _to_num(args[1])
    pv = _to_num(args[2])
    fv = _to_num(args[3]) if len(args) > 3 else 0.0
    ptype = int(_to_num(args[4])) if len(args) > 4 else 0
    if rate == 0:
        return -(pv + fv) / pmt
    # Newton's method
    guess = 0.1
    for _ in range(100):
        r = guess
        factor = (1 + r) ** nper if isinstance(nper, (int, float)) else (1 + r)
        # Compute f(guess) = pv*(1+r)^n + pmt*(1+r*type)*((1+r)^n - 1)/r + fv
        f = pv * (1 + r) ** guess + pmt * (1 + r * ptype) * ((1 + r) ** guess - 1) / r + fv
        # Use direct formula instead
        # NPER = log((pmt*(1+rate*type) - fv*rate) / (pv*rate + pmt*(1+rate*type))) / log(1+rate)
        a = pmt * (1 + rate * ptype) - fv * rate
        b = pv * rate + pmt * (1 + rate * ptype)
        if a == 0 or b == 0:
            break
        try:
            return math.log(a / b) / math.log(1 + rate)
        except (ValueError, ZeroDivisionError):
            break
    return 0.0

@_register("NPV")
def _fn_npv(args: List[Any], _cr: Dict[str, Any]) -> Any:
    """NPV(rate, value1, [value2], ...)"""
    rate = _to_num(args[0])
    values = [_to_num(v) for v in _flatten(args[1:])]
    if not values:
        return 0.0
    return sum(v / (1 + rate) ** (i + 1) for i, v in enumerate(values))

@_register("IPMT")
def _fn_ipmt(args: List[Any], _cr: Dict[str, Any]) -> Any:
    """IPMT(rate, per, nper, pv, [fv], [type])"""
    rate = _to_num(args[0])
    per = int(_to_num(args[1]))
    nper = _to_num(args[2])
    pv = _to_num(args[3])
    fv = _to_num(args[4]) if len(args) > 4 else 0.0
    ptype = int(_to_num(args[5])) if len(args) > 5 else 0
    # IPMT = PMT * (1+rate*type) - rate * (pv + pmt*((1+rate)^n - 1)/rate) * (1+rate)^(per-1)
    # Simpler: compute total payment and subtract principal portion
    pmt_val = _fn_pmt([rate, nper, pv, fv, ptype], _cr)
    if rate == 0:
        return 0.0
    # Balance before this period
    balance = pv * (1 + rate) ** (per - 1 + ptype)
    if per > 1:
        balance -= pmt_val * ((1 + rate) ** (per - 1) - 1) / rate * (1 + rate * ptype)
    interest = balance * rate
    return -interest

@_register("PPMT")
def _fn_ppmt(args: List[Any], _cr: Dict[str, Any]) -> Any:
    """PPMT(rate, per, nper, pv, [fv], [type])"""
    pmt_val = _fn_pmt(args, _cr)
    ipmt_val = _fn_ipmt(args, _cr)
    return pmt_val + ipmt_val  # Both are negative, so ppmt = pmt + ipmt

@_register("SLN")
def _fn_sln(args: List[Any], _cr: Dict[str, Any]) -> Any:
    """SLN(cost, salvage, life) - Straight-line depreciation."""
    cost = _to_num(args[0])
    salvage = _to_num(args[1])
    life = _to_num(args[2])
    if life == 0:
        raise InvalidValueException("SLN", reason="Life cannot be zero")
    return (cost - salvage) / life

@_register("SYD")
def _fn_syd(args: List[Any], _cr: Dict[str, Any]) -> Any:
    """SYD(cost, salvage, life, per) - Sum-of-years-digits depreciation."""
    cost = _to_num(args[0])
    salvage = _to_num(args[1])
    life = int(_to_num(args[2]))
    per = int(_to_num(args[3]))
    if life == 0:
        raise InvalidValueException("SYD", reason="Life cannot be zero")
    return ((cost - salvage) * (life - per + 1) * 2) / (life * (life + 1))

@_register("DB")
def _fn_db(args: List[Any], _cr: Dict[str, Any]) -> Any:
    """DB(cost, salvage, life, period, [month]) - Fixed-declining balance."""
    cost = _to_num(args[0])
    salvage = _to_num(args[1])
    life = int(_to_num(args[2]))
    period = int(_to_num(args[3]))
    month = int(_to_num(args[4])) if len(args) > 4 else 12
    rate = 1 - (salvage / cost) ** (1.0 / life)
    rate = round(rate, 3)
    total = 0.0
    for p in range(1, period):
        dep = (cost - total) * rate * (month / 12)
        total += dep
    return (cost - total) * rate * (month / 12)

@_register("DDB")
def _fn_ddb(args: List[Any], _cr: Dict[str, Any]) -> Any:
    """DDB(cost, salvage, life, period, [factor]) - Double-declining balance."""
    cost = _to_num(args[0])
    salvage = _to_num(args[1])
    life = int(_to_num(args[2]))
    period = int(_to_num(args[3]))
    factor = _to_num(args[4]) if len(args) > 4 else 2.0
    total = 0.0
    for p in range(1, period):
        dep = min((cost - total) * (factor / life), cost - total - salvage)
        total += dep
    return min((cost - total) * (factor / life), cost - total - salvage)

@_register("RATE")
def _fn_rate(args: List[Any], _cr: Dict[str, Any]) -> Any:
    """RATE(nper, pmt, pv, [fv], [type], [guess]) - Interest rate per period."""
    nper = _to_num(args[0])
    pmt = _to_num(args[1])
    pv = _to_num(args[2])
    fv = _to_num(args[3]) if len(args) > 3 else 0.0
    ptype = int(_to_num(args[4])) if len(args) > 4 else 0
    guess = _to_num(args[5]) if len(args) > 5 else 0.1
    rate = guess
    for _ in range(100):
        # f(rate) = pv*(1+rate)^nper + pmt*(1+rate*ptype)*((1+rate)^nper - 1)/rate + fv
        if abs(rate) < 1e-15:
            break
        factor = (1 + rate) ** nper
        f = pv * factor + pmt * (1 + rate * ptype) * (factor - 1) / rate + fv
        # Derivative: f'(rate)
        if abs(rate) < 1e-10:
            d = nper * pv + pmt * ptype * nper - pmt * nper * (nper - 1) / 2
        else:
            d = (nper * pv * factor
                 + pmt * (1 + rate * ptype) * (nper * rate * (1 + rate) ** (nper - 1) - ((1 + rate) ** nper - 1)) / (rate * rate)
                 + pmt * ptype * ((1 + rate) ** nper - 1) / rate)
        if abs(d) < 1e-15:
            break
        new_rate = rate - f / d
        if abs(new_rate - rate) < 1e-9:
            return new_rate
        rate = new_rate
    return rate

@_register("IRR")
def _fn_irr(args: List[Any], _cr: Dict[str, Any]) -> Any:
    """IRR - Internal Rate of Return using Newton's method."""
    values = [_to_num(v) for v in _flatten(args)]
    if len(values) < 2:
        raise ValueError("IRR requires at least one positive and one negative value")

    rate = 0.1  # initial guess
    for _ in range(100):  # max iterations
        npv = sum(v / (1 + rate) ** i for i, v in enumerate(values))
        dnpv = sum(-i * v / (1 + rate) ** (i + 1) for i, v in enumerate(values))
        if abs(dnpv) < 1e-15:
            break
        new_rate = rate - npv / dnpv
        if abs(new_rate - rate) < 1e-9:
            rate = new_rate
            break
        rate = new_rate

    return rate


# ---------------------------------------------------------------------------
# Public API
# ---------------------------------------------------------------------------

def evaluate(formula: str, cell_refs: Optional[Dict[str, Any]] = None) -> Any:
    """Evaluate an Excel formula string.

    Args:
        formula:    The formula string.  Leading ``=`` is stripped automatically.
        cell_refs:  Dictionary mapping cell addresses (e.g. ``"A1"``, ``"B2"``)
                    to their values.  Both ``"$A$1"`` and ``"A1"`` are supported
                    as lookup keys (``$`` signs are stripped during lookup).

    Returns:
        The computed result -- may be a number, string, boolean, list (for
        dynamic-array functions), or ``datetime`` instance.

    Raises:
        InvalidValueException: If the formula contains syntax errors or
                               references unknown functions.

    Examples::

        >>> evaluate("=SUM(1, 2, 3)")
        6
        >>> evaluate('=IF(A1>10, "high", "low")', {"A1": 15})
        'high'
        >>> evaluate("=CONCATENATE(\\"Hello\\", \\" \\", \\"world\\")")
        'Hello world'
    """
    if cell_refs is None:
        cell_refs = {}

    # Strip leading =
    f = formula.strip()
    if f.startswith("="):
        f = f[1:].strip()

    if not f:
        return ""

    tokens = _tokenise(f)
    parser = _Parser(tokens, cell_refs)
    return parser.parse()


def list_functions() -> List[str]:
    """Return a sorted list of all supported function names."""
    return sorted(_FUNCTIONS.keys())
