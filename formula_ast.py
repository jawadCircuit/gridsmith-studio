"""Formula AST parser, symbolic checks, and shift-aware reference rewriting."""
from __future__ import annotations

from dataclasses import dataclass, field
from decimal import Decimal, InvalidOperation
import re
from typing import Any, Iterable, Iterator, Optional

EXACT_INTEGER_LIMIT = 2 ** 53
PRECISION_ALERT = Decimal("1e15")


@dataclass
class FormulaFinding:
    kind: str
    severity: str
    detail: str
    formula: str = ""
    context: str = ""


@dataclass
class Token:
    kind: str
    value: str
    start: int
    end: int


class FormulaParseError(ValueError):
    pass


@dataclass
class Node:
    start: int
    end: int


@dataclass
class Literal(Node):
    value: Any = None
    raw: str = ""


@dataclass
class Ref(Node):
    sheet: str = ""
    col_abs: bool = False
    col: int = 0
    row_abs: bool = False
    row: int = 0
    raw: str = ""


@dataclass
class Range(Node):
    left: Ref = None
    right: Ref = None


@dataclass
class Name(Node):
    name: str = ""


@dataclass
class Unary(Node):
    op: str = ""
    operand: Node = None


@dataclass
class Binary(Node):
    op: str = ""
    left: Node = None
    right: Node = None


@dataclass
class Function(Node):
    name: str = ""
    args: list[Node] = field(default_factory=list)


def _column_index(letters: str) -> int:
    value = 0
    for char in letters.upper():
        value = value * 26 + (ord(char) - 64)
    return value


def _column_letters(index: int) -> str:
    if index < 1:
        return "A"
    out = ""
    while index:
        index, rem = divmod(index - 1, 26)
        out = chr(65 + rem) + out
    return out


_REF_CORE = r"(?:\$?[A-Z]{1,3}\$?\d+)"
_SHEET_PREFIX = r"(?:(?:'(?:[^']|'')+'|[A-Za-z_][A-Za-z0-9_.]*)!)"
_REF_RE = re.compile(rf"{_SHEET_PREFIX}?{_REF_CORE}")
_COLRANGE_RE = re.compile(
    rf"(?P<sheet>{_SHEET_PREFIX})?(?P<left>[A-Z]{{1,3}}):(?P<right>[A-Z]{{1,3}})(?![A-Z0-9])",
    re.I,
)
_STRUCT_RE = re.compile(r"[A-Za-z_][A-Za-z0-9_.]*\[[^\]]*\]")
_PART_RE = re.compile(
    r"(?:(?P<sheet>'(?:[^']|'')+'|[A-Za-z_][A-Za-z0-9_.]*)!)?"
    r"(?P<colabs>\$?)(?P<col>[A-Z]{1,3})(?P<rowabs>\$?)(?P<row>\d+)",
    re.I,
)

_OPS = ("<>", "<=", ">=", "=", "<", ">", "&", "+", "-", "*", "/", "^", "%")


class _Tokenizer:
    def __init__(self, formula: str):
        self.text = formula[1:] if formula.startswith("=") else formula
        self.items: list[Token] = []
        self._scan()

    def _add(self, kind: str, value: str, start: int, end: int) -> None:
        self.items.append(Token(kind, value, start, end))

    def _scan(self) -> None:
        text = self.text
        i = 0
        size = len(text)
        while i < size:
            ch = text[i]
            if ch.isspace():
                i += 1
                continue
            if ch == '"':
                j = i + 1
                while j < size:
                    if text[j] == '"':
                        if j + 1 < size and text[j + 1] == '"':
                            j += 2
                            continue
                        j += 1
                        break
                    j += 1
                self._add("string", text[i:j], i, j)
                i = j
                continue
            if ch == "#":
                match = re.match(r"#[A-Z0-9_/?]+!?", text[i:], re.I)
                if match:
                    self._add("error", match.group(0), i, i + len(match.group(0)))
                    i += len(match.group(0))
                    continue
            if ch.isdigit() or (ch == "." and i + 1 < size and text[i + 1].isdigit()):
                match = re.match(r"(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?", text[i:])
                if match:
                    self._add("number", match.group(0), i, i + len(match.group(0)))
                    i += len(match.group(0))
                    continue
            for op in _OPS:
                if text.startswith(op, i):
                    self._add("op", op, i, i + len(op))
                    i += len(op)
                    break
            else:
                if ch == "(":
                    self._add("lparen", ch, i, i + 1)
                    i += 1
                elif ch == ")":
                    self._add("rparen", ch, i, i + 1)
                    i += 1
                elif ch == ",":
                    self._add("comma", ch, i, i + 1)
                    i += 1
                elif ch == ":":
                    self._add("colon", ch, i, i + 1)
                    i += 1
                elif ch == ";":
                    self._add("comma", ch, i, i + 1)
                    i += 1
                else:
                    colrange = _COLRANGE_RE.match(text, i)
                    if colrange:
                        self._add("colrange", colrange.group(0), i, colrange.end())
                        i = colrange.end()
                        continue
                    struct = _STRUCT_RE.match(text, i)
                    if struct:
                        self._add("structured", struct.group(0), i, struct.end())
                        i = struct.end()
                        continue
                    ref = _REF_RE.match(text, i)
                    if ref:
                        self._add("ref", ref.group(0), i, ref.end())
                        i = ref.end()
                        continue
                    name = re.match(r"[A-Za-z_][A-Za-z0-9_.]*", text[i:])
                    if name:
                        self._add("name", name.group(0), i, i + len(name.group(0)))
                        i += len(name.group(0))
                        continue
                    raise FormulaParseError(f"Unrecognised character at position {i + 1}: {ch!r}")
                continue
            continue


class _Parser:
    def __init__(self, formula: str):
        self.formula = formula
        self.tokens = _Tokenizer(formula).items
        self.index = 0

    def peek(self) -> Optional[Token]:
        return self.tokens[self.index] if self.index < len(self.tokens) else None

    def take(self) -> Token:
        token = self.peek()
        if token is None:
            raise FormulaParseError("Unexpected end of formula")
        self.index += 1
        return token

    def match(self, kind: str, value: Optional[str] = None) -> Optional[Token]:
        token = self.peek()
        if token is None or token.kind != kind:
            return None
        if value is not None and token.value != value:
            return None
        self.index += 1
        return token

    def parse(self) -> Node:
        if not self.tokens:
            raise FormulaParseError("Empty formula")
        node = self.expression()
        if self.peek() is not None:
            raise FormulaParseError(f"Unused token: {self.peek().value!r}")
        return node

    def expression(self) -> Node:
        return self.comparison()

    def comparison(self) -> Node:
        node = self.concat()
        while self.peek() is not None and self.peek().kind == "op" and self.peek().value in ("=", "<>", "<", ">", "<=", ">="):
            token = self.take()
            right = self.concat()
            node = Binary(node.start, right.end, token.value, node, right)
        return node

    def concat(self) -> Node:
        node = self.additive()
        while self.peek() is not None and self.peek().kind == "op" and self.peek().value == "&":
            token = self.take()
            right = self.additive()
            node = Binary(node.start, right.end, token.value, node, right)
        return node

    def additive(self) -> Node:
        node = self.multiplicative()
        while self.peek() is not None and self.peek().kind == "op" and self.peek().value in ("+", "-"):
            token = self.take()
            right = self.multiplicative()
            node = Binary(node.start, right.end, token.value, node, right)
        return node

    def multiplicative(self) -> Node:
        node = self.power()
        while self.peek() is not None and self.peek().kind == "op" and self.peek().value in ("*", "/"):
            token = self.take()
            right = self.power()
            node = Binary(node.start, right.end, token.value, node, right)
        return node

    def power(self) -> Node:
        node = self.unary()
        token = self.peek()
        if token is not None and token.kind == "op" and token.value == "^":
            self.take()
            right = self.power()
            return Binary(node.start, right.end, "^", node, right)
        return node

    def unary(self) -> Node:
        token = self.peek()
        if token is not None and token.kind == "op" and token.value in ("+", "-"):
            self.take()
            operand = self.unary()
            return Unary(token.start, operand.end, token.value, operand)
        return self.primary()

    def primary(self) -> Node:
        token = self.take()
        if token.kind == "number":
            try:
                value = Decimal(token.value)
            except InvalidOperation:
                value = Decimal(0)
            return Literal(token.start, token.end, value, token.value)
        if token.kind == "string":
            return Literal(token.start, token.end, token.value[1:-1].replace('""', '"'), token.value)
        if token.kind == "error":
            return Literal(token.start, token.end, token.value, token.value)
        if token.kind == "structured":
            return Name(token.start, token.end, token.value)
        if token.kind == "colrange":
            match = _COLRANGE_RE.fullmatch(token.value)
            if not match:
                raise FormulaParseError(f"Invalid column range: {token.value!r}")
            sheet_name = (match.group("sheet") or "").rstrip("!")
            left = Ref(token.start, token.start + 1, sheet=sheet_name, col_abs=False,
                       col=_column_index(match.group("left")), row_abs=False, row=0,
                       raw=match.group("left"))
            right_start = token.start + token.value.rfind(":") + 1
            right = Ref(right_start, right_start + len(match.group("right")), sheet=sheet_name,
                        col_abs=False, col=_column_index(match.group("right")),
                        row_abs=False, row=0, raw=match.group("right"))
            return Range(token.start, token.end, left, right)
        if token.kind == "ref":
            ref = _ref_from_token(token)
            if self.match("colon") is not None:
                right = self.take()
                if right.kind == "ref":
                    return Range(ref.start, right.end, ref, _ref_from_token(right))
                if right.kind == "name" and re.fullmatch(r"[A-Z]{1,3}", right.value, re.I):
                    endpoint = Ref(right.start, right.end, sheet="", col_abs=False,
                                   col=_column_index(right.value), row_abs=False, row=1, raw=right.value)
                    return Range(ref.start, right.end, ref, endpoint)
                raise FormulaParseError("Range endpoint is not a cell or column reference")
            return ref
        if token.kind == "name":
            name = token.value
            if self.match("lparen") is not None:
                args: list[Node] = []
                if self.match("rparen") is None:
                    while True:
                        args.append(self.expression())
                        if self.match("comma") is not None:
                            continue
                        if self.match("rparen") is None:
                            raise FormulaParseError(f"Missing closing parenthesis for {name}")
                        break
                return Function(token.start, self.tokens[self.index - 1].end, name, args)
            upper = name.upper()
            if upper in ("TRUE", "FALSE"):
                return Literal(token.start, token.end, upper == "TRUE", token.value)
            return Name(token.start, token.end, name)
        if token.kind == "lparen":
            node = self.expression()
            if self.match("rparen") is None:
                raise FormulaParseError("Missing closing parenthesis")
            node.start = token.start
            node.end = self.tokens[self.index - 1].end
            return node
        raise FormulaParseError(f"Unexpected token: {token.value!r}")


def _ref_from_token(token: Token) -> Ref:
    match = _PART_RE.fullmatch(token.value)
    if not match:
        raise FormulaParseError(f"Invalid cell reference: {token.value!r}")
    return Ref(
        token.start, token.end,
        sheet=(match.group("sheet") or "").rstrip("!"),
        col_abs=bool(match.group("colabs")),
        col=_column_index(match.group("col")),
        row_abs=bool(match.group("rowabs")),
        row=int(match.group("row")),
        raw=token.value,
    )


def parse_formula(formula: str) -> Node:
    return _Parser(formula.strip()).parse()


AGGREGATE_FUNCTIONS = {
    "SUM", "SUBTOTAL", "AGGREGATE", "AVERAGE", "AVERAGEIF", "AVERAGEIFS",
    "COUNT", "COUNTA", "COUNTIF", "COUNTIFS", "SUMIF", "SUMIFS", "MIN", "MAX",
    "MEDIAN", "STDEV", "STDEV.P", "STDEV.S", "VAR", "VAR.P", "VAR.S",
}


def walk(node: Node, inside_aggregate: bool = False) -> Iterator[tuple[Node, bool]]:
    yield node, inside_aggregate
    aggregate = inside_aggregate or (isinstance(node, Function) and node.name.upper() in AGGREGATE_FUNCTIONS)
    if isinstance(node, Unary):
        yield from walk(node.operand, aggregate)
    elif isinstance(node, Binary):
        yield from walk(node.left, aggregate)
        yield from walk(node.right, aggregate)
    elif isinstance(node, Function):
        for arg in node.args:
            yield from walk(arg, aggregate)
    elif isinstance(node, Range):
        yield node.left, aggregate
        yield node.right, aggregate


def _const(node: Node) -> tuple[bool, Any]:
    if isinstance(node, Literal):
        return True, node.value
    if isinstance(node, Unary):
        ok, value = _const(node.operand)
        if not ok:
            return False, None
        try:
            number = Decimal(str(value))
            return True, (number if node.op == "+" else -number)
        except Exception:
            return False, None
    if isinstance(node, Binary):
        left_ok, left = _const(node.left)
        right_ok, right = _const(node.right)
        if not (left_ok and right_ok):
            return False, None
        try:
            if node.op in ("+", "-", "*", "/", "^"):
                a = Decimal(str(left))
                b = Decimal(str(right))
                if node.op == "+":
                    return True, a + b
                if node.op == "-":
                    return True, a - b
                if node.op == "*":
                    return True, a * b
                if node.op == "/":
                    return (False, None) if b == 0 else (True, a / b)
                if node.op == "^":
                    if b == int(b) and abs(int(b)) <= 64:
                        return True, a ** int(b)
                    return False, None
            if node.op == "&":
                return True, str(left) + str(right)
            if node.op in ("=", "<>", "<", ">", "<=", ">="):
                if left == right:
                    truth = node.op == "="
                else:
                    truth = {"<": left < right, ">": left > right, "<=": left <= right, ">=": left >= right, "<>": True}.get(node.op, False)
                return True, truth
        except Exception:
            return False, None
    if isinstance(node, Function):
        name = node.name.upper()
        if name == "IF" and len(node.args) >= 2:
            ok, cond = _const(node.args[0])
            if ok:
                branch = node.args[1] if _truthy(cond) else (node.args[2] if len(node.args) > 2 else Literal(0, 0, False, "FALSE"))
                return _const(branch)
        if name in ("AND", "OR", "NOT"):
            values = []
            for arg in node.args:
                ok, value = _const(arg)
                if not ok:
                    return False, None
                values.append(_truthy(value))
            if name == "NOT":
                return True, not values[0] if values else False
            return True, (all(values) if name == "AND" else any(values))
        if name in ("SUM", "AVERAGE", "MIN", "MAX") and node.args:
            numbers = []
            for arg in node.args:
                ok, value = _const(arg)
                if not ok:
                    return False, None
                try:
                    numbers.append(Decimal(str(value)))
                except Exception:
                    return False, None
            if not numbers:
                return False, None
            if name == "SUM":
                return True, sum(numbers, Decimal(0))
            if name == "AVERAGE":
                return True, sum(numbers, Decimal(0)) / len(numbers)
            return True, (min(numbers) if name == "MIN" else max(numbers))
    return False, None


def _truthy(value: Any) -> bool:
    if isinstance(value, bool):
        return value
    try:
        return Decimal(str(value)) != 0
    except Exception:
        return bool(value)


def references(node: Node) -> list[Ref]:
    found: list[Ref] = []
    for item, _inside in walk(node):
        if isinstance(item, Ref):
            found.append(item)
    return found


def _source_slice(formula: str, node: Node) -> str:
    start = node.start + (1 if formula.startswith("=") else 0)
    end = node.end + (1 if formula.startswith("=") else 0)
    return formula[start:end][:160]


def analyze_formula(
    formula: str,
    row: int,
    sheet: str = "",
    semantics: Optional[dict[tuple[str, int], dict[str, str]]] = None,
) -> list[FormulaFinding]:
    findings: list[FormulaFinding] = []
    try:
        tree = parse_formula(formula)
    except FormulaParseError as exc:
        return [FormulaFinding("parse_error", "warning", str(exc), formula, f"{sheet}!row {row}")]
    semantics = semantics or {}

    def semantic_for(ref: Ref) -> dict[str, str]:
        target_sheet = (ref.sheet or sheet).strip("'").replace("''", "'")
        return semantics.get((target_sheet, ref.col), {}) or {}

    for item, inside_aggregate in walk(tree):
        if isinstance(item, Literal) and isinstance(item.value, Decimal):
            value = item.value
            try:
                as_float = float(value)
            except Exception:
                continue
            if abs(value) > EXACT_INTEGER_LIMIT:
                findings.append(FormulaFinding(
                    "precision_loss", "critical",
                    f"Integer literal {item.raw} exceeds Excel's exact-integer boundary 2^53; expected result can drift.",
                    formula, f"{sheet}!row {row}",
                ))
            elif abs(value) >= PRECISION_ALERT and value == value.to_integral_value():
                findings.append(FormulaFinding(
                    "precision_loss", "warning",
                    f"Integer literal {item.raw} is above the 1e15 safe-display range; verify the last digits.",
                    formula, f"{sheet}!row {row}",
                ))
            elif abs(value) > 0 and len(value.as_tuple().digits) > 15 and as_float != float(f"{value:.15g}"):
                findings.append(FormulaFinding(
                    "precision_loss", "warning",
                    f"Decimal literal {item.raw} keeps more than 15 significant digits; Excel may round it.",
                    formula, f"{sheet}!row {row}",
                ))
        if isinstance(item, Binary) and item.op in ("=", "<>", "<", ">", "<=", ">="):
            left_refs = [n for n, _ in walk(item.left) if isinstance(n, Ref)]
            right_refs = [n for n, _ in walk(item.right) if isinstance(n, Ref)]
            if len(left_refs) == 1 and len(right_refs) == 1:
                left_sem = semantic_for(left_refs[0])
                right_sem = semantic_for(right_refs[0])
                for semantic_field in ("unit", "currency", "kind"):
                    left_value = str(left_sem.get(semantic_field, "") or "").strip().lower()
                    right_value = str(right_sem.get(semantic_field, "") or "").strip().lower()
                    if left_value and right_value and left_value != right_value:
                        left_label = item.left.raw if isinstance(item.left, Ref) else "left"
                        right_label = item.right.raw if isinstance(item.right, Ref) else "right"
                        findings.append(FormulaFinding(
                            "unit_contradiction", "warning",
                            f"{left_label} vs {right_label}: different {semantic_field} ({left_value} vs {right_value}).",
                            formula, f"{sheet}!row {row}",
                        ))
                        break
        if isinstance(item, Binary) and item.op == "/":
            right_ok, right_value = _const(item.right)
            if right_ok:
                try:
                    if Decimal(str(right_value)) == 0:
                        findings.append(FormulaFinding("division_by_zero", "critical", "Constant divisor is zero.", formula, f"{sheet}!row {row}"))
                except Exception:
                    pass
        if isinstance(item, Function) and item.name.upper() == "IF" and len(item.args) >= 2:
            ok, cond = _const(item.args[0])
            if ok:
                chosen = item.args[1] if _truthy(cond) else (item.args[2] if len(item.args) > 2 else None)
                dead = item.args[2] if _truthy(cond) and len(item.args) > 2 else (item.args[1] if not _truthy(cond) else None)
                chosen_ok, _chosen_value = _const(chosen) if chosen is not None else (True, None)
                dead_ok, _dead_value = _const(dead) if dead is not None else (False, None)
                if chosen_ok and dead_ok and dead is not None:
                    findings.append(FormulaFinding(
                        "dead_branch", "warning",
                        f"IF condition is constant {_source_slice(formula, item.args[0])}; branch {_source_slice(formula, dead)} can never execute.",
                        formula, f"{sheet}!row {row}",
                    ))
        if isinstance(item, Ref) and not inside_aggregate and item.row != row:
            findings.append(FormulaFinding(
                "cross_row_jump", "warning",
                f"Reference {item.raw} points {abs(item.row - row)} row(s) away from the formula row {row}.",
                formula, f"{sheet}!row {row}",
            ))
    try:
        ok, value = _const(tree)
        if ok and isinstance(value, Decimal):
            if abs(value) > EXACT_INTEGER_LIMIT or (abs(value) >= PRECISION_ALERT and value == value.to_integral_value()):
                if not any(f.kind == "precision_loss" and "exact-integer" in f.detail for f in findings):
                    findings.append(FormulaFinding(
                        "precision_loss", "warning",
                        f"Constant expression evaluates to {value}, outside the reliable 15-digit integer range.",
                        formula, f"{sheet}!row {row}",
                    ))
    except Exception:
        pass
    unique: list[FormulaFinding] = []
    seen: set[tuple[str, str, str]] = set()
    for finding in findings:
        key = (finding.kind, finding.severity, finding.detail)
        if key not in seen:
            seen.add(key)
            unique.append(finding)
    return unique


def rewrite_same_row_columns(formula: str, row: int, offset: int, sheet: str = "") -> tuple[str, int]:
    """Shift relative column references on one row left by offset."""
    if offset == 0 or not isinstance(formula, str) or not formula.startswith("="):
        return formula, 0
    return _rewrite_same_row_refs(formula, row, lambda col: col - offset, sheet)


def rewrite_same_row_column_map(
    formula: str, row: int, column_map: dict[int, int], sheet: str = "",
) -> tuple[str, int]:
    """Remap relative column references on one row through a column map.

    Unlike :func:`rewrite_same_row_columns`, this supports non-uniform row
    realignment where a missing middle field creates a gap in the record.
    Absolute column references stay untouched, matching Excel fill semantics.
    """
    if not column_map or not isinstance(formula, str) or not formula.startswith("="):
        return formula, 0
    return _rewrite_same_row_refs(formula, row, lambda col: column_map.get(col, col), sheet)


def _rewrite_same_row_refs(formula: str, row: int, remap, sheet: str = "") -> tuple[str, int]:
    if not isinstance(formula, str) or not formula.startswith("="):
        return formula, 0
    try:
        tree = parse_formula(formula)
    except FormulaParseError:
        return formula, 0
    replacements: list[tuple[int, int, str]] = []
    seen_spans: set[tuple[int, int]] = set()
    for ref in references(tree):
        if ref.row_abs or ref.row != row:
            continue
        if ref.col_abs:
            continue
        if ref.sheet:
            target = ref.sheet.strip("'").replace("''", "'")
            if target and sheet and target.casefold() != sheet.casefold():
                continue
        new_col = remap(ref.col)
        if new_col is None or new_col < 1 or new_col == ref.col:
            continue
        match = _PART_RE.fullmatch(ref.raw)
        if not match:
            continue
        prefix = ref.raw[:match.start("col")]
        suffix = ref.raw[match.end("col"):]
        replacement = prefix + _column_letters(new_col) + suffix
        if replacement == ref.raw:
            continue
        span = (ref.start, ref.end)
        if span in seen_spans:
            continue
        seen_spans.add(span)
        replacements.append((ref.start, ref.end, replacement))
    if not replacements:
        return formula, 0
    base = 1 if formula.startswith("=") else 0
    output = formula
    for start, end, replacement in sorted(replacements, reverse=True):
        output = output[:start + base] + replacement + output[end + base:]
    return output, len(replacements)


def cycle_blast_radius(records: Iterable[Any]) -> tuple[list[list[str]], dict[str, int]]:
    """Return dependency cycles and downstream-cell counts from formula records."""
    nodes: dict[str, list[str]] = {}
    for record in records:
        try:
            key = f"{record.sheet}!{str(record.cell).upper()}"
        except Exception:
            continue
        deps: list[str] = []
        for raw in getattr(record, "dependencies", []) or []:
            for part in re.split(r"[,;]", str(raw)):
                part = part.strip()
                if not part:
                    continue
                dep = part.upper() if "!" in part else f"{record.sheet}!{part.upper()}"
                deps.append(dep)
        nodes[key] = sorted(set(deps))
    indices: dict[str, int] = {}
    low: dict[str, int] = {}
    stack: list[str] = []
    on_stack: set[str] = set()
    groups: list[list[str]] = []
    counter = 0

    def visit(node: str) -> None:
        nonlocal counter
        indices[node] = low[node] = counter
        counter += 1
        stack.append(node)
        on_stack.add(node)
        for dep in nodes.get(node, []):
            if dep not in nodes:
                continue
            if dep not in indices:
                visit(dep)
                low[node] = min(low[node], low[dep])
            elif dep in on_stack:
                low[node] = min(low[node], indices[dep])
        if low[node] == indices[node]:
            group: list[str] = []
            while True:
                member = stack.pop()
                on_stack.discard(member)
                group.append(member)
                if member == node:
                    break
            if len(group) > 1 or node in nodes.get(node, []):
                groups.append(sorted(group))

    for node in nodes:
        if node not in indices:
            visit(node)
    reverse: dict[str, set[str]] = {node: set() for node in nodes}
    for node, deps in nodes.items():
        for dep in deps:
            if dep in reverse:
                reverse[dep].add(node)

    def downstream(start: str) -> int:
        seen = {start}
        queue = [start]
        while queue:
            current = queue.pop()
            for child in reverse.get(current, ()):
                if child not in seen:
                    seen.add(child)
                    queue.append(child)
        return len(seen) - 1

    blast: dict[str, int] = {}
    for group in groups:
        for node in group:
            blast[node] = downstream(node)
    for node in nodes:
        if node not in blast:
            for group in groups:
                if any(dep in group for dep in nodes.get(node, [])):
                    blast[node] = downstream(node)
                    break
    return groups, blast


def symbolic_summary(findings: Iterable[FormulaFinding]) -> dict[str, int]:
    counter: dict[str, int] = {}
    for finding in findings:
        counter[finding.kind] = counter.get(finding.kind, 0) + 1
    return counter


__all__ = [
    "FormulaFinding", "FormulaParseError", "Ref", "Range", "Function", "Binary",
    "Literal", "parse_formula", "references", "walk", "analyze_formula",
    "rewrite_same_row_columns", "rewrite_same_row_column_map", "cycle_blast_radius", "symbolic_summary",
    "EXACT_INTEGER_LIMIT",
]
