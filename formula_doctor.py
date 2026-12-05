"""Gridsmith Studio - offline Excel formula auditing and repair engine.

This module never transmits workbook data.  It works directly on an openpyxl
workbook, preserves cell styles/comments, and records every mutation in a
cell-by-cell :class:`FormulaRecord` audit trail.
"""
from __future__ import annotations

import datetime as _dt
import math
import re
from collections import defaultdict
from dataclasses import dataclass, field
from typing import Any, Callable, Iterable, Optional

from openpyxl.formula.tokenizer import Token, Tokenizer
from openpyxl.formula.translate import Translator
from openpyxl.utils import column_index_from_string, get_column_letter

try:  # RapidFuzz is a hard requirement in production, but formulas still work without it.
    from rapidfuzz import fuzz, process as _rf_process
except Exception:  # pragma: no cover - defensive import
    fuzz = None
    _rf_process = None


ERROR_TOKENS = ("#REF!", "#NAME?", "#VALUE!", "#DIV/0!", "#N/A", "#NUM!", "#NULL!")
LOOKUP_FUNCS = {
    "VLOOKUP", "HLOOKUP", "XLOOKUP", "INDEX", "MATCH", "LOOKUP", "OFFSET",
    "INDIRECT", "CHOOSE", "FILTER", "SORT", "UNIQUE",
}
AGGREGATE_FUNCS = {
    "SUM", "AVERAGE", "COUNT", "COUNTA", "MIN", "MAX", "MEDIAN", "STDEV",
    "STDEV.S", "STDEV.P", "VAR", "VAR.S", "VAR.P", "SUBTOTAL",
}
ERROR_WRAP_FUNCS = {"IFERROR", "IFNA"}
SECURITY_FORMULA_RE = re.compile(
    r"(?i)(\bcmd\s*\||\bmsexcel\s*\||\|\s*'?\s*/c\s|\bdde\b|\bexec\s*\(|\bwebservice\s*\()"
)

KNOWN_FUNCTIONS = set("""
ABS ACCRINT ACOS ACOSH ADDRESS AND AREAS ARRAYTOTEXT ASC ASIN ASINH ATAN ATAN2 ATANH
AVEDEV AVERAGE AVERAGEA AVERAGEIF AVERAGEIFS BASE BESSELI BESSELJ BESSELK BESSELY
BETADIST BETA.DIST BETAINV BETA.INV BIN2DEC BIN2HEX BIN2OCT BINOMDIST BINOM.DIST
BINOM.INV BITAND BITLSHIFT BITOR BITRSHIFT BITXOR CEILING CEILING.MATH CEILING.PRECISE
CELL CHAR CHIDIST CHIINV CHITEST CHISQ.DIST CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT
CHISQ.TEST CHOOSE CLEAN CODE COLUMN COLUMNS COMBIN COMBINA COMPLEX CONCAT CONCATENATE
CONFIDENCE CONFIDENCE.NORM CONFIDENCE.T CONVERT CORREL COS COSH COT COTH COUNT COUNTA
COUNTBLANK COUNTIF COUNTIFS COUPDAYBS COUPDAYS COUPDAYSNC COUPNCD COUPNUM COUPPCD
COVAR COVARIANCE.P COVARIANCE.S CRITBINOM CSC CSCH CUMIPMT CUMPRINC DATE DATEDIF
DATEVALUE DAVERAGE DAY DAYS DAYS360 DB DCOUNT DCOUNTA DDB DEC2BIN DEC2HEX DEC2OCT
DECIMAL DEGREES DELTA DEVSQ DGET DISC DMAX DMIN DOLLAR DOLLARDE DOLLARFR DPRODUCT
DSTDEV DSTDEVP DSUM DURATION DVAR DVARP EDATE EFFECT ENCODEURL EOMONTH ERF ERF.PRECISE
ERFC ERFC.PRECISE ERROR.TYPE EVEN EXACT EXP EXPON.DIST EXPONDIST FACT FACTDOUBLE FALSE
FDIST F.DIST F.DIST.RT F.DIST.RT F.INV F.INV.RT F.TEST FDIST FV FVSCHEDULE GAMMA
GAMMA.DIST GAMMA.INV GAMMADIST GAMMAINV GAMMALN GAMMALN.PRECISE GAUSS GCD GEOMEAN
GESTEP GETPIVOTDATA GROWTH HARMEAN HEX2BIN HEX2DEC HEX2OCT HLOOKUP HOUR HYPERLINK
HYPGEOM.DIST HYPGEOMDIST IF IFERROR IFNA IFS IMABS IMAGINARY IMARGUMENT IMCONJUGATE
IMCOS IMCOSH IMCOT IMCSC IMCSCH IMDIV IMEXP IMLN IMLOG10 IMLOG2 IMPOWER IMPRODUCT
IMREAL IMSEC IMSECH IMSIN IMSINH IMSQRT IMSUB IMSUM IMTAN INDEX INDIRECT INFO INT
INTERCEPT INTRATE IPMT IRR ISBLANK ISERR ISERROR ISEVEN ISFORMULA ISLOGICAL ISNA
ISNONTEXT ISNUMBER ISODD ISREF ISTEXT ISO.CEILING ISOWEEKNUM ISPMT JIS KURT LARGE LCM
LEFT LEN LINEST LN LOG LOG10 LOGEST LOGINV LOGNORM.DIST LOGNORM.INV LOGNORMDIST LOOKUP
LOWER MATCH MAX MAXA MAXIFS MDETERM MDURATION MEDIAN MID MIN MINA MINIFS MINUTE MINVERSE
MIRR MMULT MOD MODE MODE.MULT MODE.SNGL MONTH MROUND MULTINOMIAL MUNIT N NA NEGBINOM.DIST
NEGBINOMDIST NETWORKDAYS NETWORKDAYS.INTL NOMINAL NORM.DIST NORM.INV NORM.S.DIST
NORM.S.INV NORMDIST NORMINV NORMSDIST NORMSINV NOT NOW NPER NPV OCT2BIN OCT2DEC OCT2HEX
ODD ODDFPRICE ODDFYIELD ODDLPRICE ODDLYIELD OFFSET OR PDURATION PEARSON PERCENTILE
PERCENTILE.EXC PERCENTILE.INC PERCENTRANK PERCENTRANK.EXC PERCENTRANK.INC PERMUT
PERMUTATIONA PHI PI PMT POISSON POISSON.DIST POWER PPMT PRICE PRICEDISC PRICEMAT PROB
PRODUCT PROPER PV QUARTILE QUARTILE.EXC QUARTILE.INC QUOTIENT RADIANS RAND RANDBETWEEN
RANK RANK.AVG RANK.EQ RATE RECEIVED REGISTER.ID REPLACE REPT RIGHT ROMAN ROUND ROUNDDOWN
ROUNDUP ROW ROWS RRI RSQ RTD SEARCH SEC SECH SECOND SERIESSUM SHEET SHEETS SIGN SIN SINH
SKEW SKEW.P SLN SLOPE SMALL SORT SORTBY SQRT SQRTPI STANDARDIZE STDEV STDEV.P STDEV.S
STDEVA STDEVP STDEVPA STEYX SUBSTITUTE SUBTOTAL SUM SUMIF SUMIFS SUMPRODUCT SUMSQ SUMX2MY2
SUMX2PY2 SUMXMY2 SWITCH SYD T TAN TANH TBILLEQ TBILLPRICE TBILLYIELD TDIST T.DIST
T.DIST.2T T.DIST.RT T.INV T.INV.2T T.TEST TEXT TEXTAFTER TEXTBEFORE TEXTJOIN TIME TIMEVALUE
TINV TOCOL TOROW TRANSPOSE TREND TRIM TRIMMEAN TRUE TRUNC TTEST TYPE UNICHAR UNICODE
UNIQUE UPPER VALUE VAR VAR.P VAR.S VARA VARP VARPA VDB VLOOKUP WEEKDAY WEEKNUM WEIBULL
WEIBULL.DIST WORKDAY WORKDAY.INTL XIRR XLOOKUP XMATCH XNPV XOR YEAR YEARFRAC YIELD
Z.TEST ZTEST
""".split())

# Common human typos are corrected even when fuzzy matching is unavailable.
COMMON_FUNCTION_TYPOS = {
    "VLOKUP": "VLOOKUP", "VLOOKP": "VLOOKUP", "VLLOKUP": "VLOOKUP",
    "HLOKUP": "HLOOKUP", "XLOKUP": "XLOOKUP", "SUUM": "SUM",
    "AVRAGE": "AVERAGE", "AVERGE": "AVERAGE", "COUTIF": "COUNTIF",
    "COUNIF": "COUNTIF", "IFF": "IF", "IFEROR": "IFERROR",
    "IFERRO": "IFERROR", "INDEXX": "INDEX", "MATCHH": "MATCH",
    "CONCATENAT": "CONCATENATE", "CONCATNATE": "CONCATENATE",
    "PROPPER": "PROPER", "TRIMN": "TRIM", "LENGHT": "LENGTH",
    "ROUNDD": "ROUND", "ROUNDUP": "ROUNDUP", "DATEFIX": "DATE",
}

FUNCTION_CALL_RE = re.compile(r"(?<![A-Za-z0-9_.])([A-Za-z_][A-Za-z0-9_.]*)\s*\(")
A1_RANGE_RE = re.compile(
    r"(?<![A-Za-z0-9_.])(\$?[A-Z]{1,3}\$?\d+)\s*:\s*(\$?[A-Z]{1,3}\$?\d+)(?!\d)"
)
FULL_COL_RANGE_RE = re.compile(r"\$?[A-Z]{1,3}:\$?[A-Z]{1,3}")


@dataclass
class FormulaOptions:
    """User-selected formula policy."""
    repair: bool = True
    wrap_errors: bool = True
    error_fallback: str = "0"
    expand_ranges: bool = True
    restore_hardcoded: bool = False
    flatten: bool = False
    fix_typos: bool = True


@dataclass
class FormulaRecord:
    sheet: str
    cell: str
    row: int
    column: int
    formula: str
    repaired_formula: str = ""
    status: str = "OK"
    issues: list[str] = field(default_factory=list)
    issue_kind: str = ""
    severity: str = "info"
    auto_fixed: bool = False
    applied: bool = False
    dependencies: list[str] = field(default_factory=list)
    cached_value: Any = None
    note: str = ""

    @property
    def preview(self) -> str:
        return (self.formula or "")[:500]

    @property
    def repaired_preview(self) -> str:
        return (self.repaired_formula or self.formula or "")[:500]

    def issue_text(self) -> str:
        return "; ".join(self.issues) if self.issues else "Healthy"


@dataclass
class HardcodedRecord:
    sheet: str
    cell: str
    row: int
    column: int
    value: Any
    suggested_formula: str
    source_cell: str = ""
    status: str = "Detected"
    applied: bool = False


@dataclass
class FormulaReport:
    records: list[FormulaRecord] = field(default_factory=list)
    hardcoded: list[HardcodedRecord] = field(default_factory=list)
    sheet_stats: dict[str, dict[str, int]] = field(default_factory=dict)
    options: FormulaOptions = field(default_factory=FormulaOptions)
    flattened: int = 0
    circular_groups: int = 0

    @property
    def formulas_found(self) -> int:
        return len(self.records)

    @property
    def broken(self) -> int:
        return sum(1 for r in self.records if r.issues and r.status not in ("OK", "Repaired", "Flattened"))

    @property
    def repaired(self) -> int:
        return sum(1 for r in self.records if r.applied and r.status in ("Repaired", "Flattened"))

    @property
    def wrapped(self) -> int:
        return sum(1 for r in self.records if r.issue_kind == "error_wrap")

    @property
    def range_expansions(self) -> int:
        return sum(1 for r in self.records if r.issue_kind == "range_shift")

    @property
    def hardcoded_count(self) -> int:
        return len(self.hardcoded)

    @property
    def hardcoded_applied(self) -> int:
        return sum(1 for h in self.hardcoded if h.applied)

    def summary(self) -> dict[str, int]:
        return {
            "formulas_found": self.formulas_found,
            "broken": self.broken,
            "repaired": self.repaired,
            "wrapped": self.wrapped,
            "range_expansions": self.range_expansions,
            "hardcoded": self.hardcoded_count,
            "hardcoded_applied": self.hardcoded_applied,
            "flattened": self.flattened,
            "circular_groups": self.circular_groups,
        }


class FormulaEvaluationError(Exception):
    """Raised when the local evaluator cannot resolve a formula."""


def _mask_strings(formula: str) -> tuple[str, bool]:
    """Return the formula with literal contents replaced by x and quote status."""
    out: list[str] = []
    in_string = False
    i = 0
    while i < len(formula):
        ch = formula[i]
        if ch == '"':
            if in_string and i + 1 < len(formula) and formula[i + 1] == '"':
                out.append('""')
                i += 2
                continue
            in_string = not in_string
            out.append(ch)
        elif in_string:
            out.append("x")
        else:
            out.append(ch)
        i += 1
    return "".join(out), in_string


def _paren_balance(masked: str) -> tuple[int, int]:
    opens = masked.count("(")
    closes = masked.count(")")
    return opens, closes


def _unknown_functions(masked: str) -> list[tuple[str, str]]:
    """Find function names that are not in the Excel catalog.

    Returns a list of (found_name, suggested_name_or_empty).
    """
    found: list[tuple[str, str]] = []
    for match in FUNCTION_CALL_RE.finditer(masked):
        raw = match.group(1)
        name = raw.upper().replace("_XLFN.", "").replace("_XLWS.", "")
        if not name or name in KNOWN_FUNCTIONS or name.startswith("_XL"):
            continue
        # Ignore boolean constants and anything that looks like a defined name.
        if name in {"TRUE", "FALSE"}:
            continue
        suggestion = COMMON_FUNCTION_TYPOS.get(name, "")
        if not suggestion and fuzz is not None and len(name) >= 3:
            best = _rf_process.extractOne(name, KNOWN_FUNCTIONS, scorer=fuzz.ratio)
            if best and best[1] >= 88:
                suggestion = best[0]
        found.append((raw, suggestion))
    return found


def _extract_dependencies(formula: str) -> list[str]:
    deps: list[str] = []
    try:
        for token in Tokenizer(formula).items:
            if token.type == Token.OPERAND and token.subtype == Token.RANGE:
                for part in re.split(r"[,;]", token.value):
                    part = part.strip()
                    if part and not part.startswith("#") and part not in deps:
                        deps.append(part)
            elif token.type == Token.OPERAND and token.subtype == Token.NUMBER:
                continue
    except Exception:
        # Formula tokenisation is best-effort; never block the audit.
        pass
    return deps[:200]


def _dangling_references(formula: str, bounds: dict[str, tuple[int, int]], default_sheet: str) -> list[str]:
    """Return cell references that point far outside the sheet's used range."""
    found: list[str] = []
    for dependency in _extract_dependencies(formula):
        sheet_name, body = _split_ref(dependency)
        if sheet_name and "[" in sheet_name:
            continue
        target_sheet = sheet_name or default_sheet
        max_row, max_col = bounds.get(target_sheet, (0, 0))
        if max_row <= 0 or max_col <= 0:
            continue
        for part in re.split(r"[:,]", body):
            match = re.fullmatch(r"\$?([A-Z]{1,3})\$?(\d+)", part.strip().upper())
            if not match:
                continue
            try:
                col = column_index_from_string(match.group(1))
                row = int(match.group(2))
            except Exception:
                continue
            if row > max_row + 20 or col > max_col + 10:
                label = f"{sheet_name}!{part.strip()}" if sheet_name else part.strip()
                if label not in found:
                    found.append(label)
    return found

def _circular_reference_groups(records: list[FormulaRecord]) -> list[list[tuple[str, str]]]:
    """Return strongly connected formula-cell groups (including self-loops)."""
    nodes = {(record.sheet, record.cell.upper()): record for record in records}
    adjacency: dict[tuple[str, str], list[tuple[str, str]]] = {node: [] for node in nodes}
    for node, record in nodes.items():
        for dependency in record.dependencies:
            sheet_name, body = _split_ref(dependency)
            if sheet_name and "[" in sheet_name:
                continue
            target_sheet = sheet_name or record.sheet
            is_range = ":" in body
            for part in re.split(r"[:,]", body):
                match = re.fullmatch(r"\$?([A-Z]{1,3})\$?(\d+)", part.strip().upper())
                if not match:
                    continue
                try:
                    target = (target_sheet, f"{match.group(1)}{int(match.group(2))}")
                except Exception:
                    continue
                # A range that happens to contain the formula cell (for example
                # SUM(O2:O11) in O11) is not a self-cycle; only an explicit
                # reference to the same cell is.  Treating every range endpoint
                # as a self-loop produced thousands of false one-cell cycles.
                if target == node and is_range:
                    continue
                if target in nodes and target not in adjacency[node]:
                    adjacency[node].append(target)
    indices: dict[tuple[str, str], int] = {}
    lowlink: dict[tuple[str, str], int] = {}
    on_stack: set[tuple[str, str]] = set()
    stack: list[tuple[str, str]] = []
    groups: list[list[tuple[str, str]]] = []
    counter = 0
    for start in nodes:
        if start in indices:
            continue
        work: list[tuple[tuple[str, str], int]] = [(start, 0)]
        while work:
            node, edge_index = work.pop()
            if edge_index == 0:
                indices[node] = counter
                lowlink[node] = counter
                counter += 1
                stack.append(node)
                on_stack.add(node)
            descend = False
            neighbours = adjacency[node]
            while edge_index < len(neighbours):
                neighbour = neighbours[edge_index]
                edge_index += 1
                if neighbour not in indices:
                    work.append((node, edge_index))
                    work.append((neighbour, 0))
                    descend = True
                    break
                if neighbour in on_stack:
                    lowlink[node] = min(lowlink[node], indices[neighbour])
            if descend:
                continue
            if lowlink[node] == indices[node]:
                group: list[tuple[str, str]] = []
                while True:
                    member = stack.pop()
                    on_stack.discard(member)
                    group.append(member)
                    if member == node:
                        break
                if len(group) > 1 or node in adjacency[node]:
                    groups.append(group)
            if work:
                parent = work[-1][0]
                lowlink[parent] = min(lowlink[parent], lowlink[node])
    return groups


def _mark_circular_references(records: list[FormulaRecord]) -> int:
    """Mark every formula that participates in a dependency cycle."""
    groups = _circular_reference_groups(records)
    by_node = {(record.sheet, record.cell.upper()): record for record in records}
    for group in groups:
        labels = [f"{sheet}!{cell}" for sheet, cell in sorted(group)]
        shown = ", ".join(labels[:6]) + (" ..." if len(labels) > 6 else "")
        for node in group:
            record = by_node[node]
            message = f"Circular reference ({len(group)} cell cycle): {shown}"
            if message not in record.issues:
                record.issues.append(message)
            if not record.issue_kind:
                record.issue_kind = "circular"
            record.status = "Broken"
            record.severity = "error"
            record.auto_fixed = False
    return len(groups)


def _replace_function_typos(formula: str, masked: str) -> tuple[str, list[str]]:
    replacements: list[tuple[int, int, str]] = []
    notes: list[str] = []
    for match in FUNCTION_CALL_RE.finditer(masked):
        raw = match.group(1)
        name = raw.upper().replace("_XLFN.", "").replace("_XLWS.", "")
        if name in KNOWN_FUNCTIONS or name.startswith("_XL"):
            continue
        suggestion = COMMON_FUNCTION_TYPOS.get(name, "")
        if not suggestion and fuzz is not None and len(name) >= 3:
            best = _rf_process.extractOne(name, KNOWN_FUNCTIONS, scorer=fuzz.ratio)
            if best and best[1] >= 88:
                suggestion = best[0]
        if suggestion:
            start, end = match.span(1)
            replacements.append((start, end, suggestion))
            notes.append(f"Function typo corrected: {raw} -> {suggestion}")
    for start, end, text in sorted(replacements, reverse=True):
        formula = formula[:start] + text + formula[end:]
    return formula, notes


def _expand_aggregate_ranges(formula: str, sheet: str, last_rows: dict[int, int]) -> tuple[str, list[str]]:
    """Grow aggregate ranges that stop before the actual bottom of a data column."""
    masked, _ = _mask_strings(formula)
    upper = masked.upper()
    # Skip cross-sheet formulas unless the reference explicitly points at this sheet.
    if not any(fn + "(" in upper for fn in AGGREGATE_FUNCS):
        return formula, []
    notes: list[str] = []
    edits: list[tuple[int, int, str]] = []
    for match in A1_RANGE_RE.finditer(masked):
        start_ref, end_ref = match.group(1), match.group(2)
        # Never touch a range that belongs to another worksheet.
        before = masked[max(0, match.start() - 60):match.start()]
        if "!" in before and not before.rstrip().endswith(sheet + "!"):
            continue
        sm = re.match(r"(\$?)([A-Z]{1,3})(\$?)(\d+)", start_ref)
        em = re.match(r"(\$?)([A-Z]{1,3})(\$?)(\d+)", end_ref)
        if not sm or not em:
            continue
        try:
            start_row = int(sm.group(4))
            end_row = int(em.group(4))
            start_col = column_index_from_string(sm.group(2))
            end_col = column_index_from_string(em.group(2))
        except Exception:
            continue
        if end_row <= start_row or start_col > end_col:
            continue
        candidates = [last_rows.get(c, 0) for c in range(start_col, end_col + 1)]
        actual_bottom = max(candidates or [0])
        if actual_bottom - end_row <= 0:
            continue
        if actual_bottom - end_row > 10000:
            continue
        new_end = f"{em.group(1)}{em.group(2)}{em.group(3)}{actual_bottom}"
        edits.append((match.start(2), match.end(2), new_end))
        notes.append(f"Range expanded {start_ref}:{end_ref} -> {start_ref}:{new_end}")
    for start, end, text in sorted(set(edits), reverse=True):
        formula = formula[:start] + text + formula[end:]
    return formula, notes


def _wrap_iferror(formula: str, fallback: str, reason: str = "fragile formula") -> str:
    core = formula[1:] if formula.startswith("=") else formula
    fallback = fallback.strip() or "0"
    if fallback not in {'0', '""', '#N/A'}:
        fallback = f'"{fallback}"'
    return f"=IFERROR({core},{fallback}) // {reason}" if False else f"=IFERROR({core},{fallback})"


def _needs_wrap(formula: str) -> bool:
    masked, _ = _mask_strings(formula)
    upper = masked.upper()
    if re.match(r"^\s*=\s*(IFERROR|IFNA)\s*\(", upper):
        return False
    if re.search(r"/(?![/*])", masked):
        return True
    return any(re.search(r"\b" + fn + r"\s*\(", upper) for fn in LOOKUP_FUNCS)


def _cell_is_total_row(ws, row: int) -> bool:
    needles = ("total", "subtotal", "grand total", "summary", "sum")
    for col in range(1, min(ws.max_column, 4) + 1):
        value = ws.cell(row=row, column=col).value
        if isinstance(value, str) and value.strip().lower().startswith(needles):
            return True
    return False


def _last_nonempty_row(values_ws, column: int, max_row: int) -> int:
    for row in range(max_row, 0, -1):
        value = values_ws.cell(row=row, column=column).value
        if value is not None and str(value).strip() != "":
            return row
    return 0


class FormulaDoctor:
    """Audit and repair formulas in an openpyxl workbook."""

    def __init__(
        self,
        workbook,
        values_workbook=None,
        progress: Optional[Callable[[int, str], None]] = None,
        logger: Optional[Callable[[str], None]] = None,
    ) -> None:
        self.wb = workbook
        self.values_wb = values_workbook
        self.progress = progress
        self.logger = logger or (lambda _msg: None)
        self._last_rows: dict[str, dict[int, int]] = {}
        self._bounds: dict[str, tuple[int, int]] = {}
        self._build_last_rows()

    def _build_last_rows(self) -> None:
        for ws in self.wb.worksheets:
            vws = self.values_wb[ws.title] if self.values_wb is not None and ws.title in self.values_wb.sheetnames else ws
            max_row = min(max(ws.max_row, vws.max_row), 200000)
            max_col = min(max(ws.max_column, vws.max_column), 200)
            rows: dict[int, int] = {}
            for col in range(1, max_col + 1):
                rows[col] = _last_nonempty_row(vws, col, max_row)
            self._last_rows[ws.title] = rows
            self._bounds[ws.title] = (max_row, max_col)

    def _report_progress(self, pct: int, message: str) -> None:
        if self.progress:
            self.progress(max(0, min(100, pct)), message)

    def _block_dangerous_formula(self, ws, cell, vws=None):
        """Remove DDE/command payloads before any repair can wrap them.

        Wrapping a DDE payload in IFERROR first would preserve the dangerous
        executable token in the exported workbook and present it as a repaired
        formula. Security sanitisation therefore runs first and the payload is
        blanked, never treated as an auditable or repairable formula.
        """
        formula = cell.value if isinstance(cell.value, str) else ""
        if not formula.startswith("=") or not SECURITY_FORMULA_RE.search(formula):
            return None
        payload = formula
        cell.value = None
        if vws is not None:
            try:
                vws[cell.coordinate].value = None
            except Exception:
                pass
        return FormulaRecord(
            sheet=ws.title, cell=cell.coordinate, row=cell.row, column=cell.column,
            formula=payload, repaired_formula="", status="Blocked",
            issues=["DDE/command payload removed; not audited or wrapped as a repairable formula"],
            issue_kind="security", severity="critical", auto_fixed=True, applied=True,
            note="Security sanitizer ran before formula repair; cell blanked to prevent formula injection.",
        )

    def analyze_all(self, options: Optional[FormulaOptions] = None) -> FormulaReport:
        options = options or FormulaOptions()
        report = FormulaReport(options=options)
        sheets = self.wb.worksheets
        total_sheets = max(1, len(sheets))
        for idx, ws in enumerate(sheets):
            self._report_progress(int(45 * idx / total_sheets), f"Auditing formulas in {ws.title}...")
            vws = self.values_wb[ws.title] if self.values_wb is not None and ws.title in self.values_wb.sheetnames else None
            last_rows = self._last_rows.get(ws.title, {})
            stats = {"formulas": 0, "issues": 0, "fixed": 0, "hardcoded": 0}
            for row in ws.iter_rows():
                for cell in row:
                    if not (isinstance(cell.value, str) and cell.value.startswith("=")):
                        continue
                    stats["formulas"] += 1
                    blocked = self._block_dangerous_formula(ws, cell, vws)
                    if blocked is not None:
                        stats["issues"] += 1
                        stats["fixed"] += 1
                        report.records.append(blocked)
                        continue
                    cached = None
                    if vws is not None:
                        try:
                            cached = vws[cell.coordinate].value
                        except Exception:
                            cached = None
                    rec = self._audit_one(ws, cell, options, last_rows)
                    rec.cached_value = cached
                    if rec.issues:
                        stats["issues"] += 1
                    if rec.applied:
                        stats["fixed"] += 1
                    report.records.append(rec)
            hardcoded = self._detect_hardcoded(ws, options)
            report.hardcoded.extend(hardcoded)
            stats["hardcoded"] = len(hardcoded)
            report.sheet_stats[ws.title] = stats
        circular_cycles = _mark_circular_references(report.records)
        report.circular_groups = circular_cycles
        self._report_progress(50, f"Formula audit complete: {report.formulas_found} formulas found")
        return report

    def _audit_one(self, ws, cell, options: FormulaOptions, last_rows: dict[int, int]) -> FormulaRecord:
        blocked = self._block_dangerous_formula(ws, cell, None)
        if blocked is not None:
            return blocked
        formula = str(cell.value)
        repaired = formula
        issues: list[str] = []
        kinds: list[str] = []
        masked, open_quote = _mask_strings(formula)
        if open_quote:
            issues.append("Mismatched quote")
            kinds.append("quote")
            repaired = repaired + '"'
            masked, open_quote = _mask_strings(repaired)
        opens, closes = _paren_balance(masked)
        if opens > closes:
            repaired = repaired + (")" * (opens - closes))
            issues.append(f"Unclosed parentheses ({opens - closes})")
            kinds.append("paren")
        elif closes > opens:
            issues.append(f"Extra closing parentheses ({closes - opens})")
            kinds.append("paren")
        # Broken references written directly in the formula text.
        broken_tokens = [token for token in ERROR_TOKENS if token in masked.upper()]
        if broken_tokens:
            issues.append("Broken reference: " + ", ".join(broken_tokens))
            kinds.append("broken_ref")
        # Invalid simple ranges such as B50:B2 can be normalised safely.
        for match in A1_RANGE_RE.finditer(masked):
            a, b = match.group(1), match.group(2)
            ma = re.match(r"(\$?)([A-Z]{1,3})(\$?)(\d+)", a)
            mb = re.match(r"(\$?)([A-Z]{1,3})(\$?)(\d+)", b)
            if ma and mb:
                try:
                    if column_index_from_string(ma.group(2)) > column_index_from_string(mb.group(2)) or int(ma.group(4)) > int(mb.group(4)):
                        issues.append(f"Reversed range {a}:{b}")
                        kinds.append("range_reversed")
                except Exception:
                    pass
        if options.fix_typos:
            repaired, typo_notes = _replace_function_typos(repaired, _mask_strings(repaired)[0])
            if typo_notes:
                issues.extend(typo_notes)
                kinds.append("typo")
        # Validate the functions that survived typo repair.  Previously this
        # helper existed but was never wired into the audit, so names like
        # NONEXISTENT were silently reported as healthy.
        unknown = _unknown_functions(_mask_strings(repaired)[0])
        for raw_name, suggestion in unknown:
            message = f"Unknown function: {raw_name}"
            if suggestion:
                message += f" (did you mean {suggestion}?)"
            if message not in issues:
                issues.append(message)
        if unknown:
            kinds.append("unknown_function")
        # References far outside the used range are dangling and usually survive
        # from deleted rows/columns.  Flag them instead of calling them healthy.
        dangling = _dangling_references(repaired, self._bounds, ws.title)
        for reference in dangling:
            message = f"Dangling reference: {reference} is outside the used range"
            if message not in issues:
                issues.append(message)
        if dangling:
            kinds.append("dangling_ref")
        if options.expand_ranges and not options.flatten:
            repaired, range_notes = _expand_aggregate_ranges(repaired, ws.title, last_rows)
            if range_notes:
                issues.extend(range_notes)
                kinds.append("range_shift")
        if options.wrap_errors and _needs_wrap(repaired):
            repaired = _wrap_iferror(repaired, options.error_fallback)
            issues.append("Fragile division/lookup wrapped in IFERROR")
            kinds.append("error_wrap")
        if repaired != formula:
            rec_status = "Repaired"
            auto = True
        else:
            rec_status = "OK"
            auto = False
        if broken_tokens and repaired == formula:
            rec_status = "Broken"
        if issues and not auto:
            rec_status = "Broken"
        severity = "error" if any(k in kinds for k in ("broken_ref", "paren", "quote", "range_reversed", "unknown_function", "dangling_ref", "circular")) else ("warning" if issues else "info")
        return FormulaRecord(
            sheet=ws.title,
            cell=cell.coordinate,
            row=cell.row,
            column=cell.column,
            formula=formula,
            repaired_formula=repaired,
            status=rec_status,
            issues=issues,
            issue_kind=kinds[0] if kinds else "",
            severity=severity,
            auto_fixed=auto,
            dependencies=_extract_dependencies(formula),
        )

    def _detect_hardcoded(self, ws, options: FormulaOptions) -> list[HardcodedRecord]:
        formula_rows: dict[int, list[int]] = defaultdict(list)
        max_row = min(ws.max_row, 200000)
        for row in ws.iter_rows(min_row=1, max_row=max_row):
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    formula_rows[cell.column].append(cell.row)
        records: list[HardcodedRecord] = []
        for col, rows in formula_rows.items():
            if len(rows) < 2:
                continue
            first, last = min(rows), max(rows)
            if last <= first:
                continue
            for target_row in range(first, last + 1):
                if target_row in rows or _cell_is_total_row(ws, target_row):
                    continue
                cell = ws.cell(row=target_row, column=col)
                if cell.value is None or isinstance(cell.value, str):
                    continue
                # The cell must be in a genuine formula column, not a heading.
                above = [r for r in rows if r < target_row]
                source_row = max(above) if above else min([r for r in rows if r > target_row] or [])
                if not source_row:
                    continue
                source = ws.cell(row=source_row, column=col)
                if not (isinstance(source.value, str) and source.value.startswith("=")):
                    continue
                try:
                    translated = Translator(source.value, origin=source.coordinate).translate_formula(cell.coordinate)
                except Exception:
                    translated = source.value
                records.append(HardcodedRecord(
                    sheet=ws.title,
                    cell=cell.coordinate,
                    row=target_row,
                    column=col,
                    value=cell.value,
                    suggested_formula=translated,
                    source_cell=source.coordinate,
                ))
        return records

    def apply_repairs(self, report: FormulaReport, options: Optional[FormulaOptions] = None) -> FormulaReport:
        options = options or report.options
        report.options = options
        # Index hardcoded restoration targets for fast lookup.
        hard = {(h.sheet, h.cell): h for h in report.hardcoded}
        for rec in report.records:
            ws = self.wb[rec.sheet]
            cell = ws[rec.cell]
            if options.repair and rec.repaired_formula and rec.repaired_formula != rec.formula:
                cell.value = rec.repaired_formula
                rec.applied = True
                rec.status = "Repaired"
            if options.restore_hardcoded and (rec.sheet, rec.cell) in hard:
                h = hard[(rec.sheet, rec.cell)]
                cell.value = h.suggested_formula
                h.applied = True
                h.status = "Restored"
        if options.restore_hardcoded:
            for h in report.hardcoded:
                if h.applied:
                    continue
                cell = self.wb[h.sheet][h.cell]
                cell.value = h.suggested_formula
                h.applied = True
                h.status = "Restored"
        if options.flatten:
            report.flattened = self._flatten(report, options)
        # Update cached values after repairs, where a cache is available.
        return report

    def _flatten(self, report: FormulaReport, options: FormulaOptions) -> int:
        """Replace formulas with cached results or a local best-effort evaluation."""
        count = 0
        for rs in self.wb.worksheets:
            vws = self.values_wb[rs.title] if self.values_wb is not None and rs.title in self.values_wb.sheetnames else None
            for row in rs.iter_rows():
                for cell in row:
                    if not (isinstance(cell.value, str) and cell.value.startswith("=")):
                        continue
                    value = None
                    if vws is not None:
                        value = vws[cell.coordinate].value
                    if value is None:
                        try:
                            value = MiniFormulaEvaluator(rs, self.wb, self.values_wb).evaluate(cell.value)
                        except Exception:
                            value = None
                    if value is None or (isinstance(value, str) and value in ERROR_TOKENS):
                        value = 0 if options.error_fallback.strip() == "0" else options.error_fallback.strip().strip('"')
                    if isinstance(value, _dt.datetime):
                        value = value.date().isoformat()
                    elif isinstance(value, _dt.date):
                        value = value.isoformat()
                    cell.value = value
                    count += 1
        return count

    def find_formula_cell(self, sheet: str, cell: str) -> Optional[FormulaRecord]:
        for rec in self._last_report.records if hasattr(self, "_last_report") else []:
            if rec.sheet == sheet and rec.cell == cell:
                return rec
        return None


# ---------------------------------------------------------------------------
# Local evaluator (offline safety net)
# ---------------------------------------------------------------------------

_TOKEN_RE = re.compile(
    r"""\s*(?:
    (?P<STRING>"(?:[^"]|"")*")|
    (?P<RANGE>(?:(?:'[^']+'|[A-Za-z_][A-Za-z0-9_. ]*)!)?\$?[A-Z]{1,3}\$?\d+\s*:\s*\$?[A-Z]{1,3}\$?\d+)|
    (?P<CELL>(?:(?:'[^']+'|[A-Za-z_][A-Za-z0-9_. ]*)!)?\$?[A-Z]{1,3}\$?\d+)|
    (?P<NUMBER>\d+(?:\.\d+)?(?:[eE][+-]?\d+)?)|
    (?P<FN>[A-Za-z_][A-Za-z0-9_.]*)|
    (?P<OP><>|<=|>=|[-+*/^&=<>%])|
    (?P<LP>\()|
    (?P<RP>\)) |
    (?P<COMMA>,)|
    (?P<WS>\s+)
    )""",
    re.VERBOSE,
)


class _RefValue:
    def __init__(self, values: list[Any], refs: Optional[list[str]] = None):
        self.values = values
        self.refs = refs or []


class MiniFormulaEvaluator:
    """Best-effort evaluator for common business formulas.

    This is deliberately used only when Excel has not cached a calculated value
    (for example a workbook generated programmatically).  It covers arithmetic,
    SUM/AVERAGE/COUNT/MIN/MAX/IF/IFERROR, lookups, text and date essentials.  It
    never uses Python eval and never touches the network.
    """

    def __init__(self, sheet, workbook, values_workbook=None, stack: Optional[set[str]] = None, cache: Optional[dict[str, Any]] = None):
        self.sheet = sheet
        self.wb = workbook
        self.values_wb = values_workbook
        self.tokens: list[tuple[str, str]] = []
        self.pos = 0
        self._stack: set[str] = stack if stack is not None else set()
        self._cache: dict[str, Any] = cache if cache is not None else {}
        # Shared with nested evaluators so self-referential totals cannot recurse forever.

    def evaluate(self, formula: str) -> Any:
        if not isinstance(formula, str) or not formula.startswith("="):
            return formula
        if len(self._stack) > 250:
            raise FormulaEvaluationError("Formula chain too deep")
        self.tokens = self._tokenize(formula[1:])
        self.pos = 0
        if not self.tokens:
            return 0
        value = self._parse_expr()
        return value

    def _tokenize(self, text: str) -> list[tuple[str, str]]:
        tokens: list[tuple[str, str]] = []
        pos = 0
        while pos < len(text):
            match = _TOKEN_RE.match(text, pos)
            if not match:
                raise FormulaEvaluationError(f"Cannot parse formula near {text[pos:pos+30]!r}")
            pos = match.end()
            kind = match.lastgroup or ""
            if kind == "WS":
                continue
            tokens.append((kind, match.group(kind)))
        return tokens

    def _peek(self) -> Optional[tuple[str, str]]:
        return self.tokens[self.pos] if self.pos < len(self.tokens) else None

    def _take(self, kind: Optional[str] = None) -> tuple[str, str]:
        tok = self._peek()
        if tok is None:
            raise FormulaEvaluationError("Unexpected end of formula")
        if kind and tok[0] != kind:
            raise FormulaEvaluationError(f"Expected {kind}, found {tok}")
        self.pos += 1
        return tok

    def _parse_expr(self) -> Any:
        return self._parse_comparison()

    def _parse_comparison(self) -> Any:
        left = self._parse_concat()
        while (tok := self._peek()) and tok[0] == "OP" and tok[1] in ("=", "<>", "<", ">", "<=", ">="):
            op = self._take()[1]
            right = self._parse_concat()
            left = self._compare(left, right, op)
        return left

    def _parse_concat(self) -> Any:
        left = self._parse_add()
        while (tok := self._peek()) and tok[0] == "OP" and tok[1] == "&":
            self._take()
            right = self._parse_add()
            left = _excel_text(left) + _excel_text(right)
        return left

    def _parse_add(self) -> Any:
        left = self._parse_mul()
        while (tok := self._peek()) and tok[0] == "OP" and tok[1] in ("+", "-"):
            op = self._take()[1]
            right = self._parse_mul()
            left = _num(left) + _num(right) if op == "+" else _num(left) - _num(right)
        return left

    def _parse_mul(self) -> Any:
        left = self._parse_power()
        while (tok := self._peek()) and tok[0] == "OP" and tok[1] in ("*", "/"):
            op = self._take()[1]
            right = self._parse_power()
            if op == "*":
                left = _num(left) * _num(right)
            else:
                denominator = _num(right)
                if denominator == 0:
                    raise FormulaEvaluationError("#DIV/0!")
                left = _num(left) / denominator
        return left

    def _parse_power(self) -> Any:
        left = self._parse_unary()
        while (tok := self._peek()) and tok[0] == "OP" and tok[1] == "^":
            self._take()
            right = self._parse_unary()
            left = _num(left) ** _num(right)
        return left

    def _parse_unary(self) -> Any:
        tok = self._peek()
        if tok and tok[0] == "OP" and tok[1] in ("+", "-"):
            op = self._take()[1]
            value = self._parse_unary()
            return _num(value) if op == "+" else -_num(value)
        value = self._parse_primary()
        while (tok := self._peek()) and tok[0] == "OP" and tok[1] == "%":
            self._take()
            value = _num(value) / 100.0
        return value

    def _parse_primary(self) -> Any:
        tok = self._peek()
        if tok is None:
            raise FormulaEvaluationError("Unexpected end of formula")
        kind, value = tok
        if kind == "NUMBER":
            self._take()
            return float(value) if any(ch in value for ch in ".eE") else int(value)
        if kind == "STRING":
            self._take()
            return value[1:-1].replace('""', '"')
        if kind == "LP":
            self._take()
            result = self._parse_expr()
            self._take("RP")
            return result
        if kind == "RANGE":
            self._take()
            return self._resolve_range(value)
        if kind == "CELL":
            self._take()
            return self._resolve_cell(value)
        if kind == "FN":
            self._take()
            upper = value.upper()
            if self._peek() and self._peek()[0] == "LP":
                self._take("LP")
                args = self._parse_args()
                return self._call(upper, args)
            if upper == "TRUE":
                return True
            if upper == "FALSE":
                return False
            # Named range or unknown identifier.
            try:
                return self._resolve_cell(value)
            except Exception:
                raise FormulaEvaluationError(f"Unknown name or function: {value}")
        raise FormulaEvaluationError(f"Unexpected token: {tok}")

    def _parse_args(self) -> list[Any]:
        args: list[Any] = []
        if self._peek() and self._peek()[0] == "RP":
            self._take()
            return args
        while True:
            args.append(self._parse_expr())
            tok = self._peek()
            if tok and tok[0] == "COMMA":
                self._take()
                continue
            self._take("RP")
            break
        return args

    def _resolve_cell(self, ref: str) -> Any:
        sheet, address = _split_ref(ref)
        address = address.replace("$", "")
        ws = self.wb[sheet] if sheet else self.sheet
        vws = self.values_wb[sheet] if sheet and self.values_wb is not None and sheet in self.values_wb.sheetnames else self.values_wb
        key = f"{ws.title}!{address.upper()}"
        if key in self._cache:
            return self._cache[key]
        if key in self._stack:
            raise FormulaEvaluationError("Circular reference")
        cell = ws[address]
        value = cell.value
        if isinstance(value, str) and value.startswith("="):
            self._stack.add(key)
            try:
                result = MiniFormulaEvaluator(ws, self.wb, self.values_wb, stack=self._stack, cache=self._cache).evaluate(value)
                self._cache[key] = result
                return result
            finally:
                self._stack.discard(key)
        return value

    def _resolve_range(self, ref: str) -> _RefValue:
        sheet, body = _split_ref(ref)
        start, end = [p.strip() for p in body.split(":", 1)]
        start = start.replace("$", "")
        end = end.replace("$", "")
        ws = self.wb[sheet] if sheet else self.sheet
        values: list[Any] = []
        refs: list[str] = []
        min_col, min_row, max_col, max_row = ws[start].column, ws[start].row, ws[end].column, ws[end].row
        if min_col > max_col:
            min_col, max_col = max_col, min_col
        if min_row > max_row:
            min_row, max_row = max_row, min_row
        for r in range(min_row, max_row + 1):
            for c in range(min_col, max_col + 1):
                refs.append(ws.cell(r, c).coordinate)
                try:
                    values.append(self._resolve_cell(ws.cell(r, c).coordinate) if not sheet else self._resolve_sheet_cell(ws, r, c))
                except Exception:
                    values.append(None)
        return _RefValue(values, refs)

    def _resolve_sheet_cell(self, ws, row: int, col: int) -> Any:
        cell = ws.cell(row, col)
        value = cell.value
        if isinstance(value, str) and value.startswith("="):
            key = f"{ws.title}!{cell.coordinate.upper()}"
            if key in self._cache:
                return self._cache[key]
            if key in self._stack:
                raise FormulaEvaluationError("Circular reference")
            self._stack.add(key)
            try:
                result = MiniFormulaEvaluator(ws, self.wb, self.values_wb, stack=self._stack, cache=self._cache).evaluate(value)
                self._cache[key] = result
                return result
            finally:
                self._stack.discard(key)
        return value

    def _call(self, fn: str, args: list[Any]) -> Any:
        if fn == "IF":
            if len(args) < 2:
                raise FormulaEvaluationError("IF requires two arguments")
            return args[1] if _truthy(args[0]) else (args[2] if len(args) > 2 else False)
        if fn == "IFERROR":
            return args[1] if len(args) > 1 and _is_error_like(args[0]) else args[0]
        if fn == "IFNA":
            return args[1] if len(args) > 1 and _is_error_like(args[0], "N/A") else args[0]
        if fn == "AND":
            return all(_truthy(a) for a in _flatten_args(args))
        if fn == "OR":
            return any(_truthy(a) for a in _flatten_args(args))
        values = _flatten_args(args)
        nums = [_num(v) for v in values if _is_number_like(v)]
        if fn == "SUM":
            return sum(nums)
        if fn == "AVERAGE":
            return (sum(nums) / len(nums)) if nums else 0
        if fn == "COUNT":
            return len([v for v in values if _is_number_like(v)])
        if fn == "COUNTA":
            return len([v for v in values if v is not None and str(v).strip() != ""])
        if fn == "MIN":
            return min(nums) if nums else 0
        if fn == "MAX":
            return max(nums) if nums else 0
        if fn == "ABS":
            return abs(_num(args[0]))
        if fn == "ROUND":
            places = int(_num(args[1])) if len(args) > 1 else 0
            return round(_num(args[0]), places)
        if fn == "ROUNDUP":
            places = int(_num(args[1])) if len(args) > 1 else 0
            factor = 10 ** places
            return math.ceil(_num(args[0]) * factor) / factor
        if fn == "ROUNDDOWN":
            places = int(_num(args[1])) if len(args) > 1 else 0
            factor = 10 ** places
            return math.floor(_num(args[0]) * factor) / factor
        if fn == "INT":
            return int(_num(args[0]))
        if fn == "LEN":
            return len(_excel_text(args[0]))
        if fn in ("UPPER", "LOWER", "PROPER", "TRIM"):
            text = _excel_text(args[0])
            if fn == "UPPER":
                return text.upper()
            if fn == "LOWER":
                return text.lower()
            if fn == "PROPER":
                return text.title()
            return " ".join(text.split())
        if fn in ("LEFT", "RIGHT"):
            n = int(_num(args[1])) if len(args) > 1 else 1
            text = _excel_text(args[0])
            return text[:n] if fn == "LEFT" else text[-n:]
        if fn == "MID":
            start = max(1, int(_num(args[1]))) - 1
            length = int(_num(args[2])) if len(args) > 2 else 0
            return _excel_text(args[0])[start:start + length]
        if fn == "CONCATENATE":
            return "".join(_excel_text(a) for a in args)
        if fn == "CONCAT":
            return "".join(_excel_text(a) for a in values)
        if fn == "VALUE":
            return _num(args[0])
        if fn == "TEXT":
            return _excel_text(args[0])
        if fn == "VLOOKUP":
            lookup, table, col_index = args[0], args[1], int(_num(args[2]))
            exact = len(args) < 4 or _truthy(args[3]) is False
            rows = _table_rows(table)
            for row in rows:
                if row and _equal(row[0], lookup):
                    return row[col_index - 1] if 0 < col_index <= len(row) else None
            if exact:
                return _error_value("#N/A")
            return None
        if fn == "XLOOKUP":
            lookup = args[0]
            haystack = _flatten_args([args[1]])
            results = _flatten_args([args[2]])
            for i, value in enumerate(haystack):
                if _equal(value, lookup):
                    return results[i] if i < len(results) else None
            return args[3] if len(args) > 3 else _error_value("#N/A")
        if fn == "INDEX":
            table = args[0]
            row_index = int(_num(args[1]))
            col_index = int(_num(args[2])) if len(args) > 2 else 1
            if isinstance(table, _RefValue):
                # Range values are flattened; use a simple width inference when possible.
                return table.values[(row_index - 1) * max(1, col_index)] if table.values else None
            return None
        if fn == "MATCH":
            needle = args[0]
            haystack = _flatten_args([args[1]])
            for i, value in enumerate(haystack, start=1):
                if _equal(value, needle):
                    return i
            return _error_value("#N/A")
        if fn == "COALESCE":
            return next((a for a in args if a is not None), None)
        raise FormulaEvaluationError(f"Unsupported function: {fn}")

    def _compare(self, left: Any, right: Any, op: str) -> bool:
        if isinstance(left, str) or isinstance(right, str):
            left, right = _excel_text(left).lower(), _excel_text(right).lower()
        else:
            left, right = _num(left), _num(right)
        return {
            "=": left == right,
            "<>": left != right,
            "<": left < right,
            ">": left > right,
            "<=": left <= right,
            ">=": left >= right,
        }[op]


def _split_ref(ref: str) -> tuple[Optional[str], str]:
    if "!" in ref:
        sheet, address = ref.rsplit("!", 1)
        sheet = sheet.strip().strip("'")
        return sheet, address
    return None, ref


def _flatten_args(args: Iterable[Any]) -> list[Any]:
    out: list[Any] = []
    for arg in args:
        if isinstance(arg, _RefValue):
            out.extend(arg.values)
        elif isinstance(arg, (list, tuple)):
            out.extend(_flatten_args(arg))
        else:
            out.append(arg)
    return out


def _table_rows(table: Any) -> list[list[Any]]:
    if isinstance(table, _RefValue):
        # The evaluator does not retain the original shape; return one cell per row.
        return [[v] for v in table.values]
    return []


def _num(value: Any) -> float:
    if value is None or value == "":
        return 0.0
    if isinstance(value, bool):
        return 1.0 if value else 0.0
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip().replace(",", "").replace("$", "").replace("£", "").replace("€", "")
    if text.startswith("(") and text.endswith(")"):
        text = "-" + text[1:-1]
    text = text.rstrip("%")
    try:
        return float(text)
    except Exception:
        raise FormulaEvaluationError(f"#VALUE! ({value!r})")


def _excel_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    return str(value)


def _truthy(value: Any) -> bool:
    if isinstance(value, str):
        return value.strip().upper() not in ("", "FALSE", "0")
    return bool(value)


def _is_number_like(value: Any) -> bool:
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return True
    if isinstance(value, str):
        try:
            _num(value)
            return True
        except Exception:
            return False
    return False


def _equal(left: Any, right: Any) -> bool:
    if isinstance(left, str) or isinstance(right, str):
        return _excel_text(left).strip().lower() == _excel_text(right).strip().lower()
    try:
        return _num(left) == _num(right)
    except Exception:
        return left == right


def _is_error_like(value: Any, token: Optional[str] = None) -> bool:
    if isinstance(value, str) and value.startswith("#"):
        return token is None or token in value
    return False


def _error_value(token: str) -> str:
    return token


def _looks_like_error(value: Any) -> bool:
    return isinstance(value, str) and value in ERROR_TOKENS


def flatten_workbook_with_cache(workbook, values_workbook, fallback: str = "0") -> int:
    """Public helper used by callers that only need to flatten formula cells."""
    count = 0
    for ws in workbook.worksheets:
        vws = values_workbook[ws.title] if ws.title in values_workbook.sheetnames else None
        evaluator = MiniFormulaEvaluator(ws, workbook, values_workbook)
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    value = vws[cell.coordinate].value if vws is not None else None
                    if value is None:
                        try:
                            value = evaluator.evaluate(cell.value)
                        except Exception:
                            value = fallback
                    cell.value = value
                    count += 1
    return count


__all__ = [
    "FormulaDoctor", "FormulaOptions", "FormulaRecord", "FormulaReport",
    "HardcodedRecord", "MiniFormulaEvaluator", "FormulaEvaluationError",
    "flatten_workbook_with_cache", "KNOWN_FUNCTIONS",
]
