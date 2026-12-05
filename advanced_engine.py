"""Advanced analysis: zones, locale evidence, entities, forensics, and rules."""
from __future__ import annotations

from dataclasses import dataclass, field, asdict
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
import difflib
import hashlib
import json
import math
from pathlib import Path
import re
import unicodedata
from typing import Any, Iterable, Optional

from formula_ast import (
    FormulaFinding, FormulaParseError, analyze_formula, cycle_blast_radius,
    parse_formula, references, rewrite_same_row_columns, symbolic_summary,
)
from deep_cleaner import (
    ID_HINT_RE, NULL_TOKENS, _date_evidence_dayfirst, _is_blank, _looks_like_date_text,
    clean_text, normalize_email, normalize_phone, parse_numeric,
    robust_parse_date,
)


PERIOD_RE = re.compile(r"^(?:\d{4}[-/.]?Q[1-4]|Q[1-4][-_/]?\d{4}|\d{4}[-/.]\d{1,2}|\d{1,2}[-/.]\d{4}|(?:19|20)\d{2})$", re.I)
DATE_LIKE_RE = re.compile(r"^\s*(?:\d{1,4}\s*[/.-]\s*\d{1,2}(?:\s*[/.-]\s*\d{1,4})?|\d{5}(?:\.0+)?|(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\b)", re.I)
TOTAL_RE = re.compile(r"(?i)(?:^|\b)(?:sub[- ]?total|grand[- ]?total|total|roll[- ]?up|মোট|সর্বমোট|المجموع|الإجمالي|合计|总计|小计)(?:$|\b)")
DDE_RE = re.compile(r"(?i)(?:cmd\||msexcel\||msaccess\||dde\b|\|\s*'!|=cmd)")

LEGAL_SUFFIXES = {
    "ltd", "limited", "llc", "inc", "incorporated", "corp", "corporation",
    "co", "company", "plc", "pvt", "private", "gmbh", "sarl", "ltda", "kft",
    "ag", "bv", "nv", "sa", "srl", "spa", "pte", "sdn", "bhd", "oy", "ab",
    "লিমিটেড", "লিঃ", "প্রাঃ", "মহাজন", "محدودة", "شركة", "المحدودة",
    "有限公司", "股份有限公司", "公司", "有限会社", "株式会社",
}
NAME_STOP_TOKENS = LEGAL_SUFFIXES | {"the", "and", "of", "and", "&"}


def _json_value(value: Any) -> Any:
    if value is None:
        return None
    if isinstance(value, (date, datetime)):
        return value.isoformat()
    if isinstance(value, Decimal):
        return str(value)
    if isinstance(value, float):
        if math.isnan(value) or math.isinf(value):
            return None
        return value
    if isinstance(value, (bool, int, str)):
        return value
    return str(value)


def _text(value: Any) -> str:
    return "" if value is None else str(value).strip()


def _date_ref(sheet: str, row: int, col: int) -> str:
    return f"{sheet}!{_col_letters(col)}{row}"


def _col_letters(index: int) -> str:
    if index < 1:
        return "A"
    out = ""
    while index:
        index, rem = divmod(index - 1, 26)
        out = chr(65 + rem) + out
    return out


def _cell_ref(row: int, col: int) -> str:
    return f"{_col_letters(col)}{row}"


@dataclass
class Zone:
    sheet: str
    index: int
    min_row: int
    min_col: int
    max_row: int
    max_col: int
    header_row: int
    orientation: str = "table"
    kind: str = "table"
    note: str = ""

    @property
    def range(self) -> str:
        return f"{_cell_ref(self.min_row, self.min_col)}:{_cell_ref(self.max_row, self.max_col)}"

    @property
    def rows(self) -> int:
        return max(0, self.max_row - self.min_row + 1)

    @property
    def cols(self) -> int:
        return max(0, self.max_col - self.min_col + 1)


@dataclass
class LocaleColumn:
    sheet: str
    column: str
    column_index: int
    total: int
    iso: int
    dmy: int
    mdy: int
    ambiguous: int
    decision: str
    confidence: float
    warnings: list[str] = field(default_factory=list)
    ambiguous_values: list[str] = field(default_factory=list)
    suggestions: list[str] = field(default_factory=list)


@dataclass
class LocaleReport:
    columns: list[LocaleColumn] = field(default_factory=list)
    review_columns: set[str] = field(default_factory=set)
    review_cells: set[str] = field(default_factory=set)

    @property
    def ambiguous_count(self) -> int:
        return sum(col.ambiguous for col in self.columns)


@dataclass
class EntityFinding:
    group_id: int
    key: str
    signal: str
    rows: list[str] = field(default_factory=list)
    cells: list[str] = field(default_factory=list)
    status: str = "Review"
    conflicts: list[str] = field(default_factory=list)
    confidence: float = 0.0
    note: str = ""


@dataclass
class EntityReport:
    groups: list[EntityFinding] = field(default_factory=list)
    review_columns: set[str] = field(default_factory=set)
    review_cells: set[str] = field(default_factory=set)

    @property
    def conflicts(self) -> int:
        return sum(1 for group in self.groups if group.status == "Quarantine")


@dataclass
class ForensicFinding:
    sheet: str
    cell: str
    kind: str
    severity: str
    detail: str
    value: Any = None
    suggestion: str = ""


@dataclass
class HiddenThreat:
    sheet: str
    cell: str
    threat: str
    severity: str
    detail: str
    formula: str = ""


@dataclass
class AdvancedReport:
    zones: list[Zone] = field(default_factory=list)
    normalized_rows: list[dict[str, Any]] = field(default_factory=list)
    locale: LocaleReport = field(default_factory=LocaleReport)
    entities: EntityReport = field(default_factory=EntityReport)
    forensics: list[ForensicFinding] = field(default_factory=list)
    formula_findings: list[FormulaFinding] = field(default_factory=list)
    formula_cycles: list[list[str]] = field(default_factory=list)
    blast_radius: dict[str, int] = field(default_factory=dict)
    hidden_threats: list[HiddenThreat] = field(default_factory=list)
    review_columns: set[str] = field(default_factory=set)
    review_cells: set[str] = field(default_factory=set)
    options: dict[str, Any] = field(default_factory=dict)
    notes: list[str] = field(default_factory=list)

    @property
    def finding_count(self) -> int:
        return (len(self.formula_findings) + len(self.forensics) + len(self.hidden_threats)
                + self.entities.conflicts + self.locale.ambiguous_count)

    @property
    def zone_count(self) -> int:
        return len(self.zones)

    @property
    def transposed_count(self) -> int:
        return sum(1 for zone in self.zones if zone.orientation == "transposed")

    @property
    def entity_conflicts(self) -> int:
        return self.entities.conflicts

    @property
    def ambiguous_dates(self) -> int:
        return self.locale.ambiguous_count

    def summary(self) -> dict[str, Any]:
        return {
            "zones": self.zone_count,
            "transposed_zones": self.transposed_count,
            "normalized_rows": len(self.normalized_rows),
            "formula_findings": len(self.formula_findings),
            "formula_cycles": len(self.formula_cycles),
            "entity_groups": len(self.entities.groups),
            "entity_conflicts": self.entity_conflicts,
            "ambiguous_dates": self.ambiguous_dates,
            "forensics": len(self.forensics),
            "hidden_threats": len(self.hidden_threats),
        }


def _is_blank(value: Any) -> bool:
    if value is None:
        return True
    if isinstance(value, str):
        return not value.strip()
    return False


def _cell_used(value: Any) -> bool:
    return not _is_blank(value)


def _runs(values: list[bool]) -> list[tuple[int, int, int]]:
    runs: list[tuple[int, int, int]] = []
    start: Optional[int] = None
    for index, used in enumerate(values, start=1):
        if used and start is None:
            start = index
        elif not used and start is not None:
            runs.append((len(runs) + 1, start, index - 1))
            start = None
    if start is not None:
        runs.append((len(runs) + 1, start, len(values)))
    return runs


def _period_token(value: Any) -> bool:
    if isinstance(value, (date, datetime)):
        return True
    text = _text(value)
    if not text:
        return False
    return bool(PERIOD_RE.match(text) or DATE_LIKE_RE.match(text))


def _looks_like_period_header(value: Any) -> bool:
    if isinstance(value, (date, datetime)):
        return True
    text = _text(value)
    if not text:
        return False
    return bool(PERIOD_RE.match(text) and not re.match(r"^\d{4}$", text))


def _header_offset(grid: list[list[Any]], r1: int, c1: int, r2: int, c2: int) -> int:
    for row in range(r1, min(r2, r1 + 8) + 1):
        nonblank = sum(1 for col in range(c1, c2 + 1) if _cell_used(grid[row - 1][col - 1]))
        dateish = sum(1 for col in range(c1, c2 + 1) if _looks_like_period_header(grid[row - 1][col - 1]))
        if dateish >= 2 or nonblank >= 2:
            return row
    return r1


def detect_zones(ws, max_zones: int = 40) -> list[Zone]:
    if ws.max_row <= 1 and ws.max_column <= 1:
        return []
    max_row = min(max(1, ws.max_row), 5000)
    max_col = min(max(1, ws.max_column), 200)
    grid = [[ws.cell(row, col).value for col in range(1, max_col + 1)] for row in range(1, max_row + 1)]
    row_used = [any(_cell_used(value) for value in row) for row in grid]
    row_runs = _runs(row_used)
    zones: list[Zone] = []
    for _ri, r1, r2 in row_runs:
        local_col_used = [
            any(_cell_used(grid[row - 1][col - 1]) for row in range(r1, r2 + 1))
            for col in range(1, max_col + 1)
        ]
        col_runs = _runs(local_col_used)
        for _ci, c1, c2 in col_runs:
            used_cells = 0
            for row in range(r1, r2 + 1):
                for col in range(c1, c2 + 1):
                    if _cell_used(grid[row - 1][col - 1]):
                        used_cells += 1
            if used_cells < 2:
                continue
            header_row = _header_offset(grid, r1, c1, r2, c2)
            header_dates = sum(1 for col in range(c1, c2 + 1) if _looks_like_period_header(grid[header_row - 1][col - 1]))
            first_col_dates = sum(1 for row in range(header_row + 1, min(r2, header_row + 30) + 1) if _period_token(grid[row - 1][c1 - 1]))
            orientation = "transposed" if header_dates >= 2 and first_col_dates <= 1 else "table"
            note = "date/period headers run across columns" if orientation == "transposed" else ""
            zones.append(Zone(ws.title, len(zones) + 1, r1, c1, r2, c2, header_row, orientation, orientation, note))
            if len(zones) >= max_zones:
                return zones
    return zones


def _zone_clean_value(value: Any, header: str) -> Any:
    """Normalize a detected-zone cell without changing its row or column."""
    if isinstance(value, (date, datetime)):
        return value
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return value if math.isfinite(float(value)) else None
    if not isinstance(value, str):
        return value
    text = clean_text(value)
    if not text:
        return None
    if text.startswith("="):
        return value
    if text.lower() in NULL_TOKENS or text in {"∞"}:
        return None
    if re.fullmatch(r"1900[-/.]0?2[-/.]29", text):
        return None
    id_like = bool(_id_header(header)) or bool(re.search(r"(?i)(?:^|_)(?:id|code|sku|zip|postal|phone|account|acct)(?:$|_)", header))
    if id_like and (re.fullmatch(r"0\d+", text) or re.search(r"[A-Za-z]", text)):
        return text
    if _looks_like_date_text(text) and not re.fullmatch(r"[+-]?\d+(?:\.\d+)?", text):
        parsed, _kind, _dayfirst, _invalid = robust_parse_date(text, None)
        if parsed is not None:
            return parsed.isoformat()
    number, _unit, percent = parse_numeric(text)
    if number is not None:
        return number / 100 if percent else number
    return text


def normalize_zone(ws, zone: Zone, max_rows: int = 2000, clean: bool = True) -> list[dict[str, Any]]:
    headers: list[str] = []
    for col in range(zone.min_col, zone.max_col + 1):
        value = ws.cell(zone.header_row, col).value
        headers.append(_text(value) or f"Column {col - zone.min_col + 1}")
    rows: list[dict[str, Any]] = []
    if zone.orientation == "transposed":
        periods = [_text(ws.cell(zone.header_row, col).value) or f"Period {col - zone.min_col + 1}" for col in range(zone.min_col + 1, zone.max_col + 1)]
        for row in range(zone.header_row + 1, min(zone.max_row, zone.header_row + max_rows) + 1):
            metric = _text(ws.cell(row, zone.min_col).value)
            if not metric:
                continue
            for offset, col in enumerate(range(zone.min_col + 1, zone.max_col + 1)):
                raw_value = ws.cell(row, col).value
                if _is_blank(raw_value):
                    continue
                value = _zone_clean_value(raw_value, metric)
                if clean and value != raw_value and not (isinstance(raw_value, str) and raw_value.startswith("=")):
                    ws.cell(row, col).value = value
                rows.append({
                    "Sheet": ws.title,
                    "Zone": zone.index,
                    "Orientation": "transposed",
                    "Source_Row": row,
                    "Source_Column": col,
                    "Metric": metric,
                    "Period": periods[offset],
                    "Value": _json_value(value),
                })
    else:
        for row in range(zone.header_row + 1, min(zone.max_row, zone.header_row + max_rows) + 1):
            record = {
                "Sheet": ws.title,
                "Zone": zone.index,
                "Orientation": "table",
                "Source_Row": row,
            }
            has_value = False
            for offset, col in enumerate(range(zone.min_col, zone.max_col + 1)):
                raw_value = ws.cell(row, col).value
                value = _zone_clean_value(raw_value, headers[offset])
                if clean and value != raw_value and not (isinstance(raw_value, str) and raw_value.startswith("=")):
                    ws.cell(row, col).value = value
                if not _is_blank(value):
                    has_value = True
                record[headers[offset]] = _json_value(value)
            if has_value:
                rows.append(record)
    return rows


def _sync_zone_outcome(outcome, ws, zone: Zone) -> None:
    """Mirror cleaned zone cells back into the exported sheet frame."""
    if outcome is None or getattr(outcome, "name", "") != ws.title:
        return
    df = getattr(outcome, "after_df", None)
    if df is None or df.empty:
        return
    source_columns = getattr(outcome, "source_columns", {}) or {}
    display = getattr(outcome, "display_df", None)
    for header in df.columns:
        col = source_columns.get(str(header))
        if col is None or not (zone.min_col <= int(col) <= zone.max_col):
            continue
        for idx in df.index:
            try:
                row = int(idx)
            except (TypeError, ValueError):
                continue
            if not (zone.min_row <= row <= zone.max_row):
                continue
            value = ws.cell(row, int(col)).value
            df.at[idx, header] = value
            if display is not None and idx in display.index and header in display.columns:
                display.at[idx, header] = value

def build_zones(workbook, unpivot: bool = False, clean_report=None) -> tuple[list[Zone], list[dict[str, Any]], list[str]]:
    zones: list[Zone] = []
    normalized: list[dict[str, Any]] = []
    notes: list[str] = []
    for ws in workbook.worksheets:
        detected = detect_zones(ws)
        for zone in detected:
            zone.index = len(zones) + 1
            zone.sheet = ws.title
            zones.append(zone)
            zone_rows = normalize_zone(ws, zone, clean=True)
            if clean_report is not None:
                for outcome in getattr(clean_report, "outcomes", []) or []:
                    _sync_zone_outcome(outcome, ws, zone)
            if unpivot:
                normalized.extend(zone_rows)
        if len(zones) > 80:
            notes.append("Zone detection capped at 80 zones; review Table_Zones.")
            break
    return zones, normalized, notes


def _year_pivot(year: int, pivot: int = 1950) -> int:
    if year >= 100:
        return year
    return 2000 + year if year < pivot % 100 else 1900 + year


def _date_patterns(value: Any) -> tuple[str, int, int, int, bool]:
    """Return kind, day, month, year, two_digit_year for a text date."""
    if isinstance(value, (date, datetime)):
        return "date", 0, 0, 0, False
    text = _text(value)
    if not text:
        return "blank", 0, 0, 0, False
    if re.fullmatch(r"0\d{1,7}", text):
        return "number", 0, 0, 0, False
    if re.fullmatch(r"\d{5}(?:\.0+)?", text):
        serial = int(float(text))
        if serial == 60:
            return "leap_bug", 0, 0, 0, False
        return "serial", 0, 0, 0, False
    if re.fullmatch(r"1900[-/.]0?2[-/.]29", text):
        return "leap_bug", 0, 0, 0, False
    iso = re.fullmatch(r"(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})", text)
    if iso:
        return "iso", int(iso.group(3)), int(iso.group(2)), int(iso.group(1)), False
    match = re.fullmatch(r"(\d{1,2})\s*[/.-]\s*(\d{1,2})\s*[/.-]\s*(\d{4}|\d{2})", text)
    if match:
        first, second, year = int(match.group(1)), int(match.group(2)), int(match.group(3))
        two = len(match.group(3)) == 2
        if first > 12 and second <= 12:
            return "dmy", first, second, year, two
        if second > 12 and first <= 12:
            return "mdy", second, first, year, two
        return "ambiguous", first, second, year, two
    if re.search(r"[A-Za-z]{3}", text):
        parsed, _kind, _dayfirst, _invalid = robust_parse_date(text, None)
        if parsed is not None:
            return "month_name", 0, 0, parsed.year, False
    return "other", 0, 0, 0, False


def analyze_locale_columns(report, day_first: Optional[str] = None, pivot: int = 1950) -> LocaleReport:
    result = LocaleReport()
    for outcome in getattr(report, "outcomes", []) or []:
        # Locale evidence is diagnostic: inspect the values before cleanup so a
        # normalized ISO date does not erase what the source actually said.
        df = getattr(outcome, "before_display_df", None)
        if df is None or len(df) == 0:
            df = outcome.after_df
        if df is None or len(df) == 0:
            continue
        for position, column in enumerate(df.columns, start=1):
            values = [value for value in df[column].tolist() if not _is_blank(value)]
            if not values:
                continue
            header = str(column)
            header_is_date = bool(re.search(r"(?i)(date|day|month|year|period|quarter|due|settle|created|updated)", header))
            text_date_evidence = sum(1 for value in values[:120] if isinstance(value, str) and _date_patterns(value)[0] in ("iso", "dmy", "mdy", "ambiguous", "month_name", "leap_bug"))
            if not header_is_date and text_date_evidence == 0:
                continue
            iso = dmy = mdy = ambiguous = serial = 0
            strong_dmy = strong_mdy = 0
            warnings: list[str] = []
            ambiguous_values: list[str] = []
            suggestions: list[str] = []
            for row_index, value in zip(df.index, df[column].tolist()):
                if _is_blank(value):
                    continue
                kind, day, month, year, two_digit = _date_patterns(value)
                if kind == "iso" or isinstance(value, (date, datetime)):
                    iso += 1
                    continue
                if kind == "leap_bug":
                    warnings.append("1900-02-29 is the Lotus 1-2-3 / Excel serial 60 artifact and is not a real date.")
                    continue
                if kind == "serial":
                    serial += 1
                    parsed, _label, _dayfirst, _invalid = robust_parse_date(value, True)
                    if parsed is not None:
                        suggestions.append(parsed.isoformat())
                    continue
                if kind == "dmy":
                    dmy += 1
                    if day > 12 and two_digit:
                        strong_dmy += 1
                elif kind == "mdy":
                    mdy += 1
                    if day > 12 and two_digit:
                        strong_mdy += 1
                elif kind == "ambiguous":
                    ambiguous += 1
                    ambiguous_values.append(_text(value))
                    if len(ambiguous_values) <= 20:
                        result.review_cells.add(f"{outcome.name}!{_cell_ref(int(row_index), position)}")
                if two_digit:
                    inferred = _year_pivot(year, pivot)
                    warnings.append(f"2-digit year {_text(value)} inferred as {inferred}; confirm the pivot window.")
                    if len(suggestions) < 20:
                        suggestions.append(f"{inferred:04d}-{month:02d}-{day:02d}")
            if not (iso + dmy + mdy + ambiguous + serial):
                continue
            date_count = iso + dmy + mdy + ambiguous + serial
            header_first = any(token in header.lower() for token in ("date", "day", "period", "quarter", "due", "settle"))
            if not header_first and date_count / max(1, len(values)) < 0.40:
                continue
            if dmy > mdy and dmy >= max(1, int(0.15 * date_count)):
                decision = "DMY"
                confidence = min(0.99, 0.55 + dmy / max(1, dmy + mdy) * 0.40)
            elif mdy > dmy and mdy >= max(1, int(0.15 * date_count)):
                decision = "MDY"
                confidence = min(0.99, 0.55 + mdy / max(1, dmy + mdy) * 0.40)
            elif strong_mdy and not strong_dmy:
                decision = "MDY"
                confidence = 0.68
                warnings.append("Unambiguous day > 12 evidence fixes month-first order even though most values are ambiguous.")
            elif strong_dmy and not strong_mdy:
                decision = "DMY"
                confidence = 0.68
                warnings.append("Unambiguous day > 12 evidence fixes day-first order even though most values are ambiguous.")
            elif iso and not (dmy or mdy or ambiguous):
                decision = "ISO"
                confidence = 0.98 if iso == date_count else min(0.97, 0.90 + iso / max(1, date_count) * 0.06)
            elif serial and not (iso or dmy or mdy or ambiguous):
                decision = "Serial"
                confidence = 0.72
            else:
                if day_first is True or str(day_first).upper() in ("DMY", "TRUE", "DAYFIRST"):
                    decision = "DMY"
                    confidence = 0.55
                elif day_first is False or str(day_first).upper() in ("MDY", "FALSE", "MONTHFIRST"):
                    decision = "MDY"
                    confidence = 0.55
                else:
                    decision = "Ambiguous"
                    confidence = 0.50
                warnings.append("No unambiguous day/month evidence in this column; ambiguous values were flagged instead of guessed.")
            if ambiguous:
                result.review_columns.add(f"{outcome.name}::{header}")
            if serial:
                warnings.append(f"{serial} Excel serial date(s) found; convert only with an explicit date policy.")
            if warnings:
                warnings = list(dict.fromkeys(warnings))[:8]
            result.columns.append(LocaleColumn(
                outcome.name, header, position, date_count, iso, dmy, mdy, ambiguous,
                decision, round(confidence, 2), warnings,
                ambiguous_values[:20], suggestions[:20],
            ))
    return result


def _normalize_name_tokens(value: Any) -> list[str]:
    text = unicodedata.normalize("NFKC", _text(value)).casefold()
    text = re.sub(r"[\u064b-\u065f\u0670]", "", text)
    text = re.sub(r"[^\w\s\u2e80-\u9fff\uac00-\ud7af\u0980-\u09ff\u0600-\u06ff&]", " ", text)
    tokens = [token for token in re.split(r"\s+", text) if token and token not in NAME_STOP_TOKENS]
    return tokens


def canonical_name(value: Any) -> str:
    return " ".join(sorted(_normalize_name_tokens(value)))


def _squash(value: Any) -> str:
    text = unicodedata.normalize("NFKC", _text(value)).casefold()
    text = re.sub(r"[\u064b-\u065f\u0670]", "", text)
    return re.sub(r"[^\w\u2e80-\u9fff\uac00-\ud7af\u0980-\u09ff\u0600-\u06ff]", "", text)


def _name_similarity(left: Any, right: Any) -> float:
    a = canonical_name(left)
    b = canonical_name(right)
    if not a or not b:
        return 0.0
    if a == b:
        return 1.0
    ratio = difflib.SequenceMatcher(None, a, b).ratio()
    left_tokens = set(_normalize_name_tokens(left))
    right_tokens = set(_normalize_name_tokens(right))
    union = left_tokens | right_tokens
    jaccard = len(left_tokens & right_tokens) / len(union) if union else 0.0
    return round(0.55 * ratio + 0.45 * jaccard, 4)


def _id_header(header: str) -> bool:
    return bool(ID_HINT_RE.search(str(header)))


def _phone_digits(value: Any) -> str:
    text = _text(value)
    digits = re.sub(r"\D", "", text)
    if not digits:
        return ""
    if digits.startswith("00"):
        digits = digits[2:]
    if len(digits) > 10:
        for code in ("880", "91", "44", "49", "33", "39", "34", "31", "86", "81", "82", "61", "1"):
            if digits.startswith(code) and len(digits) - len(code) >= 7:
                digits = digits[len(code):]
                break
    return digits


TRANSACTION_ID_RE = re.compile(r"(?i)(?:invoice|order|transaction|line|ticket|payment|receipt|shipment|batch|item|record|serial|sku|product|project|case|claim|policy)[\W_]*(?:id|no|num|number|code)?")
ENTITY_ID_RE = re.compile(r"(?i)(?:(?:customer|client|vendor|supplier|employee|contact|person|member|account|acct|party|org|entity|company)[\W_]*(?:id|no|num|number|code)\b|\b(?:tax|vat|gst|pan|tin|nid|ssn)\b)")


def _entity_id_header(header: str) -> bool:
    text = str(header)
    if TRANSACTION_ID_RE.search(text):
        return False
    if ENTITY_ID_RE.search(text):
        return True
    return bool(re.fullmatch(r"(?i)\s*id\s*", text))


def _normalized_key(value: Any, header: str) -> tuple[str, str]:
    text = _text(value)
    if not text:
        return "", ""
    lowered = str(header).lower()
    if "email" in lowered or "@" in text:
        return "email", normalize_email(text) or ""
    if re.search(r"phone|mobile|tel|fax", lowered):
        digits = _phone_digits(text)
        return "phone", digits
    normalized_header = re.sub(r"[^a-z0-9]+", "_", lowered).strip("_")
    if re.search(r"\b(tax|vat|gst|pan|tin|nid|ssn)\b", lowered):
        return "tax", re.sub(r"[\s\-/.]", "", text).upper()
    if re.search(r"(?:^|_)(?:acct|account)(?:_|$)", normalized_header):
        return "acct_code", re.sub(r"[\s\-/.]", "", text).upper()
    if _entity_id_header(header):
        return "id", re.sub(r"[\s\-/.]", "", text).upper()
    if re.search(r"name|contact|entity|customer|vendor|supplier|employee", lowered):
        return "name", canonical_name(text)
    return "", ""


def _canonical_quantity(value: Any, header: str, explicit_unit: str = "") -> tuple[str, Any]:
    if isinstance(value, (date, datetime)):
        return "date", value.isoformat()
    try:
        number, unit, pct = parse_numeric(value)
    except Exception:
        return "text", _text(value)
    if number is None:
        return "text", _text(value)
    if pct:
        return "percent", Decimal(str(number))
    unit_key = (unit or explicit_unit or "").strip().lower()
    conversions = {
        "kg": ("mass", Decimal("1000")),
        "kilogram": ("mass", Decimal("1000")),
        "g": ("mass", Decimal("1")),
        "gram": ("mass", Decimal("1")),
        "mg": ("mass", Decimal("0.001")),
        "lb": ("mass", Decimal("453.59237")),
        "lbs": ("mass", Decimal("453.59237")),
        "oz": ("mass", Decimal("28.349523125")),
        "km": ("length", Decimal("100000")),
        "m": ("length", Decimal("100")),
        "cm": ("length", Decimal("1")),
        "mm": ("length", Decimal("0.1")),
        "l": ("volume", Decimal("1000")),
        "litre": ("volume", Decimal("1000")),
        "ml": ("volume", Decimal("1")),
        "hour": ("time", Decimal("3600")),
        "hr": ("time", Decimal("3600")),
        "min": ("time", Decimal("60")),
    }
    if unit_key in conversions:
        kind, factor = conversions[unit_key]
        return kind, Decimal(str(number)) * factor
    if re.search(r"usd|eur|gbp|bdt|inr|cny|jpy|thb|aud|cad", header, re.I):
        return "currency", (re.sub(r"(?i).*?(usd|eur|gbp|bdt|inr|cny|jpy|thb|aud|cad).*", r"\1", header).lower(), Decimal(str(number)))
    return "number", Decimal(str(number))


def _equivalent_once(left: Any, right: Any, header: str, left_unit: str = "", right_unit: str = "") -> bool:
    if _is_blank(left) and _is_blank(right):
        return True
    if _is_blank(left) or _is_blank(right):
        return False
    lkind, lval = _canonical_quantity(left, header, left_unit)
    rkind, rval = _canonical_quantity(right, header, right_unit)
    if lkind == rkind and lkind in ("mass", "length", "volume", "time", "percent"):
        return abs(Decimal(str(lval)) - Decimal(str(rval))) <= max(Decimal("0.000001"), abs(Decimal(str(lval))) * Decimal("0.000001"))
    if lkind == rkind == "currency":
        return lval == rval
    if lkind == rkind == "number":
        return abs(Decimal(str(lval)) - Decimal(str(rval))) <= max(Decimal("0.000001"), abs(Decimal(str(lval))) * Decimal("0.000001"))
    return _squash(left) == _squash(right)


def _values_equivalent(left: Any, right: Any, header: str, left_units: tuple[str, ...] = (), right_units: tuple[str, ...] = ()) -> bool:
    left_choices = left_units or ("",)
    right_choices = right_units or ("",)
    for left_unit in left_choices:
        for right_unit in right_choices:
            if _equivalent_once(left, right, header, left_unit, right_unit):
                return True
    return False


def _is_conflict_column(header: str, values: list[Any]) -> bool:
    low = str(header).lower()
    if re.search(r"name|address|city|state|country|description|note|comment", low):
        return False
    if _id_header(header) or re.search(r"email|phone|mobile|tax|amount|price|cost|total|qty|quantity|date|due|settle|currency", low):
        return True
    return any(parse_numeric(value)[0] is not None for value in values[:8])


@dataclass
class _EntityRow:
    sheet: str
    row: int
    values: dict[str, Any]
    cells: dict[str, str]
    units: dict[str, tuple[str, ...]] = field(default_factory=dict)


def _collect_entity_rows(report, max_rows: int = 20000) -> list[_EntityRow]:
    rows: list[_EntityRow] = []
    for outcome in getattr(report, "outcomes", []) or []:
        df = outcome.after_df
        if df is None or len(df) == 0:
            continue
        headers = [str(column) for column in df.columns]
        for index, values in zip(df.index, df.itertuples(index=False, name=None)):
            if len(rows) >= max_rows:
                return rows
            cell_values = {header: value for header, value in zip(headers, values)}
            cells = {header: f"{outcome.name}!{_cell_ref(int(index), position)}" for position, header in enumerate(headers, start=1)}
            units = {
                header: tuple(getattr(outcome.profiles.get(header), "unit_options", ()) or ())
                for header in headers
            }
            rows.append(_EntityRow(outcome.name, int(index), cell_values, cells, units))
    return rows


def _row_grain_sheets(report) -> set[str]:
    grain: set[str] = set()
    for outcome in getattr(report, "outcomes", []) or []:
        df = outcome.after_df
        if df is None or len(df) < 3:
            continue
        for column in df.columns:
            header = str(column)
            if not (_id_header(header) or TRANSACTION_ID_RE.search(header)):
                continue
            values = [_text(value) for value in df[column].tolist() if not _is_blank(value)]
            if len(values) >= 3 and len(set(values)) / len(values) >= 0.80:
                grain.add(outcome.name)
                break
    return grain


def build_entities(report, name_threshold: float = 0.93) -> EntityReport:
    rows = _collect_entity_rows(report)
    row_grain = _row_grain_sheets(report)
    parent = list(range(len(rows)))

    def find(index: int) -> int:
        while parent[index] != index:
            parent[index] = parent[parent[index]]
            index = parent[index]
        return index

    def union(left: int, right: int) -> None:
        left_root, right_root = find(left), find(right)
        if left_root != right_root:
            parent[right_root] = left_root

    signals: dict[str, list[tuple[int, str]]] = {}
    for index, row in enumerate(rows):
        for header, value in row.values.items():
            kind, key = _normalized_key(value, header)
            if not key:
                continue
            if kind == "name" and len(key) < 3:
                continue
            if kind == "name" and row.sheet in row_grain:
                # On a transaction/record sheet a repeated person's name does not
                # make two invoices the same entity; exact contact/ID signals can.
                continue
            signal = f"{kind}|{header}|{key}"
            signals.setdefault(signal, []).append((index, header))
    for signal, members in signals.items():
        if len(members) < 2:
            continue
        if signal.startswith("id|"):
            # A small numeric identifier is often a row number, not an identity.
            raw_key = signal.rsplit("|", 1)[-1]
            if raw_key.isdigit() and len(raw_key) < 4:
                continue
        base = members[0][0]
        for index, _header in members[1:]:
            union(base, index)

    # Add conservative name similarity inside name blocks.
    name_buckets: dict[str, list[int]] = {}
    for index, row in enumerate(rows):
        name_header = next((header for header in row.values if re.search(r"name|contact|entity|customer|vendor|supplier|employee", str(header), re.I)), None)
        if name_header is None or row.sheet in row_grain:
            continue
        tokens = _normalize_name_tokens(row.values.get(name_header))
        if not tokens:
            continue
        bucketing = "".join(tokens[:2])[:8]
        if bucketing:
            name_buckets.setdefault(bucketing, []).append(index)
    for members in name_buckets.values():
        if len(members) < 2 or len(members) > 80:
            continue
        for offset, left in enumerate(members):
            left_header = next((h for h in rows[left].values if re.search(r"name|contact|entity|customer|vendor|supplier|employee", str(h), re.I)), None)
            for right in members[offset + 1:]:
                right_header = next((h for h in rows[right].values if re.search(r"name|contact|entity|customer|vendor|supplier|employee", str(h), re.I)), None)
                if not left_header or not right_header:
                    continue
                if _name_similarity(rows[left].values.get(left_header), rows[right].values.get(right_header)) >= name_threshold:
                    union(left, right)

    groups: dict[int, list[int]] = {}
    for index in range(len(rows)):
        groups.setdefault(find(index), []).append(index)
    result = EntityReport()
    group_number = 0
    for members in groups.values():
        if len(members) < 2:
            continue
        group_number += 1
        member_rows = [rows[index] for index in members]
        conflicts: list[str] = []
        conflict_cells: list[str] = []
        headers = sorted({header for row in member_rows for header in row.values})
        for header in headers:
            values = [row.values.get(header) for row in member_rows if not _is_blank(row.values.get(header))]
            if len(values) < 2 or not _is_conflict_column(header, values):
                continue
            distinct: list[tuple[Any, tuple[str, ...]]] = []
            for row in member_rows:
                value = row.values.get(header)
                if _is_blank(value):
                    continue
                units = row.units.get(header, ())
                if not any(_values_equivalent(value, seen, header, units, seen_units) for seen, seen_units in distinct):
                    distinct.append((value, units))
            if len(distinct) > 1:
                conflicts.append(f"{header}: " + " vs ".join(_text(value)[:40] for value, _units in distinct[:3]))
                for row in member_rows:
                    cell = row.cells.get(header)
                    if cell and len(conflict_cells) < 200:
                        conflict_cells.append(cell)
                        result.review_cells.add(cell)
                result.review_columns.add(f"{member_rows[0].sheet}::{header}")
        kinds = set()
        best_key = ""
        best_priority = 99
        priority = {"acct_code": 0, "id": 1, "tax": 2, "email": 3, "phone": 4, "name": 5}
        for row in member_rows:
            for header, value in row.values.items():
                kind, value_key = _normalized_key(value, header)
                if not kind or not value_key:
                    continue
                kinds.add(kind)
                if priority.get(kind, 90) < best_priority:
                    best_priority = priority.get(kind, 90)
                    best_key = f"{kind}:{value_key}"
        signal_label = "exact identifier" if kinds & {"acct_code", "id", "email", "phone", "tax"} else "name similarity"
        status = "Quarantine" if conflicts else "Merge candidate"
        key = best_key or f"group {group_number}"
        # Report only the cells that actually supplied matching evidence or a
        # conflict, not every populated cell in every member row.
        evidence_cells: list[str] = []
        seen_evidence: set[str] = set()
        for header in headers:
            key_members: dict[str, list[str]] = {}
            for row in member_rows:
                value = row.values.get(header)
                kind, value_key = _normalized_key(value, header)
                cell = row.cells.get(header)
                if kind and value_key and cell:
                    key_members.setdefault(f"{kind}:{value_key}", []).append(cell)
            for matched in key_members.values():
                if len(matched) < 2:
                    continue
                for cell in matched:
                    if cell not in seen_evidence:
                        seen_evidence.add(cell)
                        evidence_cells.append(cell)
        for cell in conflict_cells:
            if cell not in seen_evidence:
                seen_evidence.add(cell)
                evidence_cells.append(cell)
        if not evidence_cells and signal_label == "name similarity":
            for row in member_rows:
                for header, value in row.values.items():
                    if re.search(r"name|contact|entity|customer|vendor|supplier|employee", str(header), re.I) and not _is_blank(value):
                        cell = row.cells.get(header)
                        if cell and cell not in seen_evidence:
                            seen_evidence.add(cell)
                            evidence_cells.append(cell)
        confidence = 0.95 if signal_label == "exact identifier" else 0.88
        result.groups.append(EntityFinding(
            group_number, key, signal_label,
            [f"{row.sheet}!{row.row}" for row in member_rows],
            evidence_cells,
            status, conflicts, confidence,
            "Conflicting nonblank values were quarantined; no silent overwrite." if conflicts else "Exact normalized values can be merged after user approval.",
        ))
    return result


def _numeric_columns(df) -> list[str]:
    result = []
    for column in df.columns:
        series = df[column].dropna()
        if len(series) < 2:
            continue
        hits = sum(1 for value in series.head(100) if not isinstance(value, (date, datetime)) and parse_numeric(value)[0] is not None)
        if hits >= max(2, int(0.60 * min(100, len(series)))):
            result.append(str(column))
    return result


def build_forensics(workbook, report, formula_report=None) -> tuple[list[ForensicFinding], list[HiddenThreat]]:
    findings: list[ForensicFinding] = []
    threats: list[HiddenThreat] = []
    for outcome in getattr(report, "outcomes", []) or []:
        df = outcome.after_df
        if df is None or len(df) == 0:
            continue
        numeric_columns = _numeric_columns(df)
        # after_df keeps the original spreadsheet index labels, but rows above a
        # finding may have been removed or realigned.  Report the coordinate in
        # the cleaned sheet, which is what the user sees in the exported view.
        row_positions = {int(index): position + 2 for position, index in enumerate(df.index)}
        total_rows: list[int] = []
        for index in df.index:
            for column in df.columns:
                if isinstance(df.at[index, column], str) and TOTAL_RE.search(df.at[index, column]):
                    total_rows.append(int(index))
                    break
        # Nested total labels are a double-count smell even before checking sums.
        total_seen = 0
        for row in sorted(set(total_rows)):
            total_seen += 1
            if total_seen > 1:
                findings.append(ForensicFinding(
                    outcome.name, f"{_cell_ref(row_positions.get(row, row), 1)}", "subtotal_double_count", "warning",
                    "More than one total/roll-up row was found; later totals may include earlier subtotals.", None,
                    "Exclude all total rows from the raw-data range or use SUBTOTAL with the correct scope.",
                ))
                break
        for row in sorted(set(total_rows))[:60]:
            prior = [int(index) for index in df.index if int(index) < row]
            prior = prior[-100:]
            for column in numeric_columns:
                total_value = parse_numeric(df.at[row, column])[0]
                if total_value is None:
                    continue
                numbers = []
                for prior_row in prior:
                    value = parse_numeric(df.at[prior_row, column])[0]
                    if value is None:
                        continue
                    label = " ".join(_text(df.at[prior_row, c]) for c in df.columns)
                    if TOTAL_RE.search(label):
                        continue
                    numbers.append(float(value))
                if len(numbers) < 2:
                    continue
                expected = sum(numbers)
                tolerance = max(0.01, abs(expected) * 0.001)
                if abs(total_value - expected) > tolerance:
                    findings.append(ForensicFinding(
                        outcome.name, f"{_cell_ref(row_positions.get(row, row), list(df.columns).index(column) + 1)}",
                        "total_mismatch", "warning",
                        f"Total {total_value:,.4f} does not match the sum of the preceding {len(numbers)} numeric row(s) ({expected:,.4f}).",
                        total_value,
                        "Confirm the total range does not double-count subtotals or omit rows.",
                    ))
                    break
        # Leading-zero identifiers and unsafe precision.
        for position, column in enumerate(df.columns, start=1):
            header = str(column)
            id_like = _id_header(header) or re.search(r"phone|mobile|zip|postal|account|code|dept|tax|pan|nid", header, re.I)
            for row, value in zip(df.index, df[column].tolist()):
                text = _text(value)
                if text.startswith("0") and bool(re.fullmatch(r"0\d+", text)) and id_like:
                    findings.append(ForensicFinding(
                        outcome.name, _cell_ref(row_positions.get(int(row), int(row)), position), "leading_zero_risk", "info",
                        "Identifier-like value begins with zero; keep the column as text so the zeros are not stripped.",
                        value, "Store as text and preserve the leading zeroes.",
                    ))
                    break
                if isinstance(value, float) and abs(value) > 1e15:
                    findings.append(ForensicFinding(
                        outcome.name, _cell_ref(row_positions.get(int(row), int(row)), position), "precision_loss", "critical",
                        "Numeric value is beyond the reliable 15-digit range; the displayed last digits may already be wrong.",
                        value, "Store money/IDs as exact text or Decimal, not float.",
                    ))
                    break
                if text and text.isdigit() and len(text) > 15 and not id_like:
                    findings.append(ForensicFinding(
                        outcome.name, _cell_ref(row_positions.get(int(row), int(row)), position), "precision_loss", "warning",
                        "Integer-like value has more than 15 digits; Excel may round the last digits.",
                        value, "Store as text if the digits are identifiers, otherwise verify precision.",
                    ))
                    break
    hidden_states = {"hidden", "veryHidden"}
    for ws in workbook.worksheets:
        state = getattr(ws, "sheet_state", "visible") or "visible"
        if state not in hidden_states:
            continue
        hardcoded = 0
        scanned = 0
        for row in ws.iter_rows():
            for cell in row:
                value = cell.value
                if value is None:
                    continue
                scanned += 1
                if isinstance(value, str) and value.startswith("="):
                    if DDE_RE.search(value) or "|'!" in value:
                        threats.append(HiddenThreat(ws.title, cell.coordinate, "dde_command", "critical", "Hidden sheet contains a DDE/command payload.", value[:500]))
                    elif value.startswith("=") and "[" in value:
                        threats.append(HiddenThreat(ws.title, cell.coordinate, "external_reference", "warning", "Hidden sheet formula references an external workbook.", value[:500]))
                    elif "@SUM" in value.upper():
                        threats.append(HiddenThreat(ws.title, cell.coordinate, "implicit_intersection", "warning", "Hidden sheet uses @SUM, which can mask legacy array behaviour.", value[:500]))
                elif isinstance(value, str) and (DDE_RE.search(value) or value.startswith("=")):
                    threats.append(HiddenThreat(ws.title, cell.coordinate, "suspicious_text", "warning", "Hidden sheet contains a suspicious command-like string.", value[:500]))
                else:
                    hardcoded += 1
        findings.append(ForensicFinding(
            ws.title, "A1", "hidden_sheet", "warning",
            f"Sheet is {state}; scanned {scanned:,} populated cell(s), {hardcoded:,} non-formula hardcode(s). Visibility was preserved.",
            state, "Review hidden content before distribution; this tool never unhides it.",
        ))
    # Formula cells on hidden sheets that belong to cycles.
    if formula_report is not None:
        cycles, _blast = cycle_blast_radius(getattr(formula_report, "records", []))
        hidden_names = {ws.title for ws in workbook.worksheets if getattr(ws, "sheet_state", "visible") in hidden_states}
        for group in cycles:
            if any(node.split("!", 1)[0] in hidden_names for node in group):
                threats.append(HiddenThreat(
                    sorted(hidden_names)[0], group[0].split("!", 1)[-1], "hidden_cycle", "warning",
                    "Circular reference group touches a hidden/very-hidden sheet.", " -> ".join(group[:8]),
                ))
    # Sanitized formula payloads are blanked before repair; retain the security
    # evidence in the threat report instead of silently dropping it.
    if formula_report is not None:
        for record in getattr(formula_report, "records", []) or []:
            if getattr(record, "issue_kind", "") == "security":
                threats.append(HiddenThreat(
                    record.sheet, record.cell, "dde_command", "critical",
                    "DDE/command payload was removed before formula repair.",
                    str(getattr(record, "formula", ""))[:500],
                ))
    # DDE on all sheets, not only hidden tabs.
    for ws in workbook.worksheets:
        if getattr(ws, "sheet_state", "visible") == "visible":
            for row in ws.iter_rows():
                for cell in row:
                    if isinstance(cell.value, str) and DDE_RE.search(cell.value):
                        threats.append(HiddenThreat(ws.title, cell.coordinate, "dde_command", "critical", "Sheet contains a DDE/command payload.", cell.value[:500]))
    return findings, threats


def _formula_semantics(report) -> dict[tuple[str, int], dict[str, str]]:
    semantics: dict[tuple[str, int], dict[str, str]] = {}
    for outcome in getattr(report, "outcomes", []) or []:
        for header, column in (outcome.source_columns or {}).items():
            profile = (outcome.profiles or {}).get(str(header))
            unit = ""
            if profile is not None and getattr(profile, "unit", ""):
                unit = profile.unit
            elif outcome.unit_columns and str(header) in outcome.unit_columns:
                unit = outcome.unit_columns[str(header)]
            currency = ""
            match = re.search(r"(?i)\b(usd|eur|gbp|bdt|inr|cny|jpy|thb|aud|cad)\b", str(header))
            if match:
                currency = match.group(1).lower()
            semantics[(outcome.name, int(column))] = {
                "unit": unit,
                "currency": currency,
                "kind": getattr(profile, "kind", "") if profile is not None else "",
                "header": str(header),
            }
    return semantics


def build_formula_analysis(formula_report) -> tuple[list[FormulaFinding], list[list[str]], dict[str, int]]:
    findings: list[FormulaFinding] = []
    if formula_report is None:
        return findings, [], {}
    semantics = _formula_semantics(getattr(formula_report, "report", None) or _NoReport())
    for record in getattr(formula_report, "records", []):
        formula = getattr(record, "formula", "")
        if not isinstance(formula, str) or not formula.startswith("="):
            continue
        findings.extend(analyze_formula(formula, int(record.row), record.sheet, semantics))
    cycles, blast = cycle_blast_radius(getattr(formula_report, "records", []))
    for group in cycles:
        findings.append(FormulaFinding(
            "circular_cycle", "critical",
            f"Circular dependency across {len(group)} cell(s): " + " -> ".join(group[:8]),
            "", group[0],
        ))
    return findings, cycles, blast


class _NoReport:
    outcomes: list[Any] = []


def run_advanced(workbook, clean_report, formula_report=None, options=None, unpivot: bool = False, day_first: Optional[str] = None) -> AdvancedReport:
    report = AdvancedReport()
    zones, normalized, notes = build_zones(workbook, unpivot=unpivot, clean_report=clean_report)
    report.zones = zones
    report.normalized_rows = normalized
    report.notes.extend(notes)
    report.locale = analyze_locale_columns(clean_report, day_first)
    report.entities = build_entities(clean_report)
    report.forensics, report.hidden_threats = build_forensics(workbook, clean_report, formula_report)
    report.formula_findings, report.formula_cycles, report.blast_radius = build_formula_analysis(formula_report)
    for finding in report.formula_findings:
        if finding.context and "!" in finding.context:
            sheet = finding.context.split("!", 1)[0]
            if finding.kind in ("unit_contradiction", "precision_loss", "cross_row_jump", "dead_branch", "division_by_zero"):
                report.review_columns.add(f"{sheet}::")
    report.review_columns.update(report.locale.review_columns)
    report.review_columns.update(report.entities.review_columns)
    report.review_cells.update(report.locale.review_cells)
    report.review_cells.update(report.entities.review_cells)
    if options is not None:
        try:
            report.options = asdict(options)
        except Exception:
            report.options = {}
    return report


def _audit_rows(report) -> list[dict[str, Any]]:
    rows: list[dict[str, Any]] = []
    for outcome in getattr(report, "outcomes", []) or []:
        for audit in getattr(outcome, "audits", []) or []:
            rows.append({
                "sheet": audit.sheet,
                "row": int(getattr(audit, "row", 0) or 0),
                "column": int(getattr(audit, "column", 0) or 0),
                "cell": str(getattr(audit, "cell", "")),
                "before": _json_value(getattr(audit, "before", None)),
                "after": _json_value(getattr(audit, "after", None)),
                "action": str(getattr(audit, "action", "")),
                "category": str(getattr(audit, "category", "")),
                "severity": str(getattr(audit, "severity", "")),
                "note": str(getattr(audit, "note", "")),
            })
    return rows


def deterministic_diff(report, max_cells: int = 5000) -> list[dict[str, Any]]:
    changes: list[dict[str, Any]] = []
    truncated = False
    for outcome in getattr(report, "outcomes", []) or []:
        before = outcome.before_display_df
        after = outcome.display_df
        if before is None or after is None:
            continue
        before_columns = list(before.columns)
        after_columns = list(after.columns)
        columns = list(dict.fromkeys([str(c) for c in before_columns] + [str(c) for c in after_columns]))
        before_by_name = {str(c): c for c in before_columns}
        after_by_name = {str(c): c for c in after_columns}
        all_rows = sorted(set(int(i) for i in before.index) | set(int(i) for i in after.index))
        for row in all_rows:
            for position, column in enumerate(columns, start=1):
                before_value = before.at[row, before_by_name[column]] if column in before_by_name and row in before.index else None
                after_value = after.at[row, after_by_name[column]] if column in after_by_name and row in after.index else None
                if _json_value(before_value) != _json_value(after_value):
                    changes.append({
                        "sheet": outcome.name,
                        "row": row,
                        "column": position,
                        "cell": f"{_cell_ref(row, position)}" if column in after_by_name else column,
                        "field": column,
                        "before": _json_value(before_value),
                        "after": _json_value(after_value),
                    })
                    if len(changes) >= max_cells:
                        truncated = True
                        break
            if truncated:
                break
        if truncated:
            break
    return changes


def rule_pack_payload(report, analysis=None, formula_report=None, advanced: Optional[AdvancedReport] = None, client_ready: bool = False) -> dict[str, Any]:
    options = {}
    try:
        options = asdict(report.options) if hasattr(report, "options") else {}
    except Exception:
        options = {}
    formula_options = {}
    if formula_report is not None and getattr(formula_report, "options", None) is not None:
        try:
            formula_options = asdict(formula_report.options)
        except Exception:
            formula_options = {}
    audits = _audit_rows(report)
    diff = deterministic_diff(report)
    rules = []
    for row in audits:
        rules.append({
            "rule": row["category"] or "Upgrade",
            "action": row["action"],
            "scope": f"{row['sheet']}!{row['cell']}" if row["cell"] else f"{row['sheet']}!R{row['row']}C{row['column']}",
            "before": row["before"],
            "after": row["after"],
            "severity": row["severity"],
            "note": row["note"],
        })
    body = {
        "schema": "gridsmith-rules",
        "version": 1,
        "client_ready": bool(client_ready),
        "sheet_order": [outcome.name for outcome in getattr(report, "outcomes", []) or []],
        "sheets": [
            {
                "name": outcome.name,
                "header_row": int(getattr(outcome, "header_row", 1) or 1),
                "source_columns": {str(k): int(v) for k, v in (getattr(outcome, "source_columns", {}) or {}).items()},
                "sheet_state": getattr(outcome, "sheet_state", "visible") or "visible",
            }
            for outcome in getattr(report, "outcomes", []) or []
        ],
        "options": options,
        "formula_options": formula_options,
        "rules": rules,
        "cell_changes": diff,
        "cell_changes_truncated": len(diff) >= 5000,
        "advanced": advanced.summary() if advanced is not None else {},
        "analysis": {
            "health_before": getattr(analysis, "health_before", None),
            "health_after": getattr(analysis, "health_after", None),
            "formulas": getattr(analysis, "formulas", None),
            "repaired": getattr(analysis, "formula_repaired", None),
            "outliers": getattr(analysis, "outliers", None),
        } if analysis is not None else {},
    }
    canonical = json.dumps(body, ensure_ascii=False, sort_keys=True, separators=(",", ":"), default=_json_value)
    body["sha256"] = hashlib.sha256(canonical.encode("utf-8")).hexdigest()
    body["diff_sha256"] = hashlib.sha256(json.dumps(diff, ensure_ascii=False, sort_keys=True, separators=(",", ":"), default=_json_value).encode("utf-8")).hexdigest()
    return body


def _yaml_dump(value: Any, indent: int = 0) -> list[str]:
    pad = "  " * indent
    if isinstance(value, dict):
        lines: list[str] = []
        for key, item in value.items():
            if isinstance(item, (dict, list)):
                lines.append(f"{pad}{key}:")
                lines.extend(_yaml_dump(item, indent + 1))
            else:
                lines.append(f"{pad}{key}: {json.dumps(item, ensure_ascii=False)}")
        return lines
    if isinstance(value, list):
        lines = []
        for item in value:
            if isinstance(item, (dict, list)):
                lines.append(f"{pad}-")
                lines.extend(_yaml_dump(item, indent + 1))
            else:
                lines.append(f"{pad}- {json.dumps(item, ensure_ascii=False)}")
        return lines
    return [f"{pad}{json.dumps(value, ensure_ascii=False)}"]


def write_rule_pack(payload: dict[str, Any], path: str | Path, fmt: str = "json") -> Path:
    target = Path(path)
    target.parent.mkdir(parents=True, exist_ok=True)
    if fmt.lower() == "yaml" or target.suffix.lower() in (".yaml", ".yml"):
        text = "\n".join(_yaml_dump(payload)) + "\n"
    else:
        text = json.dumps(payload, ensure_ascii=False, indent=2, sort_keys=True) + "\n"
    target.write_text(text, encoding="utf-8", newline="\n")
    return target


def verify_rule_pack(payload: dict[str, Any]) -> bool:
    expected = str(payload.get("sha256", "") or "")
    body = {key: value for key, value in payload.items() if key not in ("sha256", "diff_sha256")}
    canonical = json.dumps(body, ensure_ascii=False, sort_keys=True, separators=(",", ":"), default=_json_value)
    return hashlib.sha256(canonical.encode("utf-8")).hexdigest() == expected


def replay_rule_pack(input_path: str | Path, rules_path: str | Path, output_path: str | Path, progress=None) -> tuple[Path, dict[str, Any]]:
    """Replay a rules pack deterministically through the same cleaning modules."""
    from deep_cleaner import CleanOptions, DeepCleaner
    from formula_doctor import FormulaDoctor, FormulaOptions
    from analyzer import DataAnalyzer
    from exporter import WorkbookExporter
    from openpyxl import load_workbook

    payload = json.loads(Path(rules_path).read_text(encoding="utf-8"))
    if not verify_rule_pack(payload):
        raise ValueError("Rule pack hash mismatch; refusing to replay.")
    raw_options = dict(payload.get("options", {}))
    options = CleanOptions(**raw_options)
    formula_options = FormulaOptions(**dict(payload.get("formula_options", {})))
    source = Path(input_path)
    wb = load_workbook(source, data_only=False)
    values_wb = load_workbook(source, data_only=True)
    formula_report = FormulaDoctor(wb, values_wb).analyze_all(formula_options)
    report = DeepCleaner(wb, values_wb, options).run([sheet.get("name") for sheet in payload.get("sheets", []) if sheet.get("name")] or None)
    analysis = DataAnalyzer().analyze(report, formula_report)
    advanced = run_advanced(wb, report, formula_report, options, unpivot=bool(payload.get("advanced", {}).get("normalized_rows")), day_first=options.day_first)
    target = WorkbookExporter().export(
        output_path, report, analysis, formula_report,
        progress=progress, client_ready=bool(payload.get("client_ready", False)), advanced=advanced,
    )
    return target, payload


class ProposalGuard:
    """Validate BYOK proposals against deterministic review scope and safety rules."""

    ALLOWED_TYPES = {"trim_text", "fill_blank", "normalize_case", "normalize_category", "replace_values", "set_value", "replace_formula"}

    def __init__(self, report: Optional[AdvancedReport] = None, max_changes: int = 50):
        self.report = report
        self.max_changes = max_changes

    def validate(self, proposals: Iterable[dict[str, Any]], sheet: str = "", columns: Optional[set[str]] = None) -> tuple[list[dict[str, Any]], list[str]]:
        allowed_columns = {value.split("::", 1)[1] for value in (self.report.review_columns if self.report else set()) if value.startswith(f"{sheet}::")}
        if columns:
            allowed_columns |= set(columns)
        accepted: list[dict[str, Any]] = []
        rejected: list[str] = []
        for proposal in proposals:
            if not isinstance(proposal, dict):
                rejected.append("Non-object proposal rejected.")
                continue
            if len(accepted) >= self.max_changes:
                rejected.append(f"Proposal limit {self.max_changes} reached.")
                break
            kind = str(proposal.get("type", "")).strip()
            column = str(proposal.get("column", "")).strip()
            if kind not in self.ALLOWED_TYPES:
                rejected.append(f"Unsupported proposal type: {kind or '<blank>'}.")
                continue
            if not column or (allowed_columns and column not in allowed_columns):
                rejected.append(f"Proposal targets a column outside the flagged review scope: {column or '<blank>'}.")
                continue
            if kind == "replace_formula":
                formula = str(proposal.get("formula", "") or proposal.get("value", ""))
                if not formula.startswith("="):
                    rejected.append("Formula proposal must start with '='.")
                    continue
                if DDE_RE.search(formula) or "|'!" in formula or "[" in formula:
                    rejected.append("Formula proposal contains a DDE/external reference and was rejected.")
                    continue
                try:
                    parse_formula(formula)
                except FormulaParseError:
                    rejected.append("Formula proposal does not parse as a safe AST.")
                    continue
            if kind in ("set_value", "fill_blank"):
                value = proposal.get("value")
                if isinstance(value, str) and (value.startswith("=") or DDE_RE.search(value)):
                    rejected.append("Proposed literal value looks like a formula/command injection and was rejected.")
                    continue
            accepted.append(proposal)
        return accepted, rejected


__all__ = [
    "Zone", "LocaleColumn", "LocaleReport", "EntityFinding", "EntityReport",
    "ForensicFinding", "HiddenThreat", "AdvancedReport", "detect_zones",
    "normalize_zone", "run_advanced", "analyze_locale_columns", "build_entities",
    "build_forensics", "deterministic_diff", "rule_pack_payload", "write_rule_pack",
    "verify_rule_pack", "replay_rule_pack", "ProposalGuard", "canonical_name",
]
