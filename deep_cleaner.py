"""Gridsmith Studio - offline structural and data cleaning engine.

All work happens in a caller-owned background thread. The module is deliberately
UI-free so it can be tested independently and reused by the exporter.
"""
from __future__ import annotations

import datetime as _dt
import math
import re
import time
import unicodedata
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from decimal import Decimal, InvalidOperation
from typing import Any, Callable, Iterable, Optional

import numpy as np
import pandas as pd
from openpyxl.utils import get_column_letter

from header_intelligence import HeaderStructure, compose_header_labels, detect_header_structure

try:
    import ftfy
except Exception:
    ftfy = None

try:
    import phonenumbers
except Exception:
    phonenumbers = None

try:
    from rapidfuzz import fuzz, process as rf_process
except Exception:
    fuzz = None
    rf_process = None

from formula_doctor import MiniFormulaEvaluator
from formula_ast import rewrite_same_row_column_map, rewrite_same_row_columns


MAX_SHEET_CELLS = 3_000_000
MAX_SHEET_ROWS = 150_000
MAX_SHEET_COLUMNS = 200

MAX_AUDIT_ROWS = 500_000
EMAIL_RE = re.compile(r"^[A-Z0-9._%+\-]+@[A-Z0-9.\-]+\.[A-Z]{2,}$", re.I)
PHONE_CHARS_RE = re.compile(r"^[+()\-\s.\d]{7,}$")
DATE_HINT_RE = re.compile(r"(date|day|month|year|created|updated|joined|birth|dob|timestamp)", re.I)
DATE_GUARD_RE = re.compile(
    r"(?i)(?:^|[ _-])(?:id|idx|index|code|no|num|number|key|score|rank|qty|quantity|"
    r"amount|price|cost|salary|balance|count|total)(?:$|[ _-])"
)
EMAIL_HINT_RE = re.compile(r"(e[-_ ]?mail|email address)", re.I)
PHONE_HINT_RE = re.compile(r"(phone|mobile|cell|tel|telephone|contact no)", re.I)
NAME_HINT_RE = re.compile(r"(full[ _-]?name|customer[ _-]?name|employee[ _-]?name|contact[ _-]?name|first[ _-]?name|last[ _-]?name|^name$)", re.I)
ADDRESS_HINT_RE = re.compile(r"(address|street)", re.I)
ID_HINT_RE = re.compile(
    r"(^id$|_id$|(?:^|[ _-])(?:id|idx|index|code)(?:$|[ _-])|invoice|"
    r"order[ _-]?(id|no|num)|reference|ref[ _-]?no|sku|barcode|"
    r"account[ _-]?(code|no|num|id))",
    re.I,
)
STRONG_ID_HINT_RE = re.compile(
    r"(^id$|_id$|^(?:account|customer|client|employee|vendor|invoice|order|transaction|record)[ _-]?(?:id|code|no|num)$|"
    r"(?:account|customer|client|employee|invoice|order|transaction)[ _-]?(?:id|code|no|num)$)",
    re.I,
)
NUMERIC_HINT_RE = re.compile(r"(amount|price|revenue|cost|unit|qty|quantity|salary|tax|total|discount|score|age|value|balance|weight|height|margin|profit|spend|budget|rate)", re.I)
NULL_TOKENS = {
    "nan", "none", "null", "nil", "n/a", "na", "n.a.", "#n/a", "<na>",
    "inf", "+inf", "-inf", "infinity", "+infinity", "-infinity",
    "undefined", "missing", "tbd", "tba", "maybe", "unknown", "∞",
}
EXCEL_ERROR_RE = re.compile(r"^#(?:VALUE!|REF!|DIV/0!|N/A|NAME\?|NULL!|NUM!|SPILL!|CALC!)$", re.I)
FORMULA_INJECTION_RE = re.compile(
    r"(?i)(\bcmd\s*\||\|\s*['\"]?\s*/c\s|\bpowershell\b|\bdde\b|"
    r"\bexec\s*\(|\bwebservice\s*\(|\bhyperlink\s*\(\s*['\"]?\s*(?:https?|ftp)://|"
    r"\|\s*[\w.-]+\s*!|[A-Za-z0-9_]\s*!\s*a0\b)"
)
RELATIVE_DATE_DAYS = {
    "today": 0, "yesterday": -1, "tomorrow": 1,
    "day before yesterday": -2, "day after tomorrow": 2,
}
CATEGORY_HINT_RE = re.compile(r"(company|organization|organisation|city|town|country|department|division|region|state|province|status|category|vendor|supplier|segment|industry)", re.I)

ACRONYMS = {
    "USA", "UK", "UAE", "EU", "CEO", "CFO", "CTO", "COO", "CIO", "CMO", "VP",
    "VAT", "GST", "ID", "HQ", "LLC", "INC", "LTD", "PLC", "GmbH", "AG", "SA",
    "NYSE", "NASDAQ", "API", "SKU", "ROI", "KPI", "HR", "IT", "QA", "B2B",
    "B2C", "PO", "CRM", "ERP", "EMEA", "APAC", "AMER", "US", "CA", "AU",
}

LEGAL_SUFFIXES = {
    "corp", "corporation", "inc", "incorporated", "llc", "ltd", "limited",
    "plc", "gmbh", "ag", "sa", "co", "company", "holdings", "group", "the",
}

TARGET_CATEGORY_COLUMNS = {
    "company", "company name", "organization", "organisation", "org",
    "city", "town", "country", "country name", "department", "division",
    "region", "state", "province", "vendor", "supplier", "category",
    "industry", "segment", "status",
}

DATE_FORMATS = [
    "%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d", "%Y%m%d",
    "%d/%m/%Y", "%m/%d/%Y", "%d-%m-%Y", "%m-%d-%Y",
    "%d.%m.%Y", "%m.%d.%Y", "%d/%m/%y", "%m/%d/%y",
    "%d-%b-%Y", "%d-%b-%y", "%b %d, %Y", "%B %d, %Y",
    "%d %b %Y", "%d %B %Y", "%b %d %y", "%d-%B-%Y",
    "%Y-%m-%d %H:%M:%S", "%Y-%m-%dT%H:%M:%S", "%m/%d/%Y %H:%M",
    "%d/%m/%Y %H:%M", "%Y/%m/%d %H:%M:%S",
]


class CleaningCancelled(Exception):
    """Raised when the user cancels a long-running clean."""


@dataclass
class CleanOptions:
    intensity: str = "Balanced"
    repair_formulas: bool = True
    formula_mode: str = "Preserve & Repair Live Formulas"
    fuzzy_dedupe: bool = True
    exact_dedupe: bool = True
    keep_duplicates: str = "first"
    fuzzy_threshold: float = 88.0
    standardize_dates: bool = True
    standardize_numbers: bool = True
    standardize_contacts: bool = True
    title_case_names: bool = True
    parse_units: bool = True
    detect_outliers: bool = True
    fill_merged_groups: bool = True
    restore_hardcoded: bool = False
    auto_summary_rows: bool = False
    phone_region: str = "US"
    day_first: str = "auto"
    date_format: str = "YYYY-MM-DD"
    clear_error_values: bool = True
    drop_summary_rows: bool = True
    fuzzy_row_dedupe: bool = True
    merge_duplicate_blanks: bool = True

    @classmethod
    def preset(cls, intensity: str, **overrides):
        intensity = (intensity or "Balanced").title()
        if intensity == "Safe":
            values = dict(fuzzy_threshold=92.0, restore_hardcoded=False, fill_merged_groups=False,
                          fuzzy_row_dedupe=False, drop_summary_rows=False,
                          merge_duplicate_blanks=False)
        elif intensity == "Aggressive":
            values = dict(fuzzy_threshold=84.0, restore_hardcoded=True, fill_merged_groups=True,
                          fuzzy_row_dedupe=True, drop_summary_rows=True,
                          merge_duplicate_blanks=True)
        else:
            values = dict(fuzzy_threshold=88.0, restore_hardcoded=False, fill_merged_groups=True,
                          fuzzy_row_dedupe=True, drop_summary_rows=True,
                          merge_duplicate_blanks=True)
        values.update(overrides)
        return cls(intensity=intensity, **values)


@dataclass
class AuditEntry:
    sheet: str
    row: int
    column: int
    cell: str
    before: Any
    after: Any
    action: str
    category: str = "Value"
    severity: str = "info"
    note: str = ""


@dataclass
class OutlierRecord:
    sheet: str
    row: int
    column: int
    cell: str
    column_name: str
    value: Any
    method: str
    severity: str = "warning"
    reason: str = ""


@dataclass
class ColumnProfile:
    name: str
    kind: str = "text"
    non_null: int = 0
    missing: int = 0
    unique: int = 0
    unit: str = ""
    unit_options: tuple[str, ...] = ()
    percent: bool = False


@dataclass
class SheetOutcome:
    name: str
    header_row: int
    source_headers: list[str]
    source_columns: dict[str, int]
    before_df: pd.DataFrame
    before_display_df: pd.DataFrame
    after_df: pd.DataFrame
    display_df: pd.DataFrame
    audits: list[AuditEntry] = field(default_factory=list)
    outliers: list[OutlierRecord] = field(default_factory=list)
    formula_records: list[Any] = field(default_factory=list)
    hardcoded_records: list[Any] = field(default_factory=list)
    profiles: dict[str, ColumnProfile] = field(default_factory=dict)
    structural: list[str] = field(default_factory=list)
    percent_columns: set[str] = field(default_factory=set)
    unit_columns: dict[str, str] = field(default_factory=dict)
    pivot_tables: dict[str, pd.DataFrame] = field(default_factory=dict)
    summary_row: bool = False
    upgrades_applied: list[str] = field(default_factory=list)
    sheet_state: str = "visible"
    health_before: float = 0.0
    health_after: float = 0.0
    stats: dict[str, Any] = field(default_factory=dict)
    elapsed: float = 0.0

    @property
    def rows_before(self) -> int:
        return len(self.before_df)

    @property
    def rows_after(self) -> int:
        return len(self.after_df)

    @property
    def changes(self) -> int:
        return len(self.audits)

    @property
    def outliers_count(self) -> int:
        return len(self.outliers)


@dataclass
class CleanReport:
    outcomes: list[SheetOutcome] = field(default_factory=list)
    options: CleanOptions = field(default_factory=CleanOptions)
    elapsed: float = 0.0
    cancelled: bool = False

    @property
    def total_audits(self) -> int:
        return sum(len(o.audits) for o in self.outcomes)

    @property
    def total_outliers(self) -> int:
        return sum(len(o.outliers) for o in self.outcomes)

    @property
    def primary(self) -> Optional[SheetOutcome]:
        return self.outcomes[0] if self.outcomes else None

    def by_name(self, name: str) -> Optional[SheetOutcome]:
        return next((o for o in self.outcomes if o.name == name), None)


def smart_title_case(value: str) -> str:
    if not value:
        return value
    text = str(value).strip()
    if not re.search(r"[A-Za-z]", text):
        return text
    tokens = re.split(r"(\s+|[-/])", text)
    out: list[str] = []
    for token in tokens:
        if not token or token.isspace() or token in "-/":
            out.append(token)
            continue
        upper = token.upper()
        core = re.sub(r"[^A-Za-z&]", "", upper)
        if upper in ACRONYMS:
            out.append(token)
        elif token.isupper() and len(core) <= 5 and upper in ACRONYMS:
            out.append(token)
        else:
            pieces = re.split(r"([\x27\u2019])", token)
            rebuilt = ""
            for piece in pieces:
                if piece in ("\x27", "\u2019"):
                    rebuilt += piece
                elif piece:
                    rebuilt += piece[:1].upper() + piece[1:].lower()
            out.append(rebuilt)
    result = "".join(out)
    result = re.sub(r"\bInc\b\.?", "Inc.", result)
    result = re.sub(r"\bLtd\b\.?", "Ltd.", result)
    result = re.sub(r"\bCorp\b\.?", "Corp.", result)
    return result


def clean_text(value: Any):
    if value is None:
        return ""
    if isinstance(value, (int, float, _dt.date, _dt.datetime, bool)):
        return value
    text = str(value)
    if ftfy is not None and any(marker in text for marker in ("Ã", "Â", "â€", "Ã¢", "Ãƒ")):
        try:
            text = ftfy.fix_text(text)
        except Exception:
            pass
    text = unicodedata.normalize("NFKC", text)
    text = text.replace("\u00a0", " ").replace("\u200b", "").replace("\u200c", "").replace("\u200d", "")
    text = text.replace("\ufeff", "").replace("\r\n", " ").replace("\r", " ").replace("\n", " ")
    text = text.replace("\t", " ")
    text = re.sub(r"[ ]{2,}", " ", text)
    return text.strip()


def _is_record_identifier(value: Any) -> bool:
    """True for leading-zero account-like ids that must not be sprayed across columns."""
    text = str(clean_text(value)).strip()
    return bool(re.fullmatch(r"0\d{4,9}", text))

def normalize_key(value: Any, remove_legal_suffix: bool = False) -> str:
    if value is None or (isinstance(value, float) and math.isnan(value)):
        return ""
    if isinstance(value, (_dt.date, _dt.datetime)):
        return value.isoformat()
    text = clean_text(value)
    text = str(text).casefold().strip()
    text = text.replace("&", " and ")
    text = re.sub(r"[^\w\s]", " ", text)
    text = re.sub(r"\s+", " ", text).strip()
    if remove_legal_suffix:
        parts = text.split()
        while parts and parts[-1] in LEGAL_SUFFIXES:
            parts.pop()
        text = " ".join(parts)
    return text


def soundex(word: str) -> str:
    """Small, dependency-free American Soundex implementation."""
    letters = re.sub(r"[^A-Za-z]", "", word).upper()
    if not letters:
        return ""
    mapping = {
        "B": "1", "F": "1", "P": "1", "V": "1",
        "C": "2", "G": "2", "J": "2", "K": "2", "Q": "2", "S": "2", "X": "2", "Z": "2",
        "D": "3", "T": "3",
        "L": "4", "M": "5", "N": "5", "R": "6",
    }
    first = letters[0]
    encoded = [first]
    prev = mapping.get(first, "")
    for ch in letters[1:]:
        code = mapping.get(ch, "")
        if code and code != prev:
            encoded.append(code)
        if ch not in "HW":
            prev = code
    return (first + "".join(encoded[1:]) + "000")[:4]


def _is_blank(value: Any) -> bool:
    if value is None:
        return True
    if isinstance(value, float) and math.isnan(value):
        return True
    return isinstance(value, str) and value.strip() == ""


def _safe_float(value: Any) -> Optional[float]:
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        try:
            result = float(value)
            return result if math.isfinite(result) else None
        except Exception:
            return None
    try:
        return float(str(value).strip())
    except Exception:
        return None


NUMBER_WORDS = {
 "zero": 0, "one": 1, "two": 2, "three": 3, "four": 4, "five": 5,
 "six": 6, "seven": 7, "eight": 8, "nine": 9, "ten": 10,
 "eleven": 11, "twelve": 12, "thirteen": 13, "fourteen": 14,
 "fifteen": 15, "sixteen": 16, "seventeen": 17, "eighteen": 18,
 "nineteen": 19, "twenty": 20, "thirty": 30, "forty": 40,
 "fifty": 50, "sixty": 60, "seventy": 70, "eighty": 80,
 "ninety": 90, "dozen": 12, "half": 0.5, "quarter": 0.25,
 "couple": 2, "hundred": 100, "thousand": 1000, "million": 1000000,
}
NUMBER_SCALES = {"hundred": 100, "thousand": 1000, "million": 1_000_000}

def null_token(value: Any) -> bool:
 """True when a value is a disguised null such as NaN, inf, NONE, or n/a."""
 if value is None:
  return True
 if isinstance(value, float):
  return not math.isfinite(value)
 if isinstance(value, str):
  return value.strip().lower() in NULL_TOKENS
 return False

def _word_to_number(value: Any):
 """Convert spelled numbers such as 'five', 'twenty five', or 'a dozen'."""
 if not isinstance(value, str):
  return None
 text = re.sub(r"(?i)^\s*(?:about|approx\.?|approximately|around|~)\s+", "", clean_text(value))
 text = text.lower().replace(" and ", " ").replace("-", " ").strip()
 if not text:
  return None
 text = re.sub(r"\ba (?=dozen|hundred|thousand|million|couple)", "one ", text)
 words = text.split()
 if not words or any(w not in NUMBER_WORDS for w in words):
  return None
 total = 0.0
 current = 0.0
 for w in words:
  n = NUMBER_WORDS[w]
  if w in NUMBER_SCALES:
   current = (current or 1.0) * NUMBER_SCALES[w]
   if w in ("thousand", "million"):
    total += current
    current = 0.0
  else:
   current += n
 result = total + current
 return result if result or len(words) == 1 else None

def _as_clean_number(value):
    if isinstance(value, float) and value.is_integer():
        return int(value)
    return value


def parse_numeric(value: Any):
 """Return (number, unit, is_percent) while handling currency, accounting,
 spelled numbers, and hidden-not-null tokens."""
 if value is None or isinstance(value, bool):
  return None, "", False
 if isinstance(value, (int, float)):
  number = float(value)
  return (number, "", False) if math.isfinite(number) else (None, "", False)
 text = clean_text(value)
 if not text or not re.search(r"\d|[A-Za-z]", text):
  return None, "", False
 spelled = _word_to_number(text)
 if spelled is not None:
  return spelled, "", False
 negative_parens = text.startswith("(") and text.endswith(")")
 is_percent = "%" in text or "percent" in text.lower()
 if negative_parens:
  text = text[1:-1].strip()
 text = re.sub(r"(?i)\b(USD|EUR|GBP|INR|CAD|AUD|JPY|CHF|AED|SAR|BRL|MXN)\b", "", text)
 text = text.replace("$", "").replace("\u20ac", "").replace("\u00a3", "").replace("\u20b9", "").replace("\u00a5", "")
 text = "".join(ch for ch in text if unicodedata.category(ch) != "Sc")
 text = text.replace("\u00a0", " ").strip()
 unit = ""
 if re.search(r"%|\bpercent\b", text, re.I):
  text = re.sub(r"%|\bpercent\b", "", text, flags=re.I).strip()
  unit = "%"
 m = re.match(r"^([+\-]?\s*[\d][\d,\.\s]*)(?:\s*([A-Za-z][A-Za-z0-9./ ]{0,14}))?$", text)
 if not m:
  m2 = re.match(r"^([A-Za-z]{1,8})\s*([+\-]?[\d][\d,\.]*)$", text)
  if not m2:
   return None, "", False
  unit = m2.group(1)
  text = m2.group(2)
 else:
  text = m.group(1)
  if m.group(2):
   unit = m.group(2).strip()
 text = re.sub(r"\s", "", text)
 if "," in text and "." in text:
  if text.rfind(",") > text.rfind("."):
   text = text.replace(".", "").replace(",", ".")
  else:
   text = text.replace(",", "")
 elif "," in text:
  if text.count(",") == 1 and len(text.rsplit(",", 1)[1]) <= 2:
   text = text.replace(",", ".")
  else:
   text = text.replace(",", "")
 try:
  number = float(Decimal(text))
 except (InvalidOperation, ValueError):
  return None, "", False
 if negative_parens:
  number = -abs(number)
 if not math.isfinite(number):
  return None, "", False
 if unit.lower() in {"kg", "kgs", "lb", "lbs", "g", "mg", "m", "cm", "mm", "km", "ft", "in", "l", "ml", "unit", "units", "pcs"}:
  unit = unit.lower()
 return number, unit, is_percent


def _robust_days_in_month(year, month):
    if month == 2:
        return 29 if (year % 4 == 0 and (year % 100 != 0 or year % 400 == 0)) else 28
    return [31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31][month - 1]

def _looks_like_date_text(value: Any) -> bool:
    """True only for text that actually looks like a date, not a plain number."""
    text = clean_text(value)
    if not text:
        return False
    low = text.lower().strip()
    if low in RELATIVE_DATE_DAYS:
        return True
    if re.fullmatch(r"0\d{1,7}", text):
        return False
    if re.fullmatch(r"[+-]?\d{1,4}(?:\.\d+)?", text):
        return False
    if re.fullmatch(r"\d{5}(?:\.0+)?", text):
        return True
    if re.fullmatch(r"\d{8}", text):
        return True
    if re.search(r"(?i)(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)", text):
        return True
    return bool(re.search(r"\d{1,4}\s*[/.\-]\s*\d{1,2}(?:\s*[/.\-]\s*\d{1,4})?", text))


def robust_parse_date(value, dayfirst=None):
    """Return (date, fmt, ambiguous, invalid). Handles serials, relative words,
    impossible dates, and column-level day/month order."""
    if value is None or isinstance(value, bool):
        return None, "", False, False
    if isinstance(value, _dt.datetime):
        return value.date(), "datetime", False, False
    if isinstance(value, _dt.date):
        return value, "date", False, False
    if isinstance(value, (int, float)):
        if 20000 <= float(value) <= 80000:
            try:
                from openpyxl.utils.datetime import from_excel
                result = from_excel(float(value))
                if isinstance(result, _dt.datetime):
                    result = result.date()
                return result, "excel_serial", False, False
            except Exception:
                return None, "", False, False
        return None, "", False, False
    if isinstance(value, str) and value.strip().startswith("="):
        return None, "", False, False
    text = clean_text(value)
    if not text:
        return None, "", False, False
    if EXCEL_ERROR_RE.match(text.strip()):
        return None, "", False, False
    if re.fullmatch(r"0\d{1,7}", text) or re.fullmatch(r"[+-]?\d{1,4}(?:\.\d+)?", text):
        return None, "", False, False
    low = text.lower().strip()
    rel = {"today": 0, "yesterday": -1, "tomorrow": 1,
           "day before yesterday": -2, "day after tomorrow": 2}
    if low in rel:
        return _dt.date.today() + _dt.timedelta(days=rel[low]), "relative", False, False
    text = re.sub(r"(?i)\s+(?:at\s+)?\d{1,2}:\d{2}(?::\d{2})?(?:\s*[ap]\.?m\.?)?$", "", text).strip()
    m = re.match(r"^\s*(\d{1,2})\s*([/.\-])\s*(\d{1,2})\s*\2\s*(\d{2,4})(?:\s+.*)?$", text)
    if m:
        first, second, year_text = int(m.group(1)), int(m.group(3)), int(m.group(4))
        year = (2000 + year_text if year_text < 50 else 1900 + year_text) if year_text < 100 else year_text
        ambiguous = bool(first <= 12 and second <= 12 and dayfirst is True)
        if first > 12 and second > 12:
            return None, "", False, True
        if first > 12:
            day, month = first, second
        elif second > 12:
            month, day = first, second
        elif dayfirst is not True and first <= 12 and second <= 12:
            month, day = first, second
        else:
            day, month = first, second
        if not (1 <= month <= 12) or not (1 <= day <= 31):
            return None, "", ambiguous, True
        if day > _robust_days_in_month(year, month):
            return None, "", ambiguous, True
        return _dt.date(year, month, day), "numeric", ambiguous, False
    if re.match(r"^\s*\d{5}(?:\.0+)?\s*$", text):
        try:
            from openpyxl.utils.datetime import from_excel
            result = from_excel(float(text))
            if isinstance(result, _dt.datetime):
                result = result.date()
            return result, "excel_serial", False, False
        except Exception:
            pass
    for fmt in DATE_FORMATS:
        try:
            parsed = _dt.datetime.strptime(text, fmt)
        except ValueError:
            continue
        if 1900 <= parsed.year <= 2200:
            return parsed.date(), fmt, False, False
    try:
        from dateutil import parser as date_parser
        parsed = date_parser.parse(text, fuzzy=False, dayfirst=True)
        if 1900 <= parsed.year <= 2200:
            return parsed.date(), "dateutil", False, False
        return None, "", False, True
    except Exception:
        looks_like_date = bool(re.search(r"(?i)\d{1,4}\s*[/.\-]\s*\d{1,2}|(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)", text))
        return None, "", False, looks_like_date

def _date_evidence_dayfirst(values: Iterable[Any]) -> Optional[bool]:
    evidence = False
    dayfirst = False
    for value in values:
        if not isinstance(value, str):
            continue
        m = re.match(r"^\s*(\d{1,2})\s*[/.\-]\s*(\d{1,2})\s*[/.\-]\s*\d{2,4}", value)
        if not m:
            continue
        a, b = int(m.group(1)), int(m.group(2))
        if a > 12 and b <= 12:
            evidence = True
            dayfirst = True
        elif b > 12 and a <= 12:
            evidence = True
            dayfirst = False
    return dayfirst if evidence else None


def parse_date_value(value: Any, dayfirst: Optional[bool] = None):
    """Return (date, format_used, ambiguous) and never silently swap D/M/Y."""
    if value is None or isinstance(value, bool):
        return None, "", False
    if isinstance(value, _dt.datetime):
        return value.date(), "datetime", False
    if isinstance(value, _dt.date):
        return value, "date", False
    if isinstance(value, (int, float)):
        if 20000 <= float(value) <= 80000:
            try:
                from openpyxl.utils.datetime import from_excel
                result = from_excel(float(value))
                if isinstance(result, _dt.datetime):
                    result = result.date()
                return result, "excel_serial", False
            except Exception:
                return None, "", False
        return None, "", False
    text = clean_text(value)
    if not text:
        return None, "", False
    ambiguous = False
    m = re.match(r"^\s*(\d{1,2})\s*[/.\-]\s*(\d{1,2})\s*[/.\-]\s*\d{2,4}(?:\s+.*)?$", text)
    if m:
        first, second = int(m.group(1)), int(m.group(2))
        if first <= 12 and second <= 12 and dayfirst is None:
            ambiguous = True
    if m and dayfirst is not None:
        candidate_formats = (
            ["%d/%m/%Y", "%d-%m-%Y", "%d.%m.%Y", "%d/%m/%y", "%d-%m-%y"]
            if dayfirst
            else ["%m/%d/%Y", "%m-%d-%Y", "%m.%d.%Y", "%m/%d/%y", "%m-%d-%y"]
        )
        for fmt in candidate_formats:
            try:
                parsed = _dt.datetime.strptime(text, fmt)
                return parsed.date(), fmt, ambiguous
            except ValueError:
                continue
    for fmt in DATE_FORMATS:
        try:
            parsed = _dt.datetime.strptime(text, fmt)
            return parsed.date(), fmt, ambiguous
        except ValueError:
            continue
    try:
        from dateutil import parser as date_parser
        parsed = date_parser.parse(text, fuzzy=False, dayfirst=bool(dayfirst) if dayfirst is not None else False)
        if parsed.year < 1900 or parsed.year > 2200:
            return None, "", False
        if m and first <= 12 and second <= 12 and dayfirst is None:
            return None, "", True
        return parsed.date(), "dateutil", False
    except Exception:
        return None, "", ambiguous


def normalize_email(value: Any) -> Optional[str]:
    text = clean_text(value)
    if not text:
        return None
    matches = re.findall(r"[A-Z0-9._%+\-]+@[A-Z0-9.\-]+\.[A-Z]{2,}", text, re.I)
    if matches:
        return matches[0].strip().lower()
    return None


def normalize_phone(value: Any, region: str = "US") -> Optional[str]:
    cleaned = clean_text(value)
    text = str(cleaned).strip() if cleaned is not None else ""
    if not text:
        return None
    if phonenumbers is not None:
        try:
            parsed = phonenumbers.parse(text, region or "US")
            if phonenumbers.is_possible_number(parsed) and phonenumbers.is_valid_number(parsed):
                return phonenumbers.format_number(parsed, phonenumbers.PhoneNumberFormat.E164)
        except Exception:
            pass
    digits = re.sub(r"\D", "", text)
    if len(digits) < 7:
        return None
    if text.strip().startswith("+"):
        return "+" + digits
    if len(digits) == 11 and digits.startswith("1"):
        return "+" + digits
    return digits


def _header_score(values: list[Any], merged: bool) -> float:
    nonempty = [v for v in values if not _is_blank(v)]
    if len(nonempty) < 2:
        return -100.0
    texts = [str(v) for v in nonempty]
    unique = len(set(t.casefold() for t in texts))
    numeric = sum(1 for v in nonempty if isinstance(v, (int, float)) and not isinstance(v, bool))
    short_text = sum(1 for v in nonempty if isinstance(v, str) and 1 <= len(v.strip()) <= 40)
    keywords = sum(1 for v in texts if re.search(r"(name|id|date|amount|price|city|country|company|qty|quantity|email|phone|status|department|invoice|total|address)", v, re.I))
    score = len(nonempty) * 1.2 + unique * 0.6 + short_text * 0.5 + keywords * 2.2
    score -= numeric * 1.4
    if merged:
        score -= 12
    return score


def detect_header_row(ws, values_ws=None, scan_limit: int = 40) -> int:
    max_row = min(max(ws.max_row, values_ws.max_row if values_ws is not None else ws.max_row), scan_limit)
    max_col = min(max(ws.max_column, values_ws.max_column if values_ws is not None else ws.max_column), 60)
    merged_rows = set()
    for rng in ws.merged_cells.ranges:
        if rng.min_row == rng.max_row:
            merged_rows.add(rng.min_row)
    best_row, best_score = 1, -9999.0
    for row in range(1, max_row + 1):
        values: list[Any] = []
        for col in range(1, max_col + 1):
            value = None
            if values_ws is not None:
                try:
                    value = values_ws.cell(row=row, column=col).value
                except Exception:
                    value = None
            if value is None:
                value = ws.cell(row=row, column=col).value
            values.append(value)
        score = _header_score(values, row in merged_rows)
        if score > best_score + 0.01:
            best_score = score
            best_row = row
    if best_score < 0:
        return 1
    return best_row


def _dedupe_headers(headers: Iterable[Any]) -> list[str]:
    out: list[str] = []
    seen: Counter = Counter()
    for index, header in enumerate(headers, start=1):
        text = clean_text(header)
        if text == "":
            text = f"Column {index}"
        text = re.sub(r"\s+", " ", str(text)).strip()
        key = text.casefold()
        seen[key] += 1
        if seen[key] > 1:
            text = f"{text}_{seen[key]}"
        out.append(text)
    return out


class SheetTooLargeError(RuntimeError):
    """Raised before memory-heavy work when a sheet is genuinely huge."""


def _used_bounds(ws, vws=None):
    """Return the real used range, ignoring styled-but-empty cells."""
    max_row = 1
    max_col = 1
    for sheet in (ws, vws):
        if sheet is None:
            continue
        for (row, col), cell in getattr(sheet, "_cells", {}).items():
            if cell.value is not None:
                max_row = max(max_row, int(row))
                max_col = max(max_col, int(col))
        for rng in sheet.merged_cells.ranges:
            if rng.min_col <= 200:
                max_row = max(max_row, int(rng.max_row))
                max_col = max(max_col, int(rng.max_col))
    return max_row, max_col


def _cell_display(ws, vws, row: int, col: int, flatten: bool = False):
    cell = ws.cell(row=row, column=col)
    raw = cell.value
    cached = None
    if vws is not None:
        try:
            cached = vws.cell(row=row, column=col).value
        except Exception:
            cached = None
    if isinstance(raw, str) and raw.startswith("="):
        if flatten:
            if cached is not None:
                return cached
            try:
                return MiniFormulaEvaluator(ws, ws.parent, vws.parent if vws is not None else None).evaluate(raw)
            except Exception:
                return None
        return raw
    return raw


def _display_formula_value(ws, vws, formula, row: int, col: int, cache: Optional[dict[str, Any]] = None):
    if not (isinstance(formula, str) and formula.startswith("=")):
        return formula
    if vws is not None:
        cached = vws.cell(row=row, column=col).value
        if cached is not None:
            return cached
    try:
        result = MiniFormulaEvaluator(ws, ws.parent, vws.parent if vws is not None else None, cache=cache).evaluate(formula)
        if cache is not None:
            cache[f"{ws.title}!{row}{col}"] = result
        return result
    except Exception:
        return formula


class DeepCleaner:
    def __init__(
        self,
        workbook,
        values_workbook=None,
        options: Optional[CleanOptions] = None,
        progress: Optional[Callable[[int, str], None]] = None,
        cancelled: Optional[Callable[[], bool]] = None,
    ):
        self.wb = workbook
        self.vwb = values_workbook
        self.options = options or CleanOptions()
        self.progress = progress or (lambda _p, _m: None)
        self.cancelled = cancelled or (lambda: False)
        self._audit_total = 0

    def run(self, sheet_names: Optional[list[str]] = None) -> CleanReport:
        started = time.time()
        names = sheet_names or [ws.title for ws in self.wb.worksheets]
        report = CleanReport(options=self.options)
        total = max(1, len(names))
        for i, name in enumerate(names):
            if self.cancelled():
                report.cancelled = True
                raise CleaningCancelled("Cleaning cancelled by user")
            if name not in self.wb.sheetnames:
                continue
            base = int(100 * i / total)
            span = max(1, int(100 / total))
            def sheet_progress(pct: int, msg: str, _base=base, _span=span):
                self.progress(min(99, _base + int(_span * pct / 100)), msg)
            outcome = self._process_sheet(self.wb[name], sheet_progress)
            report.outcomes.append(outcome)
            self.progress(min(99, base + span), f"Completed {name}")
        report.elapsed = time.time() - started
        self.progress(100, f"Cleaning complete - {len(report.outcomes)} sheet(s), {report.total_audits:,} changes")
        return report

    def _add_audit(self, audit_list: list[AuditEntry], entry: AuditEntry) -> None:
        if self._audit_total >= MAX_AUDIT_ROWS:
            return
        audit_list.append(entry)
        self._audit_total += 1

    def _process_sheet(self, ws, progress: Callable[[int, str], None]) -> SheetOutcome:
        started = time.time()
        vws = self.vwb[ws.title] if self.vwb is not None and ws.title in self.vwb.sheetnames else None
        progress(4, "Detecting the true header row...")
        header_structure = detect_header_structure(ws, vws)
        header_row = header_structure.end_row
        bound_row, bound_col = _used_bounds(ws, vws)
        # A transposed matrix such as Metric | 2024-01 | 2024-02 can look like a
        # two-row corporate header band to the generic detector.  Its first row
        # is the real header; treating it as a title band destroys the periods
        # and shifts every metric down into the wrong columns.
        if header_row > 1:
            first_row = [ws.cell(1, col).value for col in range(1, min(bound_col, 40) + 1)]
            period_headers = sum(
                1 for value in first_row[1:]
                if isinstance(value, str) and _looks_like_date_text(value.strip())
            )
            if period_headers >= 2:
                header_row = 1
                header_structure = HeaderStructure(
                    1, 1, header_structure.score,
                    ["Transposed period header kept as a single row"],
                )
        if bound_col > MAX_SHEET_COLUMNS:
            raise SheetTooLargeError(
                f"{ws.title!r} uses {bound_col:,} columns. Gridsmith caps a sheet at "
                f"{MAX_SHEET_COLUMNS} columns so the preview stays responsive. Delete or move "
                f"the extra columns, then try again. No data was changed."
            )
        if bound_row - header_row + 1 > MAX_SHEET_ROWS:
            raise SheetTooLargeError(
                f"{ws.title!r} has about {bound_row - header_row:,} data rows. Gridsmith "
                f"caps a sheet at {MAX_SHEET_ROWS:,} rows. Split the file, or clean it in "
                f"two passes. No data was changed."
            )
        max_row = max(bound_row, header_row)
        max_col = max(bound_col, 1)
        if (max_row - header_row + 1) * max_col > MAX_SHEET_CELLS:
            raise SheetTooLargeError(
                f"{ws.title!r} has about {(max_row - header_row + 1) * max_col:,} real cells "
                f"({max_row - header_row:,} rows x {max_col} columns). Gridsmith caps a single "
                f"sheet at {MAX_SHEET_CELLS:,} cells to stay stable. Split this sheet into "
                f"smaller files, or clean it in two passes."
            )
        merged_ranges = list(ws.merged_cells.ranges)
        grid: list[list[Any]] = []
        for row in range(header_row, max_row + 1):
            values = []
            for col in range(1, max_col + 1):
                values.append(_cell_display(ws, vws, row, col, flatten=False))
            grid.append(values)
        merged_fills: list[tuple[int, int, int, int, Any]] = []
        skipped_record_merges: list[tuple[int, int, Any]] = []
        formula_cells: set[tuple[int, int]] = set()
        formula_columns: set[int] = set()
        for formula_row in ws.iter_rows(min_row=header_row, max_row=max_row, max_col=max_col):
            for formula_cell in formula_row:
                if isinstance(formula_cell.value, str) and formula_cell.value.startswith("="):
                    formula_cells.add((formula_cell.row, formula_cell.column))
                    formula_columns.add(formula_cell.column)
        for rng in merged_ranges:
            if rng.max_row < header_row:
                continue
            top = ws.cell(rng.min_row, rng.min_col).value
            if top is None and vws is not None:
                top = vws.cell(rng.min_row, rng.min_col).value
            if rng.min_col <= max_col and rng.min_row >= header_row:
                width = rng.max_col - rng.min_col + 1
                # A merged row whose only value is the record id must stay sparse.
                # Copying that id across every column corrupts unrelated fields.
                if rng.min_row > header_row and width >= 3 and _is_record_identifier(top):
                    skipped_record_merges.append((rng.min_row, rng.min_col, top))
                    continue
                # Formula cells are real data even when they sit inside a merged
                # label band.  Never spray a group label over them and never use a
                # formula as the value to spray.  Blank cells in a formula column
                # also stay blank so the column keeps its formula structure.
                if isinstance(top, str) and top.startswith("="):
                    continue
                for r in range(max(rng.min_row, header_row), min(rng.max_row, max_row) + 1):
                    for c in range(rng.min_col, min(rng.max_col, max_col) + 1):
                        if (r, c) in formula_cells or c in formula_columns:
                            continue
                        target_row = grid[r - header_row]
                        if not _is_blank(target_row[c - 1]):
                            continue
                        target_row[c - 1] = top
                merged_fills.append((rng.min_row, rng.max_row, rng.min_col, rng.max_col, top))
        raw_header_labels = [value for value in (grid[0] if grid else []) if not _is_blank(value)]
        headers = _dedupe_headers(compose_header_labels(ws, vws, header_structure, max_col))
        source_headers = list(headers)
        source_columns = {header: i + 1 for i, header in enumerate(headers)}
        while grid and all(_is_blank(v) for v in grid[-1]):
            grid.pop()
            max_row -= 1
        while max_col > 0 and all(_is_blank(row[max_col - 1]) for row in grid):
            for row in grid:
                row.pop()
            max_col -= 1
            headers.pop()
        data_rows = grid[1:]
        row_numbers = list(range(header_row + 1, header_row + 1 + len(data_rows)))
        before_df = pd.DataFrame(data_rows, index=row_numbers, columns=headers[:max_col])
        before_display_df = before_df.copy()
        formula_cache: dict[str, Any] = {}
        for pos, header in enumerate(headers[:max_col], start=1):
            if header not in before_display_df.columns:
                continue
            for idx in before_df.index:
                value = before_df.at[idx, header]
                if isinstance(value, str) and value.startswith("="):
                    before_display_df.at[idx, header] = _display_formula_value(ws, vws, value, idx, pos, cache=formula_cache)
        audits: list[AuditEntry] = []
        structural: list[str] = []
        if header_structure.start_row < header_row:
            depth = header_row - header_structure.start_row + 1
            structural.append(f"Combined a {depth}-row corporate header band (rows {header_structure.start_row}-{header_row})")
            for note in header_structure.notes:
                if note not in structural:
                    structural.append(note)
            audits.append(AuditEntry(
                ws.title, header_row, 1, f"A{header_row}", "Corporate header band",
                f"Rows {header_structure.start_row}-{header_row}",
                f"Combined {depth} header rows into hierarchical column names",
                "Structure", "info",
            ))
        elif header_row > 1:
            structural.append(f"Promoted row {header_row} to header; removed {header_row - 1} title/padding row(s)")
            audits.append(AuditEntry(ws.title, header_row, 1, f"A{header_row}", "Banner/padding", "Header row", "Header promotion", "Structure", "info"))
        if merged_ranges:
            structural.append(f"Unmerged {len(merged_ranges)} merged region(s) and propagated group labels")
            for (r1, r2, c1, c2, value) in merged_fills:
                audits.append(AuditEntry(ws.title, r1, c1, f"{get_column_letter(c1)}{r1}", "Merged region", value, "Unmerged / forward-filled", "Structure", "info"))
        if skipped_record_merges:
            structural.append(f"Kept {len(skipped_record_merges)} identifier-only merged row(s) sparse instead of copying the ID")
            for row_number, col, value in skipped_record_merges:
                self._add_audit(audits, AuditEntry(
                    ws.title, row_number, col, f"{get_column_letter(col)}{row_number}",
                    "Merged record row", value, "Kept sparse", "Structure", "warning",
                    "Merged record id not copied across columns",
                ))
        before_rows = len(before_df)
        nonempty_row_mask = ~before_df.apply(lambda r: all(_is_blank(v) for v in r), axis=1)
        removed_empty_rows = int((~nonempty_row_mask).sum())
        before_df = before_df.loc[nonempty_row_mask]
        before_display_df = before_display_df.loc[nonempty_row_mask]
        empty_cols = [c for c in before_df.columns if before_df[c].apply(_is_blank).all()]
        if empty_cols:
            before_df = before_df.drop(columns=empty_cols)
            before_display_df = before_display_df.drop(columns=empty_cols)
        headers = list(before_df.columns)
        if removed_empty_rows:
            structural.append(f"Purged {removed_empty_rows} completely empty row(s)")
        if empty_cols:
            structural.append(f"Purged {len(empty_cols)} completely empty column(s)")
        if self.options.fill_merged_groups:
            filled_count = 0
            for (r1, r2, c1, c2, value) in merged_fills:
                header = headers[c1 - 1] if 0 <= c1 - 1 < len(headers) else None
                if header is None or header not in before_df.columns:
                    continue
                for idx in before_df.index:
                    if r1 < idx <= r2 and _is_blank(before_df.at[idx, header]):
                        before_df.at[idx, header] = value
                        before_display_df.at[idx, header] = value
                        filled_count += 1
            if filled_count:
                structural.append(f"Forward-filled {filled_count} hierarchical group cell(s)")
        after_df = before_df.copy()
        progress(10, "Realigning shifted records...")
        if len(after_df) > 1:
            after_df, shifted_rows = self._realign_shifted_rows(ws, after_df, audits)
            if shifted_rows:
                structural.append(f"Realigned {shifted_rows} shifted row(s) without dropping data")
        progress(12, "Normalising whitespace, encodings, and cell values...")
        profiles = self._clean_cells(ws, after_df, audits, progress)
        after_df = after_df.drop(columns=[c for c in after_df.columns if after_df[c].apply(_is_blank).all()])
        progress(42, "Removing repeated header rows...")
        if self.options.drop_summary_rows and len(after_df) > 1:
            after_df, repeated_headers = self._drop_repeated_header_rows(ws, after_df, raw_header_labels, audits)
            if repeated_headers:
                structural.append(f"Removed {repeated_headers} repeated header row(s) inside the table")
        progress(44, "Dropping summary and total rows...")
        if self.options.drop_summary_rows and len(after_df) > 1:
            after_df, dropped_summary = self._drop_summary_rows(ws, after_df, audits)
            if dropped_summary:
                structural.append(f"Dropped {dropped_summary} TOTAL/SUBTOTAL summary row(s)")
        progress(46, "Merging duplicate records...")
        if self.options.merge_duplicate_blanks and len(after_df) > 1:
            before_merge = len(after_df)
            after_df, merged_rows = self._merge_duplicate_rows(ws, after_df, audits)
            if before_merge != len(after_df):
                structural.append(f"Merged {before_merge - len(after_df)} duplicate row(s) sharing an identity key")
        progress(48, "Removing exact duplicate rows...")
        if self.options.exact_dedupe and len(after_df) > 1:
            before_dedup = len(after_df)
            after_df, duplicate_audits = self._exact_dedupe(ws, after_df)
            audits.extend(duplicate_audits)
            if before_dedup != len(after_df):
                structural.append(f"Removed {before_dedup - len(after_df)} exact duplicate row(s)")
        progress(52, "Removing near-duplicate rows...")
        if self.options.fuzzy_row_dedupe and len(after_df) > 1:
            before_fuzzy = len(after_df)
            after_df, fuzzy_rows = self._fuzzy_row_dedupe(ws, after_df, audits, profiles)
            if before_fuzzy != len(after_df):
                structural.append(f"Removed {before_fuzzy - len(after_df)} near-duplicate row(s)")
        progress(58, "Clustering near-duplicate categories...")
        if self.options.fuzzy_dedupe and len(after_df) > 1:
            fuzzy_audits = self._fuzzy_categories(ws, after_df, profiles)
            audits.extend(fuzzy_audits)
            if fuzzy_audits:
                structural.append(f"Standardized {len(fuzzy_audits)} near-duplicate categorical value(s)")
        progress(74, "Scanning anomalies with IQR and modified Z-score...")
        outliers: list[OutlierRecord] = []
        if self.options.detect_outliers:
            outliers = self._outlier_scan(ws, after_df, profiles)
        display_df = self._build_display_df(ws, vws, after_df, source_columns)
        outcome = SheetOutcome(
            name=ws.title,
            header_row=header_row,
            source_headers=source_headers,
            source_columns=source_columns,
            before_df=before_df,
            before_display_df=before_display_df,
            after_df=after_df,
            display_df=display_df,
            audits=audits,
            outliers=outliers,
            profiles=profiles,
            structural=structural,
            sheet_state=getattr(ws, "sheet_state", "visible") or "visible",
            elapsed=time.time() - started,
        )
        outcome.stats = {
            "header_row": header_row,
            "header_start_row": header_structure.start_row,
            "header_depth": header_structure.depth,
            "header_notes": list(header_structure.notes),
            "rows_before": len(before_df),
            "rows_after": len(after_df),
            "cols_before": len(before_df.columns),
            "cols_after": len(after_df.columns),
            "empty_rows_removed": removed_empty_rows,
            "empty_cols_removed": len(empty_cols),
            "duplicate_rows_removed": max(0, len(before_df) - len(after_df)),
            "audits": len(audits),
            "structural": structural,
        }
        progress(92, "Building preview and audit trail...")
        return outcome

    def _clean_cells(self, ws, df: pd.DataFrame, audits: list[AuditEntry], progress: Callable[[int, str], None]) -> dict[str, ColumnProfile]:
        profiles: dict[str, ColumnProfile] = {}
        ncols = max(1, len(df.columns))
        for c_pos, header in enumerate(list(df.columns), start=1):
            if self.cancelled():
                raise CleaningCancelled("Cleaning cancelled by user")
            series = df[header]
            header_text = str(header)
            profile = ColumnProfile(name=header, non_null=int(series.notna().sum()), missing=int(series.isna().sum()), unique=int(series.nunique(dropna=True)))
            profiles[header] = profile
            # --- pass 1: kill disguised nulls, spreadsheet errors, and injection payloads ---
            for idx, value in series.items():
                if isinstance(value, float) and not math.isfinite(value):
                    df.at[idx, header] = None
                    self._add_audit(audits, AuditEntry(ws.title, int(idx), c_pos, f"{get_column_letter(c_pos)}{idx}", value, "BLANK", "Disguised null cleared", "Null", "warning", "NaN/inf converted to a true blank cell"))
                    continue
                if not isinstance(value, str):
                    continue
                text = clean_text(value)
                if not text:
                    if value != "":
                        df.at[idx, header] = None
                    continue
                dangerous = bool(FORMULA_INJECTION_RE.search(text)) and (
                    "|" in text or bool(re.search(r"(?i)\b(cmd|powershell|dde|exec|webservice)\b", text))
                )
                if dangerous:
                    df.at[idx, header] = None
                    self._add_audit(audits, AuditEntry(ws.title, int(idx), c_pos, f"{get_column_letter(c_pos)}{idx}", value, "BLANK", "Formula injection removed", "Security", "critical", "DDE/shell payload deleted - no live formula left in the cell"))
                    continue
                if self.options.clear_error_values and EXCEL_ERROR_RE.match(text.strip()):
                    df.at[idx, header] = None
                    self._add_audit(audits, AuditEntry(ws.title, int(idx), c_pos, f"{get_column_letter(c_pos)}{idx}", value, "BLANK", "Spreadsheet error cleared", "Formula", "critical", f"{text} is a cached formula error - the calculation is broken"))
                    continue
                if text.strip().lower() in NULL_TOKENS:
                    df.at[idx, header] = None
                    self._add_audit(audits, AuditEntry(ws.title, int(idx), c_pos, f"{get_column_letter(c_pos)}{idx}", value, "BLANK", "Disguised null cleared", "Null", "warning", "NaN/inf/NONE/n-a strings converted to a true blank cell"))
            series = df[header]
            # --- pass 2: classify the column ---
            formula_share = float(series.apply(lambda v: isinstance(v, str) and v.startswith("=")).mean()) if len(series) else 0.0
            if formula_share >= 0.10:
                profile.kind = "formula"
                profile.missing = int(series.isna().sum())
                profile.non_null = int(series.notna().sum())
                continue
            nonblank = series[~series.apply(_is_blank)]
            if len(nonblank) == 0:
                profile.kind = "empty"
                continue
            sample = nonblank.head(500).tolist()
            is_date_hint = bool(DATE_HINT_RE.search(header_text))
            is_date_guard = bool(DATE_GUARD_RE.search(header_text))
            is_email_hint = bool(EMAIL_HINT_RE.search(header_text))
            is_phone_hint = bool(PHONE_HINT_RE.search(header_text))
            is_name_hint = bool(NAME_HINT_RE.search(header_text))
            is_address_hint = bool(ADDRESS_HINT_RE.search(header_text))
            is_id_hint = bool(ID_HINT_RE.search(header_text))
            is_numeric_hint = bool(NUMERIC_HINT_RE.search(header_text))
            is_category_hint = bool(CATEGORY_HINT_RE.search(header_text)) and not is_id_hint
            dayfirst = True
            if self.options.day_first == "MDY":
                dayfirst = False
            date_hits = 0
            numeric_hits = 0
            email_hits = 0
            phone_hits = 0
            percent_hits = 0
            units_seen: Counter = Counter()
            for value in sample:
                if isinstance(value, (_dt.date, _dt.datetime)):
                    date_hits += 1
                elif isinstance(value, str):
                    parsed_date, _, _, _invalid = robust_parse_date(value, dayfirst)
                    if parsed_date is not None and not is_date_guard and _looks_like_date_text(value):
                        date_hits += 1
                    number, unit, pct = parse_numeric(value)
                    if number is not None:
                        numeric_hits += 1
                        if unit:
                            units_seen[unit] += 1
                        if pct:
                            percent_hits += 1
                    if EMAIL_RE.match(value.strip()):
                        email_hits += 1
                    if PHONE_CHARS_RE.match(value.strip()) and len(re.sub(r"\D", "", value)) >= 7:
                        phone_hits += 1
                elif isinstance(value, (int, float)) and not isinstance(value, bool):
                    numeric_hits += 1
                    if (not is_date_guard and not is_numeric_hint and not is_id_hint
                            and 20000 <= float(value) <= 80000):
                        date_hits += 1
            n = max(1, len(sample))
            date_ratio = date_hits / n
            numeric_ratio = numeric_hits / n
            email_ratio = email_hits / n
            phone_ratio = phone_hits / n
            kind = "text"
            if is_email_hint or email_ratio >= 0.55:
                kind = "email"
            elif is_phone_hint or (phone_ratio >= 0.60 and not is_date_hint):
                kind = "phone"
            elif is_id_hint or is_date_guard:
                kind = "id" if is_id_hint else "numeric"
                if is_date_guard and not is_id_hint and numeric_ratio < 0.88:
                    kind = "text"
            elif is_date_hint and date_ratio >= 0.50:
                kind = "date"
            elif is_numeric_hint or numeric_ratio >= 0.88:
                kind = "numeric"
            elif date_ratio >= 0.80 and not is_numeric_hint:
                kind = "date"
            elif is_name_hint and not is_category_hint:
                kind = "name"
            elif is_category_hint:
                kind = "category"
            elif is_address_hint:
                kind = "address"
            profile.kind = kind
            if kind == "numeric" and percent_hits >= max(1, int(0.35 * n)):
                profile.percent = True
            # --- pass 3: normalise each surviving value ---
            unit_values: dict[Any, str] = {}
            for idx, value in series.items():
                if _is_blank(value):
                    continue
                original = value
                new = value
                if isinstance(value, str):
                    new = clean_text(value)
                if isinstance(new, str) and EXCEL_ERROR_RE.match(new.strip()):
                    continue
                if kind == "email":
                    email = normalize_email(new)
                    if email:
                        new = email
                elif kind == "phone" and self.options.standardize_contacts:
                    phone = normalize_phone(new, self.options.phone_region)
                    if phone:
                        new = phone
                elif kind == "date" and self.options.standardize_dates:
                    parsed_date, _fmt, _ambiguous, invalid = robust_parse_date(new, dayfirst)
                    if parsed_date is not None:
                        new = parsed_date
                    else:
                        df.at[idx, header] = None
                        reason = "Calendar date does not exist" if invalid else "Text cannot be read as a date"
                        self._add_audit(audits, AuditEntry(ws.title, int(idx), c_pos, f"{get_column_letter(c_pos)}{idx}", original, None, "Unparseable date blanked", "Date", "critical", reason + " - nulled instead of exporting garbage"))
                        continue
                elif kind == "numeric" and self.options.standardize_numbers:
                    number, unit, is_pct = parse_numeric(new)
                    if number is not None:
                        if is_pct:
                            number = number / 100.0
                            profile.percent = True
                        new = _as_clean_number(number)
                        if unit and unit != "%":
                            units_seen[unit] += 1
                            unit_values[idx] = unit
                    elif isinstance(value, str) and re.search(r"[A-Za-z]{2,}", value) and not re.fullmatch(r"(?i)(nan|[+-]?inf(inity)?|none|null|n/?a|undefined|missing)", value.strip()):
                        self._add_audit(audits, AuditEntry(ws.title, int(idx), c_pos, f"{get_column_letter(c_pos)}{idx}", original, None, "Unparseable number flagged", "Numeric", "warning", f"'{original}' cannot be a number in {header}"))
                elif kind == "name" and self.options.title_case_names:
                    new = smart_title_case(new)
                elif kind == "category":
                    upper_count = sum(1 for s in sample if isinstance(s, str) and s.isupper())
                    if upper_count >= max(2, int(0.6 * n)):
                        new = smart_title_case(new)
                elif isinstance(value, _dt.datetime) and kind == "date":
                    new = value.date()
                if isinstance(value, float) and math.isfinite(value) and abs(value - round(value)) < 1e-9 and new == value:
                    new = _as_clean_number(value)
                if new != original:
                    df.at[idx, header] = new
                    action = "Float -> integer" if isinstance(original, float) and isinstance(new, int) else "Normalized value"
                    self._add_audit(audits, AuditEntry(ws.title, int(idx), c_pos, f"{get_column_letter(c_pos)}{idx}", original, new, action, profile.kind, "info"))
            if kind == "numeric" and not profile.percent:
                df[header] = pd.Series(
                    [_as_clean_number(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else v for v in df[header].tolist()],
                    index=df.index,
                    dtype=object,
                )
            if units_seen:
                profile.unit = units_seen.most_common(1)[0][0]
                profile.unit_options = tuple(units_seen)
            profile.non_null = int(df[header].notna().sum())
            profile.missing = int(df[header].isna().sum())
            if self.cancelled():
                raise CleaningCancelled("Cleaning cancelled by user")
            progress(12 + int(34 * c_pos / ncols), f"Normalising {header}...")
        return profiles

    def _drop_repeated_header_rows(self, ws, df, header_labels, audits):
        """Remove header rows repeated in the middle of a data sheet."""
        labels = {str(clean_text(v)).strip().casefold() for v in header_labels if not _is_blank(v)}
        if len(labels) < 3 or df.empty:
            return df, 0
        drop = []
        for idx in df.index:
            values = [str(clean_text(v)).strip().casefold() for v in df.loc[idx].tolist() if not _is_blank(v)]
            if len(values) < 3:
                continue
            hits = sum(1 for value in values if value in labels)
            if hits < max(3, math.ceil(len(values) * 0.8)):
                continue
            drop.append(idx)
            self._add_audit(audits, AuditEntry(
                ws.title, int(idx), 1, f"A{idx}", "Repeated header", "Removed",
                "Repeated header row removed", "Structure", "warning",
                f"Matched {hits} of {len(values)} header label(s)",
            ))
        if not drop:
            return df, 0
        return df.drop(index=drop).copy(), len(drop)

    def _drop_summary_rows(self, ws, df, audits):
        """Remove TOTAL / SUBTOTAL / GRAND TOTAL rows, including mid-table traps."""
        if df.empty:
            return df, 0
        exact_re = re.compile(r"(?i)^\s*(?:grand\s+)?(?:sub\s*)?total\s*$|^\s*sum\s*$")
        strong_re = re.compile(
            r"(?i)^\s*(?:(?:grand\s+)?sub\s*total|total[ _-]*(?:row|line))(?:[ _-]*\d+)?\s*$"
            r"|do\s+not\s+double\s+count"
        )
        drop = []
        max_col = max(1, len(df.columns))
        for idx in df.index:
            row = df.loc[idx].tolist()
            nonblank = [v for v in row if not _is_blank(v)]
            if not nonblank:
                continue
            texts = [str(v).strip() for v in nonblank]
            strong = [v for v in texts if strong_re.search(v)]
            exact = [v for v in texts if exact_re.match(v)]
            formula_count = sum(1 for v in nonblank if isinstance(v, str) and v.startswith("="))
            if strong:
                drop.append(idx)
            elif exact and formula_count and len(nonblank) <= max(8, int(max_col * 0.55)):
                drop.append(idx)
            elif exact and len(nonblank) <= 4:
                drop.append(idx)
            else:
                continue
            self._add_audit(audits, AuditEntry(
                ws.title, int(idx), 1, f"A{idx}", "Summary row", "Removed",
                "TOTAL/SUBTOTAL row removed", "Structure", "warning",
                f"{len(strong) + len(exact)} total label(s), {formula_count} formula(s)",
            ))
        if not drop:
            return df, 0
        return df.drop(index=drop).copy(), len(drop)

    @staticmethod
    def _realign_header_kind(header):
        text = clean_text(header)
        if EMAIL_HINT_RE.search(text):
            return "email"
        if PHONE_HINT_RE.search(text):
            return "phone"
        if re.search(r"(?i)contact(?:[ _-]*(?:raw|detail|info|value))?$", text):
            return "contact"
        if re.search(r"(?i)\b(?:hs|hts|tariff|commodity)[ _-]*(?:code|no|num|number)?\b", text):
            return "sku"
        if re.search(r"(?i)\b(?:sku|part|item)[ _-]*(?:code|no|num|number)?\b", text):
            return "sku"
        if DATE_HINT_RE.search(text):
            return "date"
        if STRONG_ID_HINT_RE.search(text) or ID_HINT_RE.search(text):
            return "id"
        if re.search(r"(?i)\b(?:party|client|supplier|vendor|customer|company|owner|employee)[ _-]*(?:name|title)?\b", text):
            return "name"
        if NAME_HINT_RE.search(text):
            return "name"
        if ADDRESS_HINT_RE.search(text):
            return "notes"
        if re.search(r"(?i)^(?:unit|uom|measure|unit[ _-]?(?:of[ _-]?measure|type))$", text):
            return "unit"
        if NUMERIC_HINT_RE.search(text):
            if re.search(r"(?i)(?:price|amount|revenue|cost|total|balance|fee|tax|discount|value|unit[ _-]?price)", text):
                return "currency"
            return "number"
        if CATEGORY_HINT_RE.search(text):
            return "category"
        if re.search(r"(?i)(?:memo|note|comment|description|remark|audit)", text):
            return "notes"
        return "text"

    @staticmethod
    def _realign_value_kind(value):
        if _is_blank(value):
            return ""
        if isinstance(value, (_dt.datetime, _dt.date)):
            return "date"
        if isinstance(value, bool):
            return "text"
        if isinstance(value, (int, float)):
            if not math.isfinite(float(value)):
                return "junk"
            return "number"
        text = clean_text(value)
        if not text:
            return ""
        if text.startswith("="):
            return "formula"
        low = text.strip().lower()
        if null_token(text) or low in {"tbd", "maybe", "unknown", "inf", "nan", "+inf", "-inf", "∞", "#n/a"} or "\u221e" in low:
            return "junk"
        if re.search(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}", text):
            return "email"
        if re.fullmatch(r"0\d{4,9}", text):
            return "id"
        if re.fullmatch(r"(?i)(?:sku|hs|hts)[ _-]?[A-Za-z0-9._-]+", text):
            return "sku"
        if re.search(r"(?i)\d{1,4}\s*[/.\-]\s*\d{1,2}(?:\s*[/.\-]\s*\d{2,4})?", text) or re.search(r"(?i)\b(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\b", text):
            parsed, _fmt, _ambiguous, invalid = robust_parse_date(text, None)
            if parsed is not None or invalid or _looks_like_date_text(text):
                return "date"
        if re.match(r"^\s*[+\-(]?\s*\d[\d\s().-]{5,}\s*$", text) and len(re.sub(r"\D", "", text)) >= 7:
            return "phone"
        numeric_match = re.fullmatch(r"[\s$£€¥₹৳₦₩₽]*(?:\d[\d\s.,]*)(?:[A-Za-z%]{1,8})?", text)
        if numeric_match:
            numeric, unit, percent = parse_numeric(text)
            if numeric is None:
                cleaned = "".join(ch for ch in text if unicodedata.category(ch) != "Sc")
                numeric, unit, percent = parse_numeric(cleaned)
            if numeric is not None:
                if unit or percent or re.search(r"[$£€¥₹৳₦₩₽]", text) or text.strip()[-1:].isalpha():
                    return "currency"
                return "number"
        if re.fullmatch(r"(?i)(?:kg|g|mg|lb|lbs|oz|ton|tonne|m|cm|mm|km|ft|in|yd|mi|l|ml|gal|liter|litre|pcs?|units?|boxes|box|pack|dozen|hours?|hr|days?)", text):
            return "unit"
        if len(text) >= 20 or re.search(r"[;:\n]", text):
            return "notes"
        if re.search(r"(?i)(?:inc|ltd|llc|corp|plc|gmbh|co)\b", text) or (" " in text and re.search(r"[A-Za-z]", text)):
            return "name"
        if re.fullmatch(r"[A-Za-z][A-Za-z .&-]*", text):
            return "category"
        return "text"

    @classmethod
    def _realign_affinity(cls, value_kind, header_kind):
        if not value_kind:
            return 0.0
        if value_kind == "junk":
            return 0.0
        if value_kind == "formula":
            return 1.0
        if value_kind == header_kind:
            return 6.0
        if header_kind == "contact" and value_kind in ("email", "phone", "contact"):
            return 6.0
        if header_kind == "email" and value_kind == "contact":
            return 4.0
        if header_kind == "phone" and value_kind == "contact":
            return 4.0
        if header_kind == "id" and value_kind == "number":
            return 4.5
        if header_kind == "number" and value_kind in ("currency", "number"):
            return 4.5 if value_kind == "number" else 3.5
        if header_kind == "currency" and value_kind in ("currency", "number"):
            return 5.0 if value_kind == "currency" else 3.0
        if header_kind == "name" and value_kind in ("name", "category"):
            return 4.5 if value_kind == "name" else 3.0
        if header_kind == "category" and value_kind in ("category", "name"):
            return 4.0 if value_kind == "category" else 3.0
        if header_kind == "notes" and value_kind in ("notes", "text", "name", "category"):
            return 3.5 if value_kind == "notes" else 1.5
        if header_kind == "text":
            return 1.5
        if value_kind == "email" and header_kind in ("id", "date", "currency", "number"):
            return -6.0
        if value_kind in ("currency", "number") and header_kind in ("name", "category", "phone", "email", "notes"):
            return -4.0
        if value_kind in ("name", "category") and header_kind in ("date", "currency", "number", "id"):
            return -3.5
        if value_kind == "date" and header_kind in ("id", "currency", "number", "phone"):
            return -4.0
        if value_kind == "id" and header_kind in ("name", "category", "date"):
            return -2.0
        if value_kind == "phone" and header_kind in ("id", "date", "currency", "number"):
            return -3.0
        return 0.0

    def _realign_mapping(self, columns, values, id_position):
        """Return an old->new column mapping using header type signatures."""
        header_kinds = [self._realign_header_kind(col) for col in columns]
        rows = []
        for position, value in enumerate(values, start=1):
            kind = self._realign_value_kind(value)
            if kind and kind != "junk":
                rows.append((position, kind))
        if not rows:
            return None
        id_like = [position for position, kind in rows if kind == "id"]
        anchors = []
        if id_like:
            for position in id_like:
                targets = [id_position] if self._realign_value_kind(values[id_position - 1]) != "id" else [id_position]
                for target in targets:
                    anchors.append((position, target))
        else:
            anchor_kind = self._realign_value_kind(values[id_position - 1])
            if anchor_kind not in ("", "junk"):
                anchors.append((id_position, id_position))
        if not anchors:
            return None
        id_blank = _is_blank(values[id_position - 1])
        base_conflicts = sum(
            1 for position, kind in rows
            if self._realign_affinity(kind, header_kinds[position - 1]) <= -3.0
        )
        best = None
        seen_anchors = set()
        for source_position, target_position in anchors:
            if (source_position, target_position) in seen_anchors:
                continue
            seen_anchors.add((source_position, target_position))
            delta = target_position - source_position
            n, m = len(rows), len(columns)
            dp = [[-1e18] * (m + 1) for _ in range(n + 1)]
            back = [[None] * (m + 1) for _ in range(n + 1)]
            dp[0][0] = 0.0
            for j in range(1, m + 1):
                dp[0][j] = dp[0][j - 1]
                back[0][j] = ("skip_header", 0, j - 1)
            for i in range(1, n + 1):
                source, kind = rows[i - 1]
                expected = source + delta
                for j in range(1, m + 1):
                    options = []
                    options.append((dp[i][j - 1], ("skip_header", i, j - 1)))
                    skip_cost = 0.0 if kind == "junk" else -20.0
                    options.append((dp[i - 1][j] + skip_cost, ("skip_value", i - 1, j)))
                    match = self._realign_affinity(kind, header_kinds[j - 1])
                    distance = abs(j - expected)
                    if distance == 0:
                        match += 2.0
                    elif distance == 1:
                        match += 1.0
                    elif distance <= 2:
                        match += 0.25
                    else:
                        match -= 0.5
                    options.append((dp[i - 1][j - 1] + match, ("match", i - 1, j - 1)))
                    score, trace = max(options, key=lambda item: item[0])
                    dp[i][j] = score
                    back[i][j] = trace
            if dp[n][m] <= -1e17:
                continue
            mapping = {}
            i, j = n, m
            skipped = 0
            while i > 0 and j >= 0:
                trace = back[i][j]
                if trace is None:
                    break
                kind_trace, prev_i, prev_j = trace
                if kind_trace == "match":
                    mapping[rows[i - 1][0]] = j
                    i, j = prev_i, prev_j
                elif kind_trace == "skip_value":
                    if rows[i - 1][1] != "junk":
                        skipped += 1
                    i, j = prev_i, prev_j
                else:
                    i, j = prev_i, prev_j
            while i > 0:
                if rows[i - 1][1] != "junk":
                    skipped += 1
                i -= 1
            if skipped or mapping.get(source_position) != target_position:
                continue
            moved = sum(1 for source, target in mapping.items() if source != target)
            if moved == 0:
                continue
            candidate_conflicts = sum(
                1 for source, target in mapping.items()
                if self._realign_affinity(
                    self._realign_value_kind(values[source - 1]), header_kinds[target - 1],
                ) <= -3.0
            )
            # A blank identifier plus an identifier-looking value elsewhere is
            # already strong displacement evidence.  With a present identifier
            # require the new layout to remove several strong type conflicts.
            if id_blank:
                if candidate_conflicts > base_conflicts:
                    continue
            else:
                if base_conflicts < 2 or candidate_conflicts >= base_conflicts:
                    continue
            candidate = (base_conflicts - candidate_conflicts, -candidate_conflicts, moved, dp[n][m], mapping)
            if best is None or candidate[:4] > best[:4]:
                best = candidate
        return best[4] if best is not None else None

    def _realign_shifted_rows(self, ws, df, audits):
        """Align displaced records by header type, inserting gaps for missing fields.

        Prior versions sliced the whole row by a single offset.  A record that
        was missing one middle field therefore landed every later value under
        the wrong header (Party_Name in Phone, Contact_Raw in Party_Name, ...).
        Here each cell is matched to the header whose type signature it fits, so
        a missing Phone_ZIP leaves a blank gap instead of shifting every field.
        Formulas follow the same old->new column map.
        """
        if len(df) < 2:
            return df, 0
        columns = list(df.columns)
        id_col = next((c for c in columns if re.search(r"(?i)(?:account|acct)[ _-]?(?:code|no|num|id)$", str(c))), None)
        if id_col is None:
            id_col = next((c for c in columns if STRONG_ID_HINT_RE.search(str(c))), None)
        if id_col is None:
            return df, 0
        id_position = columns.index(id_col) + 1
        moved = 0
        for idx in df.index:
            values = [df.at[idx, col] for col in columns]
            if all(_is_blank(value) for value in values):
                continue
            mapping = self._realign_mapping(columns, values, id_position)
            if not mapping:
                continue
            new_values = [None] * len(columns)
            column_map = {source: target for source, target in mapping.items()}
            for source, target in mapping.items():
                value = values[source - 1]
                if isinstance(value, str) and value.startswith("="):
                    value, rewritten = rewrite_same_row_column_map(value, int(idx), column_map, ws.title)
                    if rewritten:
                        self._add_audit(audits, AuditEntry(
                            ws.title, int(idx), target, f"{get_column_letter(target)}{idx}",
                            values[source - 1], value, "Shift-aware formula rewrite", "Formula", "info",
                            "Moved relative column references through the realigned column map",
                        ))
                new_values[target - 1] = value
            candidate = next((clean_text(values[source - 1]) for source in mapping if source == id_position or self._realign_value_kind(values[source - 1]) == "id"), "")
            for position, value in enumerate(new_values, start=1):
                df.at[idx, columns[position - 1]] = value
            summary = ", ".join(
                f"{get_column_letter(source)}->{get_column_letter(target)}"
                for source, target in sorted(mapping.items()) if source != target
            )
            self._add_audit(audits, AuditEntry(
                ws.title, int(idx), id_position, f"{get_column_letter(id_position)}{idx}",
                "", candidate, "Shifted row realigned", "Structure", "warning",
                f"Re-aligned entire row by header type; {summary}",
            ))
            moved += 1
        return df, moved


    def _canonical_frame_keys(self, df):
        """Build row keys in one pass instead of indexing the frame per row."""
        keys = []
        for row in df.to_numpy():
            key = []
            for value in row:
                if _is_blank(value) or null_token(value):
                    key.append("")
                elif isinstance(value, _dt.datetime):
                    key.append(value.date().isoformat())
                elif isinstance(value, _dt.date):
                    key.append(value.isoformat())
                elif isinstance(value, float):
                    key.append(repr(_as_clean_number(value)))
                else:
                    key.append(re.sub(r"\s+", " ", str(value)).strip().casefold())
            keys.append(tuple(key))
        return keys

    def _canonical_row_key(self, df, index):
        key = []
        for value in df.loc[index].tolist():
            if _is_blank(value) or null_token(value):
                key.append("")
            elif isinstance(value, _dt.datetime):
                key.append(value.date().isoformat())
            elif isinstance(value, _dt.date):
                key.append(value.isoformat())
            elif isinstance(value, float):
                key.append(repr(_as_clean_number(value)))
            else:
                key.append(re.sub(r"\s+", " ", str(value)).strip().casefold())
        return tuple(key)

    def _exact_dedupe(self, ws, df):
        if df.empty:
            return df, []
        keep = "first" if str(self.options.keep_duplicates).lower().startswith("first") else "last"
        seen = {}
        duplicate_rows = []
        for idx, key in zip(df.index, self._canonical_frame_keys(df)):
            if key in seen:
                survivor = seen[key]
                if keep == "first":
                    duplicate_rows.append(idx)
                else:
                    duplicate_rows.append(survivor)
                    seen[key] = idx
            else:
                seen[key] = idx
        audits = []
        for idx in duplicate_rows:
            self._add_audit(audits, AuditEntry(ws.title, int(idx), 1, f"A{idx}", "Duplicate row", "Removed", "Exact duplicate removed", "Duplicate", "warning", "Keep-first/keep-last controls which row survives"))
        return df.drop(index=duplicate_rows).copy(), audits

    def _identity_column(self, df) -> Optional[str]:
        """Pick one genuinely identifying column for duplicate-row merging.

        Only strong identifiers (account/customer/employee/invoice/order/record
        ids) qualify.  Product codes such as SKU are deliberately excluded:
        they identify a product, not a row, and using them collapses unrelated
        transactions into a handful of survivors.
        """
        rows = max(1, len(df))
        candidates: list[tuple[float, float, int, str]] = []
        for pos, col in enumerate(df.columns):
            if not STRONG_ID_HINT_RE.search(str(col)):
                continue
            nonblank = [v for v in df[col].tolist() if not _is_blank(v) and not null_token(v)]
            if len(nonblank) < 3:
                continue
            canonical = [
                str(v).strip().casefold() if not isinstance(v, float) else repr(_as_clean_number(v))
                for v in nonblank
            ]
            unique = len(set(canonical))
            uniqueness = unique / len(nonblank)
            fill = len(nonblank) / rows
            # A column repeated across most rows is a category, not an identity.
            if uniqueness < 0.85 or fill < 0.25:
                continue
            candidates.append((uniqueness, fill, -pos, col))
        if not candidates:
            return None
        return max(candidates)[3]

    def _merge_duplicate_rows(self, ws, df, audits):
        """Merge sparse duplicate rows sharing a trustworthy identity key.

        Two rows are merged only when every populated non-key field agrees.
        Blank cells are filled from the duplicate; no populated value is ever
        overwritten.  This prevents the old behaviour where rows sharing a SKU
        were stacked into one another and identifiers leaked across columns.
        """
        if df.empty or len(df.columns) < 2:
            return df, 0
        identity = self._identity_column(df)
        if identity is None:
            return df, 0
        id_pos = list(df.columns).index(identity)
        canonical_rows = self._canonical_frame_keys(df)
        key_by_index = dict(zip(df.index, canonical_rows))
        groups = defaultdict(list)
        for idx, row_key in key_by_index.items():
            key = row_key[id_pos]
            if not key:
                continue
            groups[key].append(idx)
        values = df.astype(object).where(pd.notna(df), None).copy()
        drop = []
        merged = 0
        for _key, rows in groups.items():
            if len(rows) < 2:
                continue
            base = rows[0]
            base_key = key_by_index[base]
            for other in rows[1:]:
                other_key = key_by_index[other]
                if any(
                    other_key[i] and base_key[i] and other_key[i] != base_key[i]
                    for i in range(len(base_key))
                    if i != id_pos
                ):
                    # Same account/product code but conflicting business values:
                    # these are separate transactions, not duplicate rows.
                    continue
                filled = False
                for c_pos, col in enumerate(df.columns, start=1):
                    if c_pos - 1 == id_pos:
                        continue
                    if _is_blank(values.at[base, col]) and not _is_blank(values.at[other, col]):
                        values.at[base, col] = values.at[other, col]
                        self._add_audit(audits, AuditEntry(ws.title, int(base), c_pos, f"{get_column_letter(c_pos)}{base}", "BLANK", values.at[base, col], "Duplicate row merged", "Duplicate", "info", f"Blank filled from duplicate row {other}"))
                        filled = True
                drop.append(other)
                merged += 1
                self._add_audit(audits, AuditEntry(ws.title, int(other), 1, f"A{other}", "Duplicate row", "Merged", "Duplicate row merged", "Duplicate", "warning", f"Same identity key as row {base}" + (" - blanks filled" if filled else "")))
        if not drop:
            return df, 0
        keep_rows = [i for i in df.index if i not in set(drop)]
        return values.loc[keep_rows].copy(), merged


    def _fuzzy_row_dedupe(self, ws, df, audits, profiles):
        """Remove rows that match on every business field except the record ID and free-text notes."""
        if len(df) < 2:
            return df, 0
        ignore = {c for c, pr in profiles.items() if pr.kind == "id"}
        ignore.update(c for c in df.columns if re.search(r"(?i)note|comment|remark|description", str(c)))
        cols = [c for c in df.columns if c not in ignore]
        if not cols:
            return df, 0
        seen = {}
        drop = []
        columns = list(df.columns)
        positions = [columns.index(c) for c in cols]
        for idx, row_key in zip(df.index, self._canonical_frame_keys(df)):
            key = tuple(row_key[i] for i in positions)
            if not any(key):
                continue
            if key in seen:
                drop.append(idx)
                self._add_audit(audits, AuditEntry(ws.title, int(idx), 1, f"A{idx}", "Near-duplicate row", "Removed", "Fuzzy row duplicate removed", "Duplicate", "warning", f"All business fields match row {seen[key]} (ID and notes ignored)"))
            else:
                seen[key] = idx
        if not drop:
            return df, 0
        return df.drop(index=drop).copy(), len(drop)

    def _fuzzy_categories(self, ws, df: pd.DataFrame, profiles: dict[str, ColumnProfile]) -> list[AuditEntry]:
        audits: list[AuditEntry] = []
        threshold = float(self.options.fuzzy_threshold)
        for c_pos, header in enumerate(list(df.columns), start=1):
            profile = profiles.get(header)
            if profile is None or profile.kind not in ("category", "text", "name"):
                continue
            header_key = str(header).strip().casefold()
            is_target = header_key in TARGET_CATEGORY_COLUMNS or bool(CATEGORY_HINT_RE.search(str(header)))
            if not is_target and self.options.intensity != "Aggressive":
                continue
            series = df[header]
            values = [v for v in series.tolist() if isinstance(v, str) and not _is_blank(v) and not v.startswith("=")]
            if len(values) < 2:
                continue
            counts = Counter(values)
            unique_values = list(counts.keys())
            if len(unique_values) > 1800 or len(unique_values) < 2:
                continue
            if len(unique_values) > max(200, len(values) * 0.75):
                continue
            remove_suffix = any(term in header_key for term in ("company", "organization", "organisation", "supplier"))
            norm_keys = [normalize_key(v, remove_legal_suffix=remove_suffix) for v in unique_values]
            parent = list(range(len(unique_values)))
            def find(x: int) -> int:
                while parent[x] != x:
                    parent[x] = parent[parent[x]]
                    x = parent[x]
                return x
            def union(a: int, b: int) -> None:
                ra, rb = find(a), find(b)
                if ra != rb:
                    parent[rb] = ra
            exact_groups: dict[str, int] = {}
            for i, key in enumerate(norm_keys):
                if key in exact_groups:
                    union(exact_groups[key], i)
                else:
                    exact_groups[key] = i
            if fuzz is not None and rf_process is not None and len(unique_values) <= 1200:
                try:
                    matrix = rf_process.cdist(norm_keys, norm_keys, scorer=fuzz.token_sort_ratio, workers=-1)
                except Exception:
                    matrix = None
                if matrix is not None:
                    for i in range(len(unique_values)):
                        a = norm_keys[i]
                        if not a:
                            continue
                        sound_a = soundex(unique_values[i])
                        for j in range(i + 1, len(unique_values)):
                            b = norm_keys[j]
                            if not b or min(len(a), len(b)) < 3:
                                continue
                            score = float(max(matrix[i][j], fuzz.token_set_ratio(a, b)))
                            if sound_a and sound_a == soundex(unique_values[j]) and fuzz.ratio(a, b) >= 72:
                                score = max(score, 90.0)
                            if score >= threshold:
                                if re.findall(r"\d+", a) != re.findall(r"\d+", b):
                                    continue
                                union(i, j)
            groups: dict[int, list[int]] = defaultdict(list)
            for i in range(len(unique_values)):
                groups[find(i)].append(i)
            for indices in groups.values():
                if len(indices) < 2:
                    continue
                members = [unique_values[i] for i in indices]
                total = sum(counts[m] for m in members)
                representative = max(members, key=lambda v: (counts[v], len(v), v))
                representative = representative.rstrip(" .,;:-")
                if representative.isupper() and len(representative) > 4 and representative not in ACRONYMS:
                    representative = smart_title_case(representative)
                replacements = {m: representative for m in members if m != representative}
                if not replacements:
                    continue
                for idx, value in series.items():
                    if value in replacements:
                        new_value = replacements[value]
                        df.at[idx, header] = new_value
                        self._add_audit(audits, AuditEntry(ws.title, int(idx), c_pos, f"{get_column_letter(c_pos)}{idx}", value, new_value, "Fuzzy entity merge", "Fuzzy match", "info", f"Similarity cluster: {total} records"))
        return audits

    def _outlier_scan(self, ws, df: pd.DataFrame, profiles: dict[str, ColumnProfile]) -> list[OutlierRecord]:
        outliers: list[OutlierRecord] = []
        for c_pos, header in enumerate(df.columns, start=1):
            profile = profiles.get(header)
            if profile and profile.kind in ("email", "phone", "date", "formula", "unit"):
                continue
            values = pd.to_numeric(df[header], errors="coerce")
            valid = values.dropna()
            if len(valid) < 4:
                continue
            if ID_HINT_RE.search(str(header)) or valid.nunique() <= 1:
                continue
            q1, q3 = float(valid.quantile(0.25)), float(valid.quantile(0.75))
            iqr = q3 - q1
            median = float(valid.median())
            mad = float((valid - median).abs().median())
            lower = q1 - 1.5 * iqr
            upper = q3 + 1.5 * iqr
            if self.options.intensity == "Safe":
                lower = q1 - 3.0 * iqr
                upper = q3 + 3.0 * iqr
            lower_header = str(header).casefold()
            nonnegative_only = any(term in lower_header for term in ("age", "price", "quantity", "qty", "units", "weight", "height", "stock"))
            for idx, value in valid.items():
                if nonnegative_only and value < 0:
                    outliers.append(OutlierRecord(ws.title, int(idx), c_pos, f"{get_column_letter(c_pos)}{idx}", header, float(value), "Impossible Negative", "error", "Negative value in a non-negative measure"))
                    continue
                methods = []
                if iqr > 0 and (value < lower or value > upper):
                    methods.append("IQR")
                if mad > 0:
                    modified_z = 0.6745 * (value - median) / mad
                    if abs(modified_z) > 3.5:
                        methods.append("Modified Z-Score")
                if methods:
                    outliers.append(OutlierRecord(ws.title, int(idx), c_pos, f"{get_column_letter(c_pos)}{idx}", header, float(value), " + ".join(methods), "warning", f"Outside expected range ({lower:,.2f} to {upper:,.2f})"))
        for c_pos, header in enumerate(df.columns, start=1):
            if not ID_HINT_RE.search(str(header)):
                continue
            series = df[header].dropna().astype(str).str.strip()
            series = series[series != ""]
            counts = series.value_counts()
            for idx, value in series.items():
                if counts.get(value, 0) > 1:
                    outliers.append(OutlierRecord(ws.title, int(idx), c_pos, f"{get_column_letter(c_pos)}{idx}", header, value, "Duplicate ID", "warning", f"{counts[value]} occurrences"))
        return outliers

    def _build_display_df(self, ws, vws, df: pd.DataFrame, source_columns: dict[str, int]) -> pd.DataFrame:
        display = df.copy()
        for header in df.columns:
            if header not in source_columns:
                continue
            col = source_columns[header]
            for idx, value in df[header].items():
                if isinstance(value, str) and value.startswith("="):
                    try:
                        display.at[idx, header] = _display_formula_value(ws, vws, value, int(idx), col)
                    except Exception:
                        display.at[idx, header] = value
        return display


def _audit_outcome(outcome: SheetOutcome, row: int, col: int, before: Any, after: Any, action: str, category: str = "Upgrade") -> None:
    outcome.audits.append(AuditEntry(outcome.name, row, col, f"{get_column_letter(col)}{row}", before, after, action, category, "info"))
    outcome.upgrades_applied.append(action)


def split_full_name(outcome: SheetOutcome) -> bool:
    df = outcome.after_df
    candidates = [c for c in df.columns if re.search(r"(full[ _-]?name|customer[ _-]?name|employee[ _-]?name|contact[ _-]?name|^name$)", str(c), re.I) and not re.search(r"company|user|file|sheet", str(c), re.I)]
    if not candidates:
        return False
    source = candidates[0]
    if "First Name" in df.columns and "Last Name" in df.columns:
        return False
    first_values: dict[Any, str] = {}
    last_values: dict[Any, str] = {}
    for idx, value in df[source].items():
        if not isinstance(value, str) or _is_blank(value):
            continue
        text = re.sub(r"\s+", " ", value.strip())
        if "," in text and text.count(",") == 1:
            last, first = [p.strip() for p in text.split(",", 1)]
        else:
            parts = text.split(" ")
            first = parts[0] if parts else ""
            last = " ".join(parts[1:]) if len(parts) > 1 else ""
        first_values[idx] = smart_title_case(first)
        last_values[idx] = smart_title_case(last)
    if not first_values:
        return False
    insert_at = list(df.columns).index(source) + 1
    df.insert(insert_at, "First Name", pd.Series(first_values).reindex(df.index).fillna(""))
    df.insert(insert_at + 1, "Last Name", pd.Series(last_values).reindex(df.index).fillna(""))
    outcome.display_df = df.copy()
    for idx in df.index:
        _audit_outcome(outcome, int(idx), 1, "", first_values.get(idx, ""), f"Split name into First/Last Name ({source})")
    return True


def split_full_address(outcome: SheetOutcome) -> bool:
    df = outcome.after_df
    candidates = [c for c in df.columns if re.search(r"(full[ _-]?address|street[ _-]?address|address)", str(c), re.I)]
    if not candidates:
        return False
    source = candidates[0]
    if "Address Line" in df.columns and "City" in df.columns:
        return False
    line_vals: dict[Any, str] = {}
    city_vals: dict[Any, str] = {}
    state_vals: dict[Any, str] = {}
    zip_vals: dict[Any, str] = {}
    for idx, value in df[source].items():
        if not isinstance(value, str) or _is_blank(value):
            continue
        parts = [p.strip() for p in value.split(",")]
        line_vals[idx] = parts[0] if parts else ""
        if len(parts) > 1:
            city_vals[idx] = parts[1]
        if len(parts) > 2:
            state_zip = parts[2].split()
            if state_zip:
                state_vals[idx] = state_zip[0]
                zip_vals[idx] = " ".join(state_zip[1:])
    if not line_vals:
        return False
    insert_at = list(df.columns).index(source) + 1
    for name, vals in (("Address Line", line_vals), ("City", city_vals), ("State", state_vals), ("Postal Code", zip_vals)):
        if name not in df.columns:
            df.insert(insert_at, name, pd.Series(vals).reindex(df.index).fillna(""))
            insert_at += 1
            _audit_outcome(outcome, 0, 1, "", name, f"Extracted {name} from {source}")
    outcome.display_df = df.copy()
    return True


def add_live_summary_row(outcome: SheetOutcome) -> bool:
    df = outcome.after_df
    if df.empty or outcome.summary_row:
        return False
    numeric_cols = []
    for col in df.columns:
        values = pd.to_numeric(df[col], errors="coerce").dropna()
        if len(values) >= 2 and not ID_HINT_RE.search(str(col)):
            numeric_cols.append(col)
    if not numeric_cols:
        return False
    row = {col: "" for col in df.columns}
    first_col = df.columns[0]
    row[first_col] = "TOTAL"
    n = len(df)
    for col in numeric_cols:
        col_index = list(df.columns).index(col) + 1
        letter = get_column_letter(col_index)
        row[col] = f"=SUM({letter}2:{letter}{n + 1})"
    df = df.astype(object)
    df.loc["TOTAL", :] = row
    outcome.after_df = df
    if getattr(outcome, "display_df", None) is not None:
        display = outcome.display_df.astype(object)
        display.loc["TOTAL", :] = row
        outcome.display_df = display
    outcome.summary_row = True
    _audit_outcome(outcome, n + 2, 1, "", "TOTAL", "Injected live SUM summary row")
    return True


def build_pivot_tables(outcome: SheetOutcome, max_tables: int = 3) -> int:
    df = outcome.after_df
    if df.empty:
        return 0
    numeric_cols = []
    for col in df.columns:
        vals = pd.to_numeric(df[col], errors="coerce").dropna()
        if len(vals) >= 2 and not ID_HINT_RE.search(str(col)):
            numeric_cols.append(col)
    category_cols = []
    for col in df.columns:
        if col in numeric_cols:
            continue
        series = df[col].dropna().astype(str)
        if 1 < series.nunique() <= 40 and series.str.len().mean() < 50:
            category_cols.append(col)
    built = 0
    for cat in category_cols[:max_tables]:
        if not numeric_cols:
            break
        try:
            pivot = pd.pivot_table(df, index=cat, values=numeric_cols, aggfunc="sum", fill_value=0, margins=True, margins_name="Grand Total")
            pivot = pivot.reset_index()
            safe = re.sub(r"[^A-Za-z0-9_]+", "_", str(cat))[:25]
            outcome.pivot_tables[f"Pivot_{safe}"] = pivot
            built += 1
        except Exception:
            continue
    if built:
        outcome.upgrades_applied.append(f"Built {built} pivot-style summary tab(s)")
    return built


def apply_all_upgrades(outcome: SheetOutcome, split_names: bool = True, split_addresses: bool = True, summary: bool = True, pivots: bool = True) -> list[str]:
    applied: list[str] = []
    if split_names and split_full_name(outcome):
        applied.append("Split Full Name")
    if split_addresses and split_full_address(outcome):
        applied.append("Split Address")
    if summary and add_live_summary_row(outcome):
        applied.append("Live summary row")
    if pivots and build_pivot_tables(outcome):
        applied.append("Pivot summary tabs")
    if applied:
        outcome.display_df = outcome.after_df.copy()
    return applied


def apply_ai_cleanup_actions(outcome: SheetOutcome, actions: list[dict[str, Any]]) -> int:
    """Apply a user-approved, whitelisted AI cleanup plan to one sheet."""
    if outcome is None or not actions:
        return 0
    changed = 0
    valid = {str(c): c for c in outcome.after_df.columns}
    for action in actions[:12]:
        if not isinstance(action, dict):
            continue
        kind = str(action.get("type", "")).strip()
        column = str(action.get("column", "")).strip()
        if column not in valid:
            continue
        col_idx = list(outcome.after_df.columns).index(column) + 1
        letter = get_column_letter(col_idx)
        before_changed = changed
        if kind == "trim_text":
            for idx, value in outcome.after_df[column].items():
                if isinstance(value, str):
                    fixed = clean_text(value)
                    if fixed != value:
                        outcome.after_df.at[idx, column] = fixed
                        outcome.display_df.at[idx, column] = fixed
                        outcome.audits.append(AuditEntry(outcome.name, int(idx), col_idx, f"{letter}{idx}", value, fixed, "AI trim invisible characters", "AI", "info", "User-approved AI cleanup"))
                        changed += 1
        elif kind == "fill_blank":
            fill = action.get("value")
            if fill is not None and str(fill).strip():
                series = outcome.after_df[column]
                blanks = series.isna() | series.astype(str).str.strip().eq("")
                for idx in series[blanks].index:
                    old = series.at[idx]
                    outcome.after_df.at[idx, column] = fill
                    outcome.display_df.at[idx, column] = fill
                    outcome.audits.append(AuditEntry(outcome.name, int(idx), col_idx, f"{letter}{idx}", old, fill, "AI fill missing value", "AI", "info", "User-approved AI cleanup"))
                    changed += 1
        elif kind == "normalize_case":
            mode = str(action.get("mode", "title")).lower()
            for idx, value in outcome.after_df[column].items():
                if not isinstance(value, str):
                    continue
                fixed = smart_title_case(value) if mode == "title" else (value.upper() if mode == "upper" else value.lower())
                if fixed != value:
                    outcome.after_df.at[idx, column] = fixed
                    outcome.display_df.at[idx, column] = fixed
                    outcome.audits.append(AuditEntry(outcome.name, int(idx), col_idx, f"{letter}{idx}", value, fixed, f"AI normalize {mode} case", "AI", "info", "User-approved AI cleanup"))
                    changed += 1
        elif kind in ("normalize_category", "replace_values"):
            mapping = action.get("mapping", {})
            if isinstance(mapping, dict) and mapping:
                changed += apply_ai_category_mapping(outcome, column, mapping)
        if changed == before_changed:
            continue
    if changed and "AI cleanup" not in outcome.upgrades_applied:
        outcome.upgrades_applied.append("AI cleanup")
    return changed


def create_ai_sheet_outcome(sheet_name: str, columns: list[str], rows: list[list[Any]], notes: str = "", used_names: Optional[set[str]] = None) -> SheetOutcome:
    """Build a SheetOutcome for a fully AI-generated worksheet (already approved by the user)."""
    clean_name = re.sub(r"[\\/*?\[\]:]", "", str(sheet_name or "AI_Sheet")).strip()[:31] or "AI_Sheet"
    used = used_names or set()
    base = clean_name
    counter = 2
    while clean_name.casefold() in {str(n).casefold() for n in used}:
        suffix = f"_{counter}"
        clean_name = (base[:31 - len(suffix)] + suffix)
        counter += 1
    cols = [str(c)[:80] or f"Column {i + 1}" for i, c in enumerate(columns)]
    df = pd.DataFrame([list(r)[:len(cols)] for r in rows], columns=cols)
    df = df.where(pd.notna(df), None)
    source_columns = {str(c): i + 1 for i, c in enumerate(cols)}
    outcome = SheetOutcome(
        name=clean_name,
        header_row=1,
        source_headers=cols,
        source_columns=source_columns,
        before_df=df.copy(),
        before_display_df=df.copy(),
        after_df=df.copy(),
        display_df=df.copy(),
    )
    outcome.stats["ai_generated"] = True
    outcome.stats["ai_notes"] = notes
    outcome.upgrades_applied.append("AI worksheet builder")
    return outcome


def apply_ai_category_mapping(outcome: SheetOutcome, column: str, mapping: dict[str, str]) -> int:
    """Apply a user-approved AI mapping to a category column without any further API calls."""
    if column not in outcome.after_df.columns or not mapping:
        return 0
    changed = 0
    normalized = {str(k).strip().casefold(): str(v).strip() for k, v in mapping.items() if str(v).strip()}
    for idx, value in outcome.after_df[column].items():
        if not isinstance(value, str):
            continue
        target = normalized.get(value.strip().casefold())
        if target and target != value:
            before = value
            outcome.after_df.at[idx, column] = target
            outcome.display_df.at[idx, column] = target
            outcome.audits.append(AuditEntry(outcome.name, int(idx), 1, f"A{idx}", before, target, "AI semantic standardization", "AI", "info", "User-requested BYOK operation"))
            changed += 1
    return changed


__all__ = [
    "CleanOptions", "DeepCleaner", "CleanReport", "SheetOutcome", "AuditEntry",
    "OutlierRecord", "ColumnProfile", "CleaningCancelled", "smart_title_case",
    "clean_text", "parse_date_value", "parse_numeric", "normalize_email",
    "normalize_phone", "apply_all_upgrades", "apply_ai_category_mapping",
    "split_full_name", "split_full_address", "add_live_summary_row", "build_pivot_tables",
    "apply_ai_cleanup_actions", "create_ai_sheet_outcome",
]





