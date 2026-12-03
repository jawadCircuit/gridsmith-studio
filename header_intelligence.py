"""Corporate header intelligence for Gridsmith Studio.

Real corporate workbooks rarely start with a single clean header row. They use a
merged title banner, a blank spacer, one or two merged grouping rows, and then the
field names. This module reconstructs that whole band into stable, friendly column
labels such as ``Revenue | Q1`` instead of silently reading only the last row.

Everything here is offline and openpyxl-only so it can be unit tested without the UI.
"""
from __future__ import annotations

import datetime as _dt
import re
from dataclasses import dataclass, field
from typing import Any, Optional

from openpyxl.utils import get_column_letter

HEADER_HINT_RE = re.compile(
    r"(id|name|date|amount|price|cost|revenue|qty|quantity|total|status|region|"
    r"country|city|department|category|email|phone|address|sku|account|metric|"
    r"period|quarter|month|year|group|segment|vendor|customer|employee|product)",
    re.I,
)
NULL_TOKENS = {"", "none", "null", "nan", "n/a", "na", "n.a.", "-", "--", "—"}


def _blank(value: Any) -> bool:
    if value is None:
        return True
    text = str(value).strip()
    return text.lower() in NULL_TOKENS


def _text(value: Any) -> str:
    if _blank(value):
        return ""
    if isinstance(value, (_dt.datetime, _dt.date, _dt.time)):
        return str(value)
    return re.sub(r"\s+", " ", str(value)).strip()


def _is_date(value: Any) -> bool:
    return isinstance(value, (_dt.datetime, _dt.date, _dt.time))


def _is_number(value: Any) -> bool:
    return isinstance(value, (int, float)) and not isinstance(value, bool)


def _is_year(value: Any) -> bool:
    if not _is_number(value):
        return False
    number = float(value)
    return number.is_integer() and 1900 <= number <= 2100


def _cell_value(ws, values_ws, row: int, col: int) -> Any:
    value = None
    if values_ws is not None:
        try:
            value = values_ws.cell(row=row, column=col).value
        except Exception:
            value = None
    if value is None:
        try:
            value = ws.cell(row=row, column=col).value
        except Exception:
            value = None
    return value


@dataclass
class HeaderStructure:
    """The reconstructed header band for one worksheet."""

    start_row: int
    end_row: int
    score: float = 0.0
    notes: list[str] = field(default_factory=list)

    @property
    def header_row(self) -> int:
        return self.end_row

    @property
    def depth(self) -> int:
        return max(1, self.end_row - self.start_row + 1)


@dataclass
class _RowStats:
    row: int
    nonempty: int = 0
    texts: int = 0
    numbers: int = 0
    years: int = 0
    dates: int = 0
    max_text_len: int = 0
    unique_texts: int = 0
    merge_count: int = 0
    max_merge_span: int = 0
    fill_ratio: float = 0.0
    whole_width_title: bool = False

    @property
    def other_numbers(self) -> int:
        return max(0, self.numbers - self.years)


def _row_stats(ws, values_ws, row: int, max_col: int, merges: list[Any]) -> _RowStats:
    stats = _RowStats(row=row)
    seen: set[str] = set()
    for col in range(1, max_col + 1):
        value = _cell_value(ws, values_ws, row, col)
        if _blank(value):
            continue
        stats.nonempty += 1
        if _is_date(value):
            stats.dates += 1
        elif _is_number(value):
            stats.numbers += 1
            if _is_year(value):
                stats.years += 1
        else:
            stats.texts += 1
            text = _text(value)
            if text:
                seen.add(text.lower())
            stats.max_text_len = max(stats.max_text_len, len(text))
    stats.unique_texts = len(seen)
    stats.fill_ratio = stats.nonempty / max(1, max_col)
    for rng in merges:
        if rng.min_row <= row <= rng.max_row and rng.min_col <= max_col:
            stats.merge_count += 1
            span = min(rng.max_col, max_col) - max(rng.min_col, 1) + 1
            stats.max_merge_span = max(stats.max_merge_span, span)
    stats.whole_width_title = (
        stats.max_merge_span >= max(3, int(round(max_col * 0.6)))
        and stats.nonempty <= 1
    )
    return stats


def _header_candidate(stats: _RowStats, max_col: int) -> bool:
    if stats.nonempty < 2:
        return False
    if stats.whole_width_title:
        return False
    if stats.dates:
        return False
    if stats.other_numbers > max(1, int(stats.nonempty * 0.15)):
        return False
    label_cells = stats.texts + stats.years
    if label_cells < max(2, int(stats.nonempty * 0.5)):
        return False
    if stats.max_text_len > 70:
        return False
    if stats.texts == 0 and stats.years < 2:
        return False
    return True


def _header_score(stats: _RowStats, max_col: int) -> float:
    score = stats.texts * 1.45 + stats.years * 0.85 + stats.unique_texts * 0.35
    score += min(stats.max_merge_span, 8) * 0.45 + stats.merge_count * 0.35
    score -= stats.other_numbers * 1.8 + stats.dates * 2.2
    score -= max(0, stats.row - 1) * 0.06
    if stats.merge_count:
        score += 1.6
    if stats.max_text_len > 40:
        score -= 0.8
    return score


def _band_candidate(stats: _RowStats, max_col: int) -> bool:
    if stats.nonempty < 1 or stats.whole_width_title:
        return False
    if stats.dates or stats.other_numbers:
        return False
    if stats.max_text_len > 60:
        return False
    if stats.max_merge_span >= 2:
        return True
    return stats.nonempty >= 3 and stats.fill_ratio <= 0.85


def _data_evidence(ws, values_ws, end_row: int, max_col: int, merges: list[Any]) -> float:
    rows: list[_RowStats] = []
    for row in range(end_row + 1, min(end_row + 9, int(getattr(ws, "max_row", end_row)) + 1)):
        stats = _row_stats(ws, values_ws, row, max_col, merges)
        if stats.nonempty == 0:
            continue
        rows.append(stats)
        if len(rows) >= 4:
            break
    if not rows:
        return 0.0
    fill = sum(r.fill_ratio for r in rows) / len(rows)
    typed = 0.0
    for r in rows:
        typed += (r.numbers + r.dates) / max(1, r.nonempty)
    typed /= len(rows)
    header = rows[0]
    evidence = fill * 0.62 + typed * 0.38
    if _header_candidate(header, max_col):
        # The row below still looks like labels, so this candidate is probably a band, not data.
        evidence *= 0.30
    elif abs(header.fill_ratio - fill) < 0.12 and (header.numbers + header.dates) <= 1:
        evidence *= 0.55
    return max(0.0, min(1.0, evidence))


def _walk_header_start(stats_by_row: dict[int, _RowStats], end_row: int, max_col: int) -> int:
    start = end_row
    while start > 1 and end_row - start < 2:
        above = stats_by_row.get(start - 1)
        if above is None or not _band_candidate(above, max_col):
            break
        start -= 1
    return start


def detect_header_structure(ws, values_ws=None, scan_limit: int = 40) -> HeaderStructure:
    """Find the full corporate header band, including merged group labels."""
    max_col = max(1, min(int(getattr(ws, "max_column", 1) or 1), 80))
    max_row = max(1, int(getattr(ws, "max_row", 1) or 1))
    merges = list(getattr(ws, "merged_cells", ()).ranges)
    stats_by_row: dict[int, _RowStats] = {}
    for row in range(1, min(max_row, scan_limit) + 1):
        stats_by_row[row] = _row_stats(ws, values_ws, row, max_col, merges)

    best_row = 0
    best_score = -1_000_000.0
    for row, stats in stats_by_row.items():
        if not _header_candidate(stats, max_col):
            continue
        score = _header_score(stats, max_col)
        score += _data_evidence(ws, values_ws, row, max_col, merges) * 5.5
        for col in range(1, max_col + 1):
            value = _cell_value(ws, values_ws, row, col)
            text = _text(value)
            if text and HEADER_HINT_RE.search(text):
                score += 0.55
        if score > best_score + 0.01:
            best_row = row
            best_score = score

    if best_row == 0:
        return HeaderStructure(start_row=1, end_row=1, score=0.0, notes=["No reliable header band; kept row 1"])

    start = _walk_header_start(stats_by_row, best_row, max_col)
    notes: list[str] = []
    if start < best_row:
        notes.append(f"Header band rows {start}-{best_row} merged into nested column names")
    else:
        notes.append(f"Detected a single header row at row {best_row}")
    if any(s.whole_width_title for r, s in stats_by_row.items() if r < start):
        ignored = [r for r, s in stats_by_row.items() if r < start and s.whole_width_title]
        notes.append(f"Ignored {len(ignored)} banner/title row(s) above the header")
    return HeaderStructure(start_row=start, end_row=best_row, score=best_score, notes=notes)


def compose_header_labels(ws, values_ws, structure: HeaderStructure, max_col: int) -> list[str]:
    """Build hierarchical labels from every row in the detected header band."""
    start = max(1, int(structure.start_row))
    end = max(start, int(structure.end_row))
    max_col = max(1, min(int(max_col), 200))
    merges = list(getattr(ws, "merged_cells", ()).ranges)
    merge_values: dict[tuple[int, int], Any] = {}
    for rng in merges:
        if rng.max_row < start or rng.min_row > end:
            continue
        top = _cell_value(ws, values_ws, rng.min_row, rng.min_col)
        for row in range(max(rng.min_row, start), min(rng.max_row, end) + 1):
            for col in range(max(rng.min_col, 1), min(rng.max_col, max_col) + 1):
                merge_values[(row, col)] = top

    matrix: list[list[str]] = []
    for row in range(start, end + 1):
        values: list[str] = []
        for col in range(1, max_col + 1):
            value = merge_values.get((row, col))
            if value is None:
                value = _cell_value(ws, values_ws, row, col)
            values.append(_text(value))
        matrix.append(values)

    labels: list[str] = []
    for col in range(max_col):
        parts: list[str] = []
        for row_values in matrix:
            text = row_values[col]
            if not text:
                continue
            if parts and parts[-1].lower() == text.lower():
                continue
            if not any(part.lower() == text.lower() for part in parts):
                parts.append(text)
        if not parts:
            parts = [f"Column {get_column_letter(col + 1)}"]
        label = " | ".join(parts)
        labels.append(re.sub(r"\s+", " ", label).strip()[:120])
    return labels


def detect_header_row(ws, values_ws=None, scan_limit: int = 40) -> int:
    """Backward-compatible one-row answer for callers that only need the index."""
    return detect_header_structure(ws, values_ws, scan_limit=scan_limit).end_row
