"""Gridsmith Studio - offline analytics, health score, and chart data."""
from __future__ import annotations

import re
from collections import Counter
from dataclasses import dataclass, field
from typing import Any, Optional

import numpy as np
import pandas as pd

from formula_doctor import FormulaReport


CATEGORY_HINTS = re.compile(r"(company|city|country|department|region|status|category|vendor|supplier|segment|industry|state)", re.I)
ID_HINTS = re.compile(r"(^id$|_id$|invoice|order[ _-]?(id|no|num)|reference|ref[ _-]?no|sku|barcode)", re.I)


@dataclass
class NumericProfile:
    column: str
    count: int
    missing: int
    mean: float
    median: float
    total: float
    minimum: float
    maximum: float
    q1: float
    q3: float
    outliers: int = 0
    negative: int = 0


@dataclass
class CategoryProfile:
    column: str
    unique: int
    missing: int
    top_values: list[tuple[str, int]] = field(default_factory=list)


@dataclass
class ColumnRisk:
    sheet: str
    column: str
    score: float
    missing: int
    outliers: int
    unique: int
    reason: str


@dataclass
class SheetAnalysis:
    name: str
    health_before: float
    health_after: float
    rows_before: int
    rows_after: int
    columns_before: int
    columns_after: int
    missing_values: int
    duplicate_rows: int
    changed_cells: int
    formula_count: int
    formula_broken: int
    outlier_count: int
    numeric_profiles: list[NumericProfile] = field(default_factory=list)
    category_profiles: list[CategoryProfile] = field(default_factory=list)
    outliers_by_method: dict[str, int] = field(default_factory=dict)
    missing_by_column: dict[str, int] = field(default_factory=dict)
    chart_frame: pd.DataFrame = field(default_factory=pd.DataFrame)
    chart_numeric_columns: list[str] = field(default_factory=list)
    chart_category_columns: list[str] = field(default_factory=list)


@dataclass
class AnalysisResult:
    sheets: list[SheetAnalysis] = field(default_factory=list)
    health_before: float = 0.0
    health_after: float = 0.0
    rows: int = 0
    columns: int = 0
    cells: int = 0
    missing_values: int = 0
    duplicate_rows: int = 0
    changed_cells: int = 0
    formulas: int = 0
    formula_broken: int = 0
    formula_repaired: int = 0
    range_expansions: int = 0
    hardcoded: int = 0
    outliers: int = 0
    numeric_profiles: list[NumericProfile] = field(default_factory=list)
    category_profiles: list[CategoryProfile] = field(default_factory=list)
    outliers_by_method: dict[str, int] = field(default_factory=dict)
    missing_by_column: dict[str, int] = field(default_factory=dict)
    column_risks: list[ColumnRisk] = field(default_factory=list)
    top_issues: list[str] = field(default_factory=list)
    narrative: str = ""
    ai_briefing: str = ""
    chart_frame: pd.DataFrame = field(default_factory=pd.DataFrame)
    chart_numeric_columns: list[str] = field(default_factory=list)
    chart_category_columns: list[str] = field(default_factory=list)

    @property
    def health_gain(self) -> float:
        return round(self.health_after - self.health_before, 1)

    def grade(self) -> str:
        score = self.health_after
        if score >= 98:
            return "Pristine"
        if score >= 92:
            return "Production ready"
        if score >= 80:
            return "Good"
        if score >= 65:
            return "Needs review"
        return "At risk"


def duplicate_count(df: pd.DataFrame) -> int:
    if df.empty:
        return 0
    normalized = df.astype(object).where(df.notna(), "").astype(str)
    keys = pd.util.hash_pandas_object(normalized, index=False)
    return int(keys.duplicated(keep="first").sum())


def messy_text_ratio(df: pd.DataFrame) -> float:
    total = 0
    messy = 0
    for col in df.columns:
        for value in df[col].tolist():
            if not isinstance(value, str):
                continue
            total += 1
            if value.strip() != value or re.search(r"\s{2,}", value):
                messy += 1
            elif any(marker in value for marker in ("\u00a0", "\u200b", "\u200c", "\u200d", "\ufeff", "\r", "\n")):
                messy += 1
            elif any(marker in value for marker in ("Ã", "Â", "â€")):
                messy += 1
    return 1.0 - messy / total if total else 1.0


def type_consistency(df: pd.DataFrame) -> float:
    if df.empty or not len(df.columns):
        return 1.0
    checks: list[float] = []
    for col in df.columns:
        strings = [str(v).strip() for v in df[col].dropna().tolist() if isinstance(v, str)]
        if not strings:
            checks.append(1.0)
            continue
        salvageable = 0
        for text in strings[:500]:
            if not text or text.startswith("="):
                continue
            if re.match(r"^[+\-]?[\d,\.\s\$£€₹\(\)%]+(?:[A-Za-z]{1,5})?$", text):
                salvageable += 1
            elif re.search(r"\d{1,2}[/.\-]\d{1,2}[/.\-]\d{2,4}", text):
                salvageable += 1
        ratio = salvageable / max(1, len(strings[:500]))
        checks.append(1.0 - min(0.7, ratio) if ratio > 0.65 else 1.0)
    return float(np.mean(checks)) if checks else 1.0


DEFECT_TOKENS = {"nan", "none", "null", "nil", "n/a", "na", "n.a.", "#n/a", "<na>", "inf", "+inf", "-inf", "infinity", "-infinity", "#value!", "#ref!", "#div/0!", "undefined", "missing"}


def _defect_cell(value) -> int:
    if value is None or value is pd.NA or value is pd.NaT:
        return 0
    if isinstance(value, float) and not np.isfinite(value):
        return 0
    if isinstance(value, str) and value.strip().lower() in ("none", "null"):
        return 1
    text = str(value).strip().lower()
    if not text:
        return 0
    if text in DEFECT_TOKENS:
        return 1
    if "cmd|" in text or "powershell" in text or "|/c " in text:
        return 1
    return 0


def compute_health_score(df: pd.DataFrame, formula_total: int = 0, formula_broken: int = 0, outlier_count: int = 0, before: bool = False, defect_count: int = 0) -> float:
    if df is None or df.empty:
        return 0.0
    frame = df.copy()
    if "TOTAL" in [str(x) for x in frame.index]:
        frame = frame.drop(index=[idx for idx in frame.index if str(idx) == "TOTAL"], errors="ignore")
    cells = max(1, frame.shape[0] * frame.shape[1])
    missing = int(frame.isna().sum().sum())
    for col in frame.columns:
        missing += int(frame[col].apply(lambda v: isinstance(v, str) and v.strip() == "").sum())
    completeness = max(0.0, 1.0 - missing / cells)
    dup_ratio = duplicate_count(frame) / max(1, len(frame))
    quality = messy_text_ratio(frame)
    consistency = type_consistency(frame)
    defects = int(defect_count or 0) + sum(_defect_cell(v) for v in frame.to_numpy().ravel()) + duplicate_count(frame) * 2
    defect_ratio = defects / cells
    formula_quality = 1.0 if formula_total <= 0 else max(0.0, 1.0 - formula_broken / formula_total)
    score = 100.0 * (0.28 * (0.55 + 0.45 * completeness) + 0.14 * (1.0 - dup_ratio) ** 1.5 + 0.26 * quality + 0.20 * consistency + 0.12 * formula_quality)
    if before:
        score = min(score, 90.0 + 10.0 * (1.0 - 3.0 * (defect_ratio + dup_ratio)))
    score -= min(32.0, 100.0 * defect_ratio * 2.6)
    numeric = frame.select_dtypes(include=[np.number])
    numeric_cells = max(1, numeric.shape[0] * max(1, numeric.shape[1]))
    score -= min(5.0, 100.0 * outlier_count / numeric_cells * 0.9)
    if before and missing:
        score -= min(3.0, missing / max(1, len(frame)) * 0.8)
    return round(max(0.0, min(100.0, score)), 1)


def analysis_frame(outcome) -> pd.DataFrame:
    frame = outcome.display_df.copy() if outcome.display_df is not None else outcome.after_df.copy()
    if "TOTAL" in [str(x) for x in frame.index]:
        frame = frame.drop(index=[idx for idx in frame.index if str(idx) == "TOTAL"], errors="ignore")
    for col in frame.columns:
        frame[col] = frame[col].apply(lambda v: np.nan if isinstance(v, str) and v.startswith("=") else v)
    return frame


class DataAnalyzer:
    def analyze(self, report, formula_report: Optional[FormulaReport] = None) -> AnalysisResult:
        result = AnalysisResult()
        if formula_report is not None:
            result.formulas = formula_report.formulas_found
            result.formula_broken = formula_report.broken
            result.formula_repaired = formula_report.repaired
            result.range_expansions = formula_report.range_expansions
            result.hardcoded = formula_report.hardcoded_count
        total_rows = total_cols = total_cells = 0
        total_missing = total_dupes = total_changed = total_outliers = 0
        numeric_profiles: list[NumericProfile] = []
        category_profiles: list[CategoryProfile] = []
        column_risks: list[ColumnRisk] = []
        outliers_by_method: Counter = Counter()
        missing_by_column: Counter = Counter()
        for outcome in report.outcomes:
            frame = analysis_frame(outcome)
            before_frame = outcome.before_display_df.copy()
            if "TOTAL" in [str(x) for x in before_frame.index]:
                before_frame = before_frame.drop(index=[idx for idx in before_frame.index if str(idx) == "TOTAL"], errors="ignore")
            broken_formulas = len([r for r in outcome.formula_records if getattr(r, "issues", None) and not getattr(r, "applied", False)])
            ledger = list(getattr(outcome, "audits", []) or [])
            defect_cells = len({(a.row, a.column) for a in ledger if getattr(a, "severity", "info") in ("critical", "warning")})
            duplicate_rows = len([a for a in ledger if getattr(a, "category", "") == "Duplicate" and getattr(a, "after", "") in ("Removed", "Merged")])
            before_defects = defect_cells + duplicate_rows * max(1, len(before_frame.columns))
            before_score = compute_health_score(before_frame, formula_total=max(1, len(outcome.formula_records)), formula_broken=broken_formulas, before=True, defect_count=before_defects)
            after_score = compute_health_score(frame, formula_total=max(1, len(outcome.formula_records)), formula_broken=0)
            outcome.health_before = before_score
            outcome.health_after = after_score
            missing = int(frame.isna().sum().sum())
            for col in frame.columns:
                blanks = int(frame[col].isna().sum()) + int(frame[col].apply(lambda v: isinstance(v, str) and v.strip() == "").sum())
                missing += int(frame[col].apply(lambda v: isinstance(v, str) and v.strip() == "").sum())
                if blanks:
                    missing_by_column[str(col)] += blanks
            outlier_counts: Counter = Counter(str(o.column_name) for o in outcome.outliers)
            for col in frame.columns:
                series = frame[col]
                if not len(series):
                    continue
                raw_series = outcome.after_df[col] if col in outcome.after_df.columns else series
                formula_cells = int(raw_series.dropna().astype(str).str.startswith("=").sum())
                raw_blank = int(raw_series.isna().sum()) + int(raw_series.apply(lambda v: isinstance(v, str) and v.strip() == "").sum())
                missing_col = max(0, raw_blank - formula_cells)
                outlier_col = int(outlier_counts.get(str(col), 0))
                nonblank = raw_series.dropna()
                nonblank = nonblank[~nonblank.astype(str).str.startswith("=")]
                unique = int(nonblank.astype(str).nunique())
                blank_ratio = missing_col / max(1, len(raw_series) - formula_cells)
                outlier_ratio = outlier_col / max(1, len(series))
                score = 55.0 * blank_ratio + 35.0 * outlier_ratio
                reasons: list[str] = []
                if missing_col:
                    reasons.append(f"{blank_ratio * 100:.0f}% blank")
                if outlier_col:
                    reasons.append(f"{outlier_col} outlier(s)")
                if len(nonblank) and unique == 1:
                    score += 12.0
                    reasons.append("single repeated value")
                score = round(min(100.0, score), 1)
                if score < 3.0:
                    continue
                column_risks.append(ColumnRisk(
                    sheet=str(outcome.name), column=str(col), score=score,
                    missing=missing_col, outliers=outlier_col, unique=unique,
                    reason=", ".join(reasons) or "mixed quality signals",
                ))
            dupes = duplicate_count(frame)
            sheet_numeric: list[NumericProfile] = []
            sheet_category: list[CategoryProfile] = []
            for col in frame.columns:
                if ID_HINTS.search(str(col)):
                    continue
                numeric = pd.to_numeric(frame[col], errors="coerce").dropna()
                nonblank = frame[col].dropna()
                if len(numeric) and len(numeric) >= max(3, int(0.6 * len(nonblank) + 0.5)):
                    profile = NumericProfile(
                        column=str(col), count=int(len(numeric)), missing=int(len(frame) - len(numeric)),
                        mean=float(numeric.mean()), median=float(numeric.median()), total=float(numeric.sum()),
                        minimum=float(numeric.min()), maximum=float(numeric.max()),
                        q1=float(numeric.quantile(0.25)), q3=float(numeric.quantile(0.75)),
                        outliers=sum(1 for o in outcome.outliers if str(o.column_name) == str(col)),
                        negative=int((numeric < 0).sum()),
                    )
                    sheet_numeric.append(profile)
                    numeric_profiles.append(profile)
                    continue
                series = frame[col].dropna().astype(str)
                series = series[~series.str.startswith("=")]
                if len(series) == 0:
                    continue
                unique = int(series.nunique())
                if unique <= max(80, int(len(series) * 0.25)) and (CATEGORY_HINTS.search(str(col)) or unique <= 12 or len(series) <= 200):
                    top = [(str(k), int(v)) for k, v in series.value_counts().head(6).items()]
                    profile = CategoryProfile(column=str(col), unique=unique, missing=int(frame[col].isna().sum()), top_values=top)
                    sheet_category.append(profile)
                    category_profiles.append(profile)
            for outlier in outcome.outliers:
                outliers_by_method[outlier.method] += 1
            result.sheets.append(SheetAnalysis(
                name=outcome.name, health_before=before_score, health_after=after_score,
                rows_before=outcome.rows_before, rows_after=outcome.rows_after,
                columns_before=int(outcome.before_df.shape[1]), columns_after=int(outcome.after_df.shape[1]),
                missing_values=missing, duplicate_rows=dupes, changed_cells=len({(a.row, a.column) for a in outcome.audits if getattr(a, "severity", "info") in ("critical", "warning")}),
                formula_count=len(outcome.formula_records), formula_broken=broken_formulas,
                outlier_count=len(outcome.outliers), numeric_profiles=sheet_numeric,
                category_profiles=sheet_category, outliers_by_method=dict(Counter(o.method for o in outcome.outliers)),
                missing_by_column={str(c): int(m) for c, m in outcome.after_df.isna().sum().items() if int(m)},
                chart_frame=frame,
                chart_numeric_columns=[p.column for p in sheet_numeric[:4]],
                chart_category_columns=[p.column for p in sheet_category[:3]],
            ))
            total_rows += outcome.rows_after
            total_cols += int(outcome.after_df.shape[1])
            total_cells += int(outcome.after_df.shape[0] * outcome.after_df.shape[1])
            total_missing += missing
            total_dupes += dupes
            total_changed += len({(a.row, a.column) for a in outcome.audits if getattr(a, "severity", "info") in ("critical", "warning")})
            total_outliers += len(outcome.outliers)
        result.rows = total_rows
        result.columns = max((s.columns_after for s in result.sheets), default=0)
        result.cells = total_cells
        result.missing_values = total_missing
        result.duplicate_rows = total_dupes
        result.changed_cells = total_changed
        result.outliers = total_outliers
        result.numeric_profiles = numeric_profiles
        result.category_profiles = category_profiles
        result.outliers_by_method = dict(outliers_by_method)
        result.missing_by_column = dict(missing_by_column)
        result.column_risks = sorted(column_risks, key=lambda risk: -risk.score)[:20]
        if result.sheets:
            # Empty helper/support tabs must not drag the workbook score to zero.
            # Weight each sheet by its cleaned row count, and score only sheets
            # that actually contain data.  The sheet breakdown still shows every
            # tab, but the headline reflects the records a user can act on.
            scored = [s for s in result.sheets if s.rows_after > 0]
            if scored:
                before_weight = sum(max(1, s.rows_before) for s in scored)
                after_weight = sum(max(1, s.rows_after) for s in scored)
                result.health_before = round(
                    sum(s.health_before * max(1, s.rows_before) for s in scored) / max(1, before_weight), 1
                )
                result.health_after = round(
                    sum(s.health_after * max(1, s.rows_after) for s in scored) / max(1, after_weight), 1
                )
            else:
                result.health_before = 0.0
                result.health_after = 0.0
            result.chart_frame = pd.concat([s.chart_frame for s in result.sheets], ignore_index=True, sort=False)
            result.chart_numeric_columns = list(dict.fromkeys([c for s in result.sheets for c in s.chart_numeric_columns]))[:5]
            result.chart_category_columns = list(dict.fromkeys([c for s in result.sheets for c in s.chart_category_columns]))[:4]
        result.top_issues = self._top_issues(result, report)
        result.narrative = self._narrative(result)
        return result

    def _top_issues(self, result: AnalysisResult, report) -> list[str]:
        issues: list[str] = []
        if result.duplicate_rows:
            issues.append(f"{result.duplicate_rows:,} duplicate row(s) in the cleaned output")
        if result.missing_values:
            issues.append(f"{result.missing_values:,} blank cell(s) remain")
        if result.outliers:
            issues.append(f"{result.outliers:,} statistical outlier / duplicate-ID flag(s) for review")
        if result.formula_broken:
            issues.append(f"{result.formula_broken:,} formula issue(s) were left for manual review")
        if result.hardcoded:
            issues.append(f"{result.hardcoded:,} hardcoded cell(s) found inside formula columns")
        if result.column_risks:
            risk = result.column_risks[0]
            issues.append(f"Highest-risk column: {risk.sheet}.{risk.column} ({risk.reason})")
        seen_notes: set[str] = set()
        for outcome in report.outcomes:
            for note in outcome.structural[:2]:
                if str(note) not in seen_notes:
                    seen_notes.add(str(note))
                    issues.append(str(note))
        if not issues:
            issues.append("No material data-quality issues detected")
        return issues[:8]

    def _narrative(self, result: AnalysisResult) -> str:
        return (
            f"Gridsmith processed {result.rows:,} clean rows across {len(result.sheets)} sheet(s). "
            f"The row-weighted Data Health Score improved from {result.health_before:.1f}% to {result.health_after:.1f}% ({result.grade()}). "
            f"{result.changed_cells:,} cell-level fixes were logged, {result.formula_repaired:,} formulas were repaired, and "
            f"{result.outliers:,} anomalies were flagged for human review. "
            "Every offline engine ran locally with zero network access."
        )

    def bug_payload(self, result: AnalysisResult, report, formula_report: Optional[FormulaReport]) -> dict[str, Any]:
        """Compact evidence pack for the optional read-only AI bug review."""
        payload: dict[str, Any] = self.executive_briefing_payload(result)
        payload["formula_issues"] = []
        if formula_report is not None:
            for rec in formula_report.records:
                if not rec.issues:
                    continue
                payload["formula_issues"].append({
                    "sheet": rec.sheet, "cell": rec.cell, "status": rec.status,
                    "severity": rec.severity, "issues": rec.issues,
                    "formula": rec.preview, "repaired": rec.repaired_preview if rec.applied else "",
                })
                if len(payload["formula_issues"]) >= 40:
                    break
            payload["hardcoded"] = [
                {"sheet": h.sheet, "cell": h.cell, "value": str(h.value)[:80], "suggested": h.suggested_formula[:160]}
                for h in formula_report.hardcoded[:20]
            ]
        payload["audit_categories"] = {}
        payload["structural"] = {}
        payload["outlier_samples"] = []
        if report is not None:
            categories: Counter = Counter()
            structural: Counter = Counter()
            for outcome in report.outcomes:
                for audit in outcome.audits:
                    categories[audit.category] += 1
                for item in outcome.structural:
                    structural[str(item)[:120]] += 1
                for out in outcome.outliers[:20]:
                    payload["outlier_samples"].append({
                        "sheet": out.sheet, "cell": out.cell, "column": out.column_name,
                        "value": str(out.value)[:60], "method": out.method, "reason": out.reason[:100],
                    })
            payload["audit_categories"] = dict(categories.most_common(12))
            payload["structural"] = dict(structural.most_common(12))
            payload["outlier_samples"] = payload["outlier_samples"][:25]
        return payload

    def executive_briefing_payload(self, result: AnalysisResult) -> dict[str, Any]:
        return {
            "health_before": result.health_before,
            "health_after": result.health_after,
            "grade": result.grade(),
            "rows": result.rows,
            "columns": result.columns,
            "changed_cells": result.changed_cells,
            "duplicate_rows": result.duplicate_rows,
            "missing_values": result.missing_values,
            "outliers": result.outliers,
            "outliers_by_method": result.outliers_by_method,
            "formulas": result.formulas,
            "formula_repaired": result.formula_repaired,
            "sheets": [s.name for s in result.sheets],
            "top_issues": result.top_issues,
            "numeric_columns": [
                {"column": p.column, "count": p.count, "mean": p.mean, "median": p.median, "min": p.minimum, "max": p.maximum}
                for p in result.numeric_profiles[:8]
            ],
            "categories": [{"column": p.column, "unique": p.unique, "top": p.top_values[:6]} for p in result.category_profiles[:8]],
        }


__all__ = [
    "DataAnalyzer", "AnalysisResult", "SheetAnalysis", "NumericProfile",
    "CategoryProfile", "compute_health_score", "analysis_frame", "duplicate_count",
]


