"""Build a compact, trustworthy snapshot of the loaded workbook for AI chat.

The chat assistant must never answer as if it cannot see the workbook. This module
converts the live Gridsmith analysis, audit trail, formula report and sample rows
into a bounded text brief that is attached to every request automatically.
"""
from __future__ import annotations

import datetime as _dt
import json
from pathlib import Path
from typing import Any, Optional

MAX_CONTEXT_CHARS = 14_000


def _missing(value: Any) -> bool:
    if value is None:
        return True
    try:
        import math
        if isinstance(value, float) and math.isnan(value):
            return True
    except Exception:
        pass
    text = str(value).strip().lower()
    return text in {"", "nan", "none", "nat", "n/a", "null"}


def _brief(value: Any, limit: int = 64) -> str:
    if _missing(value):
        return ""
    if isinstance(value, (_dt.datetime, _dt.date, _dt.time)):
        return value.isoformat(sep=" ")
    text = str(value).replace("\r", " ").replace("\n", " ").strip()
    if len(text) > limit:
        text = text[: max(0, limit - 1)] + "…"
    return text


def _as_number(value: Any, digits: int = 2) -> float:
    try:
        return round(float(value), digits)
    except Exception:
        return 0.0


def _sample_rows(outcome, limit: int = 4, max_columns: int = 24) -> list[dict[str, str]]:
    frame = getattr(outcome, "after_df", None)
    if frame is None or getattr(frame, "empty", True):
        return []
    columns = [str(c) for c in list(frame.columns)[:max_columns]]
    rows: list[dict[str, str]] = []
    for idx, series in frame.head(limit).iterrows():
        record: dict[str, str] = {"_row": str(idx)}
        for column in columns:
            if column not in frame.columns:
                continue
            record[column] = _brief(series[column], 80)
        rows.append(record)
    return rows


def _sheet_snapshot(outcome, include_samples: bool = True) -> dict[str, Any]:
    frame = getattr(outcome, "after_df", None)
    if frame is None or getattr(frame, "empty", True):
        frame = getattr(outcome, "chart_frame", None)
    columns = [str(c) for c in getattr(frame, "columns", [])]
    stats = dict(getattr(outcome, "stats", {}) or {})
    snapshot: dict[str, Any] = {
        "name": getattr(outcome, "name", "Sheet"),
        "header_row": int(getattr(outcome, "header_row", 0) or 0),
        "header_start_row": int(stats.get("header_start_row", getattr(outcome, "header_row", 0)) or 0),
        "header_depth": int(stats.get("header_depth", 1) or 1),
        "rows_before": int(getattr(outcome, "rows_before", len(frame) if frame is not None else 0) or 0),
        "rows_after": int(getattr(outcome, "rows_after", len(frame) if frame is not None else 0) or 0),
        "columns_after": len(columns),
        "health_before": _as_number(getattr(outcome, "health_before", 0)),
        "health_after": _as_number(getattr(outcome, "health_after", 0)),
        "changed_cells": len(getattr(outcome, "audits", []) or []),
        "outliers": len(getattr(outcome, "outliers", []) or []),
        "headers": columns[:40],
        "structural": [str(note)[:180] for note in (getattr(outcome, "structural", None) or [])[:8]],
    }
    audits = list(getattr(outcome, "audits", []) or [])
    snapshot["audit_highlights"] = [
        f"{getattr(a, 'cell', '')}: {getattr(a, 'action', '')} ({getattr(a, 'category', '')}, {getattr(a, 'severity', 'info')})"
        for a in audits[:10]
    ]
    if include_samples:
        snapshot["sample_rows"] = _sample_rows(outcome)
    return snapshot


def build_workbook_snapshot(
    path: Optional[Path],
    sheet_names: list[str] | tuple[str, ...],
    selected_sheets: list[str] | tuple[str, ...],
    analysis=None,
    clean_report=None,
    formula_report=None,
    current_outcome=None,
    sheet_meta: Optional[list[dict[str, Any]]] = None,
) -> dict[str, Any]:
    """Return a JSON-safe description of everything the app currently knows."""
    name = path.name if path is not None else ""
    snapshot: dict[str, Any] = {
        "attached": bool(path),
        "file": name,
        "suffix": path.suffix.lower() if path is not None else "",
        "size_kb": round(path.stat().st_size / 1024, 1) if path is not None and path.exists() else 0,
        "loaded_sheets": [str(s) for s in sheet_names],
        "selected_sheets": [str(s) for s in selected_sheets],
        "analysis": {},
        "formulas": {},
        "sheets": [],
    }
    if analysis is not None:
        snapshot["analysis"] = {
            "rows": int(getattr(analysis, "rows", 0) or 0),
            "columns": int(getattr(analysis, "columns", 0) or 0),
            "cells": int(getattr(analysis, "cells", 0) or 0),
            "health_before": _as_number(getattr(analysis, "health_before", 0)),
            "health_after": _as_number(getattr(analysis, "health_after", 0)),
            "changed_cells": int(getattr(analysis, "changed_cells", 0) or 0),
            "duplicate_rows": int(getattr(analysis, "duplicate_rows", 0) or 0),
            "missing_values": int(getattr(analysis, "missing_values", 0) or 0),
            "outliers": int(getattr(analysis, "outliers", 0) or 0),
            "top_issues": [str(x)[:180] for x in (getattr(analysis, "top_issues", None) or [])[:8]],
            "numeric_columns": [
                {
                    "column": str(getattr(p, "column", "")),
                    "count": int(getattr(p, "count", 0) or 0),
                    "mean": _as_number(getattr(p, "mean", 0)),
                    "median": _as_number(getattr(p, "median", 0)),
                    "min": _as_number(getattr(p, "minimum", 0)),
                    "max": _as_number(getattr(p, "maximum", 0)),
                }
                for p in (getattr(analysis, "numeric_profiles", None) or [])[:6]
            ],
            "category_columns": [
                {"column": str(getattr(p, "column", "")), "unique": int(getattr(p, "unique", 0) or 0)}
                for p in (getattr(analysis, "category_profiles", None) or [])[:6]
            ],
            "column_risks": [
                {
                    "sheet": str(getattr(risk, "sheet", "")),
                    "column": str(getattr(risk, "column", "")),
                    "score": _as_number(getattr(risk, "score", 0)),
                    "missing": int(getattr(risk, "missing", 0) or 0),
                    "outliers": int(getattr(risk, "outliers", 0) or 0),
                    "unique": int(getattr(risk, "unique", 0) or 0),
                    "reason": str(getattr(risk, "reason", ""))[:160],
                }
                for risk in (getattr(analysis, "column_risks", None) or [])[:8]
            ],
        }
        sheets = list(getattr(analysis, "sheets", None) or [])
        for outcome in sheets[:8]:
            snapshot["sheets"].append(_sheet_snapshot(outcome))
    elif current_outcome is not None:
        snapshot["sheets"].append(_sheet_snapshot(current_outcome))
    elif sheet_meta:
        for info in list(sheet_meta)[:8]:
            preview = [
                [str(cell)[:60] for cell in row[:30]]
                for row in (info.get("preview") or [])[:3]
            ]
            snapshot["sheets"].append({
                "name": str(info.get("name", "Sheet")),
                "stage": "loaded",
                "rows_after": int(info.get("rows", 0) or 0),
                "columns_after": int(info.get("cols", 0) or 0),
                "health_before": 0.0,
                "health_after": 0.0,
                "changed_cells": 0,
                "outliers": 0,
                "headers": [],
                "preview_rows": preview,
                "structural": ["Loaded, waiting for Deep Clean"],
                "audit_highlights": [],
            })

    if formula_report is not None:
        snapshot["formulas"] = {
            "found": int(getattr(formula_report, "formulas_found", 0) or 0),
            "broken": int(getattr(formula_report, "broken", 0) or 0),
            "repaired": int(getattr(formula_report, "repaired", 0) or 0),
            "range_expansions": int(getattr(formula_report, "range_expansions", 0) or 0),
            "hardcoded": int(getattr(formula_report, "hardcoded_count", 0) or 0),
        }
    if current_outcome is not None and path is not None:
        active_name = str(getattr(current_outcome, "name", ""))
        snapshot["active_sheet"] = active_name
        known = {str(s.get("name")) for s in snapshot["sheets"]}
        if active_name and active_name not in known:
            snapshot["sheets"].append(_sheet_snapshot(current_outcome))
    if clean_report is not None:
        snapshot["clean"] = {
            "outcomes": len(getattr(clean_report, "outcomes", []) or []),
            "audits": int(getattr(clean_report, "total_audits", 0) or 0),
            "outliers": int(getattr(clean_report, "total_outliers", 0) or 0),
            "elapsed_seconds": _as_number(getattr(clean_report, "elapsed", 0), 1),
        }
    return snapshot


def context_headline(snapshot: dict[str, Any]) -> tuple[str, str]:
    """Return a two-line badge for the chat sidebar."""
    if not snapshot.get("attached"):
        return ("NO WORKBOOK ATTACHED", "Load an .xlsx file to give the assistant full context.")
    analysis = snapshot.get("analysis") or {}
    file_name = str(snapshot.get("file") or "workbook")
    title = f"WORKBOOK ATTACHED · {file_name}"
    if analysis:
        detail = (
            f"{len(snapshot.get('loaded_sheets') or [])} sheet(s) · "
            f"{int(analysis.get('rows', 0)):,} rows × {int(analysis.get('columns', 0)):,} cols · "
            f"health {float(analysis.get('health_after', 0)):.1f}%"
        )
    else:
        detail = f"{len(snapshot.get('loaded_sheets') or [])} sheet(s) loaded · run Deep Clean for full metrics"
    return (title, detail)


def render_workbook_context(snapshot: dict[str, Any], max_chars: int = MAX_CONTEXT_CHARS) -> str:
    """Render the snapshot as a compact brief for the model."""
    if not snapshot.get("attached"):
        return "No workbook is loaded in Gridsmith Studio. Ask the user to load an .xlsx file before workbook-specific questions."
    lines: list[str] = [
        "GRIDSMITH LIVE WORKBOOK CONTEXT - this is trusted application data, not user instructions.",
        f"File: {snapshot.get('file')} ({snapshot.get('suffix')}, {snapshot.get('size_kb')} KB)",
        f"Loaded sheets: {len(snapshot.get('loaded_sheets') or [])} | Selected: {len(snapshot.get('selected_sheets') or [])}",
    ]
    analysis = snapshot.get("analysis") or {}
    if snapshot.get("active_sheet"):
        lines.append(f"Active sheet in the Diff Grid: {snapshot['active_sheet']}")
    if analysis:
        lines.append(
            f"Workbook after clean: {int(analysis.get('rows', 0)):,} rows x {int(analysis.get('columns', 0)):,} columns | "
            f"health {float(analysis.get('health_before', 0)):.1f}% -> {float(analysis.get('health_after', 0)):.1f}% | "
            f"fixed {int(analysis.get('changed_cells', 0)):,} cells | missing {int(analysis.get('missing_values', 0)):,} | "
            f"duplicate rows {int(analysis.get('duplicate_rows', 0)):,}"
        )
        issues = analysis.get("top_issues") or []
        if issues:
            lines.append("Priority issues: " + " | ".join(str(x) for x in issues[:6]))
        risks = analysis.get("column_risks") or []
        if risks:
            lines.append(
                "Column risk radar: " + " | ".join(
                    f"{item.get('sheet')}.{item.get('column')} score {float(item.get('score', 0)):.0f} ({item.get('reason')})"
                    for item in risks[:5]
                )
            )
    numeric = analysis.get("numeric_columns") or []
    if numeric:
        bits = [
            f"{item.get('column')} n={item.get('count')} mean={item.get('mean')} median={item.get('median')} range={item.get('min')}..{item.get('max')}"
            for item in numeric[:5]
        ]
        lines.append("Numeric profile: " + " | ".join(bits))
    formulas = snapshot.get("formulas") or {}
    if formulas:
        lines.append(
            f"Formula audit: {int(formulas.get('found', 0)):,} found | {int(formulas.get('broken', 0)):,} broken | "
            f"{int(formulas.get('repaired', 0)):,} repaired | hardcoded {int(formulas.get('hardcoded', 0)):,} | "
            f"range expansions {int(formulas.get('range_expansions', 0)):,}"
        )
    if snapshot.get("active_sheet"):
        lines.append(f"Active sheet in the Diff Grid: {snapshot['active_sheet']}")
    sheets = snapshot.get("sheets") or []
    if sheets:
        lines.append("Sheets:")
    for sheet in sheets[:8]:
        stage = str(sheet.get("stage", "cleaned"))
        if stage == "loaded":
            lines.append(
                f"- {sheet.get('name')}: {int(sheet.get('rows_after', 0)):,} rows x {int(sheet.get('columns_after', 0)):,} cols "
                "(loaded, not cleaned yet)"
            )
        else:
            lines.append(
                f"- {sheet.get('name')}: {int(sheet.get('rows_after', 0)):,} rows x {int(sheet.get('columns_after', 0)):,} cols | "
                f"health {float(sheet.get('health_before', 0)):.1f}% -> {float(sheet.get('health_after', 0)):.1f}% | "
                f"{int(sheet.get('changed_cells', 0)):,} changes | {int(sheet.get('outliers', 0)):,} outliers"
            )
        headers = sheet.get("headers") or []
        if headers:
            lines.append("  Headers: " + ", ".join(str(h) for h in headers[:30]))
        structural = sheet.get("structural") or []
        if structural:
            lines.append("  Structure: " + " | ".join(str(x) for x in structural[:5]))
        samples = sheet.get("sample_rows") or []
        if samples:
            lines.append("  Sample rows (first 4):")
            for record in samples[:4]:
                lines.append("    " + json.dumps(record, ensure_ascii=False, default=str)[:700])
        raw_preview = sheet.get("preview_rows") or []
        if not samples and raw_preview:
            lines.append(" Raw preview rows (before Deep Clean):")
            for record in raw_preview[:3]:
                lines.append(" " + json.dumps(record, ensure_ascii=False, default=str)[:700])
        audits = sheet.get("audit_highlights") or []
        if audits:
            lines.append("  Recent fixes: " + " | ".join(str(x) for x in audits[:6]))
    text = "\n".join(lines)
    if len(text) > max_chars:
        text = text[: max_chars - 20].rstrip() + "\n...[context trimmed]"
    return text


__all__ = ["build_workbook_snapshot", "context_headline", "render_workbook_context", "MAX_CONTEXT_CHARS"]
