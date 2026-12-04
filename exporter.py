"""Gridsmith Studio - styled multi-tab XLSX exporter."""
from __future__ import annotations

import datetime as _dt
import math
import re
from pathlib import Path
from typing import Any, Optional

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.formula.translate import Translator
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo


NAVY = "0B1220"
NAVY_2 = "111C31"
ACCENT = "28D7C0"
ACCENT_DARK = "0E7C6B"
WHITE = "FFFFFF"
MUTED = "8FA0B8"
RED = "FF5C6C"
AMBER = "FFB020"
GREEN = "35D07F"
LIGHT_ROW = "F4F7FB"
BORDER = "D9E1EC"
# Workbooks above this size are exported without row striping. Striping a
# 100k-row sheet means formatting 1.8 million individual cells, which is what
# used to stall (and eventually kill) the export on very messy data.
MAX_STRIPED_ROWS = 6000
MAX_STRIPED_AUDIT_ROWS = 20000
MAX_AUDIT_ROWS = 15000
MAX_FORMULA_ROWS = 15000
_COMPACT_STYLED = False
OUTLIER_FONT = Font(color=NAVY, bold=True)
OUTLIER_FILLS = {RED: PatternFill("solid", fgColor=RED), AMBER: PatternFill("solid", fgColor=AMBER)}
DATA_ALIGNMENT = Alignment(vertical="center", wrap_text=True)


def _clean_sheet_name(name: str, used: set[str]) -> str:
    base = re.sub(r"[\\/*?:\[\]]", "_", str(name)).strip() or "Sheet"
    base = base[:31]
    candidate = base
    n = 2
    while candidate.casefold() in used:
        suffix = f"_{n}"
        candidate = base[:31 - len(suffix)] + suffix
        n += 1
    used.add(candidate.casefold())
    return candidate


EXPORT_DATE_FORMAT = "YYYY-MM-DD"
DATE_NUMBER_FORMATS = {
    "YYYY-MM-DD": "yyyy-mm-dd",
    "DD/MM/YYYY": "dd/mm/yyyy",
    "MM/DD/YYYY": "mm/dd/yyyy",
}


def _write_cell(ws, row: int, col: int, value: Any, style: Optional[str] = None):
    cell = ws.cell(row=row, column=col)
    if value is None:
        cell.value = None
    elif isinstance(value, float) and math.isnan(value):
        cell.value = None
    elif isinstance(value, (_dt.datetime, _dt.date)):
        cell.value = value
        cell.number_format = DATE_NUMBER_FORMATS.get(str(EXPORT_DATE_FORMAT or "YYYY-MM-DD"), "yyyy-mm-dd")
    elif isinstance(value, (list, dict, tuple, set)):
        cell.value = str(value)[:32000]
    else:
        cell.value = value
    cell.alignment = DATA_ALIGNMENT
    if style == "header":
        cell.font = Font(bold=True, color=WHITE, size=10)
        cell.fill = PatternFill("solid", fgColor=NAVY)
        cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    elif style == "section":
        cell.font = Font(bold=True, color=WHITE, size=12)
        cell.fill = PatternFill("solid", fgColor=NAVY_2)
    return cell


def _style_data_sheet(ws, n_rows: int, n_cols: int, widths: list[int]) -> None:
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A2"
    if n_rows > 0 and n_cols > 0:
        ws.auto_filter.ref = f"A1:{get_column_letter(n_cols)}{max(1, n_rows)}"
    for idx, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = max(10, min(42, width))
    ws.row_dimensions[1].height = 30
    if _COMPACT_STYLED or n_rows > MAX_STRIPED_ROWS:
        return
    for r in range(2, max(2, n_rows + 1)):
        if r % 2 == 0:
            for c in range(1, n_cols + 1):
                ws.cell(r, c).fill = PatternFill("solid", fgColor=LIGHT_ROW)
        ws.row_dimensions[r].height = 18


def _translate_formula(formula: str, source_row: Any, export_row: int, col_letter: str) -> str:
    if not isinstance(formula, str) or not formula.startswith("="):
        return formula
    if not isinstance(source_row, int):
        return formula
    if isinstance(source_row, bool):
        return formula
    try:
        return Translator(formula, origin=f"{col_letter}{source_row}").translate_formula(f"{col_letter}{export_row}")
    except Exception:
        return formula


def _write_data_sheet(wb: Workbook, outcome, sheet_name: str):
    ws = wb.create_sheet(sheet_name)
    df = outcome.after_df
    headers = [str(c) for c in df.columns]
    for c, header in enumerate(headers, start=1):
        _write_cell(ws, 1, c, header, "header")
    outlier_map: dict[tuple[int, int], str] = {}
    for o in outcome.outliers:
        severity = RED if o.method in ("Impossible Negative",) else AMBER
        outlier_map[(o.row, o.column)] = severity
    rows = df.to_numpy()
    for r_offset, source_index in enumerate(df.index, start=2):
        row = rows[r_offset - 2]
        for c_offset, value in enumerate(row, start=1):
            letter = get_column_letter(c_offset)
            if isinstance(value, str) and value.startswith("="):
                value = _translate_formula(value, source_index, r_offset, letter)
            cell = _write_cell(ws, r_offset, c_offset, value)
            profile = outcome.profiles.get(str(headers[c_offset - 1]))
            if profile is not None and profile.percent:
                cell.number_format = "0.00%"
            elif isinstance(value, float):
                cell.number_format = "#,##0.00"
            elif isinstance(value, int):
                cell.number_format = "#,##0"
            key = (int(source_index) if isinstance(source_index, int) else -1, c_offset)
            if key in outlier_map:
                cell.fill = OUTLIER_FILLS[outlier_map[key]]
                cell.font = OUTLIER_FONT
    widths = []
    for col in df.columns:
        values = [str(v) for v in df[col].head(200) if v is not None]
        widths.append(max([len(str(col))] + [len(v) for v in values]) + 2)
    _style_data_sheet(ws, len(df) + 1, len(headers), widths)
    if len(df) <= MAX_STRIPED_ROWS:
        try:
            table_ref = f"A1:{get_column_letter(len(headers))}{len(df) + 1}"
            table = Table(displayName=f"Clean_{re.sub(r'[^A-Za-z0-9]', '', sheet_name)[:20]}_{abs(hash(sheet_name)) % 9999}")
            table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=False, showColumnStripes=False)
            table.ref = table_ref
            ws.add_table(table)
        except Exception:
            pass
    return ws


def _add_audit_sheet(wb: Workbook, report, used: set[str]) -> None:
    ws = wb.create_sheet(_clean_sheet_name("Cleanup_Audit", used))
    headers = ["Sheet", "Row", "Column", "Cell", "Before", "After", "Action", "Category", "Severity", "Note"]
    for c, header in enumerate(headers, start=1):
        _write_cell(ws, 1, c, header, "header")
    entries = [audit for outcome in report.outcomes for audit in outcome.audits]
    omitted = 0
    if len(entries) > MAX_AUDIT_ROWS:
        errors = [a for a in entries if a.severity == "error"]
        warnings = [a for a in entries if a.severity == "warning"]
        infos = [a for a in entries if a.severity not in ("error", "warning")]
        keep = errors + warnings
        keep = keep[:MAX_AUDIT_ROWS]
        remaining = MAX_AUDIT_ROWS - len(keep)
        if remaining > 0:
            keep.extend(infos[:remaining])
        omitted = len(entries) - len(keep)
        entries = keep
    row_num = 2
    for audit in entries:
        values = [audit.sheet, audit.row, audit.column, audit.cell, audit.before, audit.after, audit.action, audit.category, audit.severity, audit.note]
        for c, value in enumerate(values, start=1):
            _write_cell(ws, row_num, c, value)
        if audit.severity == "warning":
            ws.cell(row_num, 9).fill = PatternFill("solid", fgColor=AMBER)
        elif audit.severity == "error":
            ws.cell(row_num, 9).fill = PatternFill("solid", fgColor=RED)
        row_num += 1
    widths = [18, 8, 8, 10, 30, 30, 26, 16, 10, 38]
    _COMPACT_STYLED = row_num - 1 > MAX_STRIPED_AUDIT_ROWS
    try:
        _style_data_sheet(ws, row_num - 1, len(headers), widths)
    finally:
        _COMPACT_STYLED = False
    if omitted:
        ws.merge_cells(start_row=row_num + 1, start_column=1, end_row=row_num + 1, end_column=len(headers))
        note = ws.cell(row_num + 1, 1, f"{omitted:,} lower-priority informational audit rows were omitted to keep this workbook responsive. All errors and warnings are listed above.")
        note.font = Font(size=10, italic=True, color=MUTED)


def _add_formula_sheet(wb: Workbook, formula_report, used: set[str]) -> None:
    ws = wb.create_sheet(_clean_sheet_name("Formula_Audit", used))
    headers = ["Sheet", "Cell", "Status", "Issues", "Original Formula", "Repaired Formula", "Applied", "Severity", "Note"]
    for c, header in enumerate(headers, start=1):
        _write_cell(ws, 1, c, header, "header")
    if formula_report is None:
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(headers))
        note = ws.cell(2, 1, "No formula audit data was available for this export.")
        note.font = Font(size=10, italic=True, color=MUTED)
        _style_data_sheet(ws, 1, len(headers), [18, 10, 14, 38, 50, 50, 9, 10, 34])
        return
    records = list(formula_report.records)
    omitted = 0
    if len(records) > MAX_FORMULA_ROWS:
        problem = [r for r in records if getattr(r, "issues", None) or getattr(r, "applied", False)]
        rest = [r for r in records if not (getattr(r, "issues", None) or getattr(r, "applied", False))]
        keep = problem[:MAX_FORMULA_ROWS]
        keep.extend(rest[:max(0, MAX_FORMULA_ROWS - len(keep))])
        omitted = len(records) - len(keep)
        records = keep
    row_num = 2
    for record in records:
        values = [record.sheet, record.cell, record.status, record.issue_text(), record.formula, record.repaired_formula, "Yes" if record.applied else "No", record.severity, record.note]
        for c, value in enumerate(values, start=1):
            _write_cell(ws, row_num, c, value)
        if record.severity in ("high", "error"):
            ws.cell(row_num, 8).fill = PatternFill("solid", fgColor=RED)
        elif record.severity == "warning":
            ws.cell(row_num, 8).fill = PatternFill("solid", fgColor=AMBER)
        row_num += 1
    for hard in formula_report.hardcoded:
        values = [hard.sheet, hard.cell, hard.status, "Hardcoded value in a formula column", hard.value, hard.suggested_formula, "Yes" if hard.applied else "No", "warning", hard.source_cell]
        for c, value in enumerate(values, start=1):
            _write_cell(ws, row_num, c, value)
        row_num += 1
    _style_data_sheet(ws, row_num - 1, len(headers), [18, 10, 14, 38, 50, 50, 9, 10, 34])
    if omitted:
        ws.merge_cells(start_row=row_num + 1, start_column=1, end_row=row_num + 1, end_column=len(headers))
        note = ws.cell(row_num + 1, 1, f"{omitted:,} clean formula rows were omitted. Every formula with a problem or repair is listed above.")
        note.font = Font(size=10, italic=True, color=MUTED)


def _add_summary_sheet(wb: Workbook, analysis, report, used: set[str], formula_report=None) -> None:
    ws = wb.create_sheet(_clean_sheet_name("Executive_Summary", used), 0)
    ws.sheet_view.showGridLines = False
    ws.merge_cells("A1:F2")
    title = ws["A1"]
    title.value = "GRIDSMITH STUDIO"
    title.font = Font(size=24, bold=True, color=WHITE)
    title.fill = PatternFill("solid", fgColor=NAVY)
    title.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.merge_cells("A3:F3")
    ws["A3"].value = "Offline Data Quality Report  |  Zero telemetry  |  Zero API calls"
    ws["A3"].font = Font(size=11, color=ACCENT, italic=True)
    ws["A3"].fill = PatternFill("solid", fgColor=NAVY)
    ws["A3"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 34
    ws.row_dimensions[2].height = 20
    ws.row_dimensions[3].height = 24

    kpis = [
        ("HEALTH BEFORE", f"{analysis.health_before:.1f}%", RED),
        ("HEALTH AFTER", f"{analysis.health_after:.1f}%", GREEN),
        ("CLEAN ROWS", f"{analysis.rows:,}", ACCENT),
        ("CELLS FIXED", f"{analysis.changed_cells:,}", ACCENT),
        ("OUTLIERS", f"{analysis.outliers:,}", AMBER),
        ("FORMULAS REPAIRED", f"{analysis.formula_repaired:,}", ACCENT),
    ]
    for idx, (label, value, color) in enumerate(kpis):
        row = 5 + (idx // 3) * 3
        col = 1 + (idx % 3) * 2
        ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col + 1)
        cell = ws.cell(row, col, label)
        cell.font = Font(size=9, bold=True, color=MUTED)
        cell.fill = PatternFill("solid", fgColor=NAVY_2)
        cell.alignment = Alignment(horizontal="center")
        ws.merge_cells(start_row=row + 1, start_column=col, end_row=row + 1, end_column=col + 1)
        cell = ws.cell(row + 1, col, value)
        cell.font = Font(size=20, bold=True, color=color)
        cell.fill = PatternFill("solid", fgColor=NAVY_2)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[row + 1].height = 34
    row = 12
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
    cell = ws.cell(row, 1, analysis.grade().upper())
    cell.font = Font(size=13, bold=True, color=GREEN if analysis.health_after >= 92 else AMBER)
    cell.fill = PatternFill("solid", fgColor=NAVY)
    cell.alignment = Alignment(horizontal="center", vertical="center")
    row += 2
    ws.cell(row, 1, "WHAT WAS FOUND").font = Font(size=12, bold=True, color=NAVY)
    row += 1
    formula_issues = [r for r in (getattr(formula_report, "records", None) or []) if r.issues][:15]
    for rec in formula_issues:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
        shown = rec.issue_text()  # modern formula resolve functions may return values
        cell = ws.cell(row, 1, f"- {rec.sheet}!{rec.cell}: {shown}")
        cell.font = Font(size=10, color=RED if rec.severity in ("high", "error") else AMBER)
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[row].height = 20
        row += 1
    for issue in analysis.top_issues:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
        cell = ws.cell(row, 1, f"- {issue}")
        cell.font = Font(size=10, color=NAVY)
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[row].height = 20
        row += 1
    row += 1
    ws.cell(row, 1, "SHEET BREAKDOWN").font = Font(size=12, bold=True, color=NAVY)
    row += 1
    headers = ["Sheet", "Health Before", "Health After", "Rows", "Missing", "Outliers"]
    for c, header in enumerate(headers, start=1):
        _write_cell(ws, row, c, header, "header")
    row += 1
    for sheet in analysis.sheets:
        values = [sheet.name, f"{sheet.health_before:.1f}%", f"{sheet.health_after:.1f}%", sheet.rows_after, sheet.missing_values, sheet.outlier_count]
        for c, value in enumerate(values, start=1):
            _write_cell(ws, row, c, value)
        row += 1
    row += 1
    ws.cell(row, 1, "ENGINE SUMMARY").font = Font(size=12, bold=True, color=NAVY)
    row += 1
    deduped = sum(1 for o in report.outcomes for a in o.audits if getattr(a, "category", "") == "Duplicate" and getattr(a, "after", "") in ("Removed", "Merged"))
    lines = [
        f"Structural cleanup: {sum(len(o.structural) for o in report.outcomes)} operations logged.",
        f"Formula audit: {analysis.formulas} formulas, {analysis.formula_repaired} repaired, {analysis.range_expansions} ranges expanded.",
        f"Outliers flagged (never deleted): {analysis.outliers}. Duplicate rows removed/merged: {deduped}.",
        "All processing was performed locally. No workbook content left this computer.",
    ]
    for line in lines:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
        cell = ws.cell(row, 1, line)
        cell.font = Font(size=10, color=NAVY_2)
        cell.alignment = Alignment(wrap_text=True)
        row += 1
    row += 2
    chart = BarChart()
    chart.title = "Health Score by Sheet"
    chart.y_axis.title = "Score"
    chart.height = 7.5
    chart.width = 15
    if analysis.sheets:
        start = row - len(analysis.sheets) - 2
        data = Reference(ws, min_col=2, max_col=3, min_row=start, max_row=start + len(analysis.sheets))
        cats = Reference(ws, min_col=1, min_row=start + 1, max_row=start + len(analysis.sheets))
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(cats)
        ws.add_chart(chart, f"A{row}")
    widths = [24, 16, 16, 10, 12, 14]
    for idx, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = width


def _add_records_sheet(wb: Workbook, title: str, headers: list[str], rows: list[list[Any]], used: set[str], widths: Optional[list[int]] = None, limit: int = 15000) -> None:
    ws = wb.create_sheet(_clean_sheet_name(title, used))
    for c, header in enumerate(headers, start=1):
        _write_cell(ws, 1, c, header, "header")
    for r_offset, values in enumerate(rows[:limit], start=2):
        for c, value in enumerate(values, start=1):
            _write_cell(ws, r_offset, c, value)
    if len(rows) > limit:
        ws.cell(len(rows[:limit]) + 3, 1, f"{len(rows) - limit:,} additional rows omitted from this audit tab.").font = Font(size=10, italic=True, color=MUTED)
    _style_data_sheet(ws, min(len(rows), limit) + 1, len(headers), widths or [24] * len(headers))


def _add_advanced_sheets(wb: Workbook, advanced, used: set[str], rule_payload: Optional[dict[str, Any]] = None) -> None:
    if advanced is None:
        return
    zone_rows = []
    for zone in getattr(advanced, "zones", []) or []:
        zone_rows.append([zone.sheet, zone.index, zone.range, zone.header_row, zone.orientation, zone.rows, zone.cols, zone.note])
    if zone_rows:
        _add_records_sheet(wb, "Table_Zones", ["Sheet", "Zone", "Range", "Header Row", "Orientation", "Rows", "Columns", "Note"], zone_rows, used, [24, 8, 20, 10, 14, 8, 9, 48])
    normalized = list(getattr(advanced, "normalized_rows", []) or [])
    if normalized:
        headers: list[str] = []
        for record in normalized:
            for key in record:
                if key not in headers:
                    headers.append(str(key))
        rows = [[record.get(header) for header in headers] for record in normalized]
        _add_records_sheet(wb, "Normalized_View", headers, rows, used, [22] * len(headers), limit=5000)
    locale_rows = []
    for column in getattr(getattr(advanced, "locale", None), "columns", []) or []:
        locale_rows.append([
            column.sheet, column.column, column.total, column.iso, column.dmy, column.mdy,
            column.ambiguous, column.decision, f"{column.confidence:.2f}",
            "; ".join(column.warnings[:6]), "; ".join(column.ambiguous_values[:20]), "; ".join(column.suggestions[:20]),
        ])
    if locale_rows:
        _add_records_sheet(wb, "Locale_Evidence", ["Sheet", "Column", "Values", "ISO", "DMY", "MDY", "Ambiguous", "Decision", "Confidence", "Warnings", "Ambiguous Values", "Suggestions"], locale_rows, used, [22, 22, 8, 7, 7, 7, 10, 12, 10, 60, 50, 50])
    entity_rows = []
    for group in getattr(getattr(advanced, "entities", None), "groups", []) or []:
        entity_rows.append([
            group.group_id, group.key, group.signal, "; ".join(group.rows[:200]),
            "; ".join(group.cells[:200]), group.status, "; ".join(group.conflicts[:20]),
            f"{group.confidence:.2f}", group.note,
        ])
    if entity_rows:
        _add_records_sheet(wb, "Entity_Matches", ["Group", "Key", "Signal", "Rows", "Cells", "Status", "Conflicts", "Confidence", "Note"], entity_rows, used, [8, 36, 16, 50, 60, 16, 60, 10, 48])
    forensic_rows = []
    for finding in getattr(advanced, "forensics", []) or []:
        forensic_rows.append([finding.sheet, finding.cell, finding.kind, finding.severity, finding.detail, finding.value, finding.suggestion])
    for threat in getattr(advanced, "hidden_threats", []) or []:
        forensic_rows.append([threat.sheet, threat.cell, threat.threat, threat.severity, threat.detail, threat.formula, "Inspect the hidden/very-hidden sheet without unhiding it."])
    if forensic_rows:
        _add_records_sheet(wb, "Forensics", ["Sheet", "Cell", "Kind", "Severity", "Detail", "Value", "Action"], forensic_rows, used, [22, 10, 22, 10, 70, 40, 50])
    symbolic_rows = []
    for finding in getattr(advanced, "formula_findings", []) or []:
        symbolic_rows.append([finding.context, finding.kind, finding.severity, finding.detail, finding.formula[:500]])
    for group in getattr(advanced, "formula_cycles", []) or []:
        symbolic_rows.append([group[0], "cycle_group", "critical", " -> ".join(group[:20]), ""])
    for cell, count in sorted((getattr(advanced, "blast_radius", {}) or {}).items()):
        symbolic_rows.append([cell, "blast_radius", "warning", f"{count} downstream cell(s) would be affected.", ""])
    if symbolic_rows:
        _add_records_sheet(wb, "Formula_Symbolic", ["Where", "Finding", "Severity", "Detail", "Formula"], symbolic_rows, used, [22, 20, 10, 90, 70])
    if rule_payload is not None:
        rule_rows = []
        for rule in rule_payload.get("rules", [])[:1000]:
            rule_rows.append([rule.get("rule", ""), rule.get("action", ""), rule.get("scope", ""), rule.get("before", ""), rule.get("after", ""), rule.get("severity", ""), rule.get("note", "")])
        if rule_rows:
            _add_records_sheet(wb, "Rules", ["Rule", "Action", "Scope", "Before", "After", "Severity", "Note"], rule_rows, used, [26, 18, 22, 40, 40, 10, 54])
        diff_rows = []
        for change in rule_payload.get("cell_changes", [])[:10000]:
            diff_rows.append([change.get("sheet", ""), change.get("field", ""), change.get("cell", ""), change.get("before", ""), change.get("after", "")])
        if diff_rows:
            _add_records_sheet(wb, "Change_Diff", ["Sheet", "Field", "Cell", "Before", "After"], diff_rows, used, [24, 24, 12, 40, 40])



class WorkbookExporter:
    def export(self, path: str | Path, report, analysis, formula_report=None, progress=None, client_ready: bool = False, advanced=None, rule_pack_path: str | Path | None = None, rule_pack_format: str = "json") -> Path:
        def _progress(pct, message):
            if progress is not None:
                progress(pct, message)
        _progress(3, "Preparing clean workbook...")
        target = Path(path)
        target.parent.mkdir(parents=True, exist_ok=True)
        wb = Workbook()
        wb.remove(wb.active)
        used: set[str] = set()
        data_outcomes = [outcome for outcome in report.outcomes if outcome.rows_after > 0]
        if not data_outcomes:
            raise ValueError("No cleaned data rows to export.")
        for index, outcome in enumerate(data_outcomes):
            name = "Cleaned_Data" if index == 0 else outcome.name
            ws = _write_data_sheet(wb, outcome, _clean_sheet_name(name, used))
            state = getattr(outcome, "sheet_state", "visible") or "visible"
            if state in ("visible", "hidden", "veryHidden"):
                ws.sheet_state = state
            _progress(8 + int(56 * (index + 1) / max(1, len(data_outcomes))), f"Writing {outcome.name}...")
        rule_payload = None
        if not client_ready and advanced is not None:
            from advanced_engine import rule_pack_payload
            rule_payload = rule_pack_payload(report, analysis, formula_report, advanced, client_ready=False)
        if not client_ready:
            _add_summary_sheet(wb, analysis, report, used, formula_report)
            _add_formula_sheet(wb, formula_report, used)
            _add_audit_sheet(wb, report, used)
            _add_advanced_sheets(wb, advanced, used, rule_payload)
            for outcome in report.outcomes:
                for pivot_name, pivot in outcome.pivot_tables.items():
                    if pivot is None or pivot.empty:
                        continue
                    ws = wb.create_sheet(_clean_sheet_name(pivot_name, used))
                    for c, header in enumerate([str(x) for x in pivot.columns], start=1):
                        _write_cell(ws, 1, c, header, "header")
                    for r_offset, row in enumerate(pivot.itertuples(index=False), start=2):
                        for c, value in enumerate(row, start=1):
                            _write_cell(ws, r_offset, c, value)
                    _style_data_sheet(ws, len(pivot) + 1, len(pivot.columns), [24] * len(pivot.columns))
            wb.properties.title = "Gridsmith Studio Cleaned Workbook"
            wb.properties.creator = "Gridsmith Studio"
            wb.properties.description = "Offline cleanup report. No telemetry. No macros."
        else:
            wb.properties.title = "Cleaned Data"
            wb.properties.creator = ""
            wb.properties.description = ""
        if wb.worksheets and all(ws.sheet_state != "visible" for ws in wb.worksheets):
            wb.worksheets[0].sheet_state = "visible"
        try:
            wb.calculation.fullCalcOnLoad = True
        except Exception:
            pass
        _progress(94, "Finalising workbook export...")
        wb.save(target)
        if not client_ready and advanced is not None and rule_payload is not None:
            from advanced_engine import write_rule_pack
            rules_target = Path(rule_pack_path) if rule_pack_path is not None else target.with_name(target.stem + ".rules.json")
            write_rule_pack(rule_payload, rules_target, fmt=rule_pack_format)
            _progress(98, f"Rule pack written: {rules_target.name}")
        _progress(100, "Export complete")
        return target


__all__ = ["WorkbookExporter"]
