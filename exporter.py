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
    cell.alignment = Alignment(vertical="center", wrap_text=True)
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


def _write_data_sheet(wb: Workbook, outcome, sheet_name: str) -> None:
    ws = wb.create_sheet(sheet_name)
    df = outcome.after_df
    headers = [str(c) for c in df.columns]
    for c, header in enumerate(headers, start=1):
        _write_cell(ws, 1, c, header, "header")
    outlier_map: dict[tuple[int, int], str] = {}
    for o in outcome.outliers:
        severity = RED if o.method in ("Impossible Negative",) else AMBER
        outlier_map[(o.row, o.column)] = severity
    source_to_export: dict[Any, int] = {}
    for r_offset, source_index in enumerate(df.index, start=2):
        source_to_export[source_index] = r_offset
    for r_offset, (source_index, row) in enumerate(df.iterrows(), start=2):
        for c_offset, (col_name, value) in enumerate(row.items(), start=1):
            letter = get_column_letter(c_offset)
            if isinstance(value, str) and value.startswith("="):
                value = _translate_formula(value, source_index, r_offset, letter)
            cell = _write_cell(ws, r_offset, c_offset, value)
            profile = outcome.profiles.get(str(col_name))
            if profile is not None and profile.percent:
                cell.number_format = "0.00%"
            elif isinstance(value, float):
                cell.number_format = "#,##0.00"
            elif isinstance(value, int):
                cell.number_format = "#,##0"
            if (int(source_index) if isinstance(source_index, int) else -1, c_offset) in outlier_map:
                cell.fill = PatternFill("solid", fgColor=outlier_map[(int(source_index) if isinstance(source_index, int) else -1, c_offset)])
                cell.font = Font(color=NAVY, bold=True)
    widths = []
    for col in df.columns:
        values = [str(v) for v in df[col].head(200) if v is not None]
        widths.append(max([len(str(col))] + [len(v) for v in values]) + 2)
    _style_data_sheet(ws, len(df) + 1, len(headers), widths)
    try:
        table_ref = f"A1:{get_column_letter(len(headers))}{len(df) + 1}"
        table = Table(displayName=f"Clean_{re.sub(r'[^A-Za-z0-9]', '', sheet_name)[:20]}_{abs(hash(sheet_name)) % 9999}")
        table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=False, showColumnStripes=False)
        table.ref = table_ref
        ws.add_table(table)
    except Exception:
        pass


def _add_audit_sheet(wb: Workbook, report, used: set[str]) -> None:
    ws = wb.create_sheet(_clean_sheet_name("Cleanup_Audit", used))
    headers = ["Sheet", "Row", "Column", "Cell", "Before", "After", "Action", "Category", "Severity", "Note"]
    for c, header in enumerate(headers, start=1):
        _write_cell(ws, 1, c, header, "header")
    row_num = 2
    for outcome in report.outcomes:
        for audit in outcome.audits:
            values = [audit.sheet, audit.row, audit.column, audit.cell, audit.before, audit.after, audit.action, audit.category, audit.severity, audit.note]
            for c, value in enumerate(values, start=1):
                _write_cell(ws, row_num, c, value)
            if audit.severity == "warning":
                ws.cell(row_num, 9).fill = PatternFill("solid", fgColor=AMBER)
            elif audit.severity == "error":
                ws.cell(row_num, 9).fill = PatternFill("solid", fgColor=RED)
            row_num += 1
    widths = [18, 8, 8, 10, 30, 30, 26, 16, 10, 38]
    _style_data_sheet(ws, row_num - 1, len(headers), widths)


def _add_formula_sheet(wb: Workbook, formula_report, used: set[str]) -> None:
    if formula_report is None:
        return
    ws = wb.create_sheet(_clean_sheet_name("Formula_Audit", used))
    headers = ["Sheet", "Cell", "Status", "Issues", "Original Formula", "Repaired Formula", "Applied", "Severity", "Note"]
    for c, header in enumerate(headers, start=1):
        _write_cell(ws, 1, c, header, "header")
    row_num = 2
    for record in formula_report.records:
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


class WorkbookExporter:
    def export(self, path: str | Path, report, analysis, formula_report=None) -> Path:
        target = Path(path)
        target.parent.mkdir(parents=True, exist_ok=True)
        wb = Workbook()
        wb.remove(wb.active)
        used: set[str] = set()
        for index, outcome in enumerate(report.outcomes):
            name = "Cleaned_Data" if index == 0 else outcome.name
            _write_data_sheet(wb, outcome, _clean_sheet_name(name, used))
        _add_summary_sheet(wb, analysis, report, used, formula_report)
        _add_formula_sheet(wb, formula_report, used)
        _add_audit_sheet(wb, report, used)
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
        try:
            wb.calculation.fullCalcOnLoad = True
        except Exception:
            pass
        wb.save(target)
        return target


__all__ = ["WorkbookExporter"]
