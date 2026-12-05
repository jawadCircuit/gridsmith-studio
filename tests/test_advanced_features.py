"""Regression tests for the advanced Gridsmith feature groups."""
from __future__ import annotations

import datetime as dt
import json
import sys
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace

import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from openpyxl import Workbook, load_workbook

from advanced_engine import (
    ProposalGuard, Zone, _date_patterns, _normalized_key, analyze_locale_columns,
    build_entities, build_forensics, build_zones, deterministic_diff, normalize_zone,
    replay_rule_pack, rule_pack_payload, run_advanced, verify_rule_pack, write_rule_pack,
)
from analyzer import DataAnalyzer
from deep_cleaner import CleanOptions, DeepCleaner, _looks_like_date_text, parse_numeric, robust_parse_date
from exporter import WorkbookExporter
from formula_ast import analyze_formula, cycle_blast_radius, parse_formula, rewrite_same_row_columns
from formula_doctor import FormulaDoctor, FormulaOptions


def _load_pair(path: Path):
    return load_workbook(path, data_only=False), load_workbook(path, data_only=True)


def _clean_pair(path: Path):
    wb, values = _load_pair(path)
    fr = FormulaDoctor(wb, values).analyze_all(FormulaOptions())
    report = DeepCleaner(wb, values, CleanOptions()).run()
    return wb, values, fr, report


class FormulaAstTests(unittest.TestCase):
    def test_symbolic_contradiction_dead_branch_precision_and_cross_row(self):
        contradiction = analyze_formula("=N7=O7", 7, "Data", {("Data", 14): {"currency": "USD"}, ("Data", 15): {"currency": "EUR"}})
        self.assertIn("unit_contradiction", [finding.kind for finding in contradiction])
        self.assertIn("dead_branch", [finding.kind for finding in analyze_formula("=IF(1=1,1,2)", 2, "Data")])
        precision = analyze_formula("=1e15+1", 2, "Data")
        self.assertIn("precision_loss", [finding.kind for finding in precision])
        cross = analyze_formula("=O8+1", 7, "Data")
        self.assertIn("cross_row_jump", [finding.kind for finding in cross])
        self.assertIn("Function", type(parse_formula("=VLOOKUP(A4,CUSTOMER_MASTER!A:D,4,FALSE)")).__name__)

    def test_shift_rewrite_and_cycle_blast(self):
        text, changed = rewrite_same_row_columns("=L69*M69+N69", 69, 1, "S")
        self.assertEqual(text, "=K69*L69+M69")
        self.assertEqual(changed, 3)
        records = [
            SimpleNamespace(sheet="S", cell="A1", dependencies=["B1"]),
            SimpleNamespace(sheet="S", cell="B1", dependencies=["A1"]),
            SimpleNamespace(sheet="S", cell="C1", dependencies=["C1"]),
            SimpleNamespace(sheet="S", cell="D1", dependencies=["E1"]),
            SimpleNamespace(sheet="S", cell="E1", dependencies=["F1"]),
            SimpleNamespace(sheet="S", cell="F1", dependencies=["D1"]),
            SimpleNamespace(sheet="S", cell="G1", dependencies=["A1"]),
            SimpleNamespace(sheet="S", cell="H1", dependencies=["G1"]),
        ]
        groups, blast = cycle_blast_radius(records)
        self.assertTrue(any({"S!A1", "S!B1"} <= set(group) for group in groups))
        self.assertTrue(any(group == ["S!C1"] for group in groups))
        self.assertTrue(any({"S!D1", "S!E1", "S!F1"} <= set(group) for group in groups))
        self.assertGreaterEqual(blast.get("S!A1", 0), 2)


class AdvancedReportTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory(prefix="gridsmith_test_")
        self.addCleanup(self.tmp.cleanup)

    def _workbook(self) -> Path:
        path = Path(self.tmp.name) / "advanced.xlsx"
        wb = Workbook()
        ws = wb.active
        ws.title = "Sales"
        ws.append(["Invoice ID", "Customer Name", "Company", "Email", "Phone", "Tax ID", "Invoice Date", "Due Date", "Amount", "Total"])
        ws.append(["INV-001", "JOHN O'BRIEN", "GLOBEX", "john@example.com", "+1 (212) 555-0101", "0012345", "03/06/2024", "2024-02-08", 100, "=I2*2"])
        ws.append(["INV-002", "john o brien", "GLOBEX", "JOHN@example.com", "2125550101", "0012345", "05/12/2023", "2023-05-03", 200, "=I3*2"])
        ws.append(["INV-003", "MARY JONES", "ACME", "mary@example.com", "02079460958", "00099", "13/06/2024", "2024-06-13", 300, "=I4*2"])
        people = wb.create_sheet("People")
        people.append(["Name", "Email", "Phone", "Hire Date", "Tax ID"])
        people.append(["JOHN O'BRIEN", "john@example.com", "+1 212 555 0101", "2020-01-15", "0012345"])
        people.append(["জনাব করিম", "karim@example.com", "01712345678", "2021-02-20", "777"])
        people.append(["محمد علي", "ali@example.com", "+880 1812345678", "2022-03-25", "888"])
        people.append(["王小明", "wang@example.com", "+86 13800138000", "2023-04-30", "999"])
        people.append(["JOHN O'BRIEN", "john@example.com", "+1 212 555 0101", "2020-01-15", "999"])
        hidden = wb.create_sheet("Internal")
        hidden["A1"] = "=cmd|' /C calc'!A0"
        hidden["A2"] = 7
        hidden.sheet_state = "hidden"
        deep = wb.create_sheet("Deep")
        deep["A1"] = "=1+1"
        deep["B2"] = "000123"
        deep.sheet_state = "veryHidden"
        wb.save(path)
        return path

    def test_zones_entities_locale_forensics_and_deterministic_rules(self):
        path = self._workbook()
        wb, values, fr, report = _clean_pair(path)
        advanced = run_advanced(wb, report, fr, None, unpivot=True)
        summary = advanced.summary()
        self.assertGreaterEqual(summary["zones"], 2)
        self.assertEqual(summary["hidden_threats"], 1)
        self.assertEqual([ws.sheet_state for ws in wb.worksheets], ["visible", "visible", "hidden", "veryHidden"])
        self.assertTrue(advanced.locale.columns)
        invoice = next(column for column in advanced.locale.columns if column.column == "Invoice Date")
        self.assertEqual(invoice.decision, "DMY")
        self.assertGreaterEqual(invoice.ambiguous, 1)
        self.assertTrue(advanced.entities.groups)
        self.assertGreaterEqual(advanced.entities.conflicts, 1)
        self.assertTrue(advanced.normalized_rows)
        payload_a = rule_pack_payload(report, None, fr, advanced)
        payload_b = rule_pack_payload(report, None, fr, advanced)
        self.assertEqual(payload_a["sha256"], payload_b["sha256"])
        self.assertTrue(verify_rule_pack(payload_a))
        payload_a["client_ready"] = True
        self.assertFalse(verify_rule_pack(payload_a))

    def test_export_tabs_rules_and_replay(self):
        path = self._workbook()
        wb, values, fr, report = _clean_pair(path)
        advanced = run_advanced(wb, report, fr, None, unpivot=True)
        analysis = DataAnalyzer().analyze(report, fr)
        full = Path(self.tmp.name) / "full.xlsx"
        WorkbookExporter().export(full, report, analysis, fr, advanced=advanced)
        rules = full.with_name(full.stem + ".rules.json")
        self.assertTrue(rules.exists())
        exported = load_workbook(full, read_only=True)
        for name in ("Table_Zones", "Normalized_View", "Locale_Evidence", "Entity_Matches", "Forensics", "Formula_Symbolic", "Rules", "Change_Diff"):
            self.assertIn(name, exported.sheetnames)
        self.assertEqual(exported["Internal"].sheet_state, "hidden")
        self.assertEqual(exported["Deep"].sheet_state, "veryHidden")
        exported.close()
        client = Path(self.tmp.name) / "client.xlsx"
        WorkbookExporter().export(client, report, analysis, fr, client_ready=True, advanced=advanced)
        self.assertFalse(client.with_name(client.stem + ".rules.json").exists())
        client_sheets = load_workbook(client, read_only=True).sheetnames
        self.assertNotIn("Forensics", client_sheets)
        replay = Path(self.tmp.name) / "replay.xlsx"
        target, payload = replay_rule_pack(path, rules, replay)
        self.assertTrue(target.exists())
        self.assertTrue(verify_rule_pack(payload))

    def test_proposal_guard_and_date_safety(self):
        guard = ProposalGuard(None, max_changes=3)
        accepted, rejected = guard.validate([
            {"type": "set_value", "column": "Amount", "value": 12},
            {"type": "replace_formula", "column": "Total", "formula": "=cmd|' /C calc'!A0"},
            {"type": "replace_formula", "column": "Total", "formula": "=A1+1"},
        ])
        self.assertEqual(len(accepted), 2)
        self.assertTrue(rejected)
        self.assertFalse(_looks_like_date_text("0012345"))
        self.assertEqual(_date_patterns("1900-02-29")[0], "leap_bug")
        self.assertEqual(robust_parse_date("03/06/24", True)[0], dt.date(2024, 6, 3))
        self.assertIsNone(robust_parse_date("1900-02-29", True)[0])
        self.assertIsNone(robust_parse_date(60, True)[0])
        number, unit, percent = parse_numeric("1.5 kg")
        self.assertEqual((number, unit, percent), (1.5, "kg", False))

    def test_mixed_units_merge_without_false_conflict(self):
        path = Path(self.tmp.name) / "units.xlsx"
        wb = Workbook()
        ws = wb.active
        ws.title = "Data"
        ws.append(["Email", "Amount", "Weight"])
        ws.append(["a@example.com", 10, "1.5 kg"])
        ws.append(["A@EXAMPLE.COM", 10, "1500 g"])
        wb.save(path)
        wb, values, fr, report = _clean_pair(path)
        advanced = run_advanced(wb, report, fr, None)
        self.assertEqual(len(advanced.entities.groups), 1)
        group = advanced.entities.groups[0]
        self.assertEqual(group.status, "Merge candidate")
        self.assertEqual(group.conflicts, [])

    def test_stacked_and_side_by_side_zones(self):
        path = Path(self.tmp.name) / "zones.xlsx"
        wb = Workbook()
        ws = wb.active
        ws.title = "Mixed"
        ws.append(["Name", "Amount", None, "City", "Population"])
        ws.append(["A", 10, None, "X", 1000])
        ws.append(["B", 20, None, "Y", 2000])
        ws.append([None, None, None, None, None])
        ws.append(["Name", "Amount", None, "City", "Population"])
        ws.append(["C", 30, None, "Z", 3000])
        ws.append(["D", 40, None, "W", 4000])
        ws.append([None, None, None, None, None])
        ws.append(["Metric", "2024-01", "2024-02", "2024-03", None])
        ws.append(["Revenue", 100, 110, 120, None])
        ws.append(["Cost", 50, 55, 60, None])
        wb.save(path)
        wb, values, fr, report = _clean_pair(path)
        zones, rows, _notes = build_zones(wb, unpivot=True)
        self.assertGreaterEqual(len(zones), 4)
        self.assertTrue(any(zone.orientation == "transposed" for zone in zones))
        self.assertTrue(any(zone.min_col >= 4 for zone in zones))
        self.assertTrue(any(zone.min_row >= 9 for zone in zones))
        self.assertTrue(rows)

    def test_transposed_zone_and_unpivot(self):
        path = Path(self.tmp.name) / "transposed.xlsx"
        wb = Workbook()
        ws = wb.active
        ws.title = "Matrix"
        ws.append(["Metric", "2024-01", "2024-02", "2024-03"])
        ws.append(["Revenue", 100, 110, 120])
        ws.append(["Cost", 50, 55, 60])
        wb.save(path)
        wb, values, fr, report = _clean_pair(path)
        zones, rows, _notes = build_zones(wb, unpivot=True)
        self.assertTrue(any(zone.orientation == "transposed" for zone in zones))
        self.assertEqual(len(rows), 6)


class ReportedRegressionTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory(prefix="gridsmith_regression_")
        self.addCleanup(self.tmp.cleanup)

    def _clean(self, wb):
        path = Path(self.tmp.name) / "regression.xlsx"
        wb.save(path)
        wb2, values = _load_pair(path)
        formula_report = FormulaDoctor(wb2, values).analyze_all(FormulaOptions())
        report = DeepCleaner(wb2, values, CleanOptions()).run()
        return wb2, values, formula_report, report

    def test_shifted_row_uses_type_signatures_not_a_blind_offset(self):
        wb = Workbook()
        ws = wb.active
        ws.title = "Shift"
        ws.append(["Account_Code", "Phone", "Party_Name", "Contact_Raw", "Tax_ID",
                   "Invoice_Date", "Quantity", "Unit_Price", "Total", "Audit_Memo"])
        ws.append(["001000", "555-0100", "ALPHA", "a@x.test", "TAX-1", "2024-01-01", 1, 10, 10, "ok"])
        ws.append(["001012", None, "ACME LTD", "ops@acme.test", "TAX-2", "2024-02-03", 5, 98.4, 492, "missing phone"])
        ws.append(["001013", "555-0103", "BETA", "b@x.test", "TAX-3", "2024-03-01", 2, 20, 40, "ok"])
        _wb, _values, _fr, report = self._clean(wb)
        row = report.outcomes[0].after_df.loc[3]
        self.assertEqual(row["Account_Code"], "001012")
        self.assertTrue(pd.isna(row["Phone"]))
        self.assertEqual(row["Party_Name"], "ACME LTD")
        self.assertEqual(row["Contact_Raw"], "ops@acme.test")
        self.assertEqual(row["Audit_Memo"], "missing phone")

    def test_merged_label_preserves_formulas_and_range_self_is_not_a_cycle(self):
        wb = Workbook()
        ws = wb.active
        ws.title = "Merge"
        ws.append([f"C{i}" for i in range(1, 21)])
        for column in range(1, 21):
            ws.cell(2, column, column * 10)
        ws.merge_cells("B2:J2")
        ws["B2"] = "Group label"
        formulas = [f"=SUM(A2:A2)+{column}" for column in range(14, 21)]
        for offset, column in enumerate(range(14, 21)):
            ws.cell(2, column, formulas[offset])
        wb2, _values, _fr, _report = self._clean(wb)
        self.assertEqual([wb2["Merge"].cell(2, c).value for c in range(14, 21)], formulas)

        cycle_wb = Workbook()
        cycle = cycle_wb.active
        cycle.title = "Cycle"
        for row in range(2, 12):
            cycle.cell(row, 15, row)
        cycle["O11"] = "=SUM(O2:O11)"
        cycle["P11"] = "=O11+1"
        cycle["Q11"] = "=P11+1"
        cycle["O11"] = "=Q11+1"
        report = FormulaDoctor(cycle_wb).analyze_all(FormulaOptions())
        self.assertEqual(report.circular_groups, 1)
        one_cell = [r for r in report.records if "1 cell cycle" in r.issue_text()]
        self.assertEqual(one_cell, [])
        self.assertEqual(len([r for r in report.records if r.issue_kind == "circular"]), 3)

    def test_detected_zones_are_cleaned_without_changing_formula_rows(self):
        wb = Workbook()
        ws = wb.active
        ws.title = "Zones"
        ws["A1"] = "Metric"
        ws["B1"] = "P1"
        raw = ["€98.400,25", "৳14,250,000", "TBD", "inf", "NaN", "∞", "MAYBE", "1900-02-29"]
        for offset, value in enumerate(raw, start=2):
            ws.cell(offset, 2, value)
        ws["C2"] = "=SUM(C3:F3)"
        zone = Zone("Zones", 1, 1, 1, 10, 3, 1, "table", "table")
        rows = normalize_zone(ws, zone)
        self.assertEqual(ws["B2"].value, 98400.25)
        self.assertEqual(ws["B3"].value, 14250000.0)
        self.assertTrue(all(ws.cell(row, 2).value is None for row in range(4, 10)))
        self.assertEqual(ws["C2"].value, "=SUM(C3:F3)")
        self.assertTrue(rows)

    def test_locale_two_digit_day_and_account_code_entity_mapping(self):
        dates = pd.DataFrame({"Settle_Date": ["12/31/99"] + ["01/02/99"] * 8}, index=range(2, 11))
        locale = analyze_locale_columns(SimpleNamespace(outcomes=[
            SimpleNamespace(name="S", after_df=dates, profiles={}),
        ]))
        settle = next(column for column in locale.columns if column.column == "Settle_Date")
        self.assertEqual(settle.decision, "MDY")
        self.assertEqual(settle.mdy, 1)
        self.assertGreaterEqual(settle.ambiguous, 1)

        self.assertEqual(_normalized_key("0012345", "Account_Code"), ("acct_code", "0012345"))
        entities_df = pd.DataFrame({
            "Account_Code": ["0012345", "0012345"],
            "Name": ["ALPHA", "BETA"],
            "Tax_ID": ["T1", "T2"],
        }, index=[2, 3])
        entity_report = build_entities(SimpleNamespace(outcomes=[
            SimpleNamespace(name="E", after_df=entities_df, profiles={}),
        ]))
        group = entity_report.groups[0]
        self.assertEqual(group.key, "acct_code:0012345")
        self.assertNotIn("E!B2", group.cells)
        self.assertTrue({"E!A2", "E!A3"} <= set(group.cells))

    def test_forensics_and_merged_record_audit_use_cleaned_coordinates_and_fields(self):
        frame = pd.DataFrame({"Account Code": ["1000", "1001", "0012345"], "Amount": [1, 2, 3]}, index=[2, 3, 10])
        report = SimpleNamespace(outcomes=[SimpleNamespace(name="S", after_df=frame, profiles={}, audits=[])])
        workbook = Workbook()
        workbook.active.title = "S"
        findings, _threats = build_forensics(workbook, report)
        zero = next(finding for finding in findings if finding.kind == "leading_zero_risk")
        self.assertEqual(zero.cell, "A4")

        wb = Workbook()
        ws = wb.active
        ws.title = "M"
        ws.append(["ID", "A", "B", "C"])
        ws.merge_cells("A2:D2")
        ws["A2"] = "0012345"
        ws.append(["0012346", 1, 2, 3])
        _wb, _values, _fr, clean_report = self._clean(wb)
        audit = next(item for item in clean_report.outcomes[0].audits if item.action == "Kept sparse")
        self.assertEqual(audit.category, "Structure")
        self.assertEqual(audit.severity, "warning")
        self.assertEqual(audit.note, "Merged record id not copied across columns")

    def test_dde_payload_is_blocked_before_formula_repair(self):
        wb = Workbook()
        ws = wb.active
        ws["A1"] = "=cmd|\' /C calc\'!A0"
        ws["B1"] = "=1/0"
        report = FormulaDoctor(wb).analyze_all(FormulaOptions())
        self.assertIsNone(ws["A1"].value)
        blocked = next(record for record in report.records if record.cell == "A1")
        self.assertEqual(blocked.issue_kind, "security")
        self.assertNotIn("IFERROR", blocked.repaired_formula)
        self.assertEqual(blocked.status, "Blocked")

    def test_secondary_transposed_zone_exports_cleaned_values_and_formula(self):
        wb = Workbook()
        ws = wb.active
        ws.title = "Sales"
        ws.append(["Account_Code", "Amount"])
        ws.append(["001000", 10])
        matrix = wb.create_sheet("Multi_Table_Transpose_Proof")
        matrix.append(["Metric", "2024-01", "2024-02"])
        matrix.append(["Raw", "€98.400,25", "৳14,250,000"])
        matrix.append(["Flags", "TBD", "MAYBE"])
        matrix.append(["Bad", "inf", "1900-02-29"])
        matrix["D2"] = "=SUM(C3:F3)"
        wb2, values, fr, report = self._clean(wb)
        advanced = run_advanced(wb2, report, fr, None, unpivot=True)
        target = Path(self.tmp.name) / "transposed_out.xlsx"
        WorkbookExporter().export(target, report, DataAnalyzer().analyze(report, fr), fr, advanced=advanced)
        exported = load_workbook(target, data_only=False)
        sheet = exported["Multi_Table_Transpose_Proof"]
        self.assertEqual([sheet.cell(1, c).value for c in range(1, 4)], ["Metric", "2024-01", "2024-02"])
        self.assertEqual(sheet["B2"].value, 98400.25)
        self.assertEqual(sheet["C2"].value, 14250000)
        self.assertEqual(sheet["D2"].value, "=SUM(C3:F3)")
        self.assertIsNone(sheet["C4"].value)
        exported.close()


if __name__ == "__main__":
    unittest.main()
