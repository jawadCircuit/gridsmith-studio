"""Headless Gridsmith CLI for deterministic clean, replay, and diff runs."""
from __future__ import annotations

import argparse
import datetime as _dt
import hashlib
import json
from pathlib import Path
import sys
from typing import Any


def _json_value(value: Any) -> Any:
    if isinstance(value, (_dt.datetime, _dt.date)):
        return value.isoformat()
    if isinstance(value, float):
        if value != value or value in (float("inf"), float("-inf")):
            return None
        return value
    if isinstance(value, (str, int, bool)) or value is None:
        return value
    return str(value)


def _clean(args) -> int:
    from openpyxl import load_workbook
    from deep_cleaner import CleanOptions, DeepCleaner
    from formula_doctor import FormulaDoctor, FormulaOptions
    from analyzer import DataAnalyzer
    from exporter import WorkbookExporter
    from advanced_engine import run_advanced

    source = Path(args.input).resolve()
    if not source.exists():
        print(f"Input not found: {source}", file=sys.stderr)
        return 2
    workbook = load_workbook(source, data_only=False)
    values_workbook = load_workbook(source, data_only=True)
    formula_report = FormulaDoctor(workbook, values_workbook).analyze_all(FormulaOptions())
    report = DeepCleaner(workbook, values_workbook, CleanOptions()).run()
    analysis = DataAnalyzer().analyze(report, formula_report)
    advanced = None if args.no_advanced else run_advanced(workbook, report, formula_report, unpivot=args.unpivot)
    target = WorkbookExporter().export(
        args.output, report, analysis, formula_report,
        client_ready=args.client_ready, advanced=advanced,
        rule_pack_path=args.rules, rule_pack_format=args.rules_format,
    )
    print(json.dumps({
        "output": str(target),
        "sheets": len(report.outcomes),
        "rows_after": sum(outcome.rows_after for outcome in report.outcomes),
        "client_ready": bool(args.client_ready),
        "advanced": advanced.summary() if advanced is not None else None,
    }, ensure_ascii=False, sort_keys=True))
    return 0


def _replay(args) -> int:
    from advanced_engine import replay_rule_pack
    target, payload = replay_rule_pack(args.input, args.rules, args.output)
    print(json.dumps({
        "output": str(target),
        "schema": payload.get("schema"),
        "version": payload.get("version"),
        "sha256": payload.get("sha256"),
    }, ensure_ascii=False, sort_keys=True))
    return 0


def _cell_ref(row: int, column: int) -> str:
    letters = ""
    while column:
        column, remainder = divmod(column - 1, 26)
        letters = chr(65 + remainder) + letters
    return f"{letters}{row}"


def _diff(args) -> int:
    from openpyxl import load_workbook

    before = load_workbook(args.before, data_only=False, read_only=True)
    after = load_workbook(args.after, data_only=False, read_only=True)
    names = list(dict.fromkeys(before.sheetnames + after.sheetnames))
    changes: list[dict[str, Any]] = []
    truncated = False
    for name in names:
        before_sheet = before[name] if name in before.sheetnames else None
        after_sheet = after[name] if name in after.sheetnames else None
        max_row = max(before_sheet.max_row if before_sheet else 0, after_sheet.max_row if after_sheet else 0)
        max_column = max(before_sheet.max_column if before_sheet else 0, after_sheet.max_column if after_sheet else 0)
        if max_row * max_column > args.max_cells:
            truncated = True
        for row in range(1, max_row + 1):
            for column in range(1, max_column + 1):
                old = before_sheet.cell(row, column).value if before_sheet and row <= before_sheet.max_row and column <= before_sheet.max_column else None
                new = after_sheet.cell(row, column).value if after_sheet and row <= after_sheet.max_row and column <= after_sheet.max_column else None
                if _json_value(old) != _json_value(new):
                    changes.append({
                        "sheet": name,
                        "cell": _cell_ref(row, column),
                        "row": row,
                        "column": column,
                        "before": _json_value(old),
                        "after": _json_value(new),
                    })
                    if len(changes) >= args.max_changes:
                        truncated = True
                        break
            if len(changes) >= args.max_changes:
                break
        if len(changes) >= args.max_changes:
            break
    payload = {
        "schema": "gridsmith-diff",
        "version": 1,
        "before": Path(args.before).name,
        "after": Path(args.after).name,
        "changes": changes,
        "truncated": truncated,
    }
    canonical = json.dumps(payload["changes"], ensure_ascii=False, sort_keys=True, separators=(",", ":"))
    payload["sha256"] = hashlib.sha256(canonical.encode("utf-8")).hexdigest()
    target = Path(args.output)
    target.parent.mkdir(parents=True, exist_ok=True)
    target.write_text(json.dumps(payload, ensure_ascii=False, indent=2, sort_keys=True) + "\n", encoding="utf-8", newline="\n")
    print(json.dumps({"output": str(target), "changes": len(changes), "truncated": truncated, "sha256": payload["sha256"]}, ensure_ascii=False, sort_keys=True))
    return 0


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(prog="gridsmith", description="Deterministic offline Gridsmith CI runner.")
    sub = parser.add_subparsers(dest="command", required=True)

    clean = sub.add_parser("clean", help="Clean a workbook and emit the advanced audit pack.")
    clean.add_argument("input")
    clean.add_argument("-o", "--output", required=True)
    clean.add_argument("--client-ready", action="store_true")
    clean.add_argument("--unpivot", action="store_true")
    clean.add_argument("--no-advanced", action="store_true")
    clean.add_argument("--rules", default=None, help="Rule pack output path; defaults beside the workbook.")
    clean.add_argument("--rules-format", choices=("json", "yaml"), default="json")
    clean.set_defaults(func=_clean)

    replay = sub.add_parser("replay", help="Replay a hashed rules pack with zero drift.")
    replay.add_argument("input")
    replay.add_argument("--rules", required=True)
    replay.add_argument("-o", "--output", required=True)
    replay.set_defaults(func=_replay)

    diff = sub.add_parser("diff", help="Write a deterministic cell-level workbook diff.")
    diff.add_argument("before")
    diff.add_argument("after")
    diff.add_argument("-o", "--output", default="gridsmith_diff.json")
    diff.add_argument("--max-changes", type=int, default=50000)
    diff.add_argument("--max-cells", type=int, default=2000000)
    diff.set_defaults(func=_diff)
    return parser


def main(argv=None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    try:
        return int(args.func(args) or 0)
    except Exception as exc:
        print(f"gridsmith: {type(exc).__name__}: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
