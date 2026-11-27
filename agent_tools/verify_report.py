"""Independent read-only report verifier for the Verifier role in multi-agent runs.

Usage:
    uv run python agent_tools/verify_report.py <output_id_or_path> \
        --plan work/<run_id>/plan.json --write-report work/<run_id>/verification.json --json
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

from spreadsheet_workspace import Workspace, verify_output
from spreadsheet_workspace.catalog import find_output

_FORMULA_PREFIXES = ("=", "+", "-", "@")


def audit_output(
    value: str | Path,
    *,
    ws: Workspace | None = None,
    plan_path: Path | None = None,
) -> dict[str, Any]:
    ws = ws or Workspace.at()
    base_check = verify_output(value, ws=ws)
    problems = list(base_check["problems"])
    checks: list[dict[str, Any]] = [
        {"name": "catalog_and_hash", "ok": base_check["ok"], "problems": base_check["problems"]}
    ]

    record = find_output(ws, value)
    if not record:
        return {"ok": False, "problems": problems, "checks": checks, "sheets": {}}

    output_path = Path(record["path"])
    validation = json.loads(record["validation_json"])
    plan: dict[str, Any] = {}
    if plan_path and plan_path.is_file():
        plan = json.loads(plan_path.read_text(encoding="utf-8"))

    sheet_audit: dict[str, Any] = {}
    if record["format"] == "xlsx" and output_path.is_file():
        with output_path.open("rb") as fh_val, output_path.open("rb") as fh_raw:
            wb_values = load_workbook(fh_val, read_only=True, data_only=True)
            wb_raw = load_workbook(fh_raw, read_only=True, data_only=False)
            try:
                sheet_stats = validation.get("sheet_stats", {})
                invariants = plan.get("invariants", {})
                required_cols = invariants.get("required_columns", [])
                expected_totals = invariants.get("expected_totals", {})
                unique_keys = invariants.get("unique_keys", [])

                for sheet_name in wb_values.sheetnames:
                    meta = sheet_stats.get(sheet_name)
                    header_row = int(meta["header_row"]) if meta else 1
                    expected_rows = int(meta["row_count"]) if meta else None

                    val_iter = wb_values[sheet_name].iter_rows(min_row=header_row, values_only=True)
                    raw_iter = wb_raw[sheet_name].iter_rows(min_row=header_row, values_only=True)
                    headers = [str(v) if v is not None else "" for v in next(val_iter, ())]
                    next(raw_iter, ())

                    data_rows: list[tuple[Any, ...]] = []
                    unescaped_formulas = 0
                    for idx, (v_row, r_row) in enumerate(zip(val_iter, raw_iter, strict=False)):
                        if expected_rows is not None and idx >= expected_rows:
                            break
                        data_rows.append(v_row)
                        for cell_raw in r_row:
                            if isinstance(cell_raw, str) and cell_raw.lstrip().startswith(
                                _FORMULA_PREFIXES
                            ):
                                unescaped_formulas += 1

                    if expected_rows is not None and len(data_rows) != expected_rows:
                        problems.append(
                            f"Row count mismatch on {sheet_name}: "
                            f"{len(data_rows)} != {expected_rows}"
                        )
                    if unescaped_formulas > 0:
                        problems.append(
                            f"Unescaped formula-like cells on {sheet_name}: {unescaped_formulas}"
                        )

                    # Apply plan invariants on data sheets (skip Audit sheet).
                    if sheet_name != "Audit" and required_cols:
                        req_list = (
                            required_cols.get(sheet_name, [])
                            if isinstance(required_cols, dict)
                            else required_cols
                        )
                        missing = [c for c in req_list if c not in headers]
                        if missing:
                            problems.append(f"Missing required columns on {sheet_name}: {missing}")

                    if sheet_name != "Audit" and unique_keys:
                        uk_list = (
                            unique_keys.get(sheet_name, [])
                            if isinstance(unique_keys, dict)
                            else unique_keys
                        )
                        if uk_list and all(k in headers for k in uk_list):
                            key_indices = [headers.index(k) for k in uk_list]
                            seen_keys: set[tuple[Any, ...]] = set()
                            dup_count = 0
                            for row in data_rows:
                                key_tuple = tuple(
                                    row[i] if i < len(row) else None for i in key_indices
                                )
                                if key_tuple in seen_keys:
                                    dup_count += 1
                                else:
                                    seen_keys.add(key_tuple)
                            if dup_count:
                                problems.append(f"Duplicate keys on {sheet_name}: {dup_count}")

                    sheet_totals_checked: dict[str, float] = {}
                    sheet_targets = (
                        expected_totals.get(sheet_name, {})
                        if isinstance(expected_totals, dict)
                        and sheet_name in expected_totals
                        and isinstance(expected_totals[sheet_name], dict)
                        else (
                            expected_totals
                            if isinstance(expected_totals, dict)
                            and all(isinstance(v, (int, float)) for v in expected_totals.values())
                            else {}
                        )
                    )
                    if sheet_name != "Audit":
                        for col_name, target in sheet_targets.items():
                            if col_name not in headers:
                                problems.append(
                                    f"Expected total column missing on {sheet_name}: {col_name}"
                                )
                                continue
                            c_idx = headers.index(col_name)
                            actual = sum(
                                float(r[c_idx])
                                for r in data_rows
                                if c_idx < len(r) and r[c_idx] is not None
                            )
                            sheet_totals_checked[col_name] = actual
                            if abs(actual - float(target)) > 1e-6 * max(1.0, abs(float(target))):
                                problems.append(
                                    f"Total mismatch on {sheet_name}.{col_name}: "
                                    f"{actual} != {target}"
                                )

                    sheet_audit[sheet_name] = {
                        "row_count": len(data_rows),
                        "columns": headers,
                        "unescaped_formulas": unescaped_formulas,
                        "totals": sheet_totals_checked,
                    }
            finally:
                wb_values.close()
                wb_raw.close()

    checks.append({"name": "sheet_invariants", "ok": not problems, "problems": problems})
    return {
        "ok": not problems,
        "output_id": record["id"],
        "path": str(output_path),
        "operation": record["operation"],
        "problems": problems,
        "checks": checks,
        "sheets": sheet_audit,
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Independent read-only verifier for Excel reports."
    )
    parser.add_argument("output", help="Published output ID or file path")
    parser.add_argument("--root", type=Path, help="Workspace root override")
    parser.add_argument("--plan", type=Path, help="Optional work/<run_id>/plan.json path")
    parser.add_argument(
        "--write-report", type=Path, help="Optional JSON path to write audit verdict"
    )
    parser.add_argument("--json", action="store_true", help="Emit JSON report")
    args = parser.parse_args(argv)

    ws = Workspace.at(args.root)
    report = audit_output(args.output, ws=ws, plan_path=args.plan)
    if args.write_report:
        args.write_report.parent.mkdir(parents=True, exist_ok=True)
        args.write_report.write_text(
            json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8"
        )
    if args.json:
        print(json.dumps(report, ensure_ascii=False, indent=2))
    else:
        status = "PASS" if report["ok"] else "FAIL"
        print(f"[{status}] {report.get('path')} (problems={len(report['problems'])})")
    return 0 if report["ok"] else 2


if __name__ == "__main__":
    sys.exit(main())
