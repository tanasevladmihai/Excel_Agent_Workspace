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

from spreadsheet_workspace import Workspace
from spreadsheet_workspace.audit import audit_output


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
