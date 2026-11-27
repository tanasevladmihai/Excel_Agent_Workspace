from __future__ import annotations

import json
import subprocess
import sys
from pathlib import Path

import pandas as pd
from openpyxl import Workbook

from spreadsheet_workspace import Workspace, init_run_workspace, write_report

REPO_ROOT = Path(__file__).resolve().parents[2]


def _make_xlsx(path: Path, rows: list[list[object]]) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Date"
    for row in rows:
        ws.append(row)
    wb.save(path)


def test_batch_intake_and_verify_report_tools(tmp_path: Path) -> None:
    ws = Workspace.at(tmp_path)
    f1 = tmp_path / "a.xlsx"
    f2 = tmp_path / "b.xlsx"
    _make_xlsx(f1, [["cod", "suma"], ["001", 10], ["002", 20]])
    _make_xlsx(f2, [["cod", "nume"], ["001", "Alpha"], ["002", "Beta"]])

    run_info = init_run_workspace("test_pipeline", ws=ws)
    run_dir = Path(run_info["run_dir"])

    intake_proc = subprocess.run(
        [
            sys.executable,
            str(REPO_ROOT / "agent_tools" / "batch_intake.py"),
            str(f1),
            str(f2),
            "--root",
            str(ws.root),
            "--run-dir",
            str(run_dir),
            "--json",
        ],
        capture_output=True,
        text=True,
        check=True,
    )
    intake_data = json.loads(intake_proc.stdout)
    assert len(intake_data["sources"]) == 2
    assert (run_dir / "profiles" / "index.json").is_file()

    plan = json.loads(Path(run_info["plan_path"]).read_text(encoding="utf-8"))
    plan["invariants"] = {
        "required_columns": {"Centralizat": ["cod", "nume", "suma"]},
        "unique_keys": {"Centralizat": ["cod"]},
        "expected_totals": {"Centralizat": {"suma": 30.0}},
    }
    Path(run_info["plan_path"]).write_text(json.dumps(plan), encoding="utf-8")

    out = write_report(
        {
            "Centralizat": pd.DataFrame(
                {"cod": ["001", "002"], "nume": ["Alpha", "Beta"], "suma": [10.0, 20.0]}
            )
        },
        name="centralizat",
        ws=ws,
        input_ids=[s["source_id"] for s in intake_data["sources"]],
        audit={"scop": "Test end-to-end"},
        text_columns={"Centralizat": ["cod"]},
    )

    verify_proc = subprocess.run(
        [
            sys.executable,
            str(REPO_ROOT / "agent_tools" / "verify_report.py"),
            out.id,
            "--root",
            str(ws.root),
            "--plan",
            run_info["plan_path"],
            "--write-report",
            run_info["verification_path"],
            "--json",
        ],
        capture_output=True,
        text=True,
        check=True,
    )
    verdict = json.loads(verify_proc.stdout)
    assert verdict["ok"] is True
    assert verdict["sheets"]["Centralizat"]["totals"]["suma"] == 30.0
    assert Path(run_info["verification_path"]).is_file()
