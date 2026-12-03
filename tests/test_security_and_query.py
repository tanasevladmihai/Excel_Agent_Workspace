from __future__ import annotations

import json
from pathlib import Path

import pandas as pd
import pytest
from openpyxl import Workbook

from spreadsheet_workspace import (
    Workspace,
    audit_output,
    import_file,
    init_run_workspace,
    query_table,
    resolve_input_path,
    resolve_output_path,
    resolve_work_path,
    write_report,
)
from spreadsheet_workspace.models import SpreadsheetError
from spreadsheet_workspace.security import validate_safe_segment


@pytest.fixture
def ws(tmp_path: Path) -> Workspace:
    ws_obj = Workspace.at(tmp_path)
    ws_obj.ensure_dirs()
    (ws_obj.root / "config").mkdir(parents=True, exist_ok=True)
    return ws_obj


def _write_toml(ws: Workspace, text: str) -> None:
    (ws.root / "config" / "workspace.toml").write_text(text, encoding="utf-8")


def _make_xlsx(path: Path, rows: list[list[object]]) -> None:
    wb = Workbook()
    sheet = wb.active
    sheet.title = "Facturi"
    for row in rows:
        sheet.append(row)
    wb.save(path)


def test_path_sandboxing_boundaries(
    ws: Workspace, tmp_path_factory: pytest.TempPathFactory
) -> None:
    outside_dir = tmp_path_factory.mktemp("outside")
    outside_file = outside_dir / "secret.xlsx"
    outside_file.write_text("x", encoding="utf-8")

    inside_file = ws.folder("inbox") / "allowed.xlsx"
    inside_file.write_text("ok", encoding="utf-8")

    assert resolve_input_path(inside_file, ws) == inside_file.resolve()
    with pytest.raises(SpreadsheetError, match="boundary"):
        resolve_input_path(outside_file, ws)

    with pytest.raises(SpreadsheetError, match="boundary"):
        resolve_input_path(ws.root / ".." / outside_dir.name / "secret.xlsx", ws)

    # Allowlisted read dir permits reading that folder, still blocks other external dirs.
    extra_dir = tmp_path_factory.mktemp("extra_in")
    extra_file = extra_dir / "shared.xlsx"
    extra_file.write_text("shared", encoding="utf-8")
    _write_toml(
        ws,
        "[security]\n"
        "allow_external_reads = false\n"
        f'allowed_read_dirs = ["{extra_dir.as_posix()}"]\n',
    )
    assert resolve_input_path(extra_file, ws) == extra_file.resolve()
    with pytest.raises(SpreadsheetError, match="boundary"):
        resolve_input_path(outside_file, ws)

    # Explicit opt-in allows any external read.
    _write_toml(ws, "[security]\nallow_external_reads = true\n")
    assert resolve_input_path(outside_file, ws) == outside_file.resolve()

    # Output and work boundaries are always strictly constrained.
    valid_out = ws.folder("outputs") / "res.xlsx"
    assert resolve_output_path(valid_out, ws) == valid_out.resolve()
    with pytest.raises(SpreadsheetError, match="boundary"):
        resolve_output_path(ws.folder("inbox") / "bad.xlsx", ws)

    valid_work = ws.root / "work" / "run1" / "plan.json"
    assert resolve_work_path(valid_work, ws) == valid_work.resolve()
    with pytest.raises(SpreadsheetError, match="boundary"):
        resolve_work_path(ws.folder("outputs") / "plan.json", ws)

    assert validate_safe_segment("run_2026_abc", "run_id") == "run_2026_abc"
    for bad in ("", " ", "../x", "a/b", r"a\b", "bad\x00id"):
        with pytest.raises(SpreadsheetError):
            validate_safe_segment(bad, "run_id")


def test_core_audit_output_passes_and_flags_mismatch(ws: Workspace) -> None:
    run_info = init_run_workspace("audit_core", ws=ws)
    plan_path = Path(run_info["plan_path"])
    plan = json.loads(plan_path.read_text(encoding="utf-8"))
    plan["invariants"] = {
        "required_columns": {"Date": ["cod", "val"]},
        "unique_keys": {"Date": ["cod"]},
        "expected_totals": {"Date": {"val": 30.0}},
    }
    plan_path.write_text(json.dumps(plan), encoding="utf-8")

    out = write_report(
        {"Date": pd.DataFrame({"cod": ["001", "002"], "val": [10.0, 20.0]})},
        name="audit_ok",
        ws=ws,
        text_columns={"Date": ["cod"]},
    )
    verdict = audit_output(out.id, ws=ws, plan_path=plan_path)
    assert verdict["ok"] is True
    assert verdict["sheets"]["Date"]["totals"]["val"] == 30.0

    # Mutate plan expectation to verify failure detection.
    plan["invariants"]["expected_totals"]["Date"]["val"] = 99.0
    plan_path.write_text(json.dumps(plan), encoding="utf-8")
    bad_verdict = audit_output(out.id, ws=ws, plan_path=plan_path)
    assert bad_verdict["ok"] is False
    assert any("Total mismatch" in p for p in bad_verdict["problems"])


def test_query_table_filters_projection_leading_zeros_and_cap(ws: Workspace) -> None:
    _write_toml(ws, "[limits]\nmax_query_rows = 3\n")
    xlsx = ws.folder("inbox") / "facturi.xlsx"
    rows: list[list[object]] = [["cod", "status", "suma"]]
    for i in range(1, 8):
        rows.append([f"{i:04d}", "Activ" if i % 2 == 1 else "Anulat", float(i * 10)])
    _make_xlsx(xlsx, rows)
    src = import_file(xlsx, ws=ws)

    res = query_table(
        src.id,
        ws=ws,
        columns=["cod", "suma"],
        filters=[{"column": "status", "operator": "eq", "value": "Activ"}],
        text_columns=["cod"],
        limit=50,
        offset=1,
    )
    assert res["columns"] == ["cod", "suma"]
    assert res["total_matching"] == 4
    assert res["limit"] == 3
    assert res["returned_rows"] == 3
    assert res["truncated"] is False
    assert [r["cod"] for r in res["rows"]] == ["0003", "0005", "0007"]

    # Truncated check when offset=0 and limit capped at 3 out of 4 matching rows.
    first_page = query_table(
        src.id,
        ws=ws,
        filters=[{"column": "status", "operator": "eq", "value": "Activ"}],
        text_columns=["cod"],
        limit=10,
        offset=0,
    )
    assert first_page["truncated"] is True
    assert first_page["returned_rows"] == 3
