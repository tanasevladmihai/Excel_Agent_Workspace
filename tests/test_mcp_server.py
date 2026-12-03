from __future__ import annotations

import asyncio
import json
from pathlib import Path
from typing import Any

import mcp
import pytest
from openpyxl import Workbook, load_workbook

from spreadsheet_workspace import Workspace
from spreadsheet_workspace.mcp_server import create_server


@pytest.fixture
def ws(tmp_path: Path) -> Workspace:
    ws_obj = Workspace.at(tmp_path)
    ws_obj.ensure_dirs()
    (ws_obj.root / "config").mkdir(parents=True, exist_ok=True)
    (ws_obj.root / "config" / "workspace.toml").write_text(
        "[limits]\nmax_input_mb = 200\npreview_rows = 10\nmax_query_rows = 3\n"
        "[security]\nallow_external_reads = false\nallowed_read_dirs = []\n",
        encoding="utf-8",
    )
    return ws_obj


def _make_xlsx(path: Path, sheets: dict[str, list[list[object]]]) -> None:
    wb = Workbook()
    first = True
    for title, rows in sheets.items():
        sheet = wb.active if first else wb.create_sheet(title)
        sheet.title = title
        first = False
        for row in rows:
            sheet.append(row)
    wb.save(path)


def _tool_text(result: Any) -> str:
    return "".join(block.text for block in result.content if hasattr(block, "text"))


def _tool_json(result: Any) -> Any:
    assert result.is_error is False, _tool_text(result)
    return json.loads(_tool_text(result))


async def test_mcp_capabilities_and_end_to_end_workflow(ws: Workspace) -> None:
    sales_xlsx = ws.folder("inbox") / "vanzari_2026.xlsx"
    _make_xlsx(
        sales_xlsx,
        {
            "Facturi": [
                ["cod_client", "oraș", "status", "valoare"],
                ["00101", "Iași", "Activ", 120.0],
                ["00102", "Cluj", "Anulat", 50.0],
                ["00103", "Iași", "Activ", 300.0],
                ["00104", "Brașov", "Activ", 450.0],
                ["00105", "Iași", "Activ", 80.0],
            ]
        },
    )

    server = create_server(ws, max_concurrency=4)
    async with mcp.Client(server) as client:
        tools_res = await client.list_tools()
        tool_names = {t.name for t in tools_res.tools}
        assert tool_names == {
            "batch_intake",
            "list_sources",
            "get_source_summary",
            "search_catalog",
            "query_table",
            "init_run_workspace",
            "edit_workbook",
            "verify_report",
            "list_outputs",
            "recover_catalog",
        }

        res_list = await client.list_resources()
        assert {str(r.uri) for r in res_list.resources} == {
            "workspace://config",
            "workspace://catalog/sources",
        }
        tmpl_list = await client.list_resource_templates()
        assert {str(t.uri_template) for t in tmpl_list.resource_templates} == {
            "workspace://sources/{source_id}/summary",
            "workspace://outputs/{output_id}",
            "workspace://runs/{run_id}/plan",
        }
        prompts_res = await client.list_prompts()
        assert {p.name for p in prompts_res.prompts} == {
            "centralize_workbooks",
            "audit_report",
        }

        # 1. Batch intake + list + summary + search
        intake = _tool_json(
            await client.call_tool("batch_intake", {"paths": [str(sales_xlsx)], "workers": 2})
        )
        assert len(intake) == 1
        source_id = intake[0]["source_id"]

        listed = _tool_json(await client.call_tool("list_sources", {"query": "vanzari"}))
        assert len(listed) == 1 and listed[0]["id"] == source_id

        summary = _tool_json(
            await client.call_tool("get_source_summary", {"source_id": source_id})
        )
        assert "cod_client" in summary["sheets"][0]["leading_zero_columns"]

        hits = _tool_json(await client.call_tool("search_catalog", {"query": "oras"}))
        assert hits and hits[0]["column_name"] == "oraș"

        # 2. Query table with filters, projection, leading zeros, and max_query_rows cap (3)
        queried = _tool_json(
            await client.call_tool(
                "query_table",
                {
                    "source_id": source_id,
                    "columns": ["cod_client", "valoare"],
                    "filters": [{"column": "status", "operator": "eq", "value": "Activ"}],
                    "text_columns": ["cod_client"],
                    "limit": 10,
                    "offset": 0,
                },
            )
        )
        assert queried["total_matching"] == 4
        assert queried["returned_rows"] == 3
        assert queried["truncated"] is True
        assert [r["cod_client"] for r in queried["rows"]] == ["00101", "00103", "00104"]

        # 3. Init run workspace + write plan invariants
        run_info = _tool_json(
            await client.call_tool("init_run_workspace", {"name": "mcp_test"})
        )
        run_id = run_info["run_id"]
        plan_path = Path(run_info["plan_path"])
        plan = json.loads(plan_path.read_text(encoding="utf-8"))
        plan["invariants"] = {"required_columns": {"Facturi": ["cod_client", "valoare"]}}
        plan_path.write_text(json.dumps(plan), encoding="utf-8")

        # 4. Edit workbook: formatting-only change must NOT overwrite cell value with None
        edited = _tool_json(
            await client.call_tool(
                "edit_workbook",
                {
                    "source": source_id,
                    "changes": [
                        {"sheet": "Facturi", "cell": "A1", "bold": True},
                        {"sheet": "Facturi", "cell": "B2", "value": "Iași-Updated"},
                    ],
                    "name": "facturi_editate",
                },
            )
        )
        output_id = edited["id"]
        wb = load_workbook(edited["path"])
        try:
            assert wb["Facturi"]["A1"].value == "cod_client"
            assert wb["Facturi"]["A1"].font.bold is True
            assert wb["Facturi"]["B2"].value == "Iași-Updated"
        finally:
            wb.close()

        # 5. Verify report + write verification.json + list outputs + recover catalog
        verification_path = Path(run_info["verification_path"])
        verdict = _tool_json(
            await client.call_tool(
                "verify_report",
                {
                    "output": output_id,
                    "plan_path": str(plan_path),
                    "write_report_path": str(verification_path),
                },
            )
        )
        assert verdict["ok"] is True
        assert verification_path.is_file()

        outputs = _tool_json(await client.call_tool("list_outputs", {}))
        assert any(o["id"] == output_id for o in outputs)

        recovered = _tool_json(await client.call_tool("recover_catalog", {}))
        assert recovered["sources_seen"] == 1
        assert recovered["outputs_seen"] == 1

        # 6. Read all 5 resources & 2 prompts
        cfg = json.loads((await client.read_resource("workspace://config")).contents[0].text)
        assert cfg["limits"]["max_query_rows"] == 3

        cat_srcs = json.loads(
            (await client.read_resource("workspace://catalog/sources")).contents[0].text
        )
        assert len(cat_srcs) == 1

        src_res = json.loads(
            (await client.read_resource(f"workspace://sources/{source_id}/summary")).contents[0].text
        )
        assert src_res["source_id"] == source_id

        out_res = json.loads(
            (await client.read_resource(f"workspace://outputs/{output_id}")).contents[0].text
        )
        assert out_res["id"] == output_id

        plan_res = json.loads(
            (await client.read_resource(f"workspace://runs/{run_id}/plan")).contents[0].text
        )
        assert plan_res["run_id"] == run_id

        prompt1 = await client.get_prompt(
            "centralize_workbooks", {"goal": "Centralizare", "file_paths": str(sales_xlsx)}
        )
        assert "batch_intake" in prompt1.messages[0].content.text
        prompt2 = await client.get_prompt(
            "audit_report", {"output_id": output_id, "run_id": run_id}
        )
        assert output_id in prompt2.messages[0].content.text


async def test_mcp_security_and_validation_guardrails(
    ws: Workspace, tmp_path_factory: pytest.TempPathFactory
) -> None:
    outside_dir = tmp_path_factory.mktemp("outside")
    outside_xlsx = outside_dir / "external.xlsx"
    _make_xlsx(outside_xlsx, {"Date": [["a"], [1]]})

    inside_xlsx = ws.folder("inbox") / "local.xlsx"
    _make_xlsx(inside_xlsx, {"Date": [["a"], [1]]})

    server = create_server(ws)
    async with mcp.Client(server) as client:
        # Outside input blocked.
        bad_intake = await client.call_tool("batch_intake", {"paths": [str(outside_xlsx)]})
        assert bad_intake.is_error is True
        assert "boundary" in _tool_text(bad_intake)

        # Import valid local file first.
        intake = _tool_json(
            await client.call_tool("batch_intake", {"paths": [str(inside_xlsx)]})
        )
        src_id = intake[0]["source_id"]

        # Outside edit_workbook destination blocked.
        bad_dest = await client.call_tool(
            "edit_workbook",
            {
                "source": src_id,
                "changes": [{"sheet": "Date", "cell": "A1", "value": "x"}],
                "destination": str(outside_dir / "escape.xlsx"),
            },
        )
        assert bad_dest.is_error is True
        assert "boundary" in _tool_text(bad_dest)

        # Outside verify_report plan_path / write_report_path blocked.
        bad_plan = await client.call_tool(
            "verify_report",
            {"output": "missing", "plan_path": str(outside_dir / "plan.json")},
        )
        assert bad_plan.is_error is True
        assert "boundary" in _tool_text(bad_plan)

        # Traversal in resource URI rejected.
        with pytest.raises(mcp.MCPError):
            await client.read_resource("workspace://runs/../../etc/plan")

        # Invalid Pydantic parameters rejected.
        bad_cell = await client.call_tool(
            "edit_workbook",
            {
                "source": src_id,
                "changes": [{"sheet": "Date", "cell": "INVALID", "value": "x"}],
            },
        )
        assert bad_cell.is_error is True

        bad_op = await client.call_tool(
            "query_table",
            {
                "source_id": src_id,
                "filters": [{"column": "a", "operator": "regex", "value": "1"}],
            },
        )
        assert bad_op.is_error is True


async def test_mcp_concurrent_tool_calls(ws: Workspace) -> None:
    files: list[Path] = []
    for idx in range(3):
        p = ws.folder("inbox") / f"concurrent_{idx}.xlsx"
        _make_xlsx(p, {"Date": [["cod", "val"], [f"00{idx}", idx + 10]]})
        files.append(p)

    server = create_server(ws, max_concurrency=2)
    async with mcp.Client(server) as client:
        intake_results = await asyncio.gather(
            *[client.call_tool("batch_intake", {"paths": [str(p)]}) for p in files]
        )
        source_ids = [_tool_json(r)[0]["source_id"] for r in intake_results]
        assert len(set(source_ids)) == 3

        query_results = await asyncio.gather(
            *[client.call_tool("query_table", {"source_id": sid}) for sid in source_ids],
            *[client.call_tool("search_catalog", {"query": "cod"}) for _ in range(3)],
        )
        assert all(res.is_error is False for res in query_results)
