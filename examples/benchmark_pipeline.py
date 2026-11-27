"""End-to-end benchmark simulating centralization of two large Excel workbooks.

Measures:
- Sequential openpyxl profiling/reading vs parallel batch-intake + calamine
- Local hybrid SQLite FTS5 search latency
- Multi-sheet styled write_report() + independent verification via verify_report

Run: uv run python examples/benchmark_pipeline.py
"""

from __future__ import annotations

import json
import shutil
import sys
import tempfile
import time
from pathlib import Path

from openpyxl import Workbook

from spreadsheet_workspace import (
    Workspace,
    aggregate,
    batch_intake,
    init_run_workspace,
    join_tables,
    profile_path,
    read_table,
    search_catalog,
    select_rows,
    write_report,
)

REPO_ROOT = Path(__file__).resolve().parents[1]
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from agent_tools.verify_report import audit_output  # noqa: E402


def _build_large_workbooks(
    folder: Path, invoice_rows: int = 15_000, client_rows: int = 3_000
) -> tuple[Path, Path]:
    sales_path = folder / "facturi_2026.xlsx"
    wb_sales = Workbook(write_only=True)
    ws_facturi = wb_sales.create_sheet("Facturi")
    ws_facturi.append(["id_factura", "cod_client", "status", "valoare_ron", "observatii_zgomot"])
    statuses = ("Încasată", "Activă", "Anulată")
    for idx in range(1, invoice_rows + 1):
        client_id = f"{(idx % client_rows) + 1:06d}"
        status = statuses[idx % 3]
        ws_facturi.append(
            [f"F{idx:07d}", client_id, status, round(100.0 + (idx % 500) * 1.25, 2), f"nota_{idx}"]
        )
    ws_meta = wb_sales.create_sheet("Arhiva_Veche")
    ws_meta.append(["info", "detalii"])
    ws_meta.append(["vers", "2025-arhivat"])
    wb_sales.save(sales_path)

    clients_path = folder / "clienti_master.xlsx"
    wb_clients = Workbook(write_only=True)
    ws_clients = wb_clients.create_sheet("Clienți")
    ws_clients.append(["cod_client", "denumire", "oraș", "segment", "camp_intern"])
    cities = ("Iași", "Cluj-Napoca", "Brașov", "Timișoara", "București")
    segments = ("Enterprise", "Mid-Market", "SME")
    for idx in range(1, client_rows + 1):
        ws_clients.append(
            [
                f"{idx:06d}",
                f"Compania {idx} SRL",
                cities[idx % len(cities)],
                segments[idx % len(segments)],
                "intern",
            ]
        )
    wb_clients.save(clients_path)
    return sales_path, clients_path


def main() -> None:
    tmp_root = Path(tempfile.mkdtemp(prefix="excel_pipeline_bench_"))
    try:
        ws = Workspace.at(tmp_root)
        inbox = ws.folder("inbox")
        ws.ensure_dirs()
        t0 = time.perf_counter()
        sales_path, clients_path = _build_large_workbooks(inbox)
        fixture_s = time.perf_counter() - t0

        # 1. Baseline: sequential openpyxl profile + read
        t0 = time.perf_counter()
        profile_path(sales_path, ws=ws, deep=True, engine="openpyxl")
        profile_path(clients_path, ws=ws, deep=True, engine="openpyxl")
        opx_profile_s = time.perf_counter() - t0

        t0 = time.perf_counter()
        read_table(
            sales_path, ws=ws, sheet="Facturi", text_columns=["cod_client"], engine="openpyxl"
        )
        read_table(
            clients_path, ws=ws, sheet="Clienți", text_columns=["cod_client"], engine="openpyxl"
        )
        opx_read_s = time.perf_counter() - t0

        # 2. New Pipeline: run-init + parallel batch_intake (calamine + deep profile + FTS5 index)
        t0 = time.perf_counter()
        run_info = init_run_workspace("centralizare_bench", ws=ws)
        summaries = batch_intake([sales_path, clients_path], ws=ws, max_workers=2)
        pipeline_intake_s = time.perf_counter() - t0

        # 3. Hybrid search latency
        t0 = time.perf_counter()
        hits_oras = search_catalog("oras", ws=ws)
        hits_val = search_catalog("valoare ron", ws=ws)
        search_ms = (time.perf_counter() - t0) * 1000.0

        # 4. Fast calamine read + filter + rationalize + multi-sheet styled report
        t0 = time.perf_counter()
        sales_id, clients_id = summaries[0]["source_id"], summaries[1]["source_id"]
        df_sales = read_table(sales_id, ws=ws, sheet="Facturi", text_columns=["cod_client"])
        df_clients = read_table(clients_id, ws=ws, sheet="Clienți", text_columns=["cod_client"])
        cal_read_s = time.perf_counter() - t0

        t0 = time.perf_counter()
        active_sales = select_rows(df_sales, "status", "ne", "Anulată")[
            ["id_factura", "cod_client", "status", "valoare_ron"]
        ]
        clean_clients = df_clients[["cod_client", "denumire", "oraș", "segment"]]
        merged = join_tables(
            active_sales, clean_clients, keys=["cod_client"], cardinality="many_to_one"
        )
        summary = aggregate(merged, by=["oraș", "segment"], values={"valoare_ron": "sum"})
        total_val = float(merged["valoare_ron"].sum())

        plan_path = Path(run_info["plan_path"])
        plan = json.loads(plan_path.read_text(encoding="utf-8"))
        plan["invariants"] = {
            "required_columns": {
                "Centralizat": ["id_factura", "cod_client", "denumire", "oraș", "valoare_ron"],
                "Sumar": ["oraș", "segment", "valoare_ron"],
            },
            "unique_keys": {"Centralizat": ["id_factura"], "Sumar": ["oraș", "segment"]},
            "expected_totals": {
                "Centralizat": {"valoare_ron": total_val},
                "Sumar": {"valoare_ron": total_val},
            },
        }
        plan_path.write_text(json.dumps(plan, ensure_ascii=False, indent=2), encoding="utf-8")

        output = write_report(
            {"Centralizat": merged, "Sumar": summary},
            name="centralizare_benchmark",
            ws=ws,
            input_ids=[sales_id, clients_id],
            style={
                "header_fill": "#1F4E78",
                "zebra_max_rows": 2000,
                "columns": {"valoare_ron": {"number_format": '#,##0.00 "RON"'}},
            },
            sheet_styles={
                "Sumar": {"title": "Sumar pe Oraș și Segment", "totals_row": ["valoare_ron"]}
            },
            audit={
                "scop": "Centralizare facturi active + clienți master",
                "filtre": ["status != Anulată"],
                "coloane_excluse": ["observatii_zgomot", "camp_intern"],
                "foi_ignorate": ["Arhiva_Veche"],
            },
            expected_totals={
                "Centralizat": {"valoare_ron": total_val},
                "Sumar": {"valoare_ron": total_val},
            },
            unique_keys={"Centralizat": ["id_factura"], "Sumar": ["oraș", "segment"]},
            text_columns={"Centralizat": ["cod_client"]},
        )
        build_report_s = time.perf_counter() - t0

        # 5. Independent audit
        t0 = time.perf_counter()
        verdict = audit_output(output.id, ws=ws, plan_path=plan_path)
        verify_s = time.perf_counter() - t0

        results = {
            "fixture_generation_s": round(fixture_s, 3),
            "baseline_openpyxl_profile_s": round(opx_profile_s, 3),
            "pipeline_batch_intake_calamine_s": round(pipeline_intake_s, 3),
            "profile_speedup_x": round(opx_profile_s / max(pipeline_intake_s, 1e-6), 2),
            "baseline_openpyxl_read_s": round(opx_read_s, 3),
            "pipeline_calamine_read_s": round(cal_read_s, 3),
            "read_speedup_x": round(opx_read_s / max(cal_read_s, 1e-6), 2),
            "hybrid_search_2_queries_ms": round(search_ms, 2),
            "search_top_hits": [
                hits_oras[0].column_name if hits_oras else None,
                hits_val[0].column_name if hits_val else None,
            ],
            "transform_and_write_report_s": round(build_report_s, 3),
            "independent_verify_s": round(verify_s, 3),
            "verify_ok": verdict["ok"],
            "centralized_rows": len(merged),
            "summary_rows": len(summary),
        }
        print(json.dumps(results, ensure_ascii=False, indent=2))
        if not verdict["ok"]:
            raise SystemExit(2)
    finally:
        shutil.rmtree(tmp_root, ignore_errors=True)


if __name__ == "__main__":
    main()
