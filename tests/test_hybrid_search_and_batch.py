from __future__ import annotations

import json
from pathlib import Path

import pytest
from openpyxl import Workbook

from spreadsheet_workspace import (
    Workspace,
    batch_intake,
    get_source_summary,
    init_run_workspace,
    recover_catalog,
    search_catalog,
)
from spreadsheet_workspace.cli import main


@pytest.fixture
def ws(tmp_path: Path) -> Workspace:
    return Workspace.at(tmp_path)


def _make_xlsx(path: Path, sheets: dict[str, list[list[object]]]) -> None:
    book = Workbook()
    first = True
    for name, rows in sheets.items():
        ws_sheet = book.active if first else book.create_sheet(name)
        ws_sheet.title = name
        first = False
        for row in rows:
            ws_sheet.append(row)
    book.save(path)


def _seed_two_workbooks(tmp_path: Path) -> list[Path]:
    sales_wb = tmp_path / "vânzări_2026.xlsx"
    _make_xlsx(
        sales_wb,
        {
            "Facturi": [
                ["cod_client", "oraș", "valoare_ron", "status_factură"],
                ["00101", "Iași", 1250.5, "Încasată"],
                ["00102", "Cluj-Napoca", 3400.0, "Neîncasată"],
                ["00103", "Brașov", 890.0, "Anulată"],
            ],
            "Note": [
                ["cod_nota", "descriere"],
                ["N1", "Reducerile de primăvară se aplică doar clienților activi"],
            ],
        },
    )

    clients_wb = tmp_path / "clienți_master.xlsx"
    _make_xlsx(
        clients_wb,
        {
            "CatalogClienți": [
                ["cod_client", "denumire_firmă", "județ", "segment"],
                ["00101", "Moldova Tech SRL", "Iași", "Enterprise"],
                ["00102", "Transilvania Retail SA", "Cluj", "SME"],
                ["00103", "Carpați Logistics SRL", "Brașov", "Enterprise"],
            ]
        },
    )
    return [sales_wb, clients_wb]


def test_batch_intake_and_source_summary(ws: Workspace, tmp_path: Path) -> None:
    paths = _seed_two_workbooks(tmp_path)
    summaries = batch_intake(paths, ws=ws, max_workers=2)
    assert len(summaries) == 2
    assert summaries[0]["file_name"] == "vânzări_2026.xlsx"
    assert len(summaries[0]["sheets"]) == 2
    facturi = summaries[0]["sheets"][0]
    assert facturi["sheet"] == "Facturi"
    assert "cod_client" in facturi["leading_zero_columns"]
    assert "cod_client" in facturi["candidate_keys"]

    # Direct catalog summary lookup matches batch summary without re-reading disk.
    fetched = get_source_summary(summaries[1]["source_id"], ws=ws)
    assert fetched["file_name"] == "clienți_master.xlsx"
    assert fetched["sheets"][0]["row_count"] == 3


def test_hybrid_search_diacritics_filters_and_retrieval_quality(
    ws: Workspace, tmp_path: Path
) -> None:
    paths = _seed_two_workbooks(tmp_path)
    summaries = batch_intake(paths, ws=ws)
    sales_id = summaries[0]["source_id"]

    # Diacritic-insensitive search ("oras" -> "oraș", "factura" -> "status_factură").
    oras_hits = search_catalog("oras", ws=ws)
    assert oras_hits
    assert oras_hits[0].column_name == "oraș"

    # Metadata filtering restricts strictly to requested source, sheet, and data type.
    filtered = search_catalog("cod_client", ws=ws, source_id=sales_id, data_type="text")
    assert filtered
    assert all(h.source_id == sales_id and h.inferred_type == "text" for h in filtered)
    assert filtered[0].column_name == "cod_client"
    assert filtered[0].has_leading_zeros is True

    sheet_filtered = search_catalog(
        "cod_client", ws=ws, source_id=sales_id, sheet="Facturi", data_type="text"
    )
    assert len(sheet_filtered) == 1
    assert sheet_filtered[0].column_name == "cod_client"

    # Special FTS5 characters never crash search.
    safe_hits = search_catalog('valoare* ("RON") -test:', ws=ws)
    assert any(h.column_name == "valoare_ron" for h in safe_hits)
    assert search_catalog("   ***   ", ws=ws) == []

    # Retrieval evaluation benchmark (precision@3 and recall@3 checkpoint).
    eval_cases = [
        ("valoare_ron", {("Facturi", "valoare_ron")}),
        ("status factura", {("Facturi", "status_factură")}),
        ("Enterprise", {("CatalogClienți", "segment")}),
        ("Moldova Tech", {("CatalogClienți", "denumire_firmă")}),
        ("judet", {("CatalogClienți", "județ")}),
        ("cod_client", {("Facturi", "cod_client"), ("CatalogClienți", "cod_client")}),
    ]
    recalls: list[float] = []
    precisions_at_2: list[float] = []
    for query, expected_pairs in eval_cases:
        results = search_catalog(query, ws=ws, top_k=3)
        returned_top3 = {(r.sheet, r.column_name) for r in results}
        returned_top2 = {(r.sheet, r.column_name) for r in results[:2]}
        recalls.append(len(expected_pairs & returned_top3) / len(expected_pairs))
        precisions_at_2.append(
            len(expected_pairs & returned_top2) / max(1, min(2, len(expected_pairs)))
        )

    assert sum(recalls) / len(recalls) >= 0.9
    assert sum(precisions_at_2) / len(precisions_at_2) >= 0.8


def test_recover_catalog_rebuilds_fts_index(ws: Workspace, tmp_path: Path) -> None:
    paths = _seed_two_workbooks(tmp_path)
    batch_intake(paths, ws=ws)
    ws.db.unlink()
    recovered = recover_catalog(ws=ws)
    assert recovered["sources_seen"] == 2
    hits = search_catalog("denumire firma", ws=ws)
    assert hits and hits[0].column_name == "denumire_firmă"


def test_cli_batch_intake_search_and_run_init(
    ws: Workspace, tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    paths = _seed_two_workbooks(tmp_path)
    rc = main(
        ["--root", str(ws.root), "batch-intake", str(paths[0]), str(paths[1]), "--json"]
    )
    assert rc == 0
    payload = json.loads(capsys.readouterr().out)
    assert len(payload) == 2

    rc_search = main(["--root", str(ws.root), "search", "Enterprise", "--json"])
    assert rc_search == 0
    search_payload = json.loads(capsys.readouterr().out)
    assert search_payload[0]["column_name"] == "segment"

    run_info = init_run_workspace("centralizare_vanzari", ws=ws)
    assert Path(run_info["plan_path"]).is_file()
    assert Path(run_info["profiles_dir"]).is_dir()
    assert Path(run_info["scripts_dir"]).is_dir()

    rc_run = main(["--root", str(ws.root), "run-init", "--name", "cli_test", "--json"])
    assert rc_run == 0
    run_payload = json.loads(capsys.readouterr().out)
    assert Path(run_payload["plan_path"]).is_file()
