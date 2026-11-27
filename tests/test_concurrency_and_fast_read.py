from __future__ import annotations

import csv
import sqlite3
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import pandas as pd
import pytest
from openpyxl import Workbook

from spreadsheet_workspace import (
    Workspace,
    import_file,
    import_files,
    profile_path,
    read_table,
    verify_catalog,
    verify_output,
    write_table,
)
from spreadsheet_workspace.catalog import SCHEMA_VERSION, ensure_schema, list_sources
from spreadsheet_workspace.models import SpreadsheetError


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


def _make_csv(path: Path, rows: list[list[str]], delimiter: str = ";") -> None:
    with path.open("w", encoding="utf-8-sig", newline="") as stream:
        csv.writer(stream, delimiter=delimiter).writerows(rows)


def test_concurrent_duplicate_import_is_idempotent(ws: Workspace, tmp_path: Path) -> None:
    path = tmp_path / "shared.xlsx"
    _make_xlsx(
        path,
        {
            "Vanzari": [
                ["cod_produs", "produs", "valoare"],
                ["001", "Ceai", 10.5],
                ["002", "Cafea", 25.0],
            ]
        },
    )

    with ThreadPoolExecutor(max_workers=8) as pool:
        futures = [pool.submit(import_file, path, ws=ws) for _ in range(8)]
        records = [f.result() for f in futures]

    ids = {r.id for r in records}
    assert len(ids) == 1
    source_dirs = [p for p in ws.folder("sources").iterdir() if p.is_dir()]
    assert len(source_dirs) == 1
    assert verify_catalog(ws=ws)["ok"]


def test_parallel_batch_import_and_concurrent_reads(ws: Workspace, tmp_path: Path) -> None:
    paths: list[Path] = []
    for idx in range(6):
        if idx % 2 == 0:
            p = tmp_path / f"batch_{idx}.xlsx"
            _make_xlsx(
                p,
                {
                    "Date": [
                        ["cod", "nume", "suma"],
                        [f"00{idx}1", f"Articol {idx}", idx * 10 + 1],
                        [f"00{idx}2", f"Articol {idx}b", idx * 10 + 2],
                    ]
                },
            )
        else:
            p = tmp_path / f"batch_{idx}.csv"
            _make_csv(
                p,
                [
                    ["cod", "nume", "suma"],
                    [f"00{idx}1", f"CSV {idx}", str(idx * 5)],
                ],
            )
        paths.append(p)

    # Mix parallel imports with concurrent catalog reads.
    def reader_loop() -> int:
        seen = 0
        for _ in range(15):
            seen += len(list_sources(ws))
        return seen

    with ThreadPoolExecutor(max_workers=4) as reader_pool:
        reader_futures = [reader_pool.submit(reader_loop) for _ in range(3)]
        records = import_files(paths, ws=ws, max_workers=4)
        for rf in reader_futures:
            assert rf.result() >= 0

    assert len(records) == 6
    assert [r.original_name for r in records] == [p.name for p in paths]
    assert len(list_sources(ws)) == 6
    assert verify_catalog(ws=ws)["ok"]


def test_concurrent_publish_outputs_no_tmp_collision(ws: Workspace) -> None:
    def publish_one(idx: int) -> str:
        frame = pd.DataFrame({"cod": [f"00{idx}", f"01{idx}"], "val": [idx + 1, idx + 2]})
        out = write_table(frame, name=f"raport_{idx}", ws=ws)
        return out.id

    with ThreadPoolExecutor(max_workers=6) as pool:
        output_ids = [f.result() for f in [pool.submit(publish_one, i) for i in range(6)]]

    assert len(set(output_ids)) == 6
    for oid in output_ids:
        assert verify_output(oid, ws=ws)["ok"]
    assert verify_catalog(ws=ws)["ok"]


def test_calamine_and_openpyxl_parity_with_deep_profile(ws: Workspace, tmp_path: Path) -> None:
    path = tmp_path / "deep.xlsx"
    _make_xlsx(
        path,
        {
            "Contracte": [
                ["cod_client", "oras", "valoare", "observatii"],
                ["00123", "Iași", 100.5, "Activ"],
                ["00456", "Cluj", 250.0, None],
                ["00789", "Iași", 150.0, "Prioritar"],
            ]
        },
    )

    prof_cal = profile_path(path, ws=ws, deep=True, engine="calamine")
    prof_opx = profile_path(path, ws=ws, deep=True, engine="openpyxl")

    assert len(prof_cal) == len(prof_opx) == 1
    assert prof_cal[0].columns == prof_opx[0].columns
    assert prof_cal[0].row_count == prof_opx[0].row_count == 3

    cols_by_name = {c.name: c for c in prof_cal[0].column_profiles}
    assert cols_by_name["cod_client"].has_leading_zeros is True
    assert cols_by_name["cod_client"].is_unique is True
    assert cols_by_name["cod_client"].inferred_type == "text"
    assert cols_by_name["oras"].distinct_count == 2
    assert cols_by_name["oras"].is_unique is False
    assert cols_by_name["valoare"].inferred_type == "float"
    assert cols_by_name["valoare"].min_value == "100.5"
    assert cols_by_name["valoare"].max_value == "250.0"
    assert cols_by_name["observatii"].null_count == 1
    assert cols_by_name["observatii"].non_null_count == 2

    df_cal = read_table(path, ws=ws, text_columns=["cod_client"], engine="calamine")
    df_opx = read_table(path, ws=ws, text_columns=["cod_client"], engine="openpyxl")
    assert df_cal["cod_client"].tolist() == ["00123", "00456", "00789"]
    assert df_cal["cod_client"].tolist() == df_opx["cod_client"].tolist()
    assert float(df_cal["valoare"].sum()) == pytest.approx(float(df_opx["valoare"].sum()))


def test_calamine_rejects_duplicate_headers(ws: Workspace, tmp_path: Path) -> None:
    path = tmp_path / "dup.xlsx"
    _make_xlsx(path, {"Date": [["cod", "cod"], ["001", "002"]]})
    with pytest.raises(SpreadsheetError, match="Duplicate column names"):
        read_table(path, ws=ws, engine="calamine")


def test_schema_migration_v1_to_v2_preserves_data(ws: Workspace) -> None:
    ws.ensure_dirs()
    db = sqlite3.connect(ws.db)
    db.executescript(
        """
        CREATE TABLE sources (
          id TEXT PRIMARY KEY, path TEXT NOT NULL UNIQUE, original_name TEXT NOT NULL,
          sha256 TEXT NOT NULL UNIQUE, size INTEGER NOT NULL, imported_at TEXT NOT NULL,
          format TEXT NOT NULL, encoding TEXT, delimiter TEXT
        );
        CREATE TABLE origins (
          source_id TEXT NOT NULL REFERENCES sources(id), original_path TEXT NOT NULL,
          imported_at TEXT NOT NULL, UNIQUE(source_id, original_path)
        );
        CREATE TABLE sheets (
          source_id TEXT NOT NULL REFERENCES sources(id), name TEXT NOT NULL,
          columns_json TEXT NOT NULL, row_count INTEGER NOT NULL,
          warnings_json TEXT NOT NULL, PRIMARY KEY(source_id, name)
        );
        CREATE TABLE outputs (
          id TEXT PRIMARY KEY, path TEXT NOT NULL UNIQUE, sha256 TEXT NOT NULL,
          created_at TEXT NOT NULL, format TEXT NOT NULL, operation TEXT NOT NULL,
          input_ids_json TEXT NOT NULL, parameters_json TEXT NOT NULL,
          validation_json TEXT NOT NULL, sidecar_path TEXT NOT NULL
        );
        PRAGMA user_version=1;
        """
    )
    db.commit()
    db.close()

    ensure_schema(ws)
    check = sqlite3.connect(ws.db)
    try:
        assert check.execute("PRAGMA user_version").fetchone()[0] == SCHEMA_VERSION
        tables = {
            row[0] for row in check.execute("SELECT name FROM sqlite_master WHERE type='table'")
        }
        assert "column_profiles" in tables
        assert "catalog_fts" in tables
    finally:
        check.close()
