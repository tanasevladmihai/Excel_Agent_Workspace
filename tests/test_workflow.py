from __future__ import annotations

import csv
import zipfile
from pathlib import Path

import pandas as pd
import pytest
from openpyxl import Workbook, load_workbook

from spreadsheet_workspace import (
    Workspace,
    aggregate,
    edit_workbook,
    import_file,
    join_tables,
    profile_path,
    read_table,
    recover_catalog,
    verify_catalog,
    verify_output,
    write_table,
)
from spreadsheet_workspace.cli import main
from spreadsheet_workspace.ingest import sha256_file
from spreadsheet_workspace.models import SpreadsheetError, UnsupportedWorkbook


@pytest.fixture
def ws(tmp_path: Path) -> Workspace:
    return Workspace.at(tmp_path)


def _csv(path: Path, rows: list[list[str]], delimiter: str = ";") -> None:
    with path.open("w", encoding="utf-8-sig", newline="") as stream:
        csv.writer(stream, delimiter=delimiter).writerows(rows)


def test_import_search_inspect_and_immutable_copy(ws: Workspace, tmp_path: Path) -> None:
    path = tmp_path / "vânzări.csv"
    _csv(path, [["cod", "oraș"], ["001", "Iași"], ["002", "Cluj"]])
    before = sha256_file(path)
    source = import_file(path, ws=ws)
    assert source.sha256 == before == sha256_file(source.path)
    assert read_table(source.id, ws=ws, text_columns=["cod"])["cod"].tolist() == ["001", "002"]
    assert profile_path(source.path, ws=ws)[0].row_count == 2
    assert import_file(path, ws=ws).id == source.id
    assert main(["--root", str(ws.root), "list", "oraș", "--json"]) == 0
    assert main(["--root", str(ws.root), "inspect", source.id, "--json"]) == 0
    assert sha256_file(path) == before


def test_join_aggregate_publish_verify_recover(ws: Workspace, tmp_path: Path) -> None:
    sales_path = tmp_path / "sales.csv"
    products_path = tmp_path / "products.csv"
    _csv(sales_path, [["cod", "qty"], ["001", "2"], ["001", "3"], ["002", "4"]])
    _csv(products_path, [["cod", "name"], ["001", "Ceai"], ["002", "Cafea"]])
    sales = import_file(sales_path, ws=ws)
    products = import_file(products_path, ws=ws)
    left = read_table(sales.id, ws=ws, text_columns=["cod"])
    right = read_table(products.id, ws=ws, text_columns=["cod"])
    joined = join_tables(left, right, keys=["cod"], cardinality="many_to_one")
    summary = aggregate(joined, by=["cod", "name"], values={"qty": "sum"})
    output = write_table(summary, name="sumar", ws=ws, input_ids=[sales.id, products.id])
    assert output.path.is_file()
    assert output.path.with_suffix(".xlsx.json").is_file()
    assert sorted(pd.read_excel(output.path)["qty"].tolist()) == [4, 5]
    assert verify_output(output.id, ws=ws)["ok"]
    assert verify_catalog(ws=ws)["ok"]
    ws.db.unlink()
    recovered = recover_catalog(ws=ws)
    assert recovered == {"sources_seen": 2, "outputs_seen": 1}
    assert verify_catalog(ws=ws)["ok"]


def test_formula_text_and_csv_quotes(ws: Workspace) -> None:
    frame = pd.DataFrame({"text": ["=1+1", "rând\nnou", 'un "citat"'], "id": ["001", "002", "003"]})
    output = write_table(frame, name="safe", fmt="csv", ws=ws)
    with output.path.open(encoding="utf-8-sig", newline="") as stream:
        rows = list(csv.DictReader(stream))
    assert rows[0]["text"] == "'=1+1"
    assert rows[1]["text"] == "rând\nnou"
    assert rows[2]["text"] == 'un "citat"'
    assert rows[0]["id"] == "001"


def test_join_guard_and_failed_export(ws: Workspace) -> None:
    left = pd.DataFrame({"key": [1, 1]})
    right = pd.DataFrame({"key": [1]})
    with pytest.raises(SpreadsheetError):
        join_tables(left, right, keys=["key"])
    with pytest.raises(SpreadsheetError):
        write_table(pd.DataFrame([[1, 2]], columns=["x", "x"]), name="bad", ws=ws)
    assert not list(ws.folder("outputs").glob("*.xlsx"))


def test_workbook_edit_and_unsupported_feature(ws: Workspace, tmp_path: Path) -> None:
    path = tmp_path / "book.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Date"
    sheet["A1"] = "original"
    sheet["B1"] = "keep"
    workbook.save(path)
    source = import_file(path, ws=ws)
    output = edit_workbook(
        source.id,
        ws=ws,
        changes=[{"sheet": "Date", "cell": "A1", "value": "nou", "bold": True}],
        create_sheets=["Sumar"],
    )
    edited = load_workbook(output.path)
    assert edited["Date"]["A1"].value == "nou"
    assert edited["Date"]["A1"].font.bold
    assert edited["Date"]["B1"].value == "keep"
    assert "Sumar" in edited
    edited.close()
    assert load_workbook(path).active["A1"].value == "original"
    unsafe = tmp_path / "unsafe.xlsx"
    with zipfile.ZipFile(path) as original, zipfile.ZipFile(unsafe, "w") as altered:
        for item in original.infolist():
            altered.writestr(item, original.read(item.filename))
        altered.writestr("xl/charts/chart1.xml", "<chart/>")
    with pytest.raises(UnsupportedWorkbook):
        edit_workbook(unsafe, ws=ws, changes=[])


def test_csv_ambiguity_and_missing_output(ws: Workspace, tmp_path: Path) -> None:
    path = tmp_path / "one_column.csv"
    path.write_text("name\nAna\n", encoding="utf-8")
    with pytest.raises(SpreadsheetError, match="delimiter"):
        import_file(path, ws=ws)
    source = import_file(path, ws=ws, delimiter=",")
    assert source.path.is_file()
    frame = pd.DataFrame({"a": [1]})
    output = write_table(frame, name="one", ws=ws)
    output.path.unlink()
    assert not verify_output(output.id, ws=ws)["ok"]
    assert not verify_catalog(ws=ws)["ok"]


def test_totals_and_replacement_backup(ws: Workspace, tmp_path: Path) -> None:
    target = tmp_path / "report.csv"
    target.write_text("old result", encoding="utf-8")
    frame = pd.DataFrame({"cod": ["001", "002"], "amount": [3, 4]})
    with pytest.raises(SpreadsheetError, match="total mismatch"):
        write_table(frame, name="report", fmt="csv", ws=ws, expected_totals={"amount": 10})
    assert target.read_text(encoding="utf-8") == "old result"
    result = write_table(
        frame,
        name="report",
        fmt="csv",
        ws=ws,
        destination=target,
        replace=True,
        expected_totals={"amount": 7},
        unique_keys=["cod"],
    )
    assert result.path == target
    backup = Path(result.validation["backup_path"])
    assert backup.read_text(encoding="utf-8") == "old result"
    assert verify_output(result.id, ws=ws)["ok"]


def test_formula_is_preserved_without_claiming_calculation(ws: Workspace, tmp_path: Path) -> None:
    path = tmp_path / "formula.xlsx"
    workbook = Workbook()
    workbook.active["A1"] = "=SUM(1,2)"
    workbook.save(path)
    result = edit_workbook(path, ws=ws, changes=[{"sheet": "Sheet", "cell": "A2", "value": "text"}])
    with_formula = load_workbook(result.path, data_only=False)
    cached = load_workbook(result.path, data_only=True)
    assert with_formula.active["A1"].value == "=SUM(1,2)"
    assert cached.active["A1"].value is None
    with_formula.close()
    cached.close()


def test_interrupted_publication_keeps_source(
    ws: Workspace, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    import spreadsheet_workspace.publish as publishing

    source_path = tmp_path / "input.csv"
    _csv(source_path, [["id", "value"], ["001", "7"]])
    source = import_file(source_path, ws=ws)
    original_hash = sha256_file(source_path)

    def fail_move(_source: Path, _target: Path) -> None:
        raise OSError("simulated interruption")

    monkeypatch.setattr(publishing.os, "replace", fail_move)
    with pytest.raises(OSError, match="simulated interruption"):
        write_table(pd.DataFrame({"id": ["001"]}), name="interrupted", ws=ws)
    assert sha256_file(source_path) == original_hash
    assert sha256_file(source.path) == original_hash
    assert not list(ws.folder("outputs").glob("*.xlsx"))
