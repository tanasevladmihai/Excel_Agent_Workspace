from __future__ import annotations

from pathlib import Path

import pandas as pd
import pytest
from openpyxl import load_workbook

from spreadsheet_workspace import Workspace, verify_output, write_report
from spreadsheet_workspace.models import SpreadsheetError


@pytest.fixture
def ws(tmp_path: Path) -> Workspace:
    return Workspace.at(tmp_path)


def test_write_report_defaults_multi_sheet_and_audit(ws: Workspace) -> None:
    centralizat = pd.DataFrame(
        {
            "cod_client": ["00101", "00102"],
            "client": ["Alpha SRL", "=HYPERLINK(\"evil\")"],
            "valoare": [1200.5, 2300.0],
        }
    )
    sumar = pd.DataFrame({"segment": ["Enterprise", "SME"], "total": [1200.5, 2300.0]})

    out = write_report(
        {"Centralizat": centralizat, "Sumar": sumar},
        name="raport_centralizat",
        ws=ws,
        input_ids=["src_a", "src_b"],
        audit={
            "scop": "Centralizare vânzări",
            "filtre": ["status != Anulată"],
            "coloane_excluse": ["observatii_interne"],
        },
        expected_totals={"Centralizat": {"valoare": 3500.5}, "Sumar": {"total": 3500.5}},
        unique_keys={"Centralizat": ["cod_client"], "Sumar": ["segment"]},
        text_columns={"Centralizat": ["cod_client"]},
    )

    assert out.path.is_file()
    assert verify_output(out.id, ws=ws)["ok"]
    wb = load_workbook(out.path)
    try:
        assert wb.sheetnames == ["Centralizat", "Sumar", "Audit"]
        ws_main = wb["Centralizat"]
        assert ws_main.freeze_panes == "A2"
        assert ws_main.auto_filter.ref == "A1:C3"
        assert ws_main["A1"].font.bold is True
        assert ws_main["A1"].fill.fgColor.rgb.endswith("1F4E78")
        assert ws_main["A2"].value == "00101"
        assert ws_main["A2"].number_format == "@"
        # Formula-like text is escaped safely.
        assert ws_main["B3"].value == "'=HYPERLINK(\"evil\")"
        assert wb["Audit"]["A1"].value == "Audit & Proveniență Raport"
    finally:
        wb.close()


def test_write_report_user_dictated_formatting_overrides(ws: Workspace) -> None:
    df = pd.DataFrame(
        {
            "cod": ["001", "002", "003"],
            "status": ["Activ", "Anulat", "Activ"],
            "suma": [100.0, 50.0, 250.0],
        }
    )
    user_style = {
        "font_name": "Arial",
        "font_size": 10,
        "header_fill": "#2E7D32",
        "header_font_color": "#FFFFFF",
        "title": "Raport Personalizat",
        "totals_row": ["suma"],
        "totals_label": "TOTAL GENERAL",
        "tab_color": "#2E7D32",
        "columns": {
            "cod": {"width": 16, "align": "center", "bold": True},
            "suma": {"number_format": '#,##0.00 "RON"', "width": 22},
        },
        "highlight_rules": [
            {
                "column": "status",
                "operator": "eq",
                "value": "Anulat",
                "fill": "#FCE4D6",
                "font_color": "#9C0006",
                "scope": "row",
            }
        ],
    }

    out = write_report(
        {"Date": df},
        name="custom_styled",
        ws=ws,
        style=user_style,
        text_columns={"Date": ["cod"]},
        expected_totals={"Date": {"suma": 400.0}},
    )

    wb = load_workbook(out.path)
    try:
        sheet = wb["Date"]
        assert sheet["A1"].value == "Raport Personalizat"
        # Header moved to row 2 because of title row.
        assert sheet["A2"].value == "cod"
        assert sheet["A2"].fill.fgColor.rgb.endswith("2E7D32")
        assert sheet["A2"].font.name == "Arial"
        assert sheet.freeze_panes == "A3"
        assert sheet.column_dimensions["A"].width == 16
        assert sheet["C3"].number_format == '#,##0.00 "RON"'
        # Row 4 corresponds to "Anulat" -> highlighted.
        assert sheet["B4"].fill.fgColor.rgb.endswith("FCE4D6")
        assert sheet["B4"].font.color.rgb.endswith("9C0006")
        # Row 6 is totals row.
        assert sheet["A6"].value == "TOTAL GENERAL"
        assert sheet["C6"].value == 400.0
    finally:
        wb.close()


def test_write_report_rejects_total_mismatch(ws: Workspace) -> None:
    df = pd.DataFrame({"cod": ["001"], "val": [10.0]})
    with pytest.raises(SpreadsheetError, match="total mismatch"):
        write_report(
            {"Date": df},
            name="bad_total",
            ws=ws,
            expected_totals={"Date": {"val": 999.0}},
        )
    assert not list(ws.folder("outputs").glob("*.xlsx"))
