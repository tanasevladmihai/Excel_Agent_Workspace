"""Multi-sheet Excel report builder with executive defaults and user-dictated styling."""

from __future__ import annotations

import uuid
from collections.abc import Mapping
from datetime import UTC, date, datetime
from pathlib import Path
from typing import Any

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .config import Workspace
from .models import OutputRecord, SpreadsheetError
from .publish import _escape_formula_text, _publish
from .tables import validate_table

DEFAULT_STYLE: dict[str, Any] = {
    "font_name": "Calibri",
    "font_size": 11,
    "header_fill": "1F4E78",
    "header_font_color": "FFFFFF",
    "header_font_size": 11,
    "header_bold": True,
    "header_height": 24,
    "title_fill": "D9E1F2",
    "title_font_color": "1F4E78",
    "title_font_size": 14,
    "zebra_fill": "F4F7FA",
    "zebra_max_rows": 5000,
    "border_color": "D9E1F2",
    "freeze_panes": "auto",
    "auto_filter": True,
    "autofit_columns": True,
    "min_col_width": 10,
    "max_col_width": 48,
    "totals_row": False,
    "totals_label": "TOTAL",
    "totals_fill": "E9EDF4",
    "tab_color": None,
    "title": None,
    "subtitle": None,
    "columns": {},
    "highlight_rules": [],
}


def _clean_hex(color: str | None) -> str | None:
    if not color:
        return None
    cleaned = color.strip().lstrip("#").upper()
    if len(cleaned) == 6 and all(ch in "0123456789ABCDEF" for ch in cleaned):
        return cleaned
    raise SpreadsheetError(f"Invalid hex color in style spec: {color}")


def _merge_style(
    base: Mapping[str, Any] | None, override: Mapping[str, Any] | None
) -> dict[str, Any]:
    merged = dict(DEFAULT_STYLE)
    for layer in (base, override):
        if not layer:
            continue
        for key, value in layer.items():
            if key == "columns" and isinstance(value, Mapping):
                cols = {k: dict(v) for k, v in merged.get("columns", {}).items()}
                for col_name, col_spec in value.items():
                    cols[col_name] = {**cols.get(col_name, {}), **dict(col_spec)}
                merged["columns"] = cols
            elif key == "highlight_rules" and isinstance(value, list):
                merged["highlight_rules"] = list(value)
            else:
                merged[key] = value
    return merged


def _matches_rule(cell_value: Any, operator: str, target: Any) -> bool:
    if cell_value is None or (isinstance(cell_value, float) and pd.isna(cell_value)):
        return False
    if operator == "eq":
        return cell_value == target or str(cell_value) == str(target)
    if operator == "ne":
        return cell_value != target and str(cell_value) != str(target)
    if operator == "contains":
        return str(target).lower() in str(cell_value).lower()
    try:
        lhs = float(cell_value)
        rhs = float(target)
    except (TypeError, ValueError):
        return False
    if operator == "gt":
        return lhs > rhs
    if operator == "ge":
        return lhs >= rhs
    if operator == "lt":
        return lhs < rhs
    if operator == "le":
        return lhs <= rhs
    raise SpreadsheetError(f"Unsupported highlight operator: {operator}")


def _default_number_format(series: pd.Series, *, is_text: bool) -> str | None:
    if is_text:
        return "@"
    if pd.api.types.is_integer_dtype(series):
        return "#,##0"
    if pd.api.types.is_float_dtype(series):
        return "#,##0.00"
    if pd.api.types.is_datetime64_any_dtype(series):
        return "yyyy-mm-dd"
    return None


def _to_excel_value(value: Any, *, is_text: bool) -> Any:
    if value is None or (not isinstance(value, str) and pd.isna(value)):
        return None
    if is_text:
        return str(value)
    if isinstance(value, pd.Timestamp):
        return value.to_pydatetime().replace(tzinfo=None)
    if isinstance(value, (datetime, date, bool, int, float, str)):
        return value
    return str(value)


def _write_styled_sheet(
    workbook: Workbook,
    sheet_name: str,
    frame: pd.DataFrame,
    *,
    spec: dict[str, Any],
    text_cols: set[str],
) -> dict[str, Any]:
    worksheet = workbook.create_sheet(title=sheet_name)
    tab_color = _clean_hex(spec.get("tab_color"))
    if tab_color:
        worksheet.sheet_properties.tabColor = tab_color

    font_name = str(spec["font_name"])
    font_size = int(spec["font_size"])
    header_fill_hex = _clean_hex(spec.get("header_fill"))
    header_font_hex = _clean_hex(spec.get("header_font_color")) or "FFFFFF"
    zebra_fill_hex = _clean_hex(spec.get("zebra_fill"))
    border_hex = _clean_hex(spec.get("border_color"))
    totals_fill_hex = _clean_hex(spec.get("totals_fill"))

    thin_side = Side(style="thin", color=border_hex) if border_hex else None
    cell_border = (
        Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
        if thin_side
        else None
    )
    header_font = Font(
        name=font_name,
        size=int(spec["header_font_size"]),
        bold=bool(spec["header_bold"]),
        color=header_font_hex,
    )
    header_fill = (
        PatternFill(fill_type="solid", fgColor=header_fill_hex) if header_fill_hex else None
    )
    zebra_fill = PatternFill(fill_type="solid", fgColor=zebra_fill_hex) if zebra_fill_hex else None
    body_font = Font(name=font_name, size=font_size)

    columns = list(frame.columns)
    num_cols = max(1, len(columns))
    current_row = 1

    if spec.get("title"):
        title_fill_hex = _clean_hex(spec.get("title_fill"))
        title_font_hex = _clean_hex(spec.get("title_font_color")) or "1F4E78"
        cell = worksheet.cell(row=current_row, column=1, value=str(spec["title"]))
        cell.font = Font(
            name=font_name, size=int(spec["title_font_size"]), bold=True, color=title_font_hex
        )
        if title_fill_hex:
            cell.fill = PatternFill(fill_type="solid", fgColor=title_fill_hex)
        cell.alignment = Alignment(vertical="center", horizontal="left")
        if num_cols > 1:
            worksheet.merge_cells(
                start_row=current_row, start_column=1, end_row=current_row, end_column=num_cols
            )
        worksheet.row_dimensions[current_row].height = 28
        current_row += 1

    if spec.get("subtitle"):
        sub_cell = worksheet.cell(row=current_row, column=1, value=str(spec["subtitle"]))
        sub_cell.font = Font(
            name=font_name, size=max(9, font_size - 1), italic=True, color="595959"
        )
        if num_cols > 1:
            worksheet.merge_cells(
                start_row=current_row, start_column=1, end_row=current_row, end_column=num_cols
            )
        current_row += 1

    header_row = current_row
    col_specs: dict[str, dict[str, Any]] = spec.get("columns", {})
    col_widths: list[int] = [len(str(col)) + 4 for col in columns]

    for col_idx, col_name in enumerate(columns, start=1):
        cell = worksheet.cell(row=header_row, column=col_idx, value=str(col_name))
        cell.font = header_font
        if header_fill:
            cell.fill = header_fill
        if cell_border:
            cell.border = cell_border
        align_h = col_specs.get(col_name, {}).get("align", "left")
        cell.alignment = Alignment(horizontal=align_h, vertical="center", wrap_text=True)
    worksheet.row_dimensions[header_row].height = int(spec["header_height"])

    col_formats: list[str | None] = []
    col_alignments: list[Alignment] = []
    col_fonts: list[Font] = []
    col_fills: list[PatternFill | None] = []
    for col_name in columns:
        c_spec = col_specs.get(col_name, {})
        is_text = col_name in text_cols
        fmt = c_spec.get("number_format")
        if fmt is None:
            fmt = _default_number_format(frame[col_name], is_text=is_text)
        col_formats.append(fmt)
        default_align = (
            "right" if (not is_text and pd.api.types.is_numeric_dtype(frame[col_name])) else "left"
        )
        col_alignments.append(
            Alignment(horizontal=c_spec.get("align", default_align), vertical="center")
        )
        c_color = _clean_hex(c_spec.get("font_color"))
        if c_spec.get("bold") or c_color:
            col_fonts.append(
                Font(
                    name=font_name,
                    size=font_size,
                    bold=bool(c_spec.get("bold", False)),
                    color=c_color or "000000",
                )
            )
        else:
            col_fonts.append(body_font)
        c_fill_hex = _clean_hex(c_spec.get("fill"))
        col_fills.append(PatternFill(fill_type="solid", fgColor=c_fill_hex) if c_fill_hex else None)

    escaped = _escape_formula_text(frame)
    use_zebra = zebra_fill is not None and len(escaped) <= int(spec["zebra_max_rows"])
    rules: list[dict[str, Any]] = spec.get("highlight_rules", [])
    col_index_map = {col_name: idx for idx, col_name in enumerate(columns)}

    data_start_row = header_row + 1
    records = escaped.itertuples(index=False, name=None)
    for row_offset, row_values in enumerate(records):
        excel_row = data_start_row + row_offset
        row_rule_fill: PatternFill | None = None
        row_rule_font: Font | None = None
        cell_rule_overrides: dict[int, tuple[PatternFill | None, Font | None]] = {}

        for rule in rules:
            r_col = rule.get("column")
            if r_col not in col_index_map:
                continue
            r_idx = col_index_map[r_col]
            if _matches_rule(row_values[r_idx], str(rule.get("operator", "eq")), rule.get("value")):
                r_fill_hex = _clean_hex(rule.get("fill"))
                r_font_hex = _clean_hex(rule.get("font_color"))
                r_fill = PatternFill(fill_type="solid", fgColor=r_fill_hex) if r_fill_hex else None
                r_font = (
                    Font(
                        name=font_name,
                        size=font_size,
                        bold=bool(rule.get("bold", False)),
                        color=r_font_hex or "000000",
                    )
                    if (r_font_hex or rule.get("bold"))
                    else None
                )
                if rule.get("scope", "row") == "cell":
                    cell_rule_overrides[r_idx] = (r_fill, r_font)
                else:
                    row_rule_fill = r_fill or row_rule_fill
                    row_rule_font = r_font or row_rule_font

        is_zebra_row = use_zebra and (row_offset % 2 == 1)
        for col_idx, raw_val in enumerate(row_values):
            col_name = columns[col_idx]
            val = _to_excel_value(raw_val, is_text=col_name in text_cols)
            cell = worksheet.cell(row=excel_row, column=col_idx + 1, value=val)
            cell.alignment = col_alignments[col_idx]
            if col_formats[col_idx]:
                cell.number_format = col_formats[col_idx]
            if cell_border:
                cell.border = cell_border

            override_fill, override_font = cell_rule_overrides.get(col_idx, (None, None))
            cell.font = override_font or row_rule_font or col_fonts[col_idx]
            chosen_fill = override_fill or row_rule_fill or col_fills[col_idx]
            if chosen_fill is not None:
                cell.fill = chosen_fill
            elif is_zebra_row and zebra_fill is not None:
                cell.fill = zebra_fill

            if val is not None and row_offset < 500:
                text_len = len(str(val)) + 3
                if text_len > col_widths[col_idx]:
                    col_widths[col_idx] = text_len

    data_end_row = data_start_row + len(escaped) - 1
    has_totals = False
    totals_row_cfg = spec.get("totals_row", False)
    if totals_row_cfg and len(escaped) > 0:
        has_totals = True
        totals_row_idx = data_end_row + 1
        target_cols = (
            set(totals_row_cfg)
            if isinstance(totals_row_cfg, (list, tuple, set))
            else {
                c for c in columns if c not in text_cols and pd.api.types.is_numeric_dtype(frame[c])
            }
        )
        totals_fill = (
            PatternFill(fill_type="solid", fgColor=totals_fill_hex) if totals_fill_hex else None
        )
        totals_font = Font(name=font_name, size=font_size, bold=True)
        for col_idx, col_name in enumerate(columns, start=1):
            cell = worksheet.cell(row=totals_row_idx, column=col_idx)
            if col_idx == 1 and col_name not in target_cols:
                cell.value = str(spec["totals_label"])
            elif col_name in target_cols:
                cell.value = float(pd.to_numeric(frame[col_name], errors="coerce").sum())
                if col_formats[col_idx - 1]:
                    cell.number_format = col_formats[col_idx - 1]
                cell.alignment = Alignment(horizontal="right", vertical="center")
            cell.font = totals_font
            if totals_fill:
                cell.fill = totals_fill
            if cell_border:
                cell.border = cell_border

    if spec.get("auto_filter") and columns:
        last_col_letter = get_column_letter(len(columns))
        filter_end = max(header_row, data_end_row)
        worksheet.auto_filter.ref = f"A{header_row}:{last_col_letter}{filter_end}"

    freeze = spec.get("freeze_panes")
    if freeze == "auto":
        worksheet.freeze_panes = f"A{header_row + 1}"
    elif isinstance(freeze, str) and freeze:
        worksheet.freeze_panes = freeze

    if spec.get("autofit_columns", True):
        min_w = float(spec["min_col_width"])
        max_w = float(spec["max_col_width"])
        for col_idx, col_name in enumerate(columns, start=1):
            explicit_w = col_specs.get(col_name, {}).get("width")
            width = (
                float(explicit_w)
                if explicit_w is not None
                else min(max(col_widths[col_idx - 1], min_w), max_w)
            )
            worksheet.column_dimensions[get_column_letter(col_idx)].width = width

    return {
        "header_row": header_row,
        "data_start_row": data_start_row,
        "data_rows": len(escaped),
        "has_totals_row": has_totals,
        "columns": columns,
    }


def _write_audit_sheet(
    workbook: Workbook,
    sheet_name: str,
    *,
    audit: Mapping[str, Any],
    sheet_meta: Mapping[str, dict[str, Any]],
    input_ids: list[str],
    style_spec: dict[str, Any],
) -> None:
    rows: list[dict[str, str]] = [
        {
            "Secțiune": "Metadate",
            "Cheie": "Generat la (UTC)",
            "Valoare": datetime.now(UTC).isoformat(),
        },
        {
            "Secțiune": "Metadate",
            "Cheie": "Surse (ID-uri)",
            "Valoare": ", ".join(input_ids) or "N/A",
        },
    ]
    for s_name, meta in sheet_meta.items():
        rows.append(
            {
                "Secțiune": "Foi generate",
                "Cheie": s_name,
                "Valoare": f"{meta['data_rows']} rânduri, {len(meta['columns'])} coloane",
            }
        )
    for key, value in audit.items():
        if isinstance(value, (list, tuple)):
            formatted = "; ".join(str(item) for item in value)
        elif isinstance(value, Mapping):
            formatted = "; ".join(f"{k}={v}" for k, v in value.items())
        else:
            formatted = str(value)
        rows.append({"Secțiune": "Raționalizare & Audit", "Cheie": str(key), "Valoare": formatted})

    audit_df = pd.DataFrame(rows)
    audit_style = _merge_style(
        style_spec,
        {
            "title": "Audit & Proveniență Raport",
            "totals_row": False,
            "columns": {
                "Secțiune": {"width": 24, "bold": True},
                "Cheie": {"width": 28},
                "Valoare": {"width": 64},
            },
        },
    )
    _write_styled_sheet(
        workbook, sheet_name, audit_df, spec=audit_style, text_cols={"Secțiune", "Cheie", "Valoare"}
    )


def write_report(
    sheets: Mapping[str, pd.DataFrame],
    *,
    name: str,
    ws: Workspace | None = None,
    input_ids: list[str] | None = None,
    parameters: dict[str, Any] | None = None,
    destination: str | Path | None = None,
    replace: bool = False,
    style: dict[str, Any] | None = None,
    sheet_styles: Mapping[str, dict[str, Any]] | None = None,
    audit: dict[str, Any] | None = None,
    audit_sheet_name: str = "Audit",
    expected_totals: Mapping[str, Mapping[str, float]] | None = None,
    unique_keys: Mapping[str, list[str]] | None = None,
    text_columns: Mapping[str, list[str]] | None = None,
) -> OutputRecord:
    """Build, validate on reopen, and atomically publish a formatted multi-sheet XLSX report."""
    ws = ws or Workspace.at()
    ws.ensure_dirs()
    if not sheets:
        raise SpreadsheetError("At least one sheet DataFrame is required")
    if audit is not None and audit_sheet_name in sheets:
        raise SpreadsheetError(f"Audit sheet name collides with data sheet: {audit_sheet_name}")

    expected_validations: dict[str, dict[str, Any]] = {}
    for sheet_name, frame in sheets.items():
        uk = (unique_keys or {}).get(sheet_name)
        expected_validations[sheet_name] = validate_table(frame, unique_keys=uk)

    workbook = Workbook()
    # Remove default blank sheet before adding named report tabs.
    workbook.remove(workbook.active)

    sheet_meta: dict[str, dict[str, Any]] = {}
    base_style = _merge_style(style, None)
    for sheet_name, frame in sheets.items():
        merged_spec = _merge_style(base_style, (sheet_styles or {}).get(sheet_name))
        t_cols = set((text_columns or {}).get(sheet_name, []))
        sheet_meta[sheet_name] = _write_styled_sheet(
            workbook, sheet_name, frame, spec=merged_spec, text_cols=t_cols
        )

    expected_sheet_names = list(sheets.keys())
    if audit is not None:
        _write_audit_sheet(
            workbook,
            audit_sheet_name,
            audit=audit,
            sheet_meta=sheet_meta,
            input_ids=input_ids or [],
            style_spec=base_style,
        )
        expected_sheet_names.append(audit_sheet_name)

    staged = ws.folder("tmp") / f"{uuid.uuid4().hex}.xlsx"
    try:
        workbook.save(staged)
        workbook.close()

        with staged.open("rb") as handle:
            reopened = load_workbook(handle, read_only=True, data_only=True)
            try:
                if reopened.sheetnames != expected_sheet_names:
                    raise SpreadsheetError("Report validation failed: sheet names changed")
                verified_totals: dict[str, dict[str, float]] = {}
                for sheet_name, meta in sheet_meta.items():
                    ws_tab = reopened[sheet_name]
                    rows_iter = ws_tab.iter_rows(min_row=meta["header_row"], values_only=True)
                    actual_header = [str(v) if v is not None else "" for v in next(rows_iter, ())]
                    if actual_header != meta["columns"]:
                        raise SpreadsheetError(
                            f"Report validation failed: header mismatch on sheet {sheet_name}"
                        )
                    actual_data_rows = []
                    for _ in range(meta["data_rows"]):
                        row = next(rows_iter, None)
                        if row is None:
                            raise SpreadsheetError(
                                f"Report validation failed: missing rows on sheet {sheet_name}"
                            )
                        actual_data_rows.append(row)

                    # Verify leading-zero text columns survived reopen as exact strings.
                    t_cols = (text_columns or {}).get(sheet_name, [])
                    for t_col in t_cols:
                        c_idx = meta["columns"].index(t_col)
                        expected_series = sheets[sheet_name][t_col].dropna().astype(str).tolist()
                        actual_vals = [
                            str(r[c_idx])
                            for r in actual_data_rows
                            if c_idx < len(r) and r[c_idx] is not None
                        ]
                        if actual_vals != expected_series:
                            raise SpreadsheetError(
                                f"Report validation failed: text column {t_col} altered on "
                                f"{sheet_name}"
                            )

                    sheet_expected_totals = (expected_totals or {}).get(sheet_name, {})
                    if sheet_expected_totals:
                        verified_totals[sheet_name] = {}
                        for col_name, target_sum in sheet_expected_totals.items():
                            if col_name not in meta["columns"]:
                                raise SpreadsheetError(
                                    f"Report total column missing on {sheet_name}: {col_name}"
                                )
                            c_idx = meta["columns"].index(col_name)
                            actual_sum = sum(
                                float(r[c_idx])
                                for r in actual_data_rows
                                if c_idx < len(r) and r[c_idx] is not None
                            )
                            if abs(actual_sum - target_sum) > 1e-6 * max(1.0, abs(target_sum)):
                                raise SpreadsheetError(
                                    f"Report total mismatch on {sheet_name}.{col_name}: "
                                    f"{actual_sum} != {target_sum}"
                                )
                            verified_totals[sheet_name][col_name] = actual_sum
            finally:
                reopened.close()

        validation = {
            "status": "passed",
            "reopened": True,
            "formula_text_escaped": True,
            "sheets": expected_sheet_names,
            "sheet_stats": {
                s_name: {
                    "row_count": expected_validations[s_name]["row_count"],
                    "columns": expected_validations[s_name]["columns"],
                    "header_row": sheet_meta[s_name]["header_row"],
                    "has_totals_row": sheet_meta[s_name]["has_totals_row"],
                }
                for s_name in sheets
            },
            "totals": verified_totals,
        }
        return _publish(
            staged,
            ws=ws,
            name=name,
            fmt="xlsx",
            operation="write_report",
            input_ids=input_ids or [],
            parameters={
                **(parameters or {}),
                "style_overrides": style or {},
                "sheet_styles": dict(sheet_styles or {}),
                "has_audit_sheet": audit is not None,
            },
            validation=validation,
            destination=Path(destination) if destination else None,
            replace=replace,
        )
    finally:
        staged.unlink(missing_ok=True)
