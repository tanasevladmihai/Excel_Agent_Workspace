"""Tabular transformations with explicit keys and values."""

from __future__ import annotations

import csv
from collections.abc import Callable, Mapping
from datetime import date, datetime
from pathlib import Path
from typing import Any

import pandas as pd
from openpyxl import load_workbook
from python_calamine import CalamineWorkbook

from .catalog import find_source
from .config import Workspace
from .inspect import csv_settings
from .models import SpreadsheetError


def _xlsx_headers_calamine(path: Path, sheet: str | None) -> list[Any]:
    workbook = CalamineWorkbook.from_path(str(path))
    try:
        target = sheet if sheet is not None else workbook.sheet_names[0]
        rows = workbook.get_sheet_by_name(target).to_python(skip_empty_area=False, nrows=1)
        if not rows:
            return []
        return [None if v == "" else v for v in rows[0]]
    finally:
        workbook.close()


def _xlsx_headers_openpyxl(path: Path, sheet: str | None) -> list[Any]:
    book = load_workbook(path, read_only=True)
    try:
        tab = book[sheet] if sheet is not None else book.worksheets[0]
        return [cell.value for cell in next(tab.iter_rows(max_row=1), ())]
    finally:
        book.close()


def read_table(
    source: str | Path,
    *,
    ws: Workspace | None = None,
    sheet: str | None = None,
    text_columns: list[str] | None = None,
    encoding: str | None = None,
    delimiter: str | None = None,
    engine: str = "auto",
) -> pd.DataFrame:
    ws = ws or Workspace.at()
    record = find_source(ws, str(source))
    path = ws.root / record["path"] if record else Path(source).resolve()
    if not path.is_file():
        raise SpreadsheetError(f"Source not found: {source}")
    dtype = {column: "string" for column in (text_columns or [])}
    try:
        if path.suffix.lower() == ".csv":
            enc, sep = csv_settings(
                path,
                encoding or (record["encoding"] if record else None),
                delimiter or (record["delimiter"] if record else None),
            )
            with path.open("r", encoding=enc, newline="") as stream:
                headers = next(csv.reader(stream, delimiter=sep), [])
            if len(headers) != len(set(headers)):
                raise SpreadsheetError("Duplicate column names; resolve them before transformation")
            frame = pd.read_csv(path, encoding=enc, sep=sep, dtype=dtype or None)
        elif path.suffix.lower() == ".xlsx":
            if engine not in ("auto", "calamine", "openpyxl"):
                raise SpreadsheetError(f"Unsupported Excel engine: {engine}")
            use_calamine = engine in ("auto", "calamine")
            if use_calamine:
                try:
                    headers = _xlsx_headers_calamine(path, sheet)
                    if len(headers) != len(set(headers)):
                        raise SpreadsheetError(
                            "Duplicate column names; resolve them before transformation"
                        )
                    frame = pd.read_excel(
                        path,
                        sheet_name=sheet if sheet is not None else 0,
                        dtype=dtype or None,
                        engine="calamine",
                    )
                except SpreadsheetError:
                    raise
                except Exception:
                    if engine == "calamine":
                        raise
                    use_calamine = False
            if not use_calamine:
                headers = _xlsx_headers_openpyxl(path, sheet)
                if len(headers) != len(set(headers)):
                    raise SpreadsheetError(
                        "Duplicate column names; resolve them before transformation"
                    )
                frame = pd.read_excel(
                    path,
                    sheet_name=sheet if sheet is not None else 0,
                    dtype=dtype or None,
                    engine="openpyxl",
                )
        else:
            raise SpreadsheetError(f"Unsupported table format: {path.suffix}")
    except SpreadsheetError:
        raise
    except Exception as exc:
        raise SpreadsheetError(f"Could not read table: {exc}") from exc
    if frame.columns.has_duplicates:
        raise SpreadsheetError("Duplicate column names; resolve them before transformation")
    return frame


def select_rows(frame: pd.DataFrame, column: str, operator: str, value: Any) -> pd.DataFrame:
    if column not in frame:
        raise SpreadsheetError(f"Missing column: {column}")
    operations: Mapping[str, Callable[[pd.Series, Any], pd.Series]] = {
        "eq": lambda s, v: s == v,
        "ne": lambda s, v: s != v,
        "gt": lambda s, v: s > v,
        "ge": lambda s, v: s >= v,
        "lt": lambda s, v: s < v,
        "le": lambda s, v: s <= v,
        "contains": lambda s, v: s.astype("string").str.contains(str(v), regex=False, na=False),
    }
    if operator not in operations:
        raise SpreadsheetError(f"Unsupported filter operator: {operator}")
    return frame.loc[operations[operator](frame[column], value).fillna(False)].copy()


def rename_columns(frame: pd.DataFrame, names: Mapping[str, str]) -> pd.DataFrame:
    missing = set(names) - set(frame.columns)
    if missing:
        raise SpreadsheetError(f"Missing columns: {sorted(missing)}")
    result = frame.rename(columns=names)
    if result.columns.has_duplicates:
        raise SpreadsheetError("Renaming would create duplicate column names")
    return result


def derive_column(frame: pd.DataFrame, name: str, values: pd.Series) -> pd.DataFrame:
    if name in frame:
        raise SpreadsheetError(f"Column already exists: {name}")
    if not values.index.equals(frame.index):
        raise SpreadsheetError("Derived values must align with input rows")
    result = frame.copy()
    result[name] = values
    return result


def append_tables(frames: list[pd.DataFrame]) -> pd.DataFrame:
    if not frames:
        raise SpreadsheetError("No tables to append")
    if any(set(frame.columns) != set(frames[0].columns) for frame in frames):
        raise SpreadsheetError("Tables have different columns")
    return pd.concat([frame[frames[0].columns] for frame in frames], ignore_index=True)


def join_tables(
    left: pd.DataFrame,
    right: pd.DataFrame,
    *,
    keys: list[str],
    how: str = "inner",
    cardinality: str = "one_to_one",
) -> pd.DataFrame:
    if not keys or any(key not in left or key not in right for key in keys):
        raise SpreadsheetError("Join keys must exist in both tables")
    if how not in ("inner", "left", "right", "outer"):
        raise SpreadsheetError(f"Unsupported join type: {how}")
    if cardinality not in ("one_to_one", "one_to_many", "many_to_one", "many_to_many"):
        raise SpreadsheetError(f"Unsupported cardinality: {cardinality}")
    try:
        return left.merge(right, on=keys, how=how, validate=cardinality)
    except Exception as exc:
        raise SpreadsheetError(f"Join failed: {exc}") from exc


def deduplicate(frame: pd.DataFrame, *, keys: list[str], keep: str = "first") -> pd.DataFrame:
    if not keys or any(key not in frame for key in keys):
        raise SpreadsheetError("Explicit deduplication keys are required")
    if keep not in ("first", "last"):
        raise SpreadsheetError("keep must be first or last")
    return frame.drop_duplicates(subset=keys, keep=keep).copy()


def aggregate(frame: pd.DataFrame, *, by: list[str], values: Mapping[str, str]) -> pd.DataFrame:
    if not by or not values or any(name not in frame for name in [*by, *values]):
        raise SpreadsheetError("Grouping and value columns must exist")
    allowed = {"sum", "mean", "min", "max", "count"}
    if set(values.values()) - allowed:
        raise SpreadsheetError("Unsupported aggregation")
    return frame.groupby(by, dropna=False).agg(dict(values)).reset_index()


def validate_table(
    frame: pd.DataFrame, *, required: list[str] | None = None, unique_keys: list[str] | None = None
) -> dict[str, Any]:
    missing = set(required or []) - set(frame.columns)
    if missing:
        raise SpreadsheetError(f"Missing required columns: {sorted(missing)}")
    if unique_keys:
        if any(key not in frame for key in unique_keys):
            raise SpreadsheetError("Unique keys must exist")
        duplicates = int(frame.duplicated(subset=unique_keys).sum())
        if duplicates:
            raise SpreadsheetError(f"Duplicate keys: {duplicates}")
    return {"row_count": len(frame), "columns": list(frame.columns), "status": "passed"}


def _json_cell(value: Any) -> Any:
    if value is None:
        return None
    if isinstance(value, (str, bool, int)):
        return value
    if isinstance(value, float):
        return None if pd.isna(value) else value
    if isinstance(value, pd.Timestamp):
        return None if pd.isna(value) else value.isoformat()
    if isinstance(value, (datetime, date)):
        return value.isoformat()
    if pd.isna(value):
        return None
    if hasattr(value, "item"):
        return value.item()
    return value


def query_table(
    source: str | Path,
    *,
    ws: Workspace | None = None,
    sheet: str | None = None,
    columns: list[str] | None = None,
    filters: list[dict[str, Any]] | None = None,
    text_columns: list[str] | None = None,
    limit: int = 50,
    offset: int = 0,
) -> dict[str, Any]:
    """Query a cataloged or workspace table with filters, projection, and bounded row slices.

    Args:
        source: Catalog source ID or spreadsheet path.
        ws: Workspace instance (defaults to repository workspace).
        sheet: Optional worksheet name for ``.xlsx`` files.
        columns: Optional subset of columns to project.
        filters: Optional list of filter dicts (``column``, ``operator``, ``value``).
        text_columns: Columns to read explicitly as strings to preserve leading zeroes.
        limit: Maximum rows to return (capped by ``limits.max_query_rows``).
        offset: Number of matching rows to skip before slicing.

    Returns:
        JSON-serializable dictionary with ``columns``, ``rows``, counts, and ``truncated`` flag.
    """
    if limit < 1:
        raise SpreadsheetError("limit must be >= 1")
    if offset < 0:
        raise SpreadsheetError("offset must be >= 0")

    ws = ws or Workspace.at()
    effective_limit = min(limit, ws.limit("max_query_rows", 100))
    frame = read_table(source, ws=ws, sheet=sheet, text_columns=text_columns)

    for flt in filters or []:
        if "column" not in flt or "operator" not in flt or "value" not in flt:
            raise SpreadsheetError("Each filter requires column, operator, and value")
        frame = select_rows(frame, str(flt["column"]), str(flt["operator"]), flt["value"])

    if columns is not None:
        missing = [col for col in columns if col not in frame.columns]
        if missing:
            raise SpreadsheetError(f"Missing columns: {missing}")
        frame = frame[columns]

    total_matching = int(len(frame))
    sliced = frame.iloc[offset : offset + effective_limit]
    col_names = [str(col) for col in sliced.columns]
    rows = [
        {col_names[idx]: _json_cell(val) for idx, val in enumerate(row)}
        for row in sliced.itertuples(index=False, name=None)
    ]
    return {
        "columns": col_names,
        "rows": rows,
        "total_matching": total_matching,
        "returned_rows": len(rows),
        "offset": offset,
        "limit": effective_limit,
        "truncated": (offset + len(rows)) < total_matching,
    }
