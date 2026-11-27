"""Bounded inspection, deep column profiling, and fast XLSX reading."""

from __future__ import annotations

import csv
import re
import zipfile
from datetime import date, datetime
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from python_calamine import CalamineWorkbook

from .config import Workspace
from .models import ColumnProfile, SpreadsheetError, TableProfile, UnsupportedWorkbook

DELIMITERS = ",;\t|"
UNSAFE_PARTS = (
    "xl/vbaproject",
    "xl/connections",
    "xl/externallinks",
    "xl/pivot",
    "xl/charts",
    "xl/drawings",
    "xl/embeddings",
    "xl/activex",
    "xl/querytables",
    "xl/slicer",
    "xl/ctrlprops",
)

_INT_RE = re.compile(r"^[+-]?\d+$")
_FLOAT_RE = re.compile(r"^[+-]?(?:\d+\.\d*|\.\d+|\d+(?:[eE][+-]?\d+))$")
_ISO_DATE_RE = re.compile(r"^\d{4}-\d{2}-\d{2}(?:[ T]\d{2}:\d{2}(?::\d{2})?)?$")
_DMY_DATE_RE = re.compile(r"^\d{2}[./-]\d{2}[./-]\d{4}$")
_MAX_DISTINCT_TRACK = 50_000
_MAX_SAMPLES = 8
_MAX_SAMPLE_LEN = 80


def check_format(path: Path, ws: Workspace) -> str:
    if not path.is_file():
        raise SpreadsheetError(f"File not found: {path}")
    if path.stat().st_size > ws.limit("max_input_mb", 200) * 1024 * 1024:
        raise SpreadsheetError("File exceeds configured size limit")
    suffix = path.suffix.lower()
    if suffix not in (".csv", ".xlsx"):
        raise UnsupportedWorkbook(f"Unsupported format for writing/import: {suffix}")
    if suffix == ".xlsx":
        if not zipfile.is_zipfile(path):
            raise SpreadsheetError("Invalid XLSX: not a ZIP workbook")
        with zipfile.ZipFile(path) as archive:
            if "xl/workbook.xml" not in archive.namelist():
                raise SpreadsheetError("Invalid XLSX: workbook part is missing")
    elif b"\x00" in path.open("rb").read(4096):
        raise SpreadsheetError("CSV appears to contain binary data")
    return suffix[1:]


def csv_settings(
    path: Path, encoding: str | None = None, delimiter: str | None = None
) -> tuple[str, str]:
    selected_encoding = encoding or "utf-8-sig"
    try:
        with path.open("r", encoding=selected_encoding, newline="") as stream:
            sample = stream.read(8192)
    except (UnicodeError, LookupError) as exc:
        raise SpreadsheetError(
            f"CSV decoding failed; specify an encoding explicitly: {exc}"
        ) from exc
    if not sample:
        raise SpreadsheetError("CSV is empty")
    if delimiter is None:
        try:
            detected = csv.Sniffer().sniff(sample, delimiters=DELIMITERS).delimiter
        except csv.Error as exc:
            raise SpreadsheetError("CSV delimiter is unclear; specify it explicitly") from exc
        if sample.count(detected) == 0:
            raise SpreadsheetError("CSV delimiter is unclear; specify it explicitly")
        delimiter = detected
    if delimiter not in DELIMITERS or len(delimiter) != 1:
        raise SpreadsheetError("Delimiter must be one of comma, semicolon, tab, or pipe")
    return selected_encoding, delimiter


def preflight_xlsx(path: Path) -> list[str]:
    """Reject OOXML parts that openpyxl cannot safely round-trip."""
    with zipfile.ZipFile(path) as archive:
        names = [name.lower() for name in archive.namelist()]
    return sorted(name for name in names if name.startswith(UNSAFE_PARTS))


class _ColumnAccumulator:
    """Streaming single-pass column profiler with bounded memory."""

    __slots__ = (
        "name",
        "non_null",
        "nulls",
        "types",
        "distinct",
        "distinct_overflow",
        "has_leading_zeros",
        "samples",
        "sample_seen",
        "min_num",
        "max_num",
        "min_date",
        "max_date",
    )

    def __init__(self, name: str) -> None:
        self.name = name
        self.non_null = 0
        self.nulls = 0
        self.types: set[str] = set()
        self.distinct: set[str] = set()
        self.distinct_overflow = False
        self.has_leading_zeros = False
        self.samples: list[str] = []
        self.sample_seen: set[str] = set()
        self.min_num: float | None = None
        self.max_num: float | None = None
        self.min_date: str | None = None
        self.max_date: str | None = None

    def observe(self, value: Any) -> None:
        if value is None:
            self.nulls += 1
            return
        if isinstance(value, str):
            stripped = value.strip()
            if not stripped:
                self.nulls += 1
                return
            self.non_null += 1
            if len(stripped) > 1 and stripped[0] == "0" and stripped.isdigit():
                self.has_leading_zeros = True
                self.types.add("text")
            elif stripped.lower() in ("true", "false"):
                self.types.add("boolean")
            elif _INT_RE.match(stripped):
                self.types.add("integer")
                num = float(int(stripped))
                self._track_num(num)
            elif _FLOAT_RE.match(stripped):
                self.types.add("float")
                self._track_num(float(stripped))
            elif _ISO_DATE_RE.match(stripped) or _DMY_DATE_RE.match(stripped):
                self.types.add("date")
                self._track_date(stripped)
            else:
                self.types.add("text")
            text_key = stripped
        elif isinstance(value, bool):
            self.non_null += 1
            self.types.add("boolean")
            text_key = str(value)
        elif isinstance(value, int):
            self.non_null += 1
            self.types.add("integer")
            self._track_num(float(value))
            text_key = str(value)
        elif isinstance(value, float):
            self.non_null += 1
            if value.is_integer():
                self.types.add("integer")
                text_key = str(int(value))
            else:
                self.types.add("float")
                text_key = str(value)
            self._track_num(value)
        elif isinstance(value, (datetime, date)):
            self.non_null += 1
            self.types.add("date")
            text_key = value.isoformat()
            self._track_date(text_key)
        else:
            self.non_null += 1
            self.types.add("text")
            text_key = str(value)

        if not self.distinct_overflow:
            self.distinct.add(text_key)
            if len(self.distinct) > _MAX_DISTINCT_TRACK:
                self.distinct_overflow = True

        if len(self.samples) < _MAX_SAMPLES and text_key not in self.sample_seen:
            self.sample_seen.add(text_key)
            self.samples.append(text_key[:_MAX_SAMPLE_LEN])

    def _track_num(self, value: float) -> None:
        if self.min_num is None or value < self.min_num:
            self.min_num = value
        if self.max_num is None or value > self.max_num:
            self.max_num = value

    def _track_date(self, value: str) -> None:
        if self.min_date is None or value < self.min_date:
            self.min_date = value
        if self.max_date is None or value > self.max_date:
            self.max_date = value

    def build(self) -> ColumnProfile:
        if not self.types:
            inferred = "empty"
        elif self.types == {"integer", "float"}:
            inferred = "float"
        elif len(self.types) == 1:
            inferred = next(iter(self.types))
        else:
            inferred = "mixed"

        min_val: str | None = None
        max_val: str | None = None
        if (
            inferred in ("integer", "float")
            and self.min_num is not None
            and self.max_num is not None
        ):
            if inferred == "integer":
                min_val = str(int(self.min_num))
                max_val = str(int(self.max_num))
            else:
                min_val = str(self.min_num)
                max_val = str(self.max_num)
        elif inferred == "date":
            min_val = self.min_date
            max_val = self.max_date

        distinct_count = len(self.distinct)
        is_unique = (
            not self.distinct_overflow
            and self.non_null > 0
            and self.nulls == 0
            and distinct_count == self.non_null
        )
        return ColumnProfile(
            name=self.name,
            inferred_type=inferred,
            non_null_count=self.non_null,
            null_count=self.nulls,
            distinct_count=distinct_count,
            is_unique=is_unique,
            has_leading_zeros=self.has_leading_zeros,
            sample_values=self.samples,
            min_value=min_val,
            max_value=max_val,
        )


def _normalize_calamine_cell(value: Any) -> Any:
    return None if value == "" else value


def _profile_xlsx_calamine(
    path: Path,
    *,
    cap: int,
    sheet: str | None,
    warnings: list[str],
    deep: bool,
) -> list[TableProfile]:
    workbook = CalamineWorkbook.from_path(str(path))
    try:
        profiles: list[TableProfile] = []
        for title in workbook.sheet_names:
            if sheet and title != sheet:
                continue
            ws_sheet = workbook.get_sheet_by_name(title)
            rows_iter = iter(ws_sheet.to_python(skip_empty_area=False))
            raw_header = next(rows_iter, [])
            header = ["" if (v is None or v == "") else str(v) for v in raw_header]
            accumulators = [_ColumnAccumulator(name) for name in header] if deep else []
            preview: list[list[Any]] = []
            count = 0
            for row in rows_iter:
                count += 1
                if len(preview) < cap:
                    preview.append([_normalize_calamine_cell(v) for v in row])
                if deep and accumulators:
                    row_len = len(row)
                    for idx, acc in enumerate(accumulators):
                        acc.observe(_normalize_calamine_cell(row[idx]) if idx < row_len else None)
            current_warnings = warnings.copy()
            if len(header) != len(set(header)):
                current_warnings.append("Duplicate column names")
            col_profiles = [acc.build() for acc in accumulators] if deep else []
            profiles.append(
                TableProfile(
                    str(path),
                    title,
                    header,
                    count,
                    preview,
                    current_warnings,
                    column_profiles=col_profiles,
                )
            )
        return profiles
    finally:
        workbook.close()


def _profile_xlsx_openpyxl(
    path: Path,
    *,
    cap: int,
    sheet: str | None,
    warnings: list[str],
    deep: bool,
) -> list[TableProfile]:
    workbook = load_workbook(path, read_only=True, data_only=False, keep_links=True)
    try:
        profiles: list[TableProfile] = []
        for worksheet in workbook.worksheets:
            if sheet and worksheet.title != sheet:
                continue
            rows = worksheet.iter_rows(values_only=True)
            header = ["" if value is None else str(value) for value in next(rows, ())]
            accumulators = [_ColumnAccumulator(name) for name in header] if deep else []
            preview: list[list[Any]] = []
            count = 0
            for row in rows:
                count += 1
                if len(preview) < cap:
                    preview.append(list(row))
                if deep and accumulators:
                    row_len = len(row)
                    for idx, acc in enumerate(accumulators):
                        acc.observe(row[idx] if idx < row_len else None)
            current_warnings = warnings.copy()
            if len(header) != len(set(header)):
                current_warnings.append("Duplicate column names")
            col_profiles = [acc.build() for acc in accumulators] if deep else []
            profiles.append(
                TableProfile(
                    str(path),
                    worksheet.title,
                    header,
                    count,
                    preview,
                    current_warnings,
                    column_profiles=col_profiles,
                )
            )
        return profiles
    finally:
        workbook.close()


def profile_path(
    path: str | Path,
    *,
    ws: Workspace | None = None,
    encoding: str | None = None,
    delimiter: str | None = None,
    sheet: str | None = None,
    deep: bool = False,
    engine: str = "auto",
) -> list[TableProfile]:
    ws = ws or Workspace.at()
    path = Path(path).resolve()
    kind = check_format(path, ws)
    cap = ws.limit("preview_rows", 10)
    if kind == "csv":
        enc, sep = csv_settings(path, encoding, delimiter)
        with path.open("r", encoding=enc, newline="") as stream:
            reader = csv.reader(stream, delimiter=sep)
            header = next(reader, [])
            if not header:
                raise SpreadsheetError("CSV has no header row")
            accumulators = [_ColumnAccumulator(name) for name in header] if deep else []
            preview: list[list[Any]] = []
            count = 0
            warnings: list[str] = []
            for row in reader:
                count += 1
                if len(preview) < cap:
                    preview.append(row)
                if len(row) != len(header) and "Uneven row widths" not in warnings:
                    warnings.append("Uneven row widths")
                if deep and accumulators:
                    row_len = len(row)
                    for idx, acc in enumerate(accumulators):
                        acc.observe(row[idx] if idx < row_len else None)
        if len(header) != len(set(header)):
            warnings.append("Duplicate column names")
        col_profiles = [acc.build() for acc in accumulators] if deep else []
        return [
            TableProfile(
                str(path),
                path.stem,
                header,
                count,
                preview,
                warnings,
                column_profiles=col_profiles,
            )
        ]

    warnings = []
    unsafe = preflight_xlsx(path)
    if unsafe:
        warnings.append(f"Unsafe to rewrite: {', '.join(unsafe[:5])}")

    if engine not in ("auto", "calamine", "openpyxl"):
        raise SpreadsheetError(f"Unsupported inspect engine: {engine}")

    try:
        if engine in ("auto", "calamine"):
            try:
                profiles = _profile_xlsx_calamine(
                    path, cap=cap, sheet=sheet, warnings=warnings, deep=deep
                )
            except Exception:
                if engine == "calamine":
                    raise
                profiles = _profile_xlsx_openpyxl(
                    path, cap=cap, sheet=sheet, warnings=warnings, deep=deep
                )
        else:
            profiles = _profile_xlsx_openpyxl(
                path, cap=cap, sheet=sheet, warnings=warnings, deep=deep
            )
    except Exception as exc:
        raise SpreadsheetError(f"Could not read XLSX: {exc}") from exc

    if sheet and not profiles:
        raise SpreadsheetError(f"Sheet not found: {sheet}")
    return profiles
