"""Bounded inspection and workbook capability checks."""

from __future__ import annotations

import csv
import zipfile
from pathlib import Path

from openpyxl import load_workbook

from .config import Workspace
from .models import SpreadsheetError, TableProfile, UnsupportedWorkbook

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


def profile_path(
    path: str | Path,
    *,
    ws: Workspace | None = None,
    encoding: str | None = None,
    delimiter: str | None = None,
    sheet: str | None = None,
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
            preview: list[list[str]] = []
            count = 0
            warnings = []
            for row in reader:
                count += 1
                if len(preview) < cap:
                    preview.append(row)
                if len(row) != len(header) and "Uneven row widths" not in warnings:
                    warnings.append("Uneven row widths")
        if len(header) != len(set(header)):
            warnings.append("Duplicate column names")
        return [TableProfile(str(path), path.stem, header, count, preview, warnings)]
    warnings = []
    unsafe = preflight_xlsx(path)
    if unsafe:
        warnings.append(f"Unsafe to rewrite: {', '.join(unsafe[:5])}")
    try:
        workbook = load_workbook(path, read_only=True, data_only=False, keep_links=True)
        profiles = []
        for worksheet in workbook.worksheets:
            if sheet and worksheet.title != sheet:
                continue
            rows = worksheet.iter_rows(values_only=True)
            header = ["" if value is None else str(value) for value in next(rows, ())]
            preview = []
            count = 0
            for row in rows:
                count += 1
                if len(preview) < cap:
                    preview.append([value for value in row])
            current_warnings = warnings.copy()
            if len(header) != len(set(header)):
                current_warnings.append("Duplicate column names")
            profiles.append(
                TableProfile(str(path), worksheet.title, header, count, preview, current_warnings)
            )
        workbook.close()
    except Exception as exc:
        raise SpreadsheetError(f"Could not read XLSX: {exc}") from exc
    if sheet and not profiles:
        raise SpreadsheetError(f"Sheet not found: {sheet}")
    return profiles
