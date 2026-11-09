"""Generate disposable fixtures and measure local read/inspection time.

Run: uv run python examples/benchmark.py
The figures are machine-specific and are not performance guarantees.
"""

from __future__ import annotations

import csv
import shutil
import time
import uuid

from openpyxl import Workbook

from spreadsheet_workspace import Workspace, profile_path, read_table


def main() -> None:
    ws = Workspace.at()
    ws.ensure_dirs()
    folder = ws.folder("tmp") / f"benchmark_{uuid.uuid4().hex}"
    folder.mkdir()
    try:
        csv_path = folder / "rows.csv"
        with csv_path.open("w", encoding="utf-8-sig", newline="") as stream:
            writer = csv.writer(stream, delimiter=";")
            writer.writerow(["id", "value"])
            writer.writerows((f"{i:06d}", i) for i in range(100_000))
        workbook = Workbook(write_only=True)
        sheet = workbook.create_sheet("Date")
        sheet.append(["id", "value"])
        for i in range(10_000):
            sheet.append([f"{i:06d}", i])
        xlsx_path = folder / "rows.xlsx"
        workbook.save(xlsx_path)
        for path in (csv_path, xlsx_path):
            begin = time.perf_counter()
            profile = profile_path(path, ws=ws, delimiter=";" if path.suffix == ".csv" else None)
            inspected = time.perf_counter() - begin
            begin = time.perf_counter()
            table = read_table(path, ws=ws, delimiter=";" if path.suffix == ".csv" else None)
            loaded = time.perf_counter() - begin
            print(
                f"{path.suffix}: bytes={path.stat().st_size}, rows={profile[0].row_count}, "
                f"inspect_s={inspected:.3f}, read_s={loaded:.3f}, loaded_rows={len(table)}"
            )
    finally:
        shutil.rmtree(folder)


if __name__ == "__main__":
    main()
