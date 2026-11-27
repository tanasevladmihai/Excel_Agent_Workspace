"""Parallel batch intake tool that writes compact JSON profiles for multi-agent runs.

Usage:
    uv run python agent_tools/batch_intake.py file1.xlsx file2.xlsx --run-dir work/<run_id> --json
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from spreadsheet_workspace import Workspace, batch_intake


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Import and deep-profile multiple spreadsheets concurrently."
    )
    parser.add_argument("paths", nargs="+", type=Path, help="Input CSV/XLSX paths")
    parser.add_argument("--root", type=Path, help="Workspace root override")
    parser.add_argument("--run-dir", type=Path, help="Optional work/<run_id> directory")
    parser.add_argument("--workers", type=int, default=4, help="Parallel worker threads")
    parser.add_argument("--encoding", help="Explicit CSV encoding")
    parser.add_argument("--delimiter", help="Explicit CSV delimiter")
    parser.add_argument("--json", action="store_true", help="Emit JSON summary to stdout")
    args = parser.parse_args(argv)

    ws = Workspace.at(args.root)
    summaries = batch_intake(
        args.paths,
        ws=ws,
        max_workers=args.workers,
        encoding=args.encoding,
        delimiter=args.delimiter,
    )

    written_profiles: list[str] = []
    if args.run_dir:
        profiles_dir = args.run_dir / "profiles"
        profiles_dir.mkdir(parents=True, exist_ok=True)
        for summary in summaries:
            profile_file = profiles_dir / f"{summary['source_id']}.json"
            profile_file.write_text(
                json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8"
            )
            written_profiles.append(str(profile_file))
        index_file = profiles_dir / "index.json"
        index_file.write_text(
            json.dumps(
                [
                    {
                        "source_id": s["source_id"],
                        "file_name": s["file_name"],
                        "sheets": [sh["sheet"] for sh in s["sheets"]],
                        "row_counts": {sh["sheet"]: sh["row_count"] for sh in s["sheets"]},
                        "profile_path": str(profiles_dir / f"{s['source_id']}.json"),
                    }
                    for s in summaries
                ],
                ensure_ascii=False,
                indent=2,
            ),
            encoding="utf-8",
        )

    payload = {"sources": summaries, "written_profiles": written_profiles}
    if args.json:
        print(json.dumps(payload, ensure_ascii=False, indent=2))
    else:
        for summary in summaries:
            sheet_info = ", ".join(
                f"{sh['sheet']} ({sh['row_count']} rânduri, {len(sh['columns'])} col)"
                for sh in summary["sheets"]
            )
            print(f"{summary['file_name']} [{summary['source_id'][:8]}]: {sheet_info}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
