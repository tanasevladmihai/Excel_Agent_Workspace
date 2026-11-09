"""Small command-line front end for discovery and verification."""

from __future__ import annotations

import argparse
import json
import sys
from dataclasses import asdict
from pathlib import Path
from typing import Any

from .catalog import connect, find_source, list_outputs, list_sources
from .config import Workspace
from .ingest import import_file
from .inspect import profile_path
from .models import SpreadsheetError
from .publish import recover_catalog, verify_catalog, verify_output


def _parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(prog="sheets", description="Local Excel and CSV workspace")
    parser.add_argument("--root", type=Path, help="Workspace root (default: project root)")
    commands = parser.add_subparsers(dest="command", required=True)
    commands.add_parser("init", help="Create managed data directories and catalog")
    imp = commands.add_parser("import", help="Import an immutable source copy")
    imp.add_argument("path", type=Path)
    imp.add_argument("--encoding")
    imp.add_argument("--delimiter")
    listing = commands.add_parser("list", help="Search imported files")
    listing.add_argument("query", nargs="?", default="")
    inspect = commands.add_parser("inspect", help="Inspect a source ID or file path")
    inspect.add_argument("source")
    inspect.add_argument("--sheet")
    inspect.add_argument("--encoding")
    inspect.add_argument("--delimiter")
    commands.add_parser("outputs", help="List published outputs")
    verify = commands.add_parser("verify", help="Verify one output or the entire catalog")
    verify.add_argument("value", nargs="?")
    verify.add_argument("--catalog", action="store_true")
    commands.add_parser("recover", help="Register intact output sidecars")
    for command in commands.choices.values():
        command.add_argument("--json", action="store_true", help="Emit machine-readable JSON")
    return parser


def _emit(value: Any, json_mode: bool) -> None:
    if json_mode:
        print(json.dumps(value, ensure_ascii=False, indent=2, default=str))
    elif isinstance(value, list):
        for row in value:
            print(row)
    else:
        print(value)


def main(argv: list[str] | None = None) -> int:
    args = _parser().parse_args(argv)
    ws = Workspace.at(args.root)
    try:
        if args.command == "init":
            with connect(ws):
                pass
            result: Any = {"root": str(ws.root), "catalog": str(ws.db)}
        elif args.command == "import":
            result = asdict(
                import_file(args.path, ws=ws, encoding=args.encoding, delimiter=args.delimiter)
            )
        elif args.command == "list":
            result = list_sources(ws, args.query)
        elif args.command == "inspect":
            record = find_source(ws, args.source)
            path = ws.root / record["path"] if record else Path(args.source)
            profiles = profile_path(
                path,
                ws=ws,
                sheet=args.sheet,
                encoding=args.encoding or (record["encoding"] if record else None),
                delimiter=args.delimiter or (record["delimiter"] if record else None),
            )
            result = [asdict(profile) for profile in profiles]
        elif args.command == "outputs":
            result = list_outputs(ws)
        elif args.command == "verify":
            if args.catalog:
                result = verify_catalog(ws=ws)
            elif args.value:
                result = verify_output(args.value, ws=ws)
            else:
                raise SpreadsheetError("Specify output ID/path or --catalog")
        else:
            result = recover_catalog(ws=ws)
        _emit(result, args.json)
        if args.command == "verify" and not result["ok"]:
            return 2
        return 0
    except (SpreadsheetError, OSError, ValueError) as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
