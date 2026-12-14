"""Command-line interface: ``docx-lab inspect | edit | create``."""

from __future__ import annotations

import argparse
import json
import sys
from collections.abc import Sequence
from pathlib import Path
from typing import Any

from docx_lab_plugin import __version__, create_docx, edit_docx, inspect_docx


def _utf8_stdio() -> None:
    for stream in (sys.stdout, sys.stderr):
        reconfigure = getattr(stream, "reconfigure", None)
        if callable(reconfigure):
            try:
                reconfigure(encoding="utf-8", errors="replace")
            except (OSError, ValueError):
                pass


def _print(data: Any) -> None:
    print(json.dumps(data, ensure_ascii=False, indent=2, default=str))


def _read_json(path: str) -> Any:
    if path == "-":
        return json.loads(sys.stdin.read())
    p = Path(path)
    if not p.is_file():
        raise FileNotFoundError(f"JSON file not found: {p}")
    return json.loads(p.read_text(encoding="utf-8-sig"))


def _cmd_inspect(args: argparse.Namespace) -> int:
    _print(inspect_docx(args.file, max_items=args.max_items))
    return 0


def _cmd_edit(args: argparse.Namespace) -> int:
    ops = _read_json(args.operations)
    base = Path(args.operations).parent if args.operations != "-" else None
    if isinstance(ops, dict) and "operations" in ops:
        ops = ops["operations"]
    _print(edit_docx(args.file, ops, args.output, overwrite=args.overwrite, base_dir=args.base_dir or base))
    return 0


def _cmd_create(args: argparse.Namespace) -> int:
    spec = _read_json(args.spec)
    base = Path(args.spec).parent if args.spec != "-" else None
    _print(create_docx(spec, args.output, overwrite=args.overwrite, base_dir=args.base_dir or base))
    return 0


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(prog="docx-lab", description="Read, edit and create Word/WPS .docx files.")
    parser.add_argument("-V", "--version", action="version", version=f"%(prog)s {__version__}")
    sub = parser.add_subparsers(dest="command", required=True)

    p = sub.add_parser("inspect", help="Show page setup, fonts, outline and form slots of a .docx.")
    p.add_argument("file")
    p.add_argument("--max-items", type=int, default=400)
    p.set_defaults(func=_cmd_inspect)

    p = sub.add_parser("edit", help="Apply JSON edit operations to an existing .docx.")
    p.add_argument("file")
    p.add_argument("operations", help="JSON file with an operations array (or '-' for stdin).")
    p.add_argument("-o", "--output", help="Output .docx (default: <name>_edited.docx).")
    p.add_argument("--overwrite", action="store_true", help="Allow writing over an existing/input file.")
    p.add_argument("--base-dir", help="Base folder for relative image paths (default: JSON file folder).")
    p.set_defaults(func=_cmd_edit)

    p = sub.add_parser("create", help="Create a new .docx from a JSON spec.")
    p.add_argument("spec", help="JSON spec file (or '-' for stdin).")
    p.add_argument("-o", "--output", required=True)
    p.add_argument("--overwrite", action="store_true")
    p.add_argument("--base-dir", help="Base folder for relative image paths (default: spec file folder).")
    p.set_defaults(func=_cmd_create)
    return parser


def main(argv: Sequence[str] | None = None) -> int:
    _utf8_stdio()
    args = build_parser().parse_args(argv)
    try:
        return int(args.func(args))
    except (FileNotFoundError, ValueError, TypeError, OSError, KeyError) as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
