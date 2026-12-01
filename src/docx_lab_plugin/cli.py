"""Command-line interface for docx-lab-plugin."""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any, Sequence

from docx_lab_plugin import (
    __version__,
    audit_docx,
    convert_to_pdf,
    fill_docx_inplace,
    inspect_docx,
    render_pdf_pages,
)

SUPPORTED_ENGINES = ("auto", "dxpdf", "libreoffice")


def _configure_utf8_stdio() -> None:
    """Safely configure UTF-8 encoding on stdout/stderr for Windows consoles."""
    for stream in (sys.stdout, sys.stderr):
        reconfigure = getattr(stream, "reconfigure", None)
        if callable(reconfigure):
            try:
                reconfigure(encoding="utf-8", errors="replace")
            except (OSError, ValueError):
                pass


def _print_json(data: Any) -> None:
    """Serialize data as readable UTF-8 JSON to stdout."""
    print(json.dumps(data, ensure_ascii=False, indent=2, default=str))


def _resolve_single_image_path(raw_str: str, payload_dir: Path) -> str:
    """Resolve a relative payload image path across POSIX and Windows separators."""
    raw_path = Path(raw_str)
    if raw_path.is_absolute():
        return raw_str

    candidates: list[Path] = [raw_path, payload_dir / raw_path]
    if "\\" in raw_str:
        normalized = Path(raw_str.replace("\\", "/"))
        if not normalized.is_absolute():
            candidates.extend([normalized, payload_dir / normalized])

    for candidate in candidates:
        if candidate.exists():
            return str(candidate.resolve())
    return raw_str


def _resolve_payload_image_paths(payload: dict[str, Any], payload_dir: Path) -> dict[str, Any]:
    """Resolve relative image paths against payload file directory if not found in CWD."""
    sections = payload.get("sections")
    if not isinstance(sections, dict):
        return payload

    resolved_sections: dict[str, Any] = {}
    for section_name, items in sections.items():
        if not isinstance(items, list):
            resolved_sections[section_name] = items
            continue

        resolved_items: list[Any] = []
        for item in items:
            if isinstance(item, dict) and item.get("type") == "image" and isinstance(item.get("path"), str):
                resolved = _resolve_single_image_path(item["path"], payload_dir)
                if resolved != item["path"]:
                    item = {**item, "path": resolved}
            resolved_items.append(item)
        resolved_sections[section_name] = resolved_items

    return {**payload, "sections": resolved_sections}


def _cmd_inspect(args: argparse.Namespace) -> int:
    result = inspect_docx(Path(args.template))
    formatted = json.dumps(result, ensure_ascii=False, indent=2, default=str)
    if args.out:
        out_path = Path(args.out)
        out_path.parent.mkdir(parents=True, exist_ok=True)
        out_path.write_text(formatted + "\n", encoding="utf-8")
    print(formatted)
    return 0


def _cmd_fill(args: argparse.Namespace) -> int:
    payload_path = Path(args.payload)
    if not payload_path.is_file():
        raise FileNotFoundError(f"Payload JSON file not found: {payload_path}")

    raw_payload = json.loads(payload_path.read_text(encoding="utf-8"))
    if not isinstance(raw_payload, dict):
        raise ValueError("Payload JSON must be a JSON object at the top level.")

    payload = _resolve_payload_image_paths(raw_payload, payload_path.parent)
    output_path = Path(args.output)

    fill_result = dict(
        fill_docx_inplace(
            Path(args.template),
            payload,
            output_path,
            sanitize_wps=not args.no_sanitize,
        )
    )

    if args.audit:
        fill_result["audit"] = audit_docx(output_path)

    if args.pdf:
        fill_result["pdf"] = convert_to_pdf(
            output_path,
            Path(args.pdf),
            engine=args.engine,
        )

    _print_json(fill_result)
    return 0


def _cmd_audit(args: argparse.Namespace) -> int:
    result = audit_docx(Path(args.file))
    _print_json(result)
    if args.strict and not bool(result.get("passed", False)):
        return 1
    return 0


def _cmd_pdf(args: argparse.Namespace) -> int:
    if args.dpi <= 0:
        raise ValueError(f"--dpi must be a positive integer, got {args.dpi}")

    pdf_path = Path(args.output)
    result = dict(
        convert_to_pdf(
            Path(args.input),
            pdf_path,
            engine=args.engine,
        )
    )

    if args.preview_dir:
        pages = render_pdf_pages(pdf_path, Path(args.preview_dir), dpi=args.dpi)
        result["preview_pages"] = pages

    _print_json(result)
    return 0


def build_parser() -> argparse.ArgumentParser:
    """Build the top-level CLI argument parser."""
    parser = argparse.ArgumentParser(
        prog="docx-lab",
        description="In-place OOXML lab report template filler, WPS sanitizer/auditor, and PDF converter.",
    )
    parser.add_argument(
        "-V",
        "--version",
        action="version",
        version=f"%(prog)s {__version__}",
    )

    subparsers = parser.add_subparsers(dest="command", required=True)

    # inspect
    p_inspect = subparsers.add_parser(
        "inspect",
        help="Inspect fillable cover fields, table sections, and WPS diagnostics in a .docx template.",
    )
    p_inspect.add_argument("template", help="Path to the template .docx file.")
    p_inspect.add_argument(
        "--out",
        metavar="SLOTS_JSON",
        help="Optional output path to save the inspection JSON.",
    )
    p_inspect.set_defaults(func=_cmd_inspect)

    # fill
    p_fill = subparsers.add_parser(
        "fill",
        help="Fill a .docx template in-place from a structured JSON payload.",
    )
    p_fill.add_argument("template", help="Path to the source template .docx file.")
    p_fill.add_argument("payload", help="Path to the structured payload JSON file.")
    p_fill.add_argument(
        "-o",
        "--output",
        required=True,
        metavar="OUTPUT_DOCX",
        help="Path for the filled output .docx file.",
    )
    p_fill.add_argument(
        "--no-sanitize",
        action="store_true",
        help="Skip automatic WPS Office compatibility sanitization.",
    )
    p_fill.add_argument(
        "--pdf",
        metavar="OUTPUT_PDF",
        help="Optional output path to also convert the filled .docx to PDF.",
    )
    p_fill.add_argument(
        "--engine",
        choices=SUPPORTED_ENGINES,
        default="auto",
        help="PDF conversion engine when --pdf is set (default: auto).",
    )
    p_fill.add_argument(
        "--audit",
        action="store_true",
        help="Run the 12-point WPS/OOXML audit on the generated .docx and include results.",
    )
    p_fill.set_defaults(func=_cmd_fill)

    # audit
    p_audit = subparsers.add_parser(
        "audit",
        help="Audit a .docx file across 12 OOXML fidelity and WPS compatibility checks.",
    )
    p_audit.add_argument("file", help="Path to the .docx file to audit.")
    p_audit.add_argument(
        "--strict",
        action="store_true",
        help="Return exit code 1 if any audit check fails.",
    )
    p_audit.set_defaults(func=_cmd_audit)

    # pdf
    p_pdf = subparsers.add_parser(
        "pdf",
        help="Convert a .docx file to PDF (via dxpdf or LibreOffice) with optional PNG page previews.",
    )
    p_pdf.add_argument("input", help="Path to the input .docx file.")
    p_pdf.add_argument(
        "-o",
        "--output",
        required=True,
        metavar="OUTPUT_PDF",
        help="Path for the output .pdf file.",
    )
    p_pdf.add_argument(
        "--engine",
        choices=SUPPORTED_ENGINES,
        default="auto",
        help="PDF conversion engine (default: auto).",
    )
    p_pdf.add_argument(
        "--preview-dir",
        metavar="DIR",
        help="Optional directory to render PDF pages as PNG images for visual inspection.",
    )
    p_pdf.add_argument(
        "--dpi",
        type=int,
        default=150,
        help="Resolution in DPI for rendered PNG previews (default: 150).",
    )
    p_pdf.set_defaults(func=_cmd_pdf)

    return parser


def main(argv: Sequence[str] | None = None) -> int:
    """Entrypoint for the docx-lab CLI."""
    _configure_utf8_stdio()
    parser = build_parser()
    args = parser.parse_args(argv)
    try:
        return int(args.func(args))
    except (FileNotFoundError, ValueError, RuntimeError, json.JSONDecodeError, OSError) as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
