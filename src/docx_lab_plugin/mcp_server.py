"""FastMCP stdio server exposing docx-lab-plugin tools to AI agents."""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

try:
    from mcp.server.fastmcp import FastMCP
except ModuleNotFoundError:  # mcp >= 2.0 renamed FastMCP -> MCPServer
    from mcp.server.mcpserver import MCPServer as FastMCP

from docx_lab_plugin import (
    audit_docx,
    convert_to_pdf,
    fill_docx_inplace,
    inspect_docx,
    render_pdf_pages,
)

mcp = FastMCP("docx-lab-plugin")


def _to_json(data: Any) -> str:
    """Serialize response payloads as readable UTF-8 JSON."""
    return json.dumps(data, ensure_ascii=False, indent=2, default=str)


@mcp.tool()
def inspect_docx_template(docx_path: str) -> str:
    """Inspect a .docx lab report template for fillable slots and WPS diagnostics.

    Scans cover fields (including fragmented runs and multi-slot lines), table
    section headings, red instructional prompts, cell widths, and WPS layout
    risks.

    Args:
        docx_path: Path to the template .docx file.

    Returns:
        Formatted JSON string containing `file`, `cover_fields`, `table_slots`,
        and `diagnostics`.
    """
    result = inspect_docx(Path(docx_path))
    return _to_json(result)


@mcp.tool()
def fill_docx_report(
    template_path: str,
    payload_json: str,
    output_path: str,
    sanitize_wps: bool = True,
    export_pdf_path: str = "",
    pdf_engine: str = "auto",
) -> str:
    """Fill a .docx lab report template in-place while preserving its OOXML styling.

    Preserves headers, footers, page numbers, table borders, cover underlines,
    and signature blocks. Optionally applies WPS Office compatibility
    sanitization and exports directly to PDF.

    Args:
        template_path: Path to the source template .docx file.
        payload_json: JSON object string with `cover_fields`, `sections`
            (`subheading`, `paragraph`, `code`, `image` items), and optional
            `keep_together_headings`.
        output_path: Destination path for the filled .docx file.
        sanitize_wps: Apply 7-point WPS Office compatibility sanitization
            (default: True).
        export_pdf_path: Optional destination path to export a PDF after filling.
        pdf_engine: PDF engine when `export_pdf_path` is set: `auto`, `dxpdf`,
            or `libreoffice` (default: `auto`).

    Returns:
        Formatted JSON string summarizing filled fields, sections, inserted
        images, WPS audit status, and optional PDF export details.
    """
    try:
        payload = json.loads(payload_json)
    except json.JSONDecodeError as exc:
        raise ValueError(f"Invalid payload_json: {exc}") from exc

    if not isinstance(payload, dict):
        raise ValueError("payload_json must decode to a JSON object.")

    out_docx = Path(output_path)
    result = dict(
        fill_docx_inplace(
            Path(template_path),
            payload,
            out_docx,
            sanitize_wps=sanitize_wps,
        )
    )
    result["audit"] = audit_docx(out_docx)

    if export_pdf_path.strip():
        result["pdf"] = convert_to_pdf(
            out_docx,
            Path(export_pdf_path),
            engine=pdf_engine,
        )

    return _to_json(result)


@mcp.tool()
def audit_docx_wps(docx_path: str) -> str:
    """Audit a .docx file across 12 OOXML fidelity and WPS Office compatibility checks.

    Checks ZIP/XML well-formedness, media relationships, `w:ulTrailSpace`,
    cover hard page break, fixed table layout, exact row height clipping,
    inline image bounds, unique drawing IDs, East Asian font coverage, residual
    red prompt hints, header/footer integrity, and table borders.

    Args:
        docx_path: Path to the .docx file to audit.

    Returns:
        Formatted JSON string with `passed`, `pass_count`, `total_checks`,
        `checks`, and `issues`.
    """
    result = audit_docx(Path(docx_path))
    return _to_json(result)


@mcp.tool()
def convert_docx_to_pdf(
    docx_path: str,
    pdf_path: str,
    engine: str = "auto",
    preview_dir: str = "",
    dpi: int = 150,
) -> str:
    """Convert a .docx file to high-fidelity PDF and optionally render PNG previews.

    Uses the Rust+Skia `dxpdf` engine by default without requiring Microsoft
    Word or WPS Office, with automatic LibreOffice headless fallback when
    `engine="auto"`.

    Args:
        docx_path: Path to the input .docx file.
        pdf_path: Destination path for the output .pdf file.
        engine: Conversion engine: `auto`, `dxpdf`, or `libreoffice`
            (default: `auto`).
        preview_dir: Optional directory path to render each PDF page as a PNG
            for visual verification.
        dpi: Resolution in DPI for rendered preview PNGs (default: 150).

    Returns:
        Formatted JSON string containing conversion metadata and optional
        `preview_pages` paths.
    """
    if dpi <= 0:
        raise ValueError(f"dpi must be a positive integer, got {dpi}")

    out_pdf = Path(pdf_path)
    result = dict(convert_to_pdf(Path(docx_path), out_pdf, engine=engine))

    if preview_dir.strip():
        result["preview_pages"] = render_pdf_pages(
            out_pdf,
            Path(preview_dir),
            dpi=dpi,
        )

    return _to_json(result)


def main() -> None:
    """Run the docx-lab-plugin FastMCP stdio server."""
    mcp.run()


if __name__ == "__main__":
    main()
