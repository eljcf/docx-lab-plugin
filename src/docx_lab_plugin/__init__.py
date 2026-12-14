"""docx-lab-plugin: read, edit and create Word/WPS-compatible .docx files."""

from __future__ import annotations

from pathlib import Path
from typing import Any

from .builder import create_docx
from .editor import edit_docx
from .form import fill_form
from .inspector import inspect_docx

__version__ = "0.2.0"


def fill_docx_inplace(
    template_path: str | Path,
    payload: dict[str, Any],
    output_path: str | Path,
    *,
    overwrite: bool = False,
    base_dir: str | Path | None = None,
) -> dict[str, Any]:
    """Fill a template's cover fields and table sections (shortcut for the ``fill_form`` op)."""
    op = {"op": "fill_form"}
    for key in ("cover_fields", "sections", "keep_together_headings", "isolate_cover"):
        if key in payload:
            op[key] = payload[key]
    result = edit_docx(template_path, [op], output_path, overwrite=overwrite, base_dir=base_dir)
    return {"output_path": result["output_path"], **result["results"][0]}


__all__ = [
    "__version__",
    "create_docx",
    "edit_docx",
    "fill_docx_inplace",
    "fill_form",
    "inspect_docx",
]
