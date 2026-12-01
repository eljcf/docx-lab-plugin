"""docx-lab-plugin: In-place OOXML lab report editor, WPS sanitizer, auditor, and PDF converter."""

from __future__ import annotations

from .auditor import audit_docx
from .converter import convert_to_pdf, render_pdf_pages
from .inspector import inspect_docx
from .patcher import fill_docx_inplace
from .sanitizer import sanitize_for_wps

__version__ = "0.1.0"

__all__ = [
    "__version__",
    "inspect_docx",
    "fill_docx_inplace",
    "sanitize_for_wps",
    "audit_docx",
    "convert_to_pdf",
    "render_pdf_pages",
]
