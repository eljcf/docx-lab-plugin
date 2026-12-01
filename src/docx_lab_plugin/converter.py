"""Cross-platform DOCX-to-PDF conversion (Rust+Skia dxpdf primary + LibreOffice fallback) and PNG rendering."""

from __future__ import annotations

import os
import shutil
import subprocess
import tempfile
import time
from pathlib import Path
from typing import Any

SUPPORTED_ENGINES: tuple[str, ...] = ("auto", "dxpdf", "libreoffice")


def find_libreoffice_binary() -> Path | None:
    """Locate a LibreOffice ``soffice`` executable across Windows, macOS, and Linux."""
    for name in ("soffice", "libreoffice"):
        found = shutil.which(name)
        if found:
            return Path(found)

    candidates: list[Path] = [
        # macOS standard locations
        Path("/Applications/LibreOffice.app/Contents/MacOS/soffice"),
        Path.home() / "Applications" / "LibreOffice.app" / "Contents" / "MacOS" / "soffice",
        # Linux standard locations
        Path("/usr/bin/soffice"),
        Path("/usr/bin/libreoffice"),
        Path("/usr/local/bin/soffice"),
    ]

    # Windows standard locations
    for env_var in ("PROGRAMFILES", "PROGRAMFILES(X86)", "LOCALAPPDATA"):
        base = os.environ.get(env_var)
        if not base:
            continue
        base_path = Path(base)
        candidates.append(base_path / "LibreOffice" / "program" / "soffice.exe")
        candidates.append(base_path / "Programs" / "LibreOffice" / "program" / "soffice.exe")

    for candidate in candidates:
        if candidate.is_file():
            return candidate
    return None


def _convert_with_dxpdf(src: Path, dst: Path) -> None:
    try:
        import dxpdf  # type: ignore[import-untyped]
    except ImportError as exc:
        raise RuntimeError(
            "dxpdf is not installed. Install it with: pip install 'dxpdf>=0.8.0'"
        ) from exc

    dxpdf.convert_file(str(src), str(dst))
    if not dst.is_file() or dst.stat().st_size == 0:
        raise RuntimeError(f"dxpdf did not produce a non-empty PDF at: {dst}")

    with dst.open("rb") as fh:
        header = fh.read(4)
    if header != b"%PDF":
        raise RuntimeError(f"dxpdf output is not a valid PDF file: {dst}")


def _convert_with_libreoffice(src: Path, dst: Path) -> None:
    soffice = find_libreoffice_binary()
    if soffice is None:
        raise RuntimeError(
            "LibreOffice (soffice) was not found on PATH or standard install locations."
        )

    with tempfile.TemporaryDirectory(prefix="docx_lab_lo_") as tmp_dir:
        tmp_root = Path(tmp_dir)
        out_dir = tmp_root / "out"
        profile_dir = tmp_root / "profile"
        out_dir.mkdir(parents=True, exist_ok=True)
        profile_dir.mkdir(parents=True, exist_ok=True)

        cmd = [
            str(soffice),
            f"-env:UserInstallation={profile_dir.resolve().as_uri()}",
            "--headless",
            "--nologo",
            "--nodefault",
            "--nofirststartwizard",
            "--convert-to",
            "pdf",
            "--outdir",
            str(out_dir),
            str(src.resolve()),
        ]
        proc = subprocess.run(
            cmd,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=120,
            check=False,
        )
        if proc.returncode != 0:
            err_msg = (proc.stderr or proc.stdout or "").strip()
            raise RuntimeError(
                f"LibreOffice conversion failed (exit {proc.returncode}): {err_msg}"
            )

        generated = out_dir / f"{src.stem}.pdf"
        if not generated.is_file():
            pdfs = list(out_dir.glob("*.pdf"))
            if not pdfs:
                raise RuntimeError(
                    f"LibreOffice completed but produced no PDF in {out_dir}"
                )
            generated = pdfs[0]

        if generated.stat().st_size == 0:
            raise RuntimeError("LibreOffice produced an empty PDF file.")

        shutil.copy2(generated, dst)


def convert_to_pdf(
    docx_path: str | Path,
    pdf_path: str | Path,
    *,
    engine: str = "auto",
) -> dict[str, Any]:
    """Convert a ``.docx`` file to PDF using ``dxpdf`` (primary) or LibreOffice headless.

    Args:
        docx_path: Input ``.docx`` file path.
        pdf_path: Output ``.pdf`` file path (parent directories created automatically).
        engine: ``"auto"`` (uses ``dxpdf`` first, falls back to LibreOffice),
            ``"dxpdf"``, or ``"libreoffice"``.

    Returns:
        Metadata dictionary with ``pdf_path``, ``engine``, ``size_bytes``,
        ``elapsed_ms``, and ``fallback_reason``.
    """
    normalized_engine = engine.strip().lower()
    if normalized_engine not in SUPPORTED_ENGINES:
        raise ValueError(
            f"Unsupported PDF engine {engine!r}. Expected one of: {', '.join(SUPPORTED_ENGINES)}"
        )

    src = Path(docx_path)
    if not src.is_file():
        raise FileNotFoundError(f"Input DOCX file not found: {src}")

    dst = Path(pdf_path)
    dst.parent.mkdir(parents=True, exist_ok=True)

    start = time.perf_counter()
    used_engine = normalized_engine
    fallback_reason: str | None = None

    if normalized_engine == "dxpdf":
        _convert_with_dxpdf(src, dst)
        used_engine = "dxpdf"
    elif normalized_engine == "libreoffice":
        _convert_with_libreoffice(src, dst)
        used_engine = "libreoffice"
    else:
        try:
            _convert_with_dxpdf(src, dst)
            used_engine = "dxpdf"
        except Exception as dx_exc:
            fallback_reason = str(dx_exc)
            try:
                _convert_with_libreoffice(src, dst)
                used_engine = "libreoffice"
            except Exception as lo_exc:
                raise RuntimeError(
                    f"PDF conversion failed with all engines. "
                    f"dxpdf error: {dx_exc} | libreoffice error: {lo_exc}"
                ) from lo_exc

    elapsed_ms = round((time.perf_counter() - start) * 1000.0, 1)
    return {
        "pdf_path": str(dst),
        "engine": used_engine,
        "size_bytes": dst.stat().st_size,
        "elapsed_ms": elapsed_ms,
        "fallback_reason": fallback_reason,
    }


def render_pdf_pages(
    pdf_path: str | Path,
    out_dir: str | Path,
    *,
    dpi: int = 150,
) -> list[str]:
    """Render every page of a PDF to PNG images using PyMuPDF (``fitz``).

    Args:
        pdf_path: Input PDF file path.
        out_dir: Directory where ``page_01.png``, ``page_02.png``, ... will be written.
        dpi: Render resolution in dots per inch (default: 150).

    Returns:
        Ordered list of generated PNG file paths as strings.
    """
    if dpi <= 0:
        raise ValueError(f"dpi must be a positive integer, got {dpi}")

    src = Path(pdf_path)
    if not src.is_file():
        raise FileNotFoundError(f"PDF file not found: {src}")

    try:
        import pymupdf as fitz  # type: ignore[import-untyped]
    except ImportError:
        try:
            import fitz  # type: ignore[import-untyped]
        except ImportError as exc:
            raise RuntimeError(
                "PyMuPDF (pymupdf/fitz) is required to render PDF pages to PNG previews. "
                "Install optional preview support with: pip install 'docx-lab-plugin[preview]' "
                "(or: uv pip install pymupdf)"
            ) from exc

    target_dir = Path(out_dir)
    target_dir.mkdir(parents=True, exist_ok=True)

    rendered_paths: list[str] = []
    pdf_doc = fitz.open(str(src))
    try:
        for page_num in range(len(pdf_doc)):
            page = pdf_doc[page_num]
            pix = page.get_pixmap(dpi=dpi)
            img_path = target_dir / f"page_{page_num + 1:02d}.png"
            pix.save(str(img_path))
            rendered_paths.append(str(img_path))
    finally:
        pdf_doc.close()

    return rendered_paths
