"""Tests for PDF conversion (dxpdf + LibreOffice fallback) and PyMuPDF PNG page rendering."""

from __future__ import annotations

import shutil
import sys
from pathlib import Path

import pytest

from docx_lab_plugin import convert_to_pdf, fill_docx_inplace, render_pdf_pages
from docx_lab_plugin import converter as converter_mod
from tests.conftest import POC_SHOT_1, POC_SHOT_2, POC_STRESS, POC_TEMPLATE


def _count_pdf_pages(pdf_path: Path) -> int:
    import pymupdf

    doc = pymupdf.open(str(pdf_path))
    try:
        return len(doc)
    finally:
        doc.close()


def test_convert_filled_synthetic_report_and_render_pages(
    synthetic_template: Path,
    sample_png: Path,
    sample_jpeg: Path,
    tmp_path: Path,
) -> None:
    filled_docx = tmp_path / "filled.docx"
    fill_docx_inplace(
        synthetic_template,
        {
            "cover_fields": {
                "专业": "网络空间安全",
                "报告人": "张明远",
                "学号": "2023150042",
                "班级": "网安2班",
                "实验时间": "2026年12月01日",
            },
            "sections": {
                "实验步骤与结果": [
                    {"type": "subheading", "text": "1. 防火墙规则配置"},
                    {"type": "paragraph", "text": "配置 iptables 拦截 FTP 与 Ping 请求并保存截图证据。" * 6},
                    {"type": "code", "text": "iptables -A INPUT -p tcp --dport 21 -j DROP\niptables -L -n"},
                    {"type": "image", "path": str(sample_png), "caption": "图 1  PNG 验证图"},
                    {"type": "image", "path": str(sample_jpeg), "caption": "图 2  JPEG 验证图"},
                ],
                "实验结论": [
                    {"type": "paragraph", "text": "实验验证成功，封面硬分页隔离与表格跨页渲染正常。"},
                ],
            },
        },
        filled_docx,
        sanitize_wps=True,
    )

    out_pdf = tmp_path / "out" / "filled.pdf"
    res = convert_to_pdf(filled_docx, out_pdf, engine="dxpdf")

    assert Path(res["pdf_path"]) == out_pdf
    assert res["engine"] == "dxpdf"
    assert res["fallback_reason"] is None
    assert res["size_bytes"] > 1000
    assert res["elapsed_ms"] >= 0
    assert out_pdf.read_bytes()[:4] == b"%PDF"

    page_count = _count_pdf_pages(out_pdf)
    assert page_count >= 2, f"Expected multi-page PDF, got {page_count} page(s)"

    preview_dir = tmp_path / "previews"
    rendered = render_pdf_pages(out_pdf, preview_dir, dpi=120)
    assert len(rendered) == page_count
    for idx, img_str in enumerate(rendered, start=1):
        img_path = Path(img_str)
        assert img_path.name == f"page_{idx:02d}.png"
        assert img_path.is_file()
        assert img_path.read_bytes()[:8] == b"\x89PNG\r\n\x1a\n"


@pytest.mark.skipif(
    not (POC_TEMPLATE.is_file() and POC_SHOT_1.is_file() and POC_SHOT_2.is_file()),
    reason="Reference PoC template not present",
)
def test_convert_filled_real_poc_report_via_dxpdf(tmp_path: Path) -> None:
    template_copy = tmp_path / "template_raw.docx"
    shutil.copy2(POC_TEMPLATE, template_copy)
    filled_docx = tmp_path / "poc_filled.docx"

    fill_docx_inplace(
        template_copy,
        {
            "cover_fields": {
                "专业": "网络空间安全",
                "报告人": "张明远",
                "学号": "2023150042",
                "班级": "网安2班",
                "实验时间": "2026年11月28日",
                "实验报告提交时间": "2026年12月01日",
            },
            "sections": {
                "实验步骤与结果": [
                    {"type": "subheading", "text": "1. 禁止 FTP 访问"},
                    {"type": "paragraph", "text": "添加 TCP 21 端口 DROP 规则并测试。"},
                    {"type": "code", "text": "iptables -A INPUT -p tcp --dport 21 -j DROP"},
                    {"type": "image", "path": str(POC_SHOT_1), "caption": "图 1  FTP 拦截结果"},
                    {"type": "subheading", "text": "2. 禁止 Ping 探测"},
                    {"type": "image", "path": str(POC_SHOT_2), "caption": "图 2  Ping 拦截结果"},
                ],
                "实验结论": [
                    {"type": "paragraph", "text": "防火墙实验全部验证通过。"},
                ],
            },
        },
        filled_docx,
    )

    out_pdf = tmp_path / "poc_filled.pdf"
    res = convert_to_pdf(filled_docx, out_pdf, engine="auto")
    assert res["engine"] == "dxpdf"
    assert out_pdf.is_file() and res["size_bytes"] > 5000
    assert _count_pdf_pages(out_pdf) >= 3


@pytest.mark.skipif(not POC_STRESS.is_file(), reason="Reference PoC stress_test.docx not present")
def test_convert_real_stress_test_docx_via_dxpdf(tmp_path: Path) -> None:
    out_pdf = tmp_path / "stress_test.pdf"
    res = convert_to_pdf(POC_STRESS, out_pdf, engine="dxpdf")

    assert res["engine"] == "dxpdf"
    assert out_pdf.is_file()
    assert res["size_bytes"] > 5000
    assert out_pdf.read_bytes()[:4] == b"%PDF"
    assert _count_pdf_pages(out_pdf) >= 2


def test_converter_error_handling_and_auto_fallback(
    synthetic_template: Path,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    # Unknown engine
    with pytest.raises(ValueError, match="Unsupported PDF engine"):
        convert_to_pdf(synthetic_template, tmp_path / "x.pdf", engine="wkhtmltopdf")

    # Missing DOCX
    with pytest.raises(FileNotFoundError):
        convert_to_pdf(tmp_path / "missing.docx", tmp_path / "x.pdf", engine="auto")

    # Auto fallback from dxpdf -> libreoffice
    def fake_dxpdf_fail(src: Path, dst: Path) -> None:
        raise RuntimeError("simulated dxpdf crash")

    def fake_lo_ok(src: Path, dst: Path) -> None:
        dst.write_bytes(b"%PDF-1.4\n%simulated\n")

    monkeypatch.setattr(converter_mod, "_convert_with_dxpdf", fake_dxpdf_fail)
    monkeypatch.setattr(converter_mod, "_convert_with_libreoffice", fake_lo_ok)

    fallback_pdf = tmp_path / "fallback.pdf"
    res = convert_to_pdf(synthetic_template, fallback_pdf, engine="auto")
    assert res["engine"] == "libreoffice"
    assert res["fallback_reason"] == "simulated dxpdf crash"
    assert fallback_pdf.read_bytes().startswith(b"%PDF")

    # Both engines fail in auto mode
    def fake_lo_fail(src: Path, dst: Path) -> None:
        raise RuntimeError("simulated soffice missing")

    monkeypatch.setattr(converter_mod, "_convert_with_libreoffice", fake_lo_fail)
    with pytest.raises(RuntimeError, match="dxpdf error: simulated dxpdf crash"):
        convert_to_pdf(synthetic_template, tmp_path / "fail.pdf", engine="auto")


def test_render_pdf_pages_errors(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    dummy_pdf = tmp_path / "dummy.pdf"
    dummy_pdf.write_bytes(b"%PDF-1.4\n")

    with pytest.raises(ValueError, match="dpi"):
        render_pdf_pages(dummy_pdf, tmp_path / "out", dpi=0)

    with pytest.raises(FileNotFoundError):
        render_pdf_pages(tmp_path / "missing.pdf", tmp_path / "out", dpi=150)

    # Simulate PyMuPDF missing -> clear RuntimeError with install hint
    monkeypatch.setitem(sys.modules, "pymupdf", None)
    monkeypatch.setitem(sys.modules, "fitz", None)
    with pytest.raises(RuntimeError, match="PyMuPDF"):
        render_pdf_pages(dummy_pdf, tmp_path / "out", dpi=150)
