#!/usr/bin/env python3
"""Reproducible end-to-end evaluation & benchmark suite for docx-lab-plugin.

Measures structural preservation, 12-point OOXML/WPS compatibility auditing,
Word-free PDF rendering (dxpdf), and negative-case robustness across 4 test
scenarios without requiring Microsoft Word, WPS Office, or external private
files.

Usage:
    uv run --extra dev python eval/run_eval.py
    uv run --extra dev python eval/run_eval.py --check
    uv run --extra dev python eval/run_eval.py --out eval/results/latest.json
"""

from __future__ import annotations

import argparse
import importlib.metadata
import json
import platform
import statistics
import sys
import tempfile
import zipfile
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

import pymupdf
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_ROW_HEIGHT_RULE, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor

from docx_lab_plugin import (
    __version__,
    audit_docx,
    convert_to_pdf,
    fill_docx_inplace,
    inspect_docx,
    render_pdf_pages,
)

REPO_ROOT = Path(__file__).resolve().parent.parent
EXAMPLE_DIR = REPO_ROOT / "examples" / "lab_report"


def _set_font(run: Any, ea: str = "宋体", asc: str = "Times New Roman", sz: float = 10.5, bold: bool = False, italic: bool = False, color: RGBColor | None = None) -> None:
    run.font.name = asc
    run.font.size = Pt(sz)
    run.bold = bold
    run.italic = italic
    if color is not None:
        run.font.color.rgb = color
    r_pr = run._r.get_or_add_rPr()
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.insert(0, r_fonts)
    r_fonts.set(qn("w:eastAsia"), ea)
    r_fonts.set(qn("w:ascii"), asc)
    r_fonts.set(qn("w:hAnsi"), asc)


def _make_sample_image(path: Path, width: int, height: int, fmt: str = "png", gray: int = 180) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    pix = pymupdf.Pixmap(pymupdf.csRGB, pymupdf.IRect(0, 0, width, height), False)
    pix.clear_with(gray)
    path.write_bytes(pix.tobytes(fmt))
    return path


def _count_hf_parts(docx_path: Path) -> int:
    with zipfile.ZipFile(docx_path, "r") as zf:
        return sum(
            1
            for n in zf.namelist()
            if (n.startswith("word/header") or n.startswith("word/footer")) and n.endswith(".xml")
        )


def _measure_pdf(docx_path: Path, pdf_path: Path, runs: int = 3) -> dict[str, Any]:
    latencies: list[float] = []
    last_res: dict[str, Any] = {}
    for _ in range(runs):
        last_res = convert_to_pdf(docx_path, pdf_path, engine="dxpdf")
        latencies.append(float(last_res["elapsed_ms"]))
    pdf_doc = pymupdf.open(str(pdf_path))
    try:
        pages = len(pdf_doc)
    finally:
        pdf_doc.close()
    return {
        "engine": last_res["engine"],
        "valid_pdf": pdf_path.read_bytes()[:4] == b"%PDF",
        "pages": pages,
        "size_bytes": int(last_res["size_bytes"]),
        "median_ms": round(statistics.median(latencies), 1),
        "runs_ms": [round(x, 1) for x in latencies],
    }


def _eval_case_1_institutional(tmp_dir: Path) -> dict[str, Any]:
    """Case 1: Bundled realistic Chinese university lab report template."""
    template = EXAMPLE_DIR / "template.docx"
    payload_path = EXAMPLE_DIR / "payload.json"
    raw_payload = json.loads(payload_path.read_text(encoding="utf-8"))

    # Resolve bundled relative screenshot paths against examples/lab_report/
    sections = {}
    for sec_name, items in raw_payload["sections"].items():
        resolved = []
        for item in items:
            if item.get("type") == "image":
                item = {**item, "path": str((EXAMPLE_DIR / item["path"]).resolve())}
            resolved.append(item)
        sections[sec_name] = resolved
    payload = {**raw_payload, "sections": sections}

    raw_audit = audit_docx(template)
    raw_inspect = inspect_docx(template)
    hf_before = _count_hf_parts(template)

    out_docx = tmp_dir / "case1_filled.docx"
    out_pdf = tmp_dir / "case1_filled.pdf"
    fill_res = fill_docx_inplace(template, payload, out_docx, sanitize_wps=True)
    after_audit = audit_docx(out_docx)
    hf_after = _count_hf_parts(out_docx)
    pdf_metrics = _measure_pdf(out_docx, out_pdf, runs=3)
    preview_pngs = render_pdf_pages(out_pdf, tmp_dir / "case1_previews", dpi=120)

    passed = (
        after_audit["passed"]
        and after_audit["pass_count"] == 12
        and hf_before == hf_after
        and len(fill_res["filled_cover_fields"]) == 6
        and len(fill_res["filled_sections"]) == 2
        and fill_res["images_inserted"] == 2
        and pdf_metrics["valid_pdf"]
        and pdf_metrics["pages"] == 4
        and len(preview_pngs) == 4
    )
    return {
        "id": "institutional_lab_report",
        "description": "Bundled university lab report (multi-slot cover, red hints, exact-height trap, 2 screenshots)",
        "passed": passed,
        "diagnostics_detected": len(raw_inspect["diagnostics"]),
        "audit_before": f"{raw_audit['pass_count']}/{raw_audit['total_checks']}",
        "audit_after": f"{after_audit['pass_count']}/{after_audit['total_checks']}",
        "header_footer_parts_preserved": hf_before == hf_after,
        "cover_fields_filled": len(fill_res["filled_cover_fields"]),
        "images_inserted": fill_res["images_inserted"],
        "pdf": pdf_metrics,
        "issues": after_audit["issues"],
    }


def _build_complex_stress_template(path: Path, shot_1: Path, shot_2: Path) -> None:
    """Case 2: Merged cells (gridSpan+vMerge), OMML math, side-by-side images, repeating header."""
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
    sec.top_margin = sec.bottom_margin = Cm(2.2)
    sec.left_margin = sec.right_margin = Cm(2.5)

    hp = sec.header.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    hp._p.get_or_add_pPr().append(
        parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="6" w:space="4" w:color="4B5563"/></w:pBdr>')
    )
    _set_font(hp.add_run("Eval Case 2: Merged Table · OMML Formula · Multi-Page Header"), sz=9)

    fp = sec.footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _set_font(fp.add_run("Page "), sz=9)
    fp._p.append(parse_xml(f'<w:fldSimple {nsdecls("w")} w:instr="PAGE"/>'))
    _set_font(fp.add_run(" / "), sz=9)
    fp._p.append(parse_xml(f'<w:fldSimple {nsdecls("w")} w:instr="NUMPAGES"/>'))

    tp = doc.add_paragraph()
    tp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _set_font(tp.add_run("复杂实验报告压力评估样本"), ea="黑体", asc="SimHei", sz=16, bold=True)

    p_meta = doc.add_paragraph()
    _set_font(p_meta.add_run("实验员："), ea="黑体", asc="SimHei", sz=11, bold=True)
    r_ul = p_meta.add_run("          ")
    r_ul.underline = True
    _set_font(r_ul, ea="黑体", asc="SimHei", sz=11, bold=True)

    # Merged header + data table
    t1 = doc.add_table(rows=5, cols=4)
    t1.alignment = WD_TABLE_ALIGNMENT.CENTER
    t1._tbl.tblPr.append(
        parse_xml(
            f'<w:tblBorders {nsdecls("w")}>'
            '  <w:top w:val="single" w:sz="8" w:space="0" w:color="333333"/>'
            '  <w:left w:val="single" w:sz="8" w:space="0" w:color="333333"/>'
            '  <w:bottom w:val="single" w:sz="8" w:space="0" w:color="333333"/>'
            '  <w:right w:val="single" w:sz="8" w:space="0" w:color="333333"/>'
            '  <w:insideH w:val="single" w:sz="4" w:space="0" w:color="333333"/>'
            '  <w:insideV w:val="single" w:sz="4" w:space="0" w:color="333333"/>'
            "</w:tblBorders>"
        )
    )
    _set_font(t1.cell(0, 0).paragraphs[0].add_run("组别"), ea="黑体", sz=10, bold=True)
    m = t1.cell(0, 1).merge(t1.cell(0, 3))
    m.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    _set_font(m.paragraphs[0].add_run("拦截性能指标"), ea="黑体", sz=10, bold=True)
    t1.cell(0, 0).merge(t1.cell(1, 0))
    t1.cell(0, 0).vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    for idx, lbl in enumerate(["协议", "拦截率", "时延(ms)"], start=1):
        _set_font(t1.cell(1, idx).paragraphs[0].add_run(lbl), ea="黑体", sz=10, bold=True)
    t1.cell(2, 0).merge(t1.cell(3, 0))
    _set_font(t1.cell(2, 0).paragraphs[0].add_run("TCP"), sz=10, bold=True)
    for r_i, vals in [(2, ["FTP", "100%", "0.42"]), (3, ["Telnet", "100%", "0.39"]), (4, ["ICMP", "100%", "0.31"])]:
        if r_i == 4:
            _set_font(t1.cell(4, 0).paragraphs[0].add_run("ICMP"), sz=10, bold=True)
        for off, v in enumerate(vals, start=1):
            _set_font(t1.cell(r_i, off).paragraphs[0].add_run(v), sz=10)

    # Native OMML math formula
    p_math = doc.add_paragraph()
    p_math.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_math._p.append(
        parse_xml(
            '<m:oMathPara xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">'
            "  <m:oMath>"
            "    <m:r><m:t>Throughput = </m:t></m:r>"
            "    <m:f><m:num><m:r><m:t>N</m:t></m:r></m:num><m:den><m:r><m:t>T</m:t></m:r></m:den></m:f>"
            "    <m:r><m:t>,  c = </m:t></m:r>"
            "    <m:sSup><m:e><m:r><m:t>m</m:t></m:r></m:e><m:sup><m:r><m:t>e</m:t></m:r></m:sup></m:sSup>"
            "    <m:r><m:t> mod n</m:t></m:r>"
            "  </m:oMath>"
            "</m:oMathPara>"
        )
    )

    # Side-by-side 2-column screenshot comparison table
    t_img = doc.add_table(rows=2, cols=2)
    t_img.alignment = WD_TABLE_ALIGNMENT.CENTER
    for ci, (img_p, cap) in enumerate([(shot_1, "(a) FTP 拦截"), (shot_2, "(b) Ping 拦截")]):
        pi = t_img.cell(0, ci).paragraphs[0]
        pi.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pi.add_run().add_picture(str(img_p), width=Cm(7.0))
        pc = t_img.cell(1, ci).paragraphs[0]
        pc.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _set_font(pc.add_run(cap), sz=9.5)

    # Fillable results cell + multi-page repeating-header table
    t_fill = doc.add_table(rows=2, cols=1)
    t_fill.alignment = WD_TABLE_ALIGNMENT.CENTER
    t_fill._tbl.tblPr.append(
        parse_xml(
            f'<w:tblBorders {nsdecls("w")}>'
            '  <w:top w:val="single" w:sz="8" w:space="0" w:color="000000"/>'
            '  <w:left w:val="single" w:sz="8" w:space="0" w:color="000000"/>'
            '  <w:bottom w:val="single" w:sz="8" w:space="0" w:color="000000"/>'
            '  <w:right w:val="single" w:sz="8" w:space="0" w:color="000000"/>'
            '  <w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
            '  <w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
            "</w:tblBorders>"
        )
    )
    _set_font(t_fill.cell(0, 0).paragraphs[0].add_run("分析说明："), sz=10.5)
    _set_font(t_fill.cell(0, 0).add_paragraph().add_run("（请填写分析结论）"), sz=10.5, color=RGBColor(0xFF, 0x00, 0x00))
    _set_font(t_fill.cell(1, 0).paragraphs[0].add_run("参考说明："), sz=10.5)
    _set_font(t_fill.cell(1, 0).add_paragraph().add_run("所有规则均按链顺序执行并记录报文计数。"), sz=10.5)

    t_long = doc.add_table(rows=22, cols=3)
    t_long.alignment = WD_TABLE_ALIGNMENT.CENTER
    t_long.rows[0]._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
    for ci, hdr in enumerate(["序号", "规则命令", "说明"]):
        _set_font(t_long.cell(0, ci).paragraphs[0].add_run(hdr), ea="黑体", sz=9.5, bold=True)
    for r_i in range(1, 22):
        _set_font(t_long.cell(r_i, 0).paragraphs[0].add_run(str(r_i)), sz=9.5)
        _set_font(t_long.cell(r_i, 1).paragraphs[0].add_run(f"iptables -A INPUT -p tcp --dport {8000+r_i} -j DROP"), asc="Consolas", sz=9)
        _set_font(t_long.cell(r_i, 2).paragraphs[0].add_run(f"阻断端口 {8000+r_i} 入站连接"), sz=9.5)

    doc.save(str(path))


def _eval_case_2_complex_stress(tmp_dir: Path) -> dict[str, Any]:
    """Case 2: Merged tables, OMML math, side-by-side images, multi-page repeating headers."""
    shot_1 = EXAMPLE_DIR / "screenshots" / "shot_1_ftp_block.png"
    shot_2 = EXAMPLE_DIR / "screenshots" / "shot_2_ping_block.png"
    src_docx = tmp_dir / "stress_template.docx"
    _build_complex_stress_template(src_docx, shot_1, shot_2)

    raw_audit = audit_docx(src_docx)
    out_docx = tmp_dir / "stress_filled.docx"
    out_pdf = tmp_dir / "stress_filled.pdf"

    fill_docx_inplace(
        src_docx,
        {
            "cover_fields": {"实验员": "李华"},
            "sections": {
                "分析说明": [
                    {"type": "paragraph", "text": "合并表格、OMML 公式、并排截图与跨页重复表头全部完成原位验证。"},
                ]
            },
        },
        out_docx,
        sanitize_wps=True,
    )
    after_audit = audit_docx(out_docx)
    pdf_metrics = _measure_pdf(out_docx, out_pdf, runs=3)

    passed = (
        after_audit["passed"]
        and after_audit["pass_count"] == 12
        and pdf_metrics["valid_pdf"]
        and pdf_metrics["pages"] >= 2
    )
    return {
        "id": "complex_merged_stress",
        "description": "Merged cells (gridSpan+vMerge), native OMML formula, side-by-side images, repeating tblHeader",
        "passed": passed,
        "audit_before": f"{raw_audit['pass_count']}/{raw_audit['total_checks']}",
        "audit_after": f"{after_audit['pass_count']}/{after_audit['total_checks']}",
        "pdf": pdf_metrics,
        "issues": after_audit["issues"],
    }


def _eval_case_3_edge_cases(tmp_dir: Path) -> dict[str, Any]:
    """Case 3: No reference body, colon-only cover label, tall portrait JPEG, untouched exact-height row."""
    doc = Document()
    p1 = doc.add_paragraph()
    _set_font(p1.add_run("姓名："), ea="黑体", sz=12, bold=True)

    tbl = doc.add_table(rows=2, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.rows[0].cells[0].width = Cm(14.0)
    tbl.rows[1].cells[0].width = Cm(14.0)
    tbl._tbl.tblPr.append(
        parse_xml(
            f'<w:tblBorders {nsdecls("w")}>'
            '  <w:top w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
            '  <w:left w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
            '  <w:bottom w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
            '  <w:right w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
            '  <w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
            '  <w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
            "</w:tblBorders>"
        )
    )
    _set_font(tbl.cell(0, 0).paragraphs[0].add_run("实验记录："), sz=10.5)
    _set_font(tbl.cell(0, 0).add_paragraph().add_run("（请填写）"), sz=10.5, color=RGBColor(0xFF, 0x00, 0x00))

    # Row 1: untouched long cell with exact-height trap
    _set_font(tbl.cell(1, 0).paragraphs[0].add_run("附注说明："), sz=10.5)
    _set_font(tbl.cell(1, 0).add_paragraph().add_run("这是一段保留不改的较长说明文字，用于验证清洗器会自动解除未触碰长行的固定行高截断风险。"), sz=10.5)
    tbl.rows[1].height = Cm(1.2)
    tbl.rows[1].height_rule = WD_ROW_HEIGHT_RULE.EXACTLY

    src_docx = tmp_dir / "edge_template.docx"
    doc.save(str(src_docx))
    tall_jpg = _make_sample_image(tmp_dir / "imgs" / "tall_portrait.jpg", 420, 1260, fmt="jpeg", gray=160)

    out_docx = tmp_dir / "edge_filled.docx"
    out_pdf = tmp_dir / "edge_filled.pdf"
    fill_res = fill_docx_inplace(
        src_docx,
        {
            "cover_fields": {"姓名": "陈晓"},
            "sections": {
                "实验记录": [
                    {"type": "paragraph", "text": "在无参考正文段落时自动回退至标准中文字体样式，并验证竖向长 JPEG 高度上限约束。"},
                    {"type": "image", "path": str(tall_jpg), "caption": "图 1  竖向 JPEG 高度上限验证"},
                ]
            },
        },
        out_docx,
        sanitize_wps=True,
    )
    after_audit = audit_docx(out_docx)
    pdf_metrics = _measure_pdf(out_docx, out_pdf, runs=3)

    passed = (
        after_audit["passed"]
        and after_audit["pass_count"] == 12
        and fill_res["images_inserted"] == 1
        and pdf_metrics["valid_pdf"]
        and pdf_metrics["pages"] >= 2
    )
    return {
        "id": "edge_no_ref_jpeg_portrait",
        "description": "No reference body fallback, colon-only label, tall portrait JPEG height cap, untouched exact-height row",
        "passed": passed,
        "audit_after": f"{after_audit['pass_count']}/{after_audit['total_checks']}",
        "pdf": pdf_metrics,
        "issues": after_audit["issues"],
    }


def _eval_case_4_negative_robustness(tmp_dir: Path) -> dict[str, Any]:
    """Case 4: Robustness against corrupted archives, missing images, and strict audit rejection."""
    bad_docx = tmp_dir / "corrupted.docx"
    bad_docx.write_bytes(b"not-a-valid-zip-archive")
    bad_audit = audit_docx(bad_docx)
    bad_zip_rejected = (not bad_audit["passed"]) and bad_audit["pass_count"] == 0

    raw_audit = audit_docx(EXAMPLE_DIR / "template.docx")
    raw_rejected = not raw_audit["passed"]

    missing_img_raised = False
    try:
        fill_docx_inplace(
            EXAMPLE_DIR / "template.docx",
            {"sections": {"实验步骤与结果": [{"type": "image", "path": str(tmp_dir / "does_not_exist.png")}]}},
            tmp_dir / "should_fail.docx",
        )
    except FileNotFoundError:
        missing_img_raised = True

    passed = bad_zip_rejected and raw_rejected and missing_img_raised
    return {
        "id": "negative_robustness",
        "description": "Corrupted ZIP rejection, raw template strict-audit failure, and missing-image error handling",
        "passed": passed,
        "checks": {
            "corrupted_zip_rejected": bad_zip_rejected,
            "raw_template_flagged_by_audit": raw_rejected,
            "missing_image_raises_file_not_found": missing_img_raised,
        },
    }


def run_all_evals() -> dict[str, Any]:
    dxpdf_ver = "unknown"
    try:
        dxpdf_ver = importlib.metadata.version("dxpdf")
    except importlib.metadata.PackageNotFoundError:
        pass

    with tempfile.TemporaryDirectory(prefix="docx_lab_eval_") as tmp_str:
        tmp_dir = Path(tmp_str)
        cases = [
            _eval_case_1_institutional(tmp_dir),
            _eval_case_2_complex_stress(tmp_dir),
            _eval_case_3_edge_cases(tmp_dir),
            _eval_case_4_negative_robustness(tmp_dir),
        ]

    all_passed = all(c["passed"] for c in cases)
    return {
        "schema_version": "1.0",
        "timestamp_utc": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
        "environment": {
            "os": platform.system(),
            "arch": platform.machine(),
            "python": platform.python_version(),
            "docx_lab_plugin": __version__,
            "dxpdf": dxpdf_ver,
        },
        "summary": {
            "cases_passed": sum(1 for c in cases if c["passed"]),
            "cases_total": len(cases),
            "all_passed": all_passed,
        },
        "cases": cases,
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Run reproducible evaluation suite for docx-lab-plugin.")
    parser.add_argument("--out", type=Path, help="Optional JSON path to save evaluation results.")
    parser.add_argument("--check", action="store_true", help="Exit with code 1 if any eval case fails.")
    args = parser.parse_args(argv)

    report = run_all_evals()
    formatted = json.dumps(report, ensure_ascii=False, indent=2)
    if args.out is not None:
        args.out.parent.mkdir(parents=True, exist_ok=True)
        args.out.write_text(formatted + "\n", encoding="utf-8")
    print(formatted)

    if args.check and not report["summary"]["all_passed"]:
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
