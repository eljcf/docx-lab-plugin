"""Shared pytest fixtures: synthetic templates, pure-Python images and an OOXML schema-order guard."""

from __future__ import annotations

import struct
import zipfile
import zlib
from collections import Counter
from pathlib import Path
from typing import Any

import pytest
from docx import Document
from docx.enum.table import WD_ROW_HEIGHT_RULE, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor
from lxml import etree

from docx_lab_plugin import ooxml

REPO_ROOT = Path(__file__).resolve().parent.parent
EXAMPLE_DIR = REPO_ROOT / "examples" / "lab_report"
EXAMPLE_TEMPLATE = EXAMPLE_DIR / "template.docx"

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = {
    "w": W_NS,
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}


# --------------------------------------------------------------------------------------
# Pure-Python images
# --------------------------------------------------------------------------------------


def _png_chunk(tag: bytes, data: bytes) -> bytes:
    return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", zlib.crc32(tag + data) & 0xFFFFFFFF)


def make_png(path: Path, width: int, height: int, rgb: tuple[int, int, int] = (200, 200, 200)) -> Path:
    """Write a valid solid-colour 8-bit RGB PNG of exact pixel dimensions (zlib + struct only)."""
    path.parent.mkdir(parents=True, exist_ok=True)
    row = b"\x00" + bytes(rgb) * width
    raw = row * height
    ihdr = struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0)
    data = (
        b"\x89PNG\r\n\x1a\n"
        + _png_chunk(b"IHDR", ihdr)
        + _png_chunk(b"IDAT", zlib.compress(raw, 9))
        + _png_chunk(b"IEND", b"")
    )
    path.write_bytes(data)
    return path


def make_bmp(path: Path, width: int, height: int, rgb: tuple[int, int, int] = (120, 160, 200)) -> Path:
    """Write a valid 24-bit uncompressed BMP."""
    path.parent.mkdir(parents=True, exist_ok=True)
    row_size = (width * 3 + 3) & ~3
    pixel = bytes((rgb[2], rgb[1], rgb[0]))
    row = pixel * width + b"\x00" * (row_size - width * 3)
    pixels = row * height
    header = b"BM" + struct.pack("<IHHI", 14 + 40 + len(pixels), 0, 0, 54)
    dib = struct.pack("<IiiHHIIiiII", 40, width, height, 1, 24, 0, len(pixels), 2835, 2835, 0, 0)
    path.write_bytes(header + dib + pixels)
    return path


# --------------------------------------------------------------------------------------
# XML helpers
# --------------------------------------------------------------------------------------


def read_part(docx_path: Path, name: str) -> etree._Element:
    with zipfile.ZipFile(docx_path) as zf:
        return etree.fromstring(zf.read(name))


def part_names(docx_path: Path) -> list[str]:
    with zipfile.ZipFile(docx_path) as zf:
        return zf.namelist()


def _clark(tag: str) -> str:
    prefix, local = tag.split(":")
    if prefix != "w":
        return ""
    return f"{{{W_NS}}}{local}"


_ORDER_CHECKS: dict[str, tuple[str, ...]] = {
    "w:pPr": ooxml.P_PR_ORDER,
    "w:rPr": ooxml.R_PR_ORDER,
    "w:tblPr": ooxml.TBL_PR_ORDER,
    "w:tcPr": ooxml.TC_PR_ORDER,
    "w:trPr": ooxml.TR_PR_ORDER,
    "w:sectPr": ooxml.SECT_PR_ORDER,
    "w:compat": ooxml.COMPAT_ORDER,
    "w:settings": ooxml.SETTINGS_ORDER,
}


def schema_order_violations(root: etree._Element, part: str = "") -> list[str]:
    """Children of the checked containers must follow the ECMA order of ``ooxml.*_ORDER``."""
    problems: list[str] = []
    for container, order in _ORDER_CHECKS.items():
        pos = {}
        for i, tag in enumerate(order):
            clark = _clark(tag)
            if clark:
                pos.setdefault(clark, i)
        for el in root.iter(_clark(container)):
            last_pos, last_tag = -1, None
            for child in el:
                if not isinstance(child.tag, str):
                    continue
                p = pos.get(child.tag)
                if p is None:
                    continue  # unknown/extension element: ignored
                if p < last_pos:
                    problems.append(
                        f"{part}: <{container}> has {etree.QName(child).localname} after "
                        f"{etree.QName(last_tag).localname}"
                    )
                last_pos, last_tag = p, child.tag
    return problems


def docx_schema_violations(docx_path: Path) -> list[str]:
    problems: list[str] = []
    for name in part_names(docx_path):
        if not (name.startswith("word/") and name.endswith(".xml")) or "/_rels/" in name:
            continue
        if name.split("/")[-1].startswith(("theme", "fontTable", "webSettings")):
            continue
        problems += schema_order_violations(read_part(docx_path, name), name)
    return problems


def assert_schema_order(docx_path: Path, baseline: Path | None = None) -> None:
    """Fail on schema-order violations; with ``baseline`` only violations it lacks count."""
    problems = docx_schema_violations(docx_path)
    if baseline is not None:
        remaining = Counter(problems) - Counter(docx_schema_violations(baseline))
        problems = list(remaining.elements())
    assert not problems, f"{docx_path.name}: schema order violations:\n" + "\n".join(problems[:20])


@pytest.fixture(autouse=True)
def _schema_order_guard(tmp_path: Path):
    """Apply the schema-order check to every .docx a test leaves in its tmp_path."""
    yield
    for path in sorted(tmp_path.rglob("*.docx")):
        if path.name.startswith("."):
            continue
        if not zipfile.is_zipfile(path):
            continue  # deliberately broken inputs
        # Files derived from the shipped example template are compared against it, so a
        # pre-existing quirk of that file is not blamed on the code under test.
        assert_schema_order(path, EXAMPLE_TEMPLATE if path.name.startswith("example") else None)


# --------------------------------------------------------------------------------------
# Synthetic templates
# --------------------------------------------------------------------------------------


def _set_run_font(
    run: Any,
    *,
    ea: str = "宋体",
    asc: str = "Times New Roman",
    size_pt: float = 10.5,
    bold: bool = False,
    underline: bool = False,
    color: RGBColor | None = None,
) -> None:
    run.font.name = asc
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.underline = underline
    if color is not None:
        run.font.color.rgb = color
    r_pr = run._r.get_or_add_rPr()
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.insert(0, r_fonts)
    r_fonts.set(qn("w:ascii"), asc)
    r_fonts.set(qn("w:hAnsi"), asc)
    r_fonts.set(qn("w:eastAsia"), ea)


def _apply_lab_table_borders_and_margins(table: Any) -> None:
    tbl_pr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="12" w:space="0" w:color="000000"/>'
        f'  <w:left w:val="single" w:sz="12" w:space="0" w:color="000000"/>'
        f'  <w:bottom w:val="single" w:sz="12" w:space="0" w:color="000000"/>'
        f'  <w:right w:val="single" w:sz="12" w:space="0" w:color="000000"/>'
        f'  <w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        f'  <w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        f"</w:tblBorders>"
    )
    margins = parse_xml(
        f'<w:tblCellMar {nsdecls("w")}>'
        f'  <w:top w:w="110" w:type="dxa"/>'
        f'  <w:left w:w="160" w:type="dxa"/>'
        f'  <w:bottom w:w="110" w:type="dxa"/>'
        f'  <w:right w:w="160" w:type="dxa"/>'
        f"</w:tblCellMar>"
    )
    ooxml.insert_in_schema_order(tbl_pr, borders, ooxml.TBL_PR_ORDER)
    ooxml.insert_in_schema_order(tbl_pr, margins, ooxml.TBL_PR_ORDER)


def build_synthetic_lab_template(path: Path) -> Path:
    """Build a realistic dirty Chinese university lab report template (no hard break, exact height, fragmented runs)."""
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(2.54)
    sec.bottom_margin = Cm(2.54)
    sec.left_margin = Cm(3.18)
    sec.right_margin = Cm(3.18)
    sec.different_first_page_header_footer = True

    hp = sec.header.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _set_run_font(hp.add_run("深圳大学计算机与软件学院实验报告"), ea="宋体", size_pt=9)

    fp = sec.footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fp._p.append(parse_xml(f'<w:fldSimple {nsdecls("w")} w:instr="PAGE"/>'))

    # Title
    tp = doc.add_paragraph()
    tp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _set_run_font(tp.add_run("实验报告"), ea="黑体", asc="SimHei", size_pt=22, bold=True)

    # Pre-filled cover field
    p_course = doc.add_paragraph()
    _set_run_font(p_course.add_run("课程名称："), ea="黑体", asc="SimHei", size_pt=14, bold=True)
    _set_run_font(
        p_course.add_run("    计算机安全导论    "),
        ea="黑体",
        asc="SimHei",
        size_pt=14,
        bold=True,
        underline=True,
    )

    # Fragmented label + split underline runs: ['专', '业：', '     ', '     ']
    p_major = doc.add_paragraph()
    _set_run_font(p_major.add_run("专"), ea="黑体", asc="SimHei", size_pt=14, bold=True)
    _set_run_font(p_major.add_run("业："), ea="黑体", asc="SimHei", size_pt=14, bold=True)
    _set_run_font(p_major.add_run("      "), ea="黑体", asc="SimHei", size_pt=14, underline=True)
    _set_run_font(p_major.add_run("      "), ea="黑体", asc="SimHei", size_pt=14, underline=True)

    # Multi-slot line: 报告人 / 学号 / 班级
    p_multi = doc.add_paragraph()
    for lbl, spaces in (("报告人：", "        "), ("  学号：", "            "), ("  班级：", "        ")):
        _set_run_font(p_multi.add_run(lbl), ea="黑体", asc="SimHei", size_pt=14, bold=True)
        _set_run_font(p_multi.add_run(spaces), ea="黑体", asc="SimHei", size_pt=14, underline=True)

    # Label WITHOUT any underline run
    p_time = doc.add_paragraph()
    _set_run_font(p_time.add_run("实验时间："), ea="黑体", asc="SimHei", size_pt=14, bold=True)

    # URL & timestamp paragraph (must NOT be misdetected as cover fields)
    p_note = doc.add_paragraph()
    _set_run_font(p_note.add_run("参考链接 http://192.168.10.10:8080 截止 10:30"), ea="宋体", size_pt=10)

    # Cover footer (intentionally NO hard page break before table!)
    p_org = doc.add_paragraph()
    p_org.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _set_run_font(p_org.add_run("教务部制"), ea="宋体", size_pt=10.5)

    # Main 1-column lab report table
    tbl = doc.add_table(rows=5, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _apply_lab_table_borders_and_margins(tbl)

    # Set explicit tblGrid without w:tblLayout="fixed" (to trigger WPS diagnostic)
    tbl_grid = tbl._tbl.find(qn("w:tblGrid"))
    if tbl_grid is not None:
        for gc in tbl_grid.findall(qn("w:gridCol")):
            gc.set(qn("w:w"), "8300")
    for row in tbl.rows:
        tc_pr = row.cells[0]._tc.get_or_add_tcPr()
        tc_w = tc_pr.find(qn("w:tcW"))
        if tc_w is None:
            tc_w = OxmlElement("w:tcW")
            tc_pr.insert(0, tc_w)
        tc_w.set(qn("w:w"), "8300")
        tc_w.set(qn("w:type"), "dxa")

    # Row 0: reference body cell (实验原理)
    c0 = tbl.rows[0].cells[0]
    _set_run_font(c0.paragraphs[0].add_run("实验原理："), ea="宋体", size_pt=10.5, bold=True)
    p0_body = c0.add_paragraph()
    p0_body.paragraph_format.first_line_indent = Cm(0.74)
    p0_body.paragraph_format.line_spacing = 1.35
    _set_run_font(p0_body.add_run("Linux netfilter 框架在内核态提供数据包过滤与状态检测能力。"), ea="宋体", size_pt=10.5)

    # Row 1: fillable cell with red prompt AND exact row height clipping trap
    tbl.rows[1].height = Cm(4.2)
    tbl.rows[1].height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
    c1 = tbl.rows[1].cells[0]
    _set_run_font(c1.paragraphs[0].add_run("实验步骤与结果："), ea="宋体", size_pt=10.5, bold=True)
    p1_red = c1.add_paragraph()
    _set_run_font(
        p1_red.add_run("（请逐条记录实验命令并粘贴截图）"),
        ea="宋体",
        size_pt=10.5,
        color=RGBColor(0xFF, 0x00, 0x00),
    )

    # Row 2: fillable cell with dark-red hint
    c2 = tbl.rows[2].cells[0]
    _set_run_font(c2.paragraphs[0].add_run("实验结论："), ea="宋体", size_pt=10.5, bold=True)
    p2_red = c2.add_paragraph()
    _set_run_font(
        p2_red.add_run("（撰写实验收获及思考）"),
        ea="宋体",
        size_pt=10.5,
        color=RGBColor(0xCC, 0x00, 0x00),
    )

    # Row 3: empty fillable cell without red hint
    c3 = tbl.rows[3].cells[0]
    _set_run_font(c3.paragraphs[0].add_run("思考题解答："), ea="宋体", size_pt=10.5, bold=True)

    # Row 4: compact tail signature block
    c4 = tbl.rows[4].cells[0]
    _set_run_font(c4.paragraphs[0].add_run("指导教师批阅意见："), ea="宋体", size_pt=10.5, bold=True)
    p4_sign = c4.add_paragraph()
    _set_run_font(p4_sign.add_run("教师签字：               日期："), ea="宋体", size_pt=10.5)

    path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(path))
    return path


def build_edge_case_template(path: Path) -> Path:
    """Build a synthetic edge-case template:
    - NO reference body paragraphs anywhere in the table (tests Songti/TNR 10.5pt fallback)
    - Merged cells (gridSpan=2 + vMerge) with STALE oversized tcW to test grid-sync safety
    - Multi-slot cover line with NO underline runs at all + trailing non-underlined label
    - Untouched long row with hRule='exact'
    """
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.left_margin = Cm(2.5)
    sec.right_margin = Cm(2.5)

    # Cover without underline runs at all (multi-slot)
    p_no_ul = doc.add_paragraph()
    _set_run_font(p_no_ul.add_run("姓名：        学号：        "), ea="黑体", asc="SimHei", size_pt=14, bold=True)

    # Cover with one underline run + trailing label without underline run
    p_mixed = doc.add_paragraph()
    _set_run_font(p_mixed.add_run("学院："), ea="黑体", asc="SimHei", size_pt=14, bold=True)
    _set_run_font(p_mixed.add_run("        "), ea="黑体", asc="SimHei", size_pt=14, underline=True)
    _set_run_font(p_mixed.add_run("  指导教师："), ea="黑体", asc="SimHei", size_pt=14, bold=True)

    # Table with 3 columns, merged cells (gridSpan & vMerge), NO non-red body paragraph
    tbl = doc.add_table(rows=4, cols=3)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _apply_lab_table_borders_and_margins(tbl)

    # Explicit 3-column tblGrid: 2000 + 3000 + 3000 = 8000 dxa
    tbl_grid = tbl._tbl.find(qn("w:tblGrid"))
    col_widths = [2000, 3000, 3000]
    if tbl_grid is not None:
        for gc, w in zip(tbl_grid.findall(qn("w:gridCol")), col_widths):
            gc.set(qn("w:w"), str(w))

    # Row 0: vertical merge col 0 (rows 0..1) + horizontal merge cols 1..2 (gridSpan=2)
    m_v = tbl.cell(0, 0).merge(tbl.cell(1, 0))
    _set_run_font(m_v.paragraphs[0].add_run("实验模块"), ea="宋体", size_pt=10.5, bold=True)

    m_h = tbl.cell(0, 1).merge(tbl.cell(0, 2))
    # Inject deliberately STALE oversized tcW (9500 > 6000 gridSpan sum!)
    tc_pr = m_h._tc.get_or_add_tcPr()
    tc_w = tc_pr.find(qn("w:tcW"))
    if tc_w is None:
        tc_w = OxmlElement("w:tcW")
        tc_pr.insert(0, tc_w)
    tc_w.set(qn("w:w"), "9500")
    tc_w.set(qn("w:type"), "dxa")
    _set_run_font(m_h.paragraphs[0].add_run("实验过程记录："), ea="宋体", size_pt=10.5, bold=True)
    p_hint = m_h.add_paragraph()
    _set_run_font(
        p_hint.add_run("（此处填写步骤与图片）"),
        ea="宋体",
        size_pt=10.5,
        color=RGBColor(0xFF, 0x00, 0x00),
    )

    # Row 1 cols 1..2: separate cells with short headings
    _set_run_font(tbl.cell(1, 1).paragraphs[0].add_run("参数名称"), ea="宋体", size_pt=10.5, bold=True)
    _set_run_font(tbl.cell(1, 2).paragraphs[0].add_run("测量结果"), ea="宋体", size_pt=10.5, bold=True)

    # Row 2: full-width merged cell (gridSpan=3), untouched long row with exact height trap
    tbl.rows[2].height = Cm(2.0)
    tbl.rows[2].height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
    m_r2 = tbl.cell(2, 0).merge(tbl.cell(2, 2))
    _set_run_font(m_r2.paragraphs[0].add_run("注意事项："), ea="宋体", size_pt=10.5, bold=True)
    p_r2 = m_r2.add_paragraph()
    _set_run_font(
        p_r2.add_run("这是一段保留在模板中、用户本次并未覆盖填写但长度超过六十个字符且包含多个段落的说明文本，用于验证即使行未被填入也会自动解除固定行高截断陷阱。"),
        ea="宋体",
        size_pt=10.5,
    )

    # Row 3: full-width merged compact remark row
    m_r3 = tbl.cell(3, 0).merge(tbl.cell(3, 2))
    _set_run_font(m_r3.paragraphs[0].add_run("备注："), ea="宋体", size_pt=10.5, bold=True)

    path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(path))
    return path


@pytest.fixture
def synthetic_template(tmp_path: Path) -> Path:
    return build_synthetic_lab_template(tmp_path / "synthetic_template.docx")


@pytest.fixture
def edge_case_template(tmp_path: Path) -> Path:
    return build_edge_case_template(tmp_path / "edge_case_template.docx")


@pytest.fixture
def sample_png(tmp_path: Path) -> Path:
    return make_png(tmp_path / "imgs" / "sample_landscape.png", 800, 450, (190, 190, 190))


@pytest.fixture
def wide_png(tmp_path: Path) -> Path:
    """Very wide image: must be scaled down to the usable width."""
    return make_png(tmp_path / "imgs" / "wide.png", 4000, 600, (90, 140, 200))


@pytest.fixture
def tall_png(tmp_path: Path) -> Path:
    return make_png(tmp_path / "imgs" / "tall.png", 300, 3000, (220, 220, 220))


@pytest.fixture
def sample_bmp(tmp_path: Path) -> Path:
    return make_bmp(tmp_path / "imgs" / "sample.bmp", 64, 32)
