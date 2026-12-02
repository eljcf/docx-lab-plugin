"""Tests for in-place OOXML patching, WPS sanitization, and 12-point auditing."""

from __future__ import annotations

import shutil
import warnings
import zipfile
from pathlib import Path

import pytest
from docx import Document
from docx.oxml.ns import qn
from lxml import etree

from docx_lab_plugin import audit_docx, fill_docx_inplace, sanitize_for_wps
from docx_lab_plugin.patcher import read_image_size
from docx_lab_plugin.sanitizer import NS_MAP
from tests.conftest import POC_SHOT_1, POC_SHOT_2, POC_TEMPLATE


def _assert_no_future_warnings(caught: list[warnings.WarningMessage]) -> None:
    fws = [w for w in caught if issubclass(w.category, FutureWarning)]
    assert fws == [], f"Unexpected FutureWarning(s): {[str(w.message) for w in fws]}"


def test_read_image_size_png_and_jpeg(sample_png: Path, sample_jpeg: Path, sample_tall_jpeg: Path) -> None:
    assert read_image_size(sample_png) == (800, 450)
    assert read_image_size(sample_jpeg) == (640, 360)
    assert read_image_size(sample_tall_jpeg) == (400, 1200)


@pytest.mark.skipif(
    not (POC_TEMPLATE.is_file() and POC_SHOT_1.is_file() and POC_SHOT_2.is_file()),
    reason="Reference PoC template/screenshots not present",
)
def test_inplace_fill_real_poc_template_12_of_12_and_fidelity(tmp_path: Path) -> None:
    template_copy = tmp_path / "template_copy.docx"
    shutil.copy2(POC_TEMPLATE, template_copy)
    out_docx = tmp_path / "filled_poc_report.docx"

    with zipfile.ZipFile(template_copy, "r") as z_orig:
        orig_hf_parts = sorted(
            n for n in z_orig.namelist()
            if (n.startswith("word/header") or n.startswith("word/footer")) and n.endswith(".xml")
        )

    payload = {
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
                {"type": "subheading", "text": "1. 配置 iptables 禁止访问 FTP 服务"},
                {
                    "type": "paragraph",
                    "text": "在防火墙节点清空旧规则链并添加丢弃 TCP 21 端口流量的 DROP 规则，随后在客户端验证连接超时。",
                },
                {
                    "type": "code",
                    "text": (
                        "iptables -F && iptables -X\n"
                        "iptables -A INPUT -p tcp --dport 21 -j DROP\n"
                        "iptables -L -n --line-numbers"
                    ),
                },
                {
                    "type": "image",
                    "path": str(POC_SHOT_1),
                    "caption": "图 1  配置 iptables 禁止访问 FTP 服务及客户端验证截图",
                    "max_width_ratio": 0.92,
                },
                {"type": "subheading", "text": "2. 配置 iptables 禁止 Ping（ICMP）探测"},
                {
                    "type": "paragraph",
                    "text": "在 INPUT 链追加针对 ICMP echo-request 的 DROP 规则，客户端 ping 100% 丢包。",
                },
                {
                    "type": "code",
                    "text": "iptables -A INPUT -p icmp --icmp-type echo-request -j DROP\niptables -L INPUT -n -v",
                },
                {
                    "type": "image",
                    "path": str(POC_SHOT_2),
                    "caption": "图 2  配置 iptables 禁止 ICMP Ping 探测及命中统计截图",
                    "max_width_ratio": 0.92,
                },
            ],
            "实验结论": [
                {
                    "type": "paragraph",
                    "text": "通过本次实验深入理解了 Linux netfilter/iptables 包过滤机制与规则匹配顺序。",
                }
            ],
        },
        "keep_together_headings": ["指导教师批阅意见", "备注"],
    }

    with warnings.catch_warnings(record=True) as caught:
        warnings.simplefilter("always")
        summary = fill_docx_inplace(template_copy, payload, out_docx, sanitize_wps=True)
        audit = audit_docx(out_docx)

    _assert_no_future_warnings(caught)

    assert Path(summary["output_path"]) == out_docx
    assert summary["sanitized"] is True
    assert summary["images_inserted"] == 2
    assert set(summary["filled_cover_fields"]) == set(payload["cover_fields"].keys())
    assert set(summary["filled_sections"]) == {"实验步骤与结果", "实验结论"}

    # Strict 12/12 WPS & OOXML audit pass
    assert audit["total_checks"] == 12
    assert audit["pass_count"] == 12, f"Audit failed: {audit['issues']}"
    assert audit["passed"] is True
    assert audit["issues"] == []

    # Verify raw XML & archive fidelity
    with zipfile.ZipFile(out_docx, "r") as z_out:
        out_hf_parts = sorted(
            n for n in z_out.namelist()
            if (n.startswith("word/header") or n.startswith("word/footer")) and n.endswith(".xml")
        )
        # Must NOT create phantom header2/3 or footer2/3 parts!
        assert out_hf_parts == orig_hf_parts, f"Header/footer parts mutated: {orig_hf_parts} -> {out_hf_parts}"

        doc_xml = etree.fromstring(z_out.read("word/document.xml"))

    # Multi-slot cover line retains 3 independent underlined runs with filled values
    multi_p = next(
        p for p in doc_xml.findall("./w:body/w:p", NS_MAP)
        if "报告人" in "".join(p.itertext()) and "学号" in "".join(p.itertext())
    )
    ul_runs = [
        "".join(r.itertext()).strip()
        for r in multi_p.findall(".//w:r", NS_MAP)
        if r.find("w:rPr/w:u", NS_MAP) is not None and "".join(r.itertext()).strip()
    ]
    assert ul_runs == ["张明远", "2023150042", "网安2班"]

    # Outer/inner borders preserved (12 / 4) and CT_TblPr schema order respected
    tbl = doc_xml.find(".//w:tbl", NS_MAP)
    assert tbl is not None
    tbl_pr = tbl.find("w:tblPr", NS_MAP)
    assert tbl_pr is not None
    borders = tbl_pr.find("w:tblBorders", NS_MAP)
    assert borders.find("w:top", NS_MAP).get(qn("w:sz")) == "12"
    assert borders.find("w:insideH", NS_MAP).get(qn("w:sz")) == "4"

    tags = [el.tag for el in tbl_pr]
    assert qn("w:tblLayout") in tags
    if qn("w:tblCellMar") in tags:
        assert tags.index(qn("w:tblLayout")) < tags.index(qn("w:tblCellMar"))
    if qn("w:tblLook") in tags:
        assert tags.index(qn("w:tblLayout")) < tags.index(qn("w:tblLook"))

    # Tail signature/remark rows protected by cantSplit; filled dynamic rows do not have cantSplit
    rows = tbl.findall("w:tr", NS_MAP)
    assert rows[4].find("w:trPr/w:cantSplit", NS_MAP) is None
    assert rows[6].find("w:trPr/w:cantSplit", NS_MAP) is not None
    assert rows[7].find("w:trPr/w:cantSplit", NS_MAP) is not None


def test_synthetic_edge_cases_jpeg_png_merged_cells_no_ref_body_windows_paths(
    edge_case_template: Path,
    sample_png: Path,
    sample_jpeg: Path,
    sample_tall_jpeg: Path,
    tmp_path: Path,
) -> None:
    """Exercises:
    - JPEG + PNG + tall portrait JPEG (height cap <= 11.5cm)
    - Missing reference body paragraph (fallback Songti / Times New Roman 10.5pt)
    - Merged cells (gridSpan + vMerge) with stale oversized tcW
    - Labels without underline runs (both pure non-underline multi-slot & trailing non-underline)
    - Windows-style backslash relative paths in payload
    - Untouched long row with hRule='exact'
    """
    out_docx = tmp_path / "edge_filled.docx"

    # Relative Windows-style backslash paths resolved relative to edge_case_template.parent (tmp_path)
    win_rel_png = "imgs\\sample_landscape.png"
    win_rel_jpg = "imgs\\nested\\sample_photo.jpg"
    win_rel_tall = "imgs\\tall_portrait.jpg"

    payload = {
        "cover_fields": {
            "姓名": "李华",
            "学号": "2024001122",
            "学院": "计算机与软件学院",
            "指导教师": "王教授",
        },
        "sections": {
            "实验过程记录": [
                {"type": "subheading", "text": "1. PNG 与 JPEG 双图测试"},
                {"type": "paragraph", "text": "验证无正文参考样式 DNA 时的宋体 10.5pt 安全回退及合并单元格缩放。"},
                {"type": "code", "text": "echo 'hello wps'\r\nuname -a"},
                {
                    "type": "image",
                    "path": win_rel_png,
                    "caption": "图 1  PNG 横图测试",
                    "max_width_ratio": 0.90,
                },
                {
                    "type": "image",
                    "path": win_rel_jpg,
                    "caption": "图 2  JPEG 嵌套 Windows 路径测试",
                    "max_width_ratio": 0.92,
                },
                {
                    "type": "image",
                    "path": win_rel_tall,
                    "caption": "图 3  高竖图 11.5cm 限高保护测试",
                    "max_width_ratio": 0.92,
                },
            ]
        },
        "keep_together_headings": ["备注"],
    }

    with warnings.catch_warnings(record=True) as caught:
        warnings.simplefilter("always")
        summary = fill_docx_inplace(edge_case_template, payload, out_docx, sanitize_wps=True)
        audit = audit_docx(out_docx)

    _assert_no_future_warnings(caught)

    assert summary["images_inserted"] == 3
    assert set(summary["filled_cover_fields"]) == {"姓名", "学号", "学院", "指导教师"}
    assert summary["filled_sections"] == ["实验过程记录"]
    assert audit["total_checks"] == 12
    assert audit["pass_count"] == 12, f"Edge-case audit failed: {audit['issues']}"
    assert audit["passed"] is True

    # Verify merged cells preserved (gridSpan & vMerge intact) and images capped <= 11.5 cm
    with zipfile.ZipFile(out_docx, "r") as z:
        doc_xml = etree.fromstring(z.read("word/document.xml"))

    assert len(doc_xml.findall(".//w:gridSpan", NS_MAP)) >= 3
    assert len(doc_xml.findall(".//w:vMerge", NS_MAP)) >= 2

    inlines = doc_xml.findall(".//wp:inline", NS_MAP)
    assert len(inlines) == 3
    max_h_emu = int(11.5 * 360000) + 100
    for inl in inlines:
        ext = inl.find("wp:extent", NS_MAP)
        assert ext is not None
        assert int(ext.get("cy")) <= max_h_emu

    # Verify fallback font applied to body paragraph (宋体 / Times New Roman)
    doc = Document(str(out_docx))
    filled_cell = doc.tables[0].cell(0, 1)
    body_paras = [p for p in filled_cell.paragraphs if "宋体 10.5pt" in p.text]
    assert len(body_paras) == 1
    r_fonts = body_paras[0].runs[0]._r.find(f"{qn('w:rPr')}/{qn('w:rFonts')}")
    assert r_fonts is not None
    assert r_fonts.get(qn("w:eastAsia")) == "宋体"
    assert r_fonts.get(qn("w:ascii")) == "Times New Roman"

    # Verify non-underline cover labels received clean underlined values
    p0_text = doc.paragraphs[0].text
    assert "李华" in p0_text and "2024001122" in p0_text
    assert any(r.underline and "李华" in r.text for r in doc.paragraphs[0].runs)
    assert any(r.underline and "2024001122" in r.text for r in doc.paragraphs[0].runs)
    assert any(r.underline and "王教授" in r.text for r in doc.paragraphs[1].runs)


def test_cover_only_fill_still_relaxes_untouched_exact_height_rows(
    synthetic_template: Path,
    tmp_path: Path,
) -> None:
    """Filling only cover_fields with sanitize_wps=True must still relax exact-height clipping traps."""
    out_docx = tmp_path / "cover_only.docx"
    fill_docx_inplace(
        synthetic_template,
        {"cover_fields": {"专业": "计算机科学与技术"}, "sections": {}},
        out_docx,
        sanitize_wps=True,
    )
    audit = audit_docx(out_docx)
    assert audit["checks"]["exact_row_height"]["passed"] is True, audit["checks"]["exact_row_height"]
    assert audit["checks"]["wps_ul_trail_space"]["passed"] is True
    assert audit["checks"]["cover_page_break"]["passed"] is True
    assert audit["checks"]["table_fixed_layout"]["passed"] is True


def test_sanitize_for_wps_standalone_and_unsanitized_fill(
    synthetic_template: Path,
    tmp_path: Path,
) -> None:
    unsanitized_path = tmp_path / "unsanitized.docx"
    summary = fill_docx_inplace(
        synthetic_template,
        {
            "cover_fields": {"专业": "软件工程"},
            "sections": {
                "实验步骤与结果": [{"type": "paragraph", "text": "第一行测试。\n第二行测试。"}],
                "实验结论": [{"type": "paragraph", "text": "实验完成。"}],
            },
        },
        unsanitized_path,
        sanitize_wps=False,
    )
    assert summary["sanitized"] is False
    raw_audit = audit_docx(unsanitized_path)
    assert raw_audit["passed"] is False
    assert raw_audit["checks"]["wps_ul_trail_space"]["passed"] is False

    # Now sanitize standalone and re-audit -> 12/12 pass
    doc = Document(str(unsanitized_path))
    with warnings.catch_warnings(record=True) as caught:
        warnings.simplefilter("always")
        san_summary = sanitize_for_wps(doc)
    _assert_no_future_warnings(caught)
    assert san_summary["ul_trail_space_added"] is True
    assert san_summary["cover_break_added"] is True
    assert san_summary["tables_fixed"] == 1

    sanitized_path = tmp_path / "sanitized.docx"
    doc.save(str(sanitized_path))
    post_audit = audit_docx(sanitized_path)
    assert post_audit["passed"] is True, post_audit["issues"]
    assert post_audit["pass_count"] == 12


def test_audit_corrupted_zip_and_patcher_validation_errors(
    synthetic_template: Path,
    tmp_path: Path,
) -> None:
    bad_zip = tmp_path / "corrupt.docx"
    bad_zip.write_bytes(b"not a zip archive")
    res = audit_docx(bad_zip)
    assert res["passed"] is False
    assert res["pass_count"] == 0
    assert res["total_checks"] == 12

    with pytest.raises(ValueError, match="Unsupported block type"):
        fill_docx_inplace(
            synthetic_template,
            {"sections": {"实验结论": [{"type": "unknown_widget", "text": "x"}]}},
            tmp_path / "err.docx",
        )


def test_legacy_doc_cover_fidelity_rebalance_fonts_numpr_and_section_break(tmp_path: Path) -> None:
    """Regression suite for legacy .doc-converted templates:
    1. Colons trapped inside underlined runs are lifted cleanly onto label runs.
    2. Wide underlines (44+ spaces) preserve exact visual width without 10-space truncation.
    3. Multi-slot cover lines rebalance overflow (e.g. 10-digit student ID) into sibling slack.
    4. Cover runs inherit the template's native font (no mixed Heiti/Songti runs).
    5. Cover page isolation uses a nextPage section break (keeps titlePg on cover only,
       avoids WPS phantom blank Page 2, and preserves dxpdf cover isolation).
    6. Body DNA cloning strips w:numPr and subheadings set keep_with_next=True.
    """
    import pymupdf
    from docx.oxml import OxmlElement, parse_xml
    from docx.oxml.ns import nsdecls

    from docx_lab_plugin import convert_to_pdf
    from docx_lab_plugin.patcher import _visual_width

    doc = Document()
    sec = doc.sections[0]
    sec.different_first_page_header_footer = True
    sec.header.paragraphs[0].add_run("课程实验报告页眉")
    fp = sec.footer.paragraphs[0]
    fp._p.append(parse_xml(f'<w:fldSimple {nsdecls("w")} w:instr="PAGE"/>'))

    # Cover paragraphs WITHOUT explicit w:eastAsia (matches legacy .doc conversion)
    p_title = doc.add_paragraph()
    p_title.add_run("深 圳 大 学 实 验 报 告")

    p_course = doc.add_paragraph()
    p_course.add_run("      课程名称：")
    r_c = p_course.add_run("         计算机图形学                    ")
    r_c.underline = True

    p_col = doc.add_paragraph()
    p_col.add_run("学院")
    r_col = p_col.add_run("：" + " " * 44)
    r_col.underline = True

    p_major = doc.add_paragraph()
    p_major.add_run("      专业")
    r_maj = p_major.add_run("：" + " " * 44)
    r_maj.underline = True

    p_multi = doc.add_paragraph()
    p_multi.add_run("      报告人")
    r_name = p_multi.add_run("：" + " " * 8)
    r_name.underline = True
    p_multi.add_run("学号")
    r_id = p_multi.add_run("：" + " " * 7)
    r_id.underline = True
    p_multi.add_run("班级：")
    r_cls = p_multi.add_run(" " * 15)
    r_cls.underline = True

    p_date = doc.add_paragraph()
    p_date.add_run("      实验报告提交时间：")
    r_dt = p_date.add_run("      年   月   日              ")
    r_dt.underline = True

    p_foot = doc.add_paragraph()
    p_foot.add_run("教务部制")

    # Table with numbered-list reference paragraph (w:numPr) in Row 0
    tbl = doc.add_table(rows=3, cols=1)
    tbl._tbl.tblPr.append(
        parse_xml(
            f'<w:tblBorders {nsdecls("w")}>'
            '  <w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
            '  <w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
            '  <w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
            '  <w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
            '  <w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
            '  <w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
            "</w:tblBorders>"
        )
    )
    tbl.cell(0, 0).paragraphs[0].add_run("实验目的与要求：")
    p_num = tbl.cell(0, 0).add_paragraph()
    p_num_pr = p_num._p.get_or_add_pPr()
    num_pr = OxmlElement("w:numPr")
    ilvl = OxmlElement("w:ilvl")
    ilvl.set(qn("w:val"), "0")
    num_id = OxmlElement("w:numId")
    num_id.set(qn("w:val"), "1")
    num_pr.append(ilvl)
    num_pr.append(num_id)
    p_num_pr.append(num_pr)
    p_num.add_run("原始编号模板条目。")

    tbl.cell(1, 0).paragraphs[0].add_run("实验过程及内容：")
    tbl.cell(2, 0).paragraphs[0].add_run("指导教师批阅意见：")

    tpl_path = tmp_path / "legacy_template.docx"
    doc.save(str(tpl_path))

    with zipfile.ZipFile(tpl_path, "r") as z_orig:
        orig_hf_parts = sorted(
            n for n in z_orig.namelist()
            if (n.startswith("word/header") or n.startswith("word/footer")) and n.endswith(".xml")
        )

    out_docx = tmp_path / "legacy_filled.docx"
    summary = fill_docx_inplace(
        tpl_path,
        {
            "cover_fields": {
                "学院": "计算机与软件学院",
                "专业": "计算机科学",
                "报告人": "吴禹佟",
                "学号": "2024150287",
                "班级": "03",
                "实验报告提交时间": "2026年11月3日",
            },
            "sections": {
                "实验目的与要求": [{"type": "paragraph", "text": "完成 OpenGL 飞机射击游戏。"}],
                "实验过程及内容": [
                    {"type": "subheading", "text": "一、总体设计"},
                    {"type": "paragraph", "text": "采用基本图元绘制己方飞机、敌机与子弹。"},
                ],
            },
        },
        out_docx,
        sanitize_wps=True,
    )

    assert set(summary["filled_cover_fields"]) == {"学院", "专业", "报告人", "学号", "班级", "实验报告提交时间"}
    audit = audit_docx(out_docx)
    assert audit["passed"] is True, audit["issues"]
    assert audit["pass_count"] == 12

    with zipfile.ZipFile(out_docx, "r") as z_out:
        out_hf_parts = sorted(
            n for n in z_out.namelist()
            if (n.startswith("word/header") or n.startswith("word/footer")) and n.endswith(".xml")
        )
        assert out_hf_parts == orig_hf_parts

    out_doc = Document(str(out_docx))

    # 1 & 2. Trapped colons lifted & wide underlines preserve exact visual width
    col_ul = [r.text for r in out_doc.paragraphs[2].runs if r.underline and r.text]
    maj_ul = [r.text for r in out_doc.paragraphs[3].runs if r.underline and r.text]
    dt_ul = [r.text for r in out_doc.paragraphs[5].runs if r.underline and r.text]
    assert col_ul and not col_ul[0].startswith(("：", ":"))
    assert _visual_width(col_ul[0]) == 44
    assert maj_ul and not maj_ul[0].startswith(("：", ":"))
    assert _visual_width(maj_ul[0]) == 44
    assert dt_ul and _visual_width(dt_ul[0]) == _visual_width("      年   月   日              ")

    # 3. Multi-slot rebalance keeps total underlined visual width == 8 + 7 + 15 == 30
    multi_uls = [r.text for r in out_doc.paragraphs[4].runs if r.underline and r.text]
    assert [t.strip() for t in multi_uls] == ["吴禹佟", "2024150287", "03"]
    assert all(not t.startswith(("：", ":")) for t in multi_uls)
    assert sum(_visual_width(t) for t in multi_uls) == 30

    # 4. Uniform cover font (all Songti, no hardcoded Heiti mismatch)
    for p in out_doc.paragraphs[:7]:
        for r in p.runs:
            if (r.text or "").strip():
                rf = r._r.find(f"{qn('w:rPr')}/{qn('w:rFonts')}")
                assert rf is not None
                assert rf.get(qn("w:eastAsia")) == "宋体"

    # 5. nextPage section break isolates cover; titlePg kept on cover section only
    cover_sect = out_doc.paragraphs[6]._p.find(f"{qn('w:pPr')}/{qn('w:sectPr')}")
    assert cover_sect is not None
    type_el = cover_sect.find(qn("w:type"))
    assert type_el is not None and type_el.get(qn("w:val")) == "nextPage"
    assert cover_sect.find(qn("w:titlePg")) is not None
    body_sect = out_doc.element.body.find(qn("w:sectPr"))
    assert body_sect is not None and body_sect.find(qn("w:titlePg")) is None

    # 6. Zero w:numPr leaked onto filled paragraphs; subheading has keep_with_next=True
    for row_idx in (0, 1):
        for p in out_doc.tables[0].rows[row_idx].cells[0].paragraphs[1:]:
            assert p._p.find(f".//{qn('w:numPr')}") is None
    sub_p = out_doc.tables[0].rows[1].cells[0].paragraphs[1]
    assert sub_p.text == "一、总体设计"
    assert sub_p.paragraph_format.keep_with_next is True

    # 7. dxpdf renders cover isolated on Page 1 with zero table leakage
    #    (Assert on ASCII markers so the check stays deterministic on headless Linux without CJK fonts)
    out_pdf = tmp_path / "legacy_filled.pdf"
    convert_to_pdf(out_docx, out_pdf, engine="dxpdf")
    pd = pymupdf.open(str(out_pdf))
    try:
        assert len(pd) >= 2
        p1_txt = pd[0].get_text()
        p2_txt = pd[1].get_text()
        assert "2024150287" in p1_txt
        assert "OpenGL" not in p1_txt
        assert "OpenGL" in p2_txt
    finally:
        pd.close()


def test_heiti_cover_template_still_inherits_heiti_font(synthetic_template: Path, tmp_path: Path) -> None:
    """Templates whose cover explicitly uses Heiti must continue inheriting Heiti on filled runs."""
    out_docx = tmp_path / "heiti_filled.docx"
    fill_docx_inplace(
        synthetic_template,
        {"cover_fields": {"专业": "计算机科学与技术"}, "sections": {}},
        out_docx,
        sanitize_wps=True,
    )
    doc = Document(str(out_docx))
    major_p = next(p for p in doc.paragraphs if "专业" in p.text)
    val_run = next(r for r in major_p.runs if "计算机科学与技术" in (r.text or ""))
    rf = val_run._r.find(f"{qn('w:rPr')}/{qn('w:rFonts')}")
    assert rf is not None
    assert rf.get(qn("w:eastAsia")) == "黑体"
