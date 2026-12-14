"""edit_docx: every operation, locators, all-or-nothing errors and formatting fidelity."""

from __future__ import annotations

import copy
import zipfile
from pathlib import Path

import pytest
from docx import Document
from docx.enum.table import WD_ROW_HEIGHT_RULE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

from docx_lab_plugin import edit_docx, inspect_docx
from docx_lab_plugin.ooxml import P_PR_ORDER, SECT_PR_ORDER, insert_in_schema_order

from .conftest import NS, read_part

W = "{%s}" % NS["w"]


def wv(el, attr: str = "val"):
    return el.get(f"{W}{attr}")


def _fonts(run, ea: str = "宋体", latin: str = "Times New Roman") -> None:
    r_pr = run._r.get_or_add_rPr()
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.insert(0, r_fonts)
    r_fonts.set(qn("w:ascii"), latin)
    r_fonts.set(qn("w:hAnsi"), latin)
    r_fonts.set(qn("w:eastAsia"), ea)


def build_edit_doc(path: Path) -> Path:
    """Top-level paragraphs (index: text)::

        0 第一章 引言 (Heading 1)      6 小节内容 Alpha
        1 正文第一段… (indent+12pt)    7 第三章 结论 (Heading 1)
        2 前缀 Al|ph|a 后缀 (3 runs)    8 继承样式的段落 (no rFonts)
        3 第二章 方法 (Heading 1)      9 分节段落 (carries a section-break sectPr)
        4 方法段落 alpha ALPHA 日期…   10 表格后的段落
        5 2.1 小节 (Heading 2)
    Tables: 0 (between 9 and 10, header row + exact-height data row), 1 (after 10, pct width).
    """
    doc = Document()
    sec = doc.sections[0]
    sec.header.paragraphs[0].text = "页眉 Alpha"
    sec.footer.paragraphs[0].text = "页脚 Alpha"

    doc.add_heading("第一章 引言", level=1)
    p1 = doc.add_paragraph()
    p1.paragraph_format.first_line_indent = Pt(24)
    r = p1.add_run("正文第一段，介绍背景。")
    r.font.size = Pt(12)
    _fonts(r)

    p2 = doc.add_paragraph()
    p2.add_run("前缀 ")
    ra = p2.add_run("Al")
    ra.bold = True
    rb = p2.add_run("ph")
    rb.italic = True
    rc = p2.add_run("a")
    rc.underline = True
    rc.font.color.rgb = RGBColor(0x00, 0x00, 0xFF)
    p2.add_run(" 后缀")

    doc.add_heading("第二章 方法", level=1)
    doc.add_paragraph("方法段落 alpha 与 ALPHA，日期 2024-05 和 2025-11。")
    doc.add_heading("2.1 小节", level=2)
    doc.add_paragraph("小节内容 Alpha")
    doc.add_heading("第三章 结论", level=1)
    doc.add_paragraph("继承样式的段落")

    p9 = doc.add_paragraph("分节段落")
    sect = copy.deepcopy(doc.element.body.find(qn("w:sectPr")))
    t = OxmlElement("w:type")
    t.set(qn("w:val"), "nextPage")
    insert_in_schema_order(sect, t, SECT_PR_ORDER)
    insert_in_schema_order(p9._p.get_or_add_pPr(), sect, P_PR_ORDER)

    t0 = doc.add_table(rows=2, cols=2)
    hdr_tr_pr = t0.rows[0]._tr.get_or_add_trPr()
    hdr_tr_pr.append(OxmlElement("w:tblHeader"))
    for i, cell in enumerate(t0.rows[0].cells):
        run = cell.paragraphs[0].add_run(f"表头{i}")
        run.bold = True
    t0.rows[1].height = Cm(1)
    t0.rows[1].height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
    for i, cell in enumerate(t0.rows[1].cells):
        run = cell.paragraphs[0].add_run(f"数据{i}")
        run.font.size = Pt(9)
        if i == 1:  # red template hint
            run.font.color.rgb = RGBColor(0xFF, 0x00, 0x00)

    doc.add_paragraph("表格后的段落")

    t1 = doc.add_table(rows=2, cols=2)
    tbl_w = t1._tbl.tblPr.find(qn("w:tblW"))
    tbl_w.set(qn("w:w"), "5000")
    tbl_w.set(qn("w:type"), "pct")
    for r_i, row in enumerate(t1.rows):
        for c_i, cell in enumerate(row.cells):
            cell.paragraphs[0].add_run(f"t1-{r_i}{c_i}")

    path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(path))
    return path


@pytest.fixture
def src(tmp_path: Path) -> Path:
    return build_edit_doc(tmp_path / "source.docx")


def run_edit(src: Path, ops, name: str = "out.docx", **kw):
    out = src.with_name(name)
    result = edit_docx(src, ops, out, **kw)
    assert Path(result["output_path"]) == out
    return out, result["results"]


def body(path: Path):
    return read_part(path, "word/document.xml").find(f"{W}body")


def top_paras(path: Path):
    return [c for c in body(path) if c.tag == f"{W}p"]


def top_tables(path: Path):
    return [c for c in body(path) if c.tag == f"{W}tbl"]


def text(el) -> str:
    return "".join(t.text or "" for t in el.iter(f"{W}t"))


def para_texts(path: Path) -> list[str]:
    return [text(p) for p in top_paras(path)]


def find_para(path: Path, needle: str):
    for p in body(path).iter(f"{W}p"):
        if needle in text(p):
            return p
    raise AssertionError(f"no paragraph contains {needle!r}")


def hf_text(path: Path, prefix: str) -> str:
    with zipfile.ZipFile(path) as zf:
        names = [n for n in zf.namelist() if n.startswith(f"word/{prefix}")]
    return " ".join(text(read_part(path, n)) for n in names)


# --------------------------------------------------------------------------------------
# replace_text
# --------------------------------------------------------------------------------------


def test_replace_text_across_fragmented_runs(src):
    out, results = run_edit(src, [{"op": "replace_text", "find": "Alpha", "replace": "Omega", "scope": "body"}])
    assert results == [{"op": "replace_text", "replacements": 2}]
    p = top_paras(out)[2]
    assert text(p) == "前缀 Omega 后缀"
    runs = p.findall(f"{W}r")
    assert [text(r) for r in runs] == ["前缀 ", "Omega", "", "", " 后缀"]
    # first matched run keeps its own formatting (bold), later runs are emptied, not restyled
    assert runs[1].find(f"{W}rPr/{W}b") is not None
    assert runs[1].find(f"{W}rPr/{W}i") is None
    assert runs[2].find(f"{W}rPr/{W}i") is not None
    assert text(top_paras(out)[6]) == "小节内容 Omega"
    assert "Alpha" in hf_text(out, "header")


def test_replace_text_regex_groups(src):
    out, results = run_edit(
        src, [{"op": "replace_text", "find": r"(\d{4})-(\d{2})", "replace": r"\2/\1", "regex": True}]
    )
    assert results[0]["replacements"] == 2
    assert "日期 05/2024 和 11/2025。" in text(top_paras(out)[4])


def test_replace_text_count_limit(src):
    out, results = run_edit(src, [{"op": "replace_text", "find": "Alpha", "replace": "Beta", "count": 1}])
    assert results[0]["replacements"] == 1
    assert text(top_paras(out)[2]) == "前缀 Beta 后缀"
    assert text(top_paras(out)[6]) == "小节内容 Alpha"
    assert "Alpha" in hf_text(out, "header") and "Alpha" in hf_text(out, "footer")


def test_replace_text_scope_headers_footers(src):
    out, results = run_edit(
        src, [{"op": "replace_text", "find": "Alpha", "replace": "Gamma", "scope": "headers_footers"}]
    )
    assert results[0]["replacements"] == 2
    assert hf_text(out, "header") == "页眉 Gamma"
    assert hf_text(out, "footer") == "页脚 Gamma"
    assert text(top_paras(out)[6]) == "小节内容 Alpha"


def test_replace_text_match_case_false(src):
    out, results = run_edit(
        src, [{"op": "replace_text", "find": "alpha", "replace": "β", "match_case": False, "scope": "body"}]
    )
    assert results[0]["replacements"] == 4
    assert text(top_paras(out)[4]).startswith("方法段落 β 与 β，")
    assert text(top_paras(out)[2]) == "前缀 β 后缀"


def test_replace_text_case_sensitive_by_default(src):
    out, results = run_edit(src, [{"op": "replace_text", "find": "alpha", "replace": "x", "scope": "body"}])
    assert results[0]["replacements"] == 1
    assert "ALPHA" in text(top_paras(out)[4])


def test_replace_text_inside_table_relaxes_and_locks(src):
    out, results = run_edit(src, [{"op": "replace_text", "find": "数据1", "replace": "更长的数据内容"}])
    assert results[0]["replacements"] == 1
    t0 = top_tables(out)[0]
    assert wv(t0.find(f"{W}tblPr/{W}tblLayout"), "type") == "fixed"
    tr_h = t0.findall(f"{W}tr")[1].find(f"{W}trPr/{W}trHeight")
    assert wv(tr_h, "hRule") == "atLeast"


# --------------------------------------------------------------------------------------
# insert
# --------------------------------------------------------------------------------------


def test_insert_after_copies_neighbour_formatting(src):
    out, results = run_edit(src, [{"op": "insert", "after": "正文第一段", "blocks": [{"type": "paragraph", "text": "新插入的段落"}]}])
    assert results[0]["inserted_elements"] == 1
    paras = top_paras(out)
    assert text(paras[2]) == "新插入的段落"
    new_p, ref_p = paras[2], paras[1]
    assert wv(new_p.find(f"{W}pPr/{W}ind"), "firstLine") == wv(ref_p.find(f"{W}pPr/{W}ind"), "firstLine") == "480"
    r_pr = new_p.find(f"{W}r/{W}rPr")
    assert wv(r_pr.find(f"{W}sz")) == "24"
    assert wv(r_pr.find(f"{W}rFonts"), "eastAsia") == "宋体"


def test_insert_before_heading(src):
    out, _ = run_edit(src, [{"op": "insert", "before": {"heading": "第二章"}, "text": "第一章的结尾"}])
    texts = para_texts(out)
    assert texts[3] == "第一章的结尾"
    assert texts[4] == "第二章 方法"


def test_insert_section_end(src):
    out, _ = run_edit(
        src,
        [{"op": "insert", "section_end": "第二章", "blocks": [
            {"type": "heading", "text": "2.2 新小节", "level": 2},
            {"type": "paragraph", "text": "新小节内容"},
        ]}],
    )
    texts = para_texts(out)
    i = texts.index("小节内容 Alpha")
    assert texts[i + 1 : i + 4] == ["2.2 新小节", "新小节内容", "第三章 结论"]
    doc = Document(str(out))
    assert next(p for p in doc.paragraphs if p.text == "2.2 新小节").style.name == "Heading 2"


def test_insert_section_end_requires_heading(src):
    with pytest.raises(ValueError, match="heading"):
        run_edit(src, [{"op": "insert", "section_end": {"text": "小节内容"}, "text": "x"}])


def test_insert_at_start_and_end(src):
    out, _ = run_edit(src, [
        {"op": "insert", "at": "start", "text": "最前面"},
        {"op": "insert", "at": "end", "blocks": [{"type": "paragraph", "text": "最后面"}]},
    ])
    b = body(out)
    first = next(c for c in b if c.tag in (f"{W}p", f"{W}tbl"))
    assert text(first) == "最前面"
    assert b[-1].tag == f"{W}sectPr"
    assert text(b[-2]) == "最后面"


def test_insert_like_locator(src):
    out, _ = run_edit(src, [{"op": "insert", "at": "end", "like": "正文第一段", "text": "像第一段"}])
    p = find_para(out, "像第一段")
    assert wv(p.find(f"{W}pPr/{W}ind"), "firstLine") == "480"
    assert wv(p.find(f"{W}r/{W}rPr/{W}sz")) == "24"


def test_insert_does_not_leak_heading_or_red(src):
    out, _ = run_edit(src, [{"op": "insert", "after": {"heading": "第三章"}, "text": "普通正文"}])
    p = find_para(out, "普通正文")
    assert p.find(f"{W}pPr/{W}pStyle") is None
    assert p.find(f".//{W}color") is None


def test_insert_lists_tables_images(src, sample_png):
    rel = sample_png.relative_to(src.parent)
    out, results = run_edit(src, [{"op": "insert", "after": "表格后的段落", "blocks": [
        {"type": "numbered_list", "items": ["一", "二"]},
        {"type": "table", "rows": [["a", "b"], ["c", "d"]]},
        {"type": "image", "path": str(rel), "caption": "图"},
        {"type": "image", "path": str(sample_png)},
    ]}])
    assert results[0]["images"] == 2
    numbering = read_part(out, "word/numbering.xml")
    tags = [c.tag for c in numbering if c.tag in (f"{W}abstractNum", f"{W}num")]
    assert f"{W}abstractNum" not in tags[tags.index(f"{W}num"):]
    ids = [d.get("id") for d in body(out).iter("{%s}docPr" % NS["wp"])]
    assert len(ids) == 2 and len(set(ids)) == 2
    sect = body(out).find(f"{W}sectPr")
    usable = (int(wv(sect.find(f"{W}pgSz"), "w")) - int(wv(sect.find(f"{W}pgMar"), "left"))
              - int(wv(sect.find(f"{W}pgMar"), "right"))) * 635
    for ext in body(out).iter("{%s}extent" % NS["wp"]):
        assert int(ext.get("cx")) <= usable
    new_tbl = top_tables(out)[1]
    assert wv(new_tbl.find(f"{W}tblPr/{W}tblLayout"), "type") == "fixed"


def test_insert_relative_image_with_base_dir(src, tmp_path):
    from .conftest import make_png

    make_png(tmp_path / "elsewhere" / "pic.png", 30, 30)
    out = src.with_name("based.docx")
    edit_docx(src, [{"op": "insert", "at": "end", "blocks": [{"type": "image", "path": "pic.png"}]}],
              out, base_dir=tmp_path / "elsewhere")
    assert body(out).find(f".//{W}drawing") is not None


# --------------------------------------------------------------------------------------
# replace_paragraph / delete
# --------------------------------------------------------------------------------------


def test_replace_paragraph_text_keeps_formatting(src):
    out, results = run_edit(src, [{"op": "replace_paragraph", "target": "正文第一段", "text": "新的 **重点** 内容"}])
    assert results[0] == {"op": "replace_paragraph", "replaced": 1}
    p = top_paras(out)[1]
    assert text(p) == "新的 重点 内容"
    assert wv(p.find(f"{W}pPr/{W}ind"), "firstLine") == "480"
    runs = p.findall(f"{W}r")
    assert all(wv(r.find(f"{W}rPr/{W}sz")) == "24" for r in runs)
    assert runs[1].find(f"{W}rPr/{W}b") is not None
    assert len(top_paras(out)) == 11


def test_replace_paragraph_blocks(src):
    out, _ = run_edit(src, [{"op": "replace_paragraph", "target": {"paragraph_index": 6}, "blocks": [
        {"type": "paragraph", "text": "替换A"},
        {"type": "bullet_list", "items": ["x", "y"]},
    ]}])
    texts = para_texts(out)
    i = texts.index("2.1 小节")
    assert texts[i + 1 : i + 5] == ["替换A", "x", "y", "第三章 结论"]
    assert "小节内容 Alpha" not in texts


def test_delete_single_and_through(src):
    out, results = run_edit(src, [
        {"op": "delete", "target": {"heading": "第二章"}, "through": "小节内容"},
        {"op": "delete", "target": "继承样式"},
    ])
    assert results[0]["deleted"] == 4 and results[1]["deleted"] == 1
    texts = para_texts(out)
    for gone in ("第二章 方法", "方法段落", "2.1 小节", "小节内容 Alpha", "继承样式的段落"):
        assert not any(t.startswith(gone) for t in texts)
    assert "第三章 结论" in texts


def test_delete_through_must_follow_target(src):
    with pytest.raises(ValueError, match="after"):
        run_edit(src, [{"op": "delete", "target": "小节内容", "through": "正文第一段"}])
    assert not src.with_name("out.docx").exists()


def test_delete_section_break_paragraph_keeps_sectpr(src):
    before = len(Document(str(src)).sections)
    out, _ = run_edit(src, [{"op": "delete", "target": "分节段落"}])
    assert len(Document(str(out)).sections) == before == 2
    holder = top_paras(out)[9]
    assert holder.find(f"{W}pPr/{W}sectPr") is not None
    assert text(holder) == ""


def test_delete_table(src):
    out, _ = run_edit(src, [{"op": "delete", "target": {"table_index": 1}}])
    assert len(top_tables(out)) == 1


def test_occurrence_locator(src):
    out, _ = run_edit(src, [{"op": "replace_paragraph", "target": {"text": "Alpha", "occurrence": 2}, "text": "第二处"}])
    assert text(top_paras(out)[6]) == "第二处"
    assert "Alpha" in text(top_paras(out)[2])
    with pytest.raises(ValueError, match="only 2"):
        run_edit(src, [{"op": "delete", "target": {"text": "Alpha", "occurrence": 3}}], name="o3.docx")


@pytest.mark.parametrize(
    ("loc", "expected"),
    [
        ({"text": "第三章 结论", "match": "exact"}, 7),
        ({"text": "表格后", "match": "startswith"}, 10),
        ({"text": r"^2\.1", "match": "regex"}, 5),
        ({"heading": "结论"}, 7),
        ({"paragraph_index": 8}, 8),
    ],
)
def test_locator_modes(src, loc, expected):
    out, _ = run_edit(src, [{"op": "replace_paragraph", "target": loc, "text": "命中"}])
    assert text(top_paras(out)[expected]) == "命中"


def test_heading_locator_skips_body_text(src):
    # "结论" body text does not exist, but heading search must ignore body paragraphs anyway
    with pytest.raises(ValueError, match="no heading"):
        run_edit(src, [{"op": "delete", "target": {"heading": "继承样式"}}])


# --------------------------------------------------------------------------------------
# tables
# --------------------------------------------------------------------------------------


def test_set_cell_replace_keeps_run_format(src):
    out, results = run_edit(src, [{"op": "set_cell", "table": 0, "row": 1, "col": 0, "text": "新值"}])
    assert results[0]["written"] is True
    tc = top_tables(out)[0].findall(f"{W}tr")[1].findall(f"{W}tc")[0]
    assert text(tc) == "新值"
    assert [text(p) for p in tc.findall(f"{W}p")] == ["新值"]
    assert wv(tc.find(f".//{W}r/{W}rPr/{W}sz")) == "18"


def test_set_cell_replace_over_red_hint_drops_colour(src):
    out, _ = run_edit(src, [{"op": "set_cell", "table": 0, "row": 1, "col": 1, "text": "新值"}])
    tc = top_tables(out)[0].findall(f"{W}tr")[1].findall(f"{W}tc")[1]
    assert text(tc) == "新值"
    assert tc.find(f".//{W}r/{W}rPr/{W}color") is None


def test_set_cell_replace_over_red_hint_keeps_size(src):
    out, _ = run_edit(src, [{"op": "set_cell", "table": 0, "row": 1, "col": 1, "text": "新值"}])
    tc = top_tables(out)[0].findall(f"{W}tr")[1].findall(f"{W}tc")[1]
    assert wv(tc.find(f".//{W}r/{W}rPr/{W}sz")) == "18"


def test_set_cell_append(src):
    out, _ = run_edit(src, [{"op": "set_cell", "table": 1, "row": 0, "col": 1, "text": "追加", "mode": "append"}])
    tc = top_tables(out)[1].findall(f"{W}tr")[0].findall(f"{W}tc")[1]
    assert [text(p) for p in tc.findall(f"{W}p")] == ["t1-01", "追加"]


def test_set_cell_blocks_with_nested_table(src, sample_png):
    out, results = run_edit(src, [{"op": "set_cell", "table": 1, "row": 1, "col": 1, "blocks": [
        {"type": "paragraph", "text": "前言"},
        {"type": "image", "path": str(sample_png)},
        {"type": "table", "rows": [["i", "j"], ["k", "l"]]},
    ]}])
    assert results[0]["inserted_elements"] >= 3
    t1 = top_tables(out)[1]
    tc = t1.findall(f"{W}tr")[1].findall(f"{W}tc")[1]
    blocks = [c for c in tc if c.tag in (f"{W}p", f"{W}tbl")]
    assert blocks[-1].tag == f"{W}p", "a cell must end with a paragraph"
    nested = tc.find(f"{W}tbl")
    assert nested is not None
    tc_w = int(wv(tc.find(f"{W}tcPr/{W}tcW"), "w"))
    nested_w = int(wv(nested.find(f"{W}tblPr/{W}tblW"), "w"))
    assert nested_w <= tc_w
    cx = int(next(tc.iter("{%s}extent" % NS["wp"])).get("cx"))
    assert cx <= tc_w * 635
    assert wv(t1.find(f"{W}tblPr/{W}tblLayout"), "type") == "fixed"
    assert text(blocks[0]) == "前言"


def test_add_table_row_clones_and_drops_header_flag(src):
    out, results = run_edit(src, [
        {"op": "add_table_row", "table": 0, "values": ["新1", {"text": "**新2**"}], "copy_row": 0},
        {"op": "add_table_row", "table": 0, "values": ["尾1"], "copy_row": 1},
    ])
    assert results[0]["rows"] == 3 and results[1]["rows"] == 4
    rows = top_tables(out)[0].findall(f"{W}tr")
    assert [text(r) for r in rows] == ["表头0表头1", "数据0数据1", "新1新2", "尾1"]
    cloned_header = rows[2]
    assert cloned_header.find(f"{W}trPr/{W}tblHeader") is None
    assert rows[0].find(f"{W}trPr/{W}tblHeader") is not None
    assert cloned_header.find(f".//{W}r/{W}rPr/{W}b") is not None
    tail = rows[3]
    assert wv(tail.find(f".//{W}r/{W}rPr/{W}sz")) == "18"
    assert wv(tail.find(f"{W}trPr/{W}trHeight"), "hRule") == "atLeast"
    assert len(tail.findall(f"{W}tc")) == 2 and text(tail.findall(f"{W}tc")[1]) == ""


def test_add_table_row_defaults_to_cloning_last_row(src):
    out, _ = run_edit(src, [{"op": "add_table_row", "table": 0, "values": ["x", "y"]}])
    rows = top_tables(out)[0].findall(f"{W}tr")
    assert [text(r) for r in rows] == ["表头0表头1", "数据0数据1", "xy"]
    assert wv(rows[2].find(f".//{W}r/{W}rPr/{W}sz")) == "18"


def test_add_table_row_after_row(src):
    out, _ = run_edit(src, [{"op": "add_table_row", "table": 1, "values": ["m", "n"], "after_row": 0}])
    rows = top_tables(out)[1].findall(f"{W}tr")
    assert [text(r) for r in rows] == ["t1-00t1-01", "mn", "t1-10t1-11"]


def test_delete_table_row(src):
    out, results = run_edit(src, [{"op": "delete_table_row", "table": 1, "row": 0}])
    assert results[0]["rows"] == 1
    assert [text(r) for r in top_tables(out)[1].findall(f"{W}tr")] == ["t1-10t1-11"]
    with pytest.raises(ValueError, match="only row"):
        run_edit(out, [{"op": "delete_table_row", "table": 1, "row": 0}], name="again.docx")


# --------------------------------------------------------------------------------------
# errors / all-or-nothing
# --------------------------------------------------------------------------------------


@pytest.mark.parametrize(
    ("ops", "message"),
    [
        ([{"op": "replace_text", "find": "引言", "replace": "X"}, {"op": "explode"}], "unknown op"),
        ([{"op": "replace_text", "find": "引言", "replace": "X"},
          {"op": "insert", "after": "不存在的文本", "text": "x"}], "no paragraph matches"),
        ([{"op": "set_cell", "table": 9, "row": 0, "col": 0, "text": "x"}], "out of range"),
        ([{"op": "set_cell", "table": 0, "row": 0, "col": 7, "text": "x"}], "out of range"),
        ([{"op": "delete_table_row", "table": 0, "row": 99}], "out of range"),
        ([{"op": "add_table_row", "table": 5, "values": []}], "out of range"),
        ([{"op": "delete", "target": {"paragraph_index": 999}}], "out of range"),
        ([{"op": "delete", "target": 12}], "locator"),
        ([{"op": "delete", "target": {"text": "  "}}], "empty"),
        ([{"op": "delete", "target": {"text": "(", "match": "regex"}}], "regex"),
        ([{"op": "replace_text", "find": "a", "replace": "two\nlines"}], "single-line"),
        ([{"op": "replace_text", "find": "(a)", "replace": r"\9", "regex": True}], "replacement"),
        ([{"op": "replace_text", "find": ""}], "find"),
        ([{"op": "insert", "text": "no anchor"}], "required"),
        ([{"op": "insert", "after": "引言"}], "blocks"),
        ([{"op": "insert", "at": "end", "blocks": [{"type": "nope"}]}], "Unknown block type"),
        ([{"op": "replace_paragraph", "target": {"table_index": 0}, "text": "x"}], "paragraph"),
        ([{"op": "replace_paragraph", "target": "引言"}], "text"),
        ([{"op": "fill_form", "sections": {"实验": "not a list"}}], "array"),
        ([], "non-empty"),
        ([{"find": "x"}], "'op'"),
    ],
)
def test_errors_are_value_errors_and_nothing_is_written(src, ops, message):
    out = src.with_name("never.docx")
    before = src.read_bytes()
    with pytest.raises(ValueError, match=message):
        edit_docx(src, ops, out)
    assert not out.exists()
    assert src.read_bytes() == before


def test_missing_image_is_file_not_found(src):
    out = src.with_name("never.docx")
    with pytest.raises(FileNotFoundError, match="operation #0"):
        edit_docx(src, [{"op": "insert", "at": "end", "blocks": [{"type": "image", "path": "nope.png"}]}], out)
    assert not out.exists()


def test_output_equal_to_input_requires_overwrite(src):
    with pytest.raises(ValueError, match="overwrite"):
        edit_docx(src, [{"op": "replace_text", "find": "引言", "replace": "序言"}], src)
    assert "序言" not in "".join(para_texts(src))
    edit_docx(src, [{"op": "replace_text", "find": "引言", "replace": "序言"}], src, overwrite=True)
    assert para_texts(src)[0] == "第一章 序言"


def test_default_output_path(src):
    result = edit_docx(src, [{"op": "replace_text", "find": "引言", "replace": "序言"}])
    assert Path(result["output_path"]) == src.with_name("source_edited.docx")
    assert Path(result["output_path"]).is_file()


def test_output_must_be_docx(src):
    with pytest.raises(ValueError, match=r"\.docx"):
        edit_docx(src, [{"op": "replace_text", "find": "a", "replace": "b"}], src.with_name("x.pdf"))


def test_legacy_doc_rejected(tmp_path):
    legacy = tmp_path / "old.docx"
    legacy.write_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\x00" * 512)
    with pytest.raises(ValueError, match="legacy binary"):
        edit_docx(legacy, [{"op": "replace_text", "find": "a", "replace": "b"}], tmp_path / "o.docx")
    with pytest.raises(ValueError, match="legacy binary"):
        inspect_docx(legacy)


def test_non_zip_and_non_word_zip_rejected(tmp_path):
    txt = tmp_path / "plain.docx"
    txt.write_text("hello", encoding="utf-8")
    with pytest.raises(ValueError, match="not a valid .docx"):
        edit_docx(txt, [{"op": "replace_text", "find": "a", "replace": "b"}], tmp_path / "o.docx")
    other = tmp_path / "other.docx"
    with zipfile.ZipFile(other, "w") as zf:
        zf.writestr("xl/workbook.xml", "<x/>")
    with pytest.raises(ValueError, match="no word/document.xml"):
        inspect_docx(other)
    with pytest.raises(FileNotFoundError):
        inspect_docx(tmp_path / "missing.docx")
    assert not (tmp_path / "o.docx").exists()


def test_control_characters_stripped(src):
    out, _ = run_edit(src, [
        {"op": "replace_text", "find": "引言", "replace": "A\x01B\x08C"},
        {"op": "insert", "at": "end", "text": "X\x00Y\x1bZ"},
        {"op": "set_cell", "table": 1, "row": 0, "col": 0, "text": "c\x0bd"},
    ])
    texts = para_texts(out)
    assert texts[0] == "第一章 ABC"
    assert "XYZ" in texts
    assert text(top_tables(out)[1].find(f"{W}tr/{W}tc")) == "cd"


# --------------------------------------------------------------------------------------
# fidelity
# --------------------------------------------------------------------------------------


def test_untouched_runs_and_tables_keep_original_formatting(src):
    out, _ = run_edit(src, [
        {"op": "replace_text", "find": "引言", "replace": "序言"},
        {"op": "insert", "after": "正文第一段", "text": "新段落"},
        {"op": "set_cell", "table": 0, "row": 1, "col": 0, "text": "改"},
    ])
    inherited = find_para(out, "继承样式的段落")
    for r in inherited.findall(f"{W}r"):
        assert r.find(f"{W}rPr/{W}rFonts") is None, "untouched run must not get forced fonts"
    heading_run = top_paras(out)[0].find(f"{W}r")
    assert heading_run.find(f"{W}rPr/{W}rFonts") is None
    fragmented = top_paras(out)[3]  # shifted by the inserted paragraph
    assert text(fragmented) == "前缀 Alpha 后缀"
    assert all(r.find(f"{W}rPr/{W}rFonts") is None for r in fragmented.findall(f"{W}r"))
    fonts_first = top_paras(out)[1].find(f"{W}r/{W}rPr/{W}rFonts")
    assert wv(fonts_first, "eastAsia") == "宋体" and wv(fonts_first, "ascii") == "Times New Roman"

    t1 = top_tables(out)[1]
    assert t1.find(f"{W}tblPr/{W}tblLayout") is None
    assert wv(t1.find(f"{W}tblPr/{W}tblW"), "type") == "pct"
    assert wv(t1.find(f"{W}tblPr/{W}tblW"), "w") == "5000"
    for tc in t1.iter(f"{W}tc"):
        assert tc.find(f".//{W}rFonts") is None
    # the touched table gets a fixed layout
    assert wv(top_tables(out)[0].find(f"{W}tblPr/{W}tblLayout"), "type") == "fixed"


def test_untouched_parts_are_byte_identical(src):
    out, _ = run_edit(src, [{"op": "replace_text", "find": "引言", "replace": "序言", "scope": "body"}])
    with zipfile.ZipFile(src) as a, zipfile.ZipFile(out) as b:
        for name in ("word/styles.xml", "word/numbering.xml"):
            assert a.read(name) == b.read(name), name


# --------------------------------------------------------------------------------------
# regressions for bugs found during the refactor review
# --------------------------------------------------------------------------------------


def test_replace_text_negative_count(src):
    try:
        out, results = run_edit(src, [{"op": "replace_text", "find": "Alpha", "replace": "Z", "count": -1, "scope": "body"}])
    except ValueError:
        return
    assert results[0]["replacements"] == 2


def test_replace_text_unknown_scope_rejected(src):
    with pytest.raises(ValueError, match="scope"):
        run_edit(src, [{"op": "replace_text", "find": "Alpha", "replace": "Z", "scope": "header"}])


@pytest.mark.parametrize(
    "ops",
    [
        [{"op": "insert", "at": "end", "blocks": 5}],
        [{"op": "delete", "target": {"paragraph_index": None}}],
        [{"op": "fill_form", "cover_fields": ["专业"]}],
        [{"op": "fill_form", "sections": "实验结论"}],
    ],
    ids=["blocks-int", "index-none", "cover-list", "sections-str"],
)
def test_malformed_ops_raise_value_error(src, ops):
    with pytest.raises(ValueError):
        edit_docx(src, ops, src.with_name("never.docx"))
    assert not src.with_name("never.docx").exists()
