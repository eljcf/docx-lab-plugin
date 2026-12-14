"""create_docx: every block type, page setup, header/footer fields and OOXML hygiene."""

from __future__ import annotations

from collections import Counter
from pathlib import Path

import pytest
from docx import Document

from docx_lab_plugin import create_docx, inspect_docx

from .conftest import NS, make_png, part_names, read_part

W = "{%s}" % NS["w"]


def wv(el, attr: str = "val"):
    return el.get(f"{W}{attr}")


@pytest.fixture
def full_spec(sample_png: Path, wide_png: Path, tall_png: Path, sample_bmp: Path) -> dict:
    return {
        "page": {"size": "A4", "orientation": "portrait"},
        "font": {"east_asia": "仿宋", "latin": "Times New Roman", "size_pt": 12},
        "heading_font": {"east_asia": "黑体"},
        "header": "课程报告 · 第 {PAGE} 页",
        "page_numbers": "第 {PAGE} 页 共 {NUMPAGES} 页",
        "properties": {"title": "测试文档", "author": "pytest"},
        "blocks": [
            {"type": "title", "text": "文档标题"},
            {"type": "heading", "text": "一、引言", "level": 1},
            {"type": "heading", "text": "1.1 背景", "level": 2},
            {"type": "heading", "text": "1.1.1 细节", "level": 3},
            {"type": "paragraph", "text": "普通文本 **加粗部分** 结尾"},
            {
                "type": "paragraph",
                "align": "center",
                "runs": [
                    {"text": "红色斜体", "color": "FF0000", "italic": True},
                    {"text": "大号下划线", "size_pt": 16, "underline": True, "font": "楷体"},
                    {"text": "H", "bold": True},
                    {"text": "2", "subscript": True},
                    {"text": "O"},
                ],
            },
            {"type": "subheading", "text": "小标题"},
            {"type": "bullet_list", "items": ["甲", {"text": "乙", "items": ["乙-1", ["乙-1-a"]]}]},
            {"type": "numbered_list", "items": ["第一步", "第二步"]},
            {"type": "numbered_list", "items": ["重新编号"]},
            {
                "type": "table",
                "rows": [["列A", "列B", "列C"], ["a1", "b1", "c1"], ["a2", "b2", "c2"]],
                "header": True,
                "col_widths_cm": [3, 4, 5],
                "merge": [[1, 0, 2, 0]],
            },
            {"type": "table", "rows": [["无表头", "x"], ["y", {"text": "**z**", "align": "right"}]], "header": False},
            {"type": "image", "path": str(sample_png), "caption": "图 1  示例图片"},
            {"type": "image", "path": str(wide_png)},
            {"type": "image", "path": str(tall_png)},
            {"type": "image", "path": str(sample_bmp), "width_cm": 2},
            {"type": "code", "text": "for i in range(3):\n\tprint(i)"},
            {"type": "page_break"},
            {"type": "paragraph", "text": "分页后的段落"},
            {"type": "page_break"},
        ],
    }


@pytest.fixture
def created(tmp_path: Path, full_spec: dict) -> tuple[Path, dict]:
    out = tmp_path / "out" / "created.docx"
    result = create_docx(full_spec, out)
    return out, result


def _body(path: Path):
    return read_part(path, "word/document.xml").find(f"{W}body")


def _top_paragraphs(path: Path):
    return [c for c in _body(path) if c.tag == f"{W}p"]


def _text(el) -> str:
    return "".join(t.text or "" for t in el.iter(f"{W}t"))


def _para(path: Path, text: str):
    for p in _body(path).iter(f"{W}p"):
        if _text(p) == text:
            return p
    raise AssertionError(f"paragraph {text!r} not found")


def _usable_width_emu(path: Path) -> int:
    sect = _body(path).find(f"{W}sectPr")
    pg_w = int(wv(sect.find(f"{W}pgSz"), "w"))
    mar = sect.find(f"{W}pgMar")
    return (pg_w - int(wv(mar, "left")) - int(wv(mar, "right"))) * 635


def _usable_height_emu(path: Path) -> int:
    sect = _body(path).find(f"{W}sectPr")
    pg_h = int(wv(sect.find(f"{W}pgSz"), "h"))
    mar = sect.find(f"{W}pgMar")
    return (pg_h - abs(int(wv(mar, "top"))) - abs(int(wv(mar, "bottom")))) * 635


# --------------------------------------------------------------------------------------


def test_create_reports_stats_and_opens(created):
    out, result = created
    assert Path(result["output_path"]) == out and out.is_file()
    assert result["images"] == 4
    assert result["blocks"] == 20
    doc = Document(str(out))
    assert doc.core_properties.title == "测试文档"
    assert doc.core_properties.author == "pytest"


def test_headings_use_real_styles(created):
    out, _ = created
    doc = Document(str(out))
    by_text = {p.text: p.style.name for p in doc.paragraphs}
    assert by_text["文档标题"] == "Title"
    assert by_text["一、引言"] == "Heading 1"
    assert by_text["1.1 背景"] == "Heading 2"
    assert by_text["1.1.1 细节"] == "Heading 3"
    style_names = {s.name for s in doc.styles}
    assert {"Title", "Heading 1", "Heading 2", "Heading 3", "List Paragraph", "Normal"} <= style_names
    # heading font configured on the style (eastAsia 黑体), not on every run
    h1 = doc.styles["Heading 1"].element
    assert wv(h1.find(f"{W}rPr/{W}rFonts"), "eastAsia") == "黑体"


def test_doc_defaults_and_compat_mode(created):
    out, _ = created
    styles = read_part(out, "word/styles.xml")
    fonts = styles.find(f"{W}docDefaults/{W}rPrDefault/{W}rPr/{W}rFonts")
    assert wv(fonts, "eastAsia") == "仿宋"
    assert wv(fonts, "ascii") == "Times New Roman"
    assert fonts.get(f"{W}eastAsiaTheme") is None
    sz = styles.find(f"{W}docDefaults/{W}rPrDefault/{W}rPr/{W}sz")
    assert wv(sz) == "24"
    settings = read_part(out, "word/settings.xml")
    modes = [
        wv(cs) for cs in settings.iter(f"{W}compatSetting") if wv(cs, "name") == "compatibilityMode"
    ]
    assert modes == ["15"]


def test_bold_markup_and_run_formatting(created):
    out, _ = created
    p = _para(out, "普通文本 加粗部分 结尾")
    runs = p.findall(f"{W}r")
    assert [_text(r) for r in runs] == ["普通文本 ", "加粗部分", " 结尾"]
    assert runs[1].find(f"{W}rPr/{W}b") is not None
    assert runs[0].find(f"{W}rPr/{W}b") is None
    assert "**" not in _text(p)

    p2 = _para(out, "红色斜体大号下划线H2O")
    assert wv(p2.find(f"{W}pPr/{W}jc")) == "center"
    r_red, r_big, r_h, r_sub, _ = p2.findall(f"{W}r")
    assert wv(r_red.find(f"{W}rPr/{W}color")) == "FF0000"
    assert r_red.find(f"{W}rPr/{W}i") is not None
    assert wv(r_big.find(f"{W}rPr/{W}sz")) == "32"
    assert wv(r_big.find(f"{W}rPr/{W}u")) == "single"
    big_fonts = r_big.find(f"{W}rPr/{W}rFonts")
    assert wv(big_fonts, "eastAsia") == "楷体" and wv(big_fonts, "ascii") == "楷体"
    assert r_h.find(f"{W}rPr/{W}b") is not None
    assert wv(r_sub.find(f"{W}rPr/{W}vertAlign")) == "subscript"


def test_subheading_is_bold_keep_next(created):
    out, _ = created
    p = _para(out, "小标题")
    assert p.find(f"{W}pPr/{W}keepNext") is not None
    assert all(r.find(f"{W}rPr/{W}b") is not None for r in p.findall(f"{W}r"))


def test_lists_numbering_structure(created):
    out, _ = created
    numbering = read_part(out, "word/numbering.xml")
    tags = [c.tag for c in numbering if c.tag in (f"{W}abstractNum", f"{W}num")]
    assert tags, "numbering.xml must contain definitions"
    first_num = tags.index(f"{W}num")
    assert f"{W}abstractNum" not in tags[first_num:], "all abstractNum must precede num"

    def num_info(text):
        p = _para(out, text)
        num_pr = p.find(f"{W}pPr/{W}numPr")
        assert num_pr is not None, text
        return int(wv(num_pr.find(f"{W}ilvl"))), wv(num_pr.find(f"{W}numId"))

    assert num_info("甲")[0] == 0
    assert num_info("乙")[0] == 0
    assert num_info("乙-1")[0] == 1
    assert num_info("乙-1-a")[0] == 2
    bullet_id = num_info("甲")[1]
    assert num_info("乙-1-a")[1] == bullet_id
    n1, n2 = num_info("第一步")[1], num_info("重新编号")[1]
    assert num_info("第二步")[1] == n1
    assert n1 != n2 != bullet_id, "each numbered list restarts with its own num"

    nums = {wv(n, "numId"): n for n in numbering.findall(f"{W}num")}
    assert nums[n2].find(f"{W}lvlOverride/{W}startOverride") is not None
    abstract_ids = {wv(a, "abstractNumId"): a for a in numbering.findall(f"{W}abstractNum")}
    bullet_abs = abstract_ids[wv(nums[bullet_id].find(f"{W}abstractNumId"))]
    assert wv(bullet_abs.find(f"{W}lvl/{W}numFmt")) == "bullet"
    num_abs = abstract_ids[wv(nums[n1].find(f"{W}abstractNumId"))]
    assert wv(num_abs.find(f"{W}lvl/{W}numFmt")) == "decimal"
    # list paragraphs use the List Paragraph style and a direct hanging indent
    p = _para(out, "乙-1")
    assert p.find(f"{W}pPr/{W}pStyle") is not None
    assert wv(p.find(f"{W}pPr/{W}ind"), "hanging") == "420"


def test_tables_fixed_layout_and_grid(created):
    out, _ = created
    tables = [c for c in _body(out) if c.tag == f"{W}tbl"]
    assert len(tables) == 2
    usable_dxa = _usable_width_emu(out) // 635
    for tbl in tables:
        tbl_pr = tbl.find(f"{W}tblPr")
        assert wv(tbl_pr.find(f"{W}tblLayout"), "type") == "fixed"
        tbl_w = tbl_pr.find(f"{W}tblW")
        assert wv(tbl_w, "type") == "dxa"
        grid = [int(wv(g, "w")) for g in tbl.findall(f"{W}tblGrid/{W}gridCol")]
        assert sum(grid) == int(wv(tbl_w, "w"))
        assert sum(grid) <= usable_dxa

    t0 = tables[0]
    grid = [int(wv(g, "w")) for g in t0.findall(f"{W}tblGrid/{W}gridCol")]
    assert grid == [int(cm * 360000 / 635) for cm in (3, 4, 5)]
    rows = t0.findall(f"{W}tr")
    assert rows[0].find(f"{W}trPr/{W}tblHeader") is not None
    assert rows[1].find(f"{W}trPr/{W}tblHeader") is None
    header_cell = rows[0].find(f"{W}tc")
    assert header_cell.find(f".//{W}r/{W}rPr/{W}b") is not None
    assert wv(header_cell.find(f"{W}tcPr/{W}shd"), "fill") == "F2F2F2"
    # vertical merge [1,0]-[2,0]
    vm1 = rows[1].find(f"{W}tc/{W}tcPr/{W}vMerge")
    vm2 = rows[2].find(f"{W}tc/{W}tcPr/{W}vMerge")
    assert vm1 is not None and wv(vm1) == "restart"
    assert vm2 is not None and wv(vm2) in (None, "continue")
    for tc in t0.iter(f"{W}tc"):
        assert tc[-1].tag == f"{W}p"

    t1 = tables[1]
    assert t1.find(f"{W}tr/{W}trPr/{W}tblHeader") is None
    grid1 = [int(wv(g, "w")) for g in t1.findall(f"{W}tblGrid/{W}gridCol")]
    assert len(set(grid1)) == 1  # equal split when no widths given
    z_cell = t1.findall(f"{W}tr")[1].findall(f"{W}tc")[1]
    assert wv(z_cell.find(f".//{W}pPr/{W}jc")) == "right"
    assert z_cell.find(f".//{W}r/{W}rPr/{W}b") is not None


def test_images_fit_page_and_unique_ids(created):
    out, _ = created
    body = _body(out)
    usable_w = _usable_width_emu(out)
    usable_h = _usable_height_emu(out)
    extents = [
        (int(e.get("cx")), int(e.get("cy")))
        for e in body.iter("{%s}extent" % NS["wp"])
    ]
    assert len(extents) == 4
    for cx, cy in extents:
        assert 0 < cx <= usable_w
        assert 0 < cy <= usable_h
    sample, wide, tall, bmp = extents
    # 800x450 png: aspect ratio kept
    assert abs(sample[0] / sample[1] - 800 / 450) < 0.01
    # wide image is scaled down to <= 90% of the usable width by default
    assert wide[0] <= int(usable_w * 0.9) + 1
    assert tall[1] <= int(usable_h * 0.85) + 1
    assert abs(bmp[0] - 2 * 360000) < 2

    ids = [d.get("id") for d in body.iter("{%s}docPr" % NS["wp"])]
    assert len(ids) == 4 and len(set(ids)) == 4

    image_p = next(p for p in body.iter(f"{W}p") if p.find(f".//{W}drawing") is not None)
    assert image_p.find(f"{W}pPr/{W}keepNext") is not None  # keeps with its caption
    caption = image_p.getnext()
    assert _text(caption) == "图 1  示例图片"
    assert wv(caption.find(f"{W}pPr/{W}jc")) == "center"
    media = [n for n in part_names(out) if n.startswith("word/media/")]
    assert any(n.endswith(".bmp") for n in media) and any(n.endswith(".png") for n in media)


def test_code_block(created):
    out, _ = created
    p = next(p for p in _body(out).iter(f"{W}p") if "range(3)" in _text(p))
    r = p.find(f"{W}r")
    fonts = r.find(f"{W}rPr/{W}rFonts")
    assert wv(fonts, "ascii") == "Consolas"
    assert wv(fonts, "eastAsia") == "仿宋"
    assert r.find(f"{W}br") is not None and r.find(f"{W}tab") is not None
    assert wv(p.find(f"{W}pPr/{W}shd"), "fill") == "F6F8FA"
    assert p.find(f"{W}pPr/{W}pBdr") is not None


def test_page_breaks(created):
    out, _ = created
    after = _para(out, "分页后的段落")
    assert after.find(f"{W}pPr/{W}pageBreakBefore") is not None
    # trailing page_break -> explicit break paragraph before the body sectPr
    paras = _top_paragraphs(out)
    last = paras[-1]
    brs = [b for b in last.iter(f"{W}br") if wv(b, "type") == "page"]
    assert brs, "trailing page_break must emit a page break paragraph"
    assert _body(out)[-1].tag == f"{W}sectPr"


def test_header_footer_fields(created):
    out, _ = created
    names = part_names(out)
    header_name = next(n for n in names if n.startswith("word/header"))
    footer_name = next(n for n in names if n.startswith("word/footer"))
    header = read_part(out, header_name)
    footer = read_part(out, footer_name)

    def instrs(root):
        return [(i.text or "").strip() for i in root.iter(f"{W}instrText")]

    assert instrs(header) == ["PAGE"]
    assert "课程报告 · 第 " in _text(header)
    assert instrs(footer) == ["PAGE", "NUMPAGES"]
    assert _text(footer).replace("1", "") == "第  页 共  页"
    kinds = [wv(f, "fldCharType") for f in footer.iter(f"{W}fldChar")]
    assert kinds == ["begin", "separate", "end"] * 2
    assert "{PAGE}" not in _text(footer) and "{NUMPAGES}" not in _text(header)
    info = inspect_docx(out)
    assert any("课程报告" in h for h in info["headers_footers"])


def test_page_numbers_true_and_footer_text(tmp_path):
    out = tmp_path / "pn.docx"
    create_docx({"footer": "机密", "page_numbers": True, "blocks": ["x"]}, out)
    footer = read_part(out, next(n for n in part_names(out) if n.startswith("word/footer")))
    assert [(i.text or "").strip() for i in footer.iter(f"{W}instrText")] == ["PAGE"]
    assert _text(footer).startswith("机密")


@pytest.mark.parametrize(
    ("page", "expected_w", "expected_h", "orient"),
    [
        ({"size": "A4", "orientation": "landscape"}, 16838, 11906, "landscape"),
        ({"size": "A4"}, 11906, 16838, None),
        ({"size": "A3", "orientation": "portrait"}, 16838, 23811, None),
        ({"size": "letter", "orientation": "landscape"}, 15840, 12240, "landscape"),
    ],
)
def test_page_setup(tmp_path, sample_png, page, expected_w, expected_h, orient):
    out = tmp_path / "page.docx"
    create_docx({"page": page, "blocks": [{"type": "image", "path": str(sample_png)}, "正文"]}, out)
    pg_sz = _body(out).find(f"{W}sectPr/{W}pgSz")
    assert abs(int(wv(pg_sz, "w")) - expected_w) <= 2
    assert abs(int(wv(pg_sz, "h")) - expected_h) <= 2
    assert wv(pg_sz, "orient") == orient
    info = inspect_docx(out)
    assert info["sections"][0]["orientation"] == ("landscape" if orient else "portrait")
    cx = int(next(_body(out).iter("{%s}extent" % NS["wp"])).get("cx"))
    assert cx <= _usable_width_emu(out)


def test_custom_margins(tmp_path):
    out = tmp_path / "m.docx"
    create_docx({"page": {"margins_cm": {"left": 2, "right": 2}}, "blocks": ["x"]}, out)
    info = inspect_docx(out)
    assert info["sections"][0]["margins_cm"]["left"] == 2.0
    assert info["sections"][0]["margins_cm"]["top"] == 2.54


def test_control_characters_are_stripped(tmp_path):
    out = tmp_path / "ctrl.docx"
    create_docx({"blocks": [{"type": "paragraph", "text": "A\x01B\x0bC\x00D"}, "E\x1fF"]}, out)
    texts = [p.text for p in Document(str(out)).paragraphs]
    assert texts == ["ABCD", "EF"]


def test_image_relative_path_uses_base_dir(tmp_path):
    make_png(tmp_path / "assets" / "rel.png", 40, 20)
    out = tmp_path / "rel.docx"
    create_docx({"blocks": [{"type": "image", "path": "assets/rel.png"}]}, out, base_dir=tmp_path)
    assert any(n.startswith("word/media/") for n in part_names(out))


@pytest.mark.parametrize(
    ("spec", "exc", "message"),
    [
        ({"blocks": []}, ValueError, "non-empty"),
        ({}, ValueError, "non-empty"),
        ([], ValueError, "object"),
        ({"blocks": [{"type": "video"}]}, ValueError, "Unknown block type"),
        ({"blocks": [{"type": "table", "rows": []}]}, ValueError, "rows"),
        ({"blocks": [{"type": "image"}]}, ValueError, "path"),
        ({"blocks": [{"type": "image", "path": "/nonexistent/x.png"}]}, FileNotFoundError, "not found"),
        ({"blocks": [{"type": "bullet_list", "items": "abc"}]}, ValueError, "items"),
        ({"blocks": [{"type": "table", "rows": [["a"]], "merge": [[0, 0, 5, 5]]}]}, ValueError, "merge"),
        ({"blocks": [42]}, ValueError, "Block #0"),
    ],
)
def test_create_errors(tmp_path, spec, exc, message):
    out = tmp_path / "err.docx"
    with pytest.raises(exc, match=message):
        create_docx(spec, out)
    assert not out.exists()


def test_corrupt_image_is_readable_error(tmp_path):
    bad = tmp_path / "bad.png"
    bad.write_bytes(b"not an image at all")
    out = tmp_path / "bad.docx"
    with pytest.raises(ValueError, match="Unsupported or corrupt image"):
        create_docx({"blocks": [{"type": "image", "path": str(bad)}]}, out)
    assert not out.exists()


def test_output_rules(tmp_path):
    out = tmp_path / "exists.docx"
    create_docx({"blocks": ["one"]}, out)
    with pytest.raises(ValueError, match="already exists"):
        create_docx({"blocks": ["two"]}, out)
    assert Document(str(out)).paragraphs[0].text == "one"
    create_docx({"blocks": ["two"]}, out, overwrite=True)
    assert Document(str(out)).paragraphs[0].text == "two"
    with pytest.raises(ValueError, match=r"\.docx"):
        create_docx({"blocks": ["x"]}, tmp_path / "x.txt")
    leftovers = [p.name for p in tmp_path.iterdir() if p.name.startswith(".")]
    assert leftovers == [], "atomic save must not leave temp files behind"


def test_no_duplicate_docpr_ids_across_many_images(tmp_path, sample_png):
    out = tmp_path / "many.docx"
    blocks = [{"type": "image", "path": str(sample_png)} for _ in range(5)]
    blocks.insert(2, {"type": "table", "rows": [["a"]]})
    create_docx({"blocks": blocks}, out)
    ids = [d.get("id") for d in _body(out).iter("{%s}docPr" % NS["wp"])]
    assert len(ids) == 5
    assert not [i for i, n in Counter(ids).items() if n > 1]
