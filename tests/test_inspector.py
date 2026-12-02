"""Unit and integration tests for docx_lab_plugin.inspector.inspect_docx."""

from __future__ import annotations

import json
import warnings
from pathlib import Path

import pytest

from docx_lab_plugin import inspect_docx
from tests.conftest import POC_TEMPLATE


def test_inspect_fragmented_runs_and_multislot_line(synthetic_template: Path) -> None:
    with warnings.catch_warnings(record=True) as caught:
        warnings.simplefilter("always")
        result = inspect_docx(synthetic_template)

    future_warnings = [w for w in caught if issubclass(w.category, FutureWarning)]
    assert future_warnings == []

    # JSON-serializable with exact contract keys
    assert set(result.keys()) == {"file", "cover_fields", "table_slots", "diagnostics"}
    serialized = json.dumps(result, ensure_ascii=False)
    assert isinstance(serialized, str)

    by_label = {item["label"]: item for item in result["cover_fields"]}
    assert "课程名称" in by_label
    assert by_label["课程名称"]["is_empty"] is False
    assert by_label["课程名称"]["current_value"] == "计算机安全导论"
    assert by_label["课程名称"]["has_underline"] is True

    # Fragmented cover run: ['专', '业：', '      ', '      ']
    assert "专业" in by_label
    assert by_label["专业"]["is_empty"] is True
    assert by_label["专业"]["has_underline"] is True
    assert by_label["专业"]["run_count"] >= 3

    # Multi-slot cover line: 报告人 / 学号 / 班级
    for expected_slot_idx, label in enumerate(("报告人", "学号", "班级")):
        assert label in by_label
        field = by_label[label]
        assert field["multi_slot_line"] is True
        assert field["slot_index"] == expected_slot_idx
        assert field["has_underline"] is True
        assert field["is_empty"] is True
    assert len({by_label[k]["paragraph_index"] for k in ("报告人", "学号", "班级")}) == 1

    # Label without underline run
    assert "实验时间" in by_label
    assert by_label["实验时间"]["has_underline"] is False
    assert by_label["实验时间"]["is_empty"] is True

    # URLs and numeric timestamps must NOT be falsely detected as cover labels
    assert "http" not in by_label
    assert "10" not in by_label


def test_inspect_red_prompts_empty_cells_and_wps_diagnostics(synthetic_template: Path) -> None:
    result = inspect_docx(synthetic_template)

    slots_by_key = {slot["section_key"]: slot for slot in result["table_slots"]}
    assert "实验步骤与结果" in slots_by_key
    steps_slot = slots_by_key["实验步骤与结果"]
    assert steps_slot["fillable"] is True
    assert steps_slot["has_exact_height"] is True
    assert steps_slot["usable_width_cm"] > 10.0
    assert len(steps_slot["red_hints"]) == 1
    assert "截图" in steps_slot["red_hints"][0]["text"]

    # Dark-red prompt hint (CC0000) detected too
    assert "实验结论" in slots_by_key
    assert slots_by_key["实验结论"]["fillable"] is True
    assert len(slots_by_key["实验结论"]["red_hints"]) == 1

    # Empty fillable cell without red hint
    assert "思考题解答" in slots_by_key
    assert slots_by_key["思考题解答"]["fillable"] is True
    assert slots_by_key["思考题解答"]["is_empty_body"] is True
    assert slots_by_key["思考题解答"]["red_hints"] == []

    # Diagnostics: ulTrailSpace, tblLayout=fixed, hRule=exact, missing hard page break
    diag_blob = "\n".join(result["diagnostics"])
    assert "ulTrailSpace" in diag_blob
    assert "tblLayout='fixed'" in diag_blob
    assert "hRule='exact'" in diag_blob
    assert "page break" in diag_blob.lower()


def test_inspect_missing_file_raises(tmp_path: Path) -> None:
    with pytest.raises(FileNotFoundError):
        inspect_docx(tmp_path / "does_not_exist.docx")


def test_inspect_legacy_doc_colons_inside_underlined_runs(tmp_path: Path) -> None:
    """Legacy .doc conversions often trap colons inside underlined runs (e.g. ['学院', '：   '])."""
    from docx import Document

    doc = Document()
    p_proj = doc.add_paragraph()
    p_proj.add_run("      实验项目名称")
    r_proj = p_proj.add_run("：     期中大作业          ")
    r_proj.underline = True

    p_col = doc.add_paragraph()
    p_col.add_run("学院")
    r_col = p_col.add_run("：" + " " * 44)
    r_col.underline = True

    p_major = doc.add_paragraph()
    p_major.add_run("      专业")
    r_major = p_major.add_run("：" + " " * 44)
    r_major.underline = True

    p_multi = doc.add_paragraph()
    p_multi.add_run("      报告人")
    r1 = p_multi.add_run("：" + " " * 8)
    r1.underline = True
    p_multi.add_run("学号")
    r2 = p_multi.add_run("：" + " " * 7)
    r2.underline = True
    p_multi.add_run("班级：")
    r3 = p_multi.add_run(" " * 15)
    r3.underline = True

    doc.add_table(rows=1, cols=1)
    tpl = tmp_path / "legacy_colons.docx"
    doc.save(str(tpl))

    result = inspect_docx(tpl)
    by_label = {item["label"]: item for item in result["cover_fields"]}
    for required in ("实验项目名称", "学院", "专业", "报告人", "学号", "班级"):
        assert required in by_label, f"Missing label {required!r} in {list(by_label)}"
        assert by_label[required]["has_underline"] is True

    assert by_label["实验项目名称"]["current_value"] == "期中大作业"
    assert by_label["实验项目名称"]["is_empty"] is False
    assert by_label["学院"]["is_empty"] is True
    assert by_label["专业"]["is_empty"] is True
    for idx, lbl in enumerate(("报告人", "学号", "班级")):
        assert by_label[lbl]["multi_slot_line"] is True
        assert by_label[lbl]["slot_index"] == idx


@pytest.mark.skipif(not POC_TEMPLATE.is_file(), reason="Reference PoC template_raw.docx not present")
def test_inspect_real_poc_template() -> None:
    result = inspect_docx(POC_TEMPLATE)
    labels = [f["label"] for f in result["cover_fields"]]
    for required in ("课程名称", "实验项目名称", "学院", "专业", "指导教师", "报告人", "学号", "班级", "实验时间", "实验报告提交时间"):
        assert required in labels

    multi = [f for f in result["cover_fields"] if f["label"] in ("报告人", "学号", "班级")]
    assert len(multi) == 3
    assert all(f["multi_slot_line"] is True for f in multi)

    slots_by_key = {s["section_key"]: s for s in result["table_slots"]}
    assert "实验步骤与结果" in slots_by_key
    assert slots_by_key["实验步骤与结果"]["has_exact_height"] is True
    assert len(slots_by_key["实验步骤与结果"]["red_hints"]) >= 1
    assert "实验结论" in slots_by_key
    assert len(slots_by_key["实验结论"]["red_hints"]) >= 1

    diag_blob = "\n".join(result["diagnostics"])
    assert "tblLayout='fixed'" in diag_blob
    assert "hRule='exact'" in diag_blob
    assert "page break" in diag_blob.lower()
    assert "ulTrailSpace" in diag_blob
