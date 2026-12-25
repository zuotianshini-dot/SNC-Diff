from pathlib import Path

from snc_diff.compare_service import CompareService
from snc_diff.diff_engine import compare_documents, inline_diff
from snc_diff.models import STATUS_ADDED, STATUS_DELETED, STATUS_IDENTICAL, STATUS_MODIFIED
from snc_diff.office_detector import ENGINE_BUILTIN
from snc_diff.parsers import parse_document
from tests.conftest import write_csv, write_docx, write_pdf, write_pptx, write_xlsx


def test_identical_word_documents(tmp_path: Path):
    a = write_docx(tmp_path / "a.docx", ["同样的标题", "同样的正文"])
    b = write_docx(tmp_path / "b.docx", ["同样的标题", "同样的正文"])
    result = compare_documents(parse_document(a), parse_document(b))
    assert result.summary.identical == 2
    assert result.summary.modified == 0
    assert result.summary.added == 0
    assert result.summary.deleted == 0
    assert result.summary.similarity == 100.0
    assert all(item.status == STATUS_IDENTICAL for item in result.items)


def test_word_modified_added_deleted(tmp_path: Path):
    a = write_docx(tmp_path / "a.docx", ["保留段落", "旧句子内容", "将被删除"])
    b = write_docx(tmp_path / "b.docx", ["保留段落", "新句子内容", "全新段落"])
    result = compare_documents(parse_document(a), parse_document(b))
    statuses = [item.status for item in result.items]
    assert STATUS_IDENTICAL in statuses
    assert STATUS_MODIFIED in statuses or STATUS_DELETED in statuses
    assert result.summary.difference_count >= 1
    modified = [i for i in result.items if i.status == STATUS_MODIFIED]
    if modified:
        assert modified[0].left_spans
        assert modified[0].right_spans


def test_inline_character_diff_highlights_changes():
    left, right = inline_diff("合同金额为100元", "合同金额为200元")
    left_text = "".join(s.text for s in left)
    right_text = "".join(s.text for s in right)
    assert left_text == "合同金额为100元"
    assert right_text == "合同金额为200元"
    assert any(s.status == STATUS_DELETED for s in left)
    assert any(s.status == STATUS_ADDED for s in right)


def test_excel_cell_level_diff(tmp_path: Path):
    a = write_xlsx(
        tmp_path / "a.xlsx",
        {"销售": {"A1": "产品", "B1": "数量", "A2": "苹果", "B2": 10}},
    )
    b = write_xlsx(
        tmp_path / "b.xlsx",
        {
            "销售": {"A1": "产品", "B1": "数量", "A2": "苹果", "B2": 12, "A3": "香蕉"},
            "新表": {"A1": "备注"},
        },
    )
    result = compare_documents(parse_document(a), parse_document(b))
    by_loc = {item.location: item for item in result.items}
    assert by_loc["销售!A1"].status == STATUS_IDENTICAL
    assert by_loc["销售!B2"].status == STATUS_MODIFIED
    assert by_loc["销售!B2"].left_text == "10"
    assert by_loc["销售!B2"].right_text == "12"
    assert by_loc["销售!A3"].status == STATUS_ADDED
    assert any(item.extra.get("sheet") == "新表" and item.status == STATUS_ADDED for item in result.items)
    assert result.summary.modified >= 1
    assert result.summary.added >= 1


def test_excel_deleted_sheet(tmp_path: Path):
    a = write_xlsx(tmp_path / "a.xlsx", {"旧表": {"A1": "x"}, "保留": {"A1": "y"}})
    b = write_xlsx(tmp_path / "b.xlsx", {"保留": {"A1": "y"}})
    result = compare_documents(parse_document(a), parse_document(b))
    assert any(item.extra.get("sheet") == "旧表" and item.status == STATUS_DELETED for item in result.items)


def test_ppt_slide_diff(tmp_path: Path):
    a = write_pptx(
        tmp_path / "a.pptx",
        [
            {"title": "封面", "body": "旧介绍", "notes": "备注A"},
            {"title": "将被删除的页", "body": "内容", "notes": ""},
        ],
    )
    b = write_pptx(
        tmp_path / "b.pptx",
        [
            {"title": "封面", "body": "新介绍", "notes": "备注A"},
            {"title": "新增页", "body": "新内容", "notes": ""},
            {"title": "第三页", "body": "额外", "notes": ""},
        ],
    )
    result = compare_documents(parse_document(a), parse_document(b))
    assert result.kind == "ppt"
    body_items = [i for i in result.items if i.location == "幻灯片 1 · 正文"]
    assert body_items and body_items[0].status == STATUS_MODIFIED
    title_items = [i for i in result.items if i.location == "幻灯片 1 · 标题"]
    assert title_items and title_items[0].status == STATUS_IDENTICAL
    assert any(i.status == STATUS_MODIFIED and i.extra.get("slide") == 2 for i in result.items)
    assert any(i.status == STATUS_ADDED and i.extra.get("slide") == 3 for i in result.items)


def test_pdf_diff_and_cross_word(tmp_path: Path):
    pdf_a = write_pdf(tmp_path / "a.pdf", ["共同段落", "PDF独有内容"])
    pdf_b = write_pdf(tmp_path / "b.pdf", ["共同段落", "PDF修改内容"])
    result = CompareService(engine=ENGINE_BUILTIN).compare(pdf_a, pdf_b)
    assert result.summary.total >= 1
    assert result.summary.similarity < 100 or result.summary.difference_count >= 1

    docx = write_docx(tmp_path / "a.docx", ["共同段落", "PDF独有内容"])
    cross = CompareService(engine=ENGINE_BUILTIN).compare(docx, pdf_a)
    assert cross.kind == "word"
    assert cross.summary.total >= 1


def test_csv_compare(tmp_path: Path):
    a = write_csv(tmp_path / "a.csv", [["A", "B"], ["1", "2"]])
    b = write_csv(tmp_path / "b.csv", [["A", "B"], ["1", "3"]])
    result = CompareService(engine=ENGINE_BUILTIN).compare(a, b)
    changed = [i for i in result.items if i.extra.get("cell") == "B2"]
    assert changed and changed[0].status == STATUS_MODIFIED
    assert changed[0].left_text == "2"
    assert changed[0].right_text == "3"
