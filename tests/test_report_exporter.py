from pathlib import Path

from openpyxl import load_workbook

from snc_diff.compare_service import CompareService
from snc_diff.office_detector import ENGINE_BUILTIN
from snc_diff.report_exporter import export_excel_report, export_html_report
from tests.conftest import write_docx, write_xlsx


def test_export_html_contains_summary_and_highlight(tmp_path: Path):
    a = write_docx(tmp_path / "a.docx", ["相同段落", "旧内容"])
    b = write_docx(tmp_path / "b.docx", ["相同段落", "新内容"])
    result = CompareService(engine=ENGINE_BUILTIN).compare(a, b)
    html_path = export_html_report(result, tmp_path / "report.html")
    text = html_path.read_text(encoding="utf-8")
    assert "SNC Diff 对比报告" in text
    assert "SNC 星际导控" in text
    assert "相似度" in text
    assert "相同" in text
    assert "修改" in text or "新增" in text or "删除" in text
    assert "相同段落" in text
    assert "tok-" in text


def test_export_excel_has_summary_and_detail_sheets(tmp_path: Path):
    a = write_xlsx(tmp_path / "a.xlsx", {"表1": {"A1": "旧值"}})
    b = write_xlsx(tmp_path / "b.xlsx", {"表1": {"A1": "新值"}})
    result = CompareService(engine=ENGINE_BUILTIN).compare(a, b)
    xlsx_path = export_excel_report(result, tmp_path / "report.xlsx")
    wb = load_workbook(xlsx_path)
    assert "摘要" in wb.sheetnames
    assert "对比明细" in wb.sheetnames
    assert "仅相同" in wb.sheetnames
    assert "仅差异" in wb.sheetnames
    summary = wb["摘要"]
    values = [summary.cell(r, 1).value for r in range(1, 12)]
    assert "相似度" in values
    detail = wb["对比明细"]
    assert detail["A1"].value == "序号"
    assert detail.max_row >= 2
    wb.close()


def test_identical_export_marks_same(tmp_path: Path):
    a = write_docx(tmp_path / "a.docx", ["完全一致"])
    b = write_docx(tmp_path / "b.docx", ["完全一致"])
    result = CompareService(engine=ENGINE_BUILTIN).compare(a, b)
    html_path = export_html_report(result, tmp_path / "same.html")
    text = html_path.read_text(encoding="utf-8")
    assert "100.0%" in text
    assert "完全一致" in text
