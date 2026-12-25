from pathlib import Path

from snc_diff.parsers import parse_document
from snc_diff.parsers.excel_parser import parse_excel
from tests.conftest import (
    write_csv,
    write_docx,
    write_odp,
    write_ods,
    write_odt,
    write_pdf,
    write_pptx,
    write_rtf,
    write_xls,
    write_xlsx,
)


def test_parse_docx_paragraphs_and_table(tmp_path: Path):
    path = write_docx(
        tmp_path / "sample.docx",
        ["第一段：合同标题", "第二段：甲方信息"],
        table=[["项目", "金额"], ["服务费", "1000"]],
    )
    doc = parse_document(path)
    texts = [b.text for b in doc.blocks]
    assert "第一段：合同标题" in texts
    assert "第二段：甲方信息" in texts
    assert any("服务费" in t and "1000" in t for t in texts)
    assert doc.kind == "word"
    assert doc.parser_name == "python-docx"


def test_parse_xlsx_sheets_and_cells(tmp_path: Path):
    path = write_xlsx(
        tmp_path / "sample.xlsx",
        {
            "销售": {"A1": "产品", "B1": "数量", "A2": "苹果", "B2": 12},
            "库存": {"A1": "仓库", "B1": "余量"},
        },
    )
    doc = parse_document(path)
    assert [s.name for s in doc.sheets] == ["销售", "库存"]
    sales = doc.sheets[0]
    assert sales.cells["A1"] == "产品"
    assert sales.cells["B2"] == "12"


def test_parse_pptx_title_body_notes(tmp_path: Path):
    path = write_pptx(
        tmp_path / "sample.pptx",
        [
            {"title": "封面标题", "body": "副标题说明", "notes": "演讲备注一"},
            {"title": "第二页", "body": "要点内容", "notes": ""},
        ],
    )
    doc = parse_document(path)
    assert len(doc.slides) == 2
    assert doc.slides[0].title == "封面标题"
    assert "副标题说明" in doc.slides[0].body
    assert "演讲备注一" in doc.slides[0].notes
    assert doc.slides[1].title == "第二页"


def test_parse_csv(tmp_path: Path):
    path = write_csv(tmp_path / "data.csv", [["姓名", "部门"], ["张三", "研发"], ["李四", "市场"]])
    doc = parse_document(path)
    sheet = doc.sheets[0]
    assert sheet.cells["A1"] == "姓名"
    assert sheet.cells["B2"] == "研发"
    assert sheet.cells["A3"] == "李四"


def test_parse_pdf_pages_and_paragraphs(tmp_path: Path):
    path = write_pdf(tmp_path / "sample.pdf", ["第一页内容 Alpha", "第二页内容 Beta"])
    doc = parse_document(path)
    full = doc.full_text
    assert "Alpha" in full or "第一页" in full
    assert "Beta" in full or "第二页" in full
    assert doc.metadata.get("pages") == 2
    assert doc.kind == "pdf"


def test_parse_rtf_and_odt(tmp_path: Path):
    rtf = write_rtf(tmp_path / "note.rtf", "RTF段落一\nRTF段落二")
    odt = write_odt(tmp_path / "note.odt", ["ODT标题", "ODT正文"])
    rtf_doc = parse_document(rtf)
    odt_doc = parse_document(odt)
    assert any("RTF" in b.text for b in rtf_doc.blocks)
    assert [b.text for b in odt_doc.blocks] == ["ODT标题", "ODT正文"]


def test_parse_xls_and_ods(tmp_path: Path):
    xls = write_xls(tmp_path / "legacy.xls", {"Sheet1": {(0, 0): "编号", (0, 1): "值", (1, 0): "A01", (1, 1): 9}})
    ods = write_ods(tmp_path / "book.ods", {"数据": [["城市", "人口"], ["上海", "2487"]]})
    xls_doc = parse_excel(xls)
    ods_doc = parse_document(ods)
    assert xls_doc.sheets[0].cells["A1"] == "编号"
    assert xls_doc.sheets[0].cells["B2"] == "9"
    assert ods_doc.sheets[0].name == "数据"
    assert ods_doc.sheets[0].cells["A2"] == "上海"


def test_parse_odp(tmp_path: Path):
    path = write_odp(tmp_path / "deck.odp", [("欢迎", "开场白"), ("总结", "结束语")])
    doc = parse_document(path)
    assert len(doc.slides) == 2
    assert doc.slides[0].title == "欢迎"
    assert "开场白" in doc.slides[0].body


def test_parse_xlsm_and_docm_as_ooxml(tmp_path: Path):
    xlsx = write_xlsx(tmp_path / "base.xlsx", {"S": {"A1": "宏表"}})
    xlsm = tmp_path / "macro.xlsm"
    xlsm.write_bytes(xlsx.read_bytes())
    docx = write_docx(tmp_path / "base.docx", ["启用宏的文档"])
    docm = tmp_path / "macro.docm"
    docm.write_bytes(docx.read_bytes())
    assert parse_document(xlsm).sheets[0].cells["A1"] == "宏表"
    assert parse_document(docm).blocks[0].text == "启用宏的文档"
