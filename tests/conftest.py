"""测试夹具：动态生成样例文档。"""

from __future__ import annotations

import zipfile
from pathlib import Path

import pytest
from docx import Document
from openpyxl import Workbook
from pptx import Presentation
from pptx.util import Inches, Pt


def write_docx(path: Path, paragraphs: list[str], table: list[list[str]] | None = None) -> Path:
    doc = Document()
    for text in paragraphs:
        doc.add_paragraph(text)
    if table:
        tbl = doc.add_table(rows=len(table), cols=len(table[0]))
        for r, row in enumerate(table):
            for c, value in enumerate(row):
                tbl.cell(r, c).text = value
    doc.save(path)
    return path


def write_xlsx(path: Path, sheets: dict[str, dict[str, object]]) -> Path:
    wb = Workbook()
    first = True
    for name, cells in sheets.items():
        ws = wb.active if first else wb.create_sheet(name)
        if first:
            ws.title = name
            first = False
        for addr, value in cells.items():
            ws[addr] = value
    wb.save(path)
    return path


def write_pptx(path: Path, slides: list[dict[str, str]]) -> Path:
    pres = Presentation()
    blank = pres.slide_layouts[6]
    title_layout = pres.slide_layouts[5]
    for spec in slides:
        layout = title_layout if spec.get("title") else blank
        slide = pres.slides.add_slide(layout)
        if spec.get("title") and slide.shapes.title is not None:
            slide.shapes.title.text = spec["title"]
        if spec.get("body"):
            box = slide.shapes.add_textbox(Inches(0.8), Inches(2.0), Inches(8), Inches(2))
            tf = box.text_frame
            tf.text = spec["body"]
            for p in tf.paragraphs:
                for run in p.runs:
                    run.font.size = Pt(18)
        if spec.get("notes"):
            notes = slide.notes_slide.notes_text_frame
            notes.text = spec["notes"]
    pres.save(path)
    return path


def write_csv(path: Path, rows: list[list[str]]) -> Path:
    import csv

    with path.open("w", encoding="utf-8-sig", newline="") as fh:
        csv.writer(fh).writerows(rows)
    return path


def _find_cjk_font() -> Path | None:
    candidates = [
        Path("/usr/share/fonts/truetype/wqy/wqy-microhei.ttc"),
        Path("/usr/share/fonts/truetype/droid/DroidSansFallbackFull.ttf"),
        Path("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc"),
        Path("/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc"),
        Path("C:/Windows/Fonts/msyh.ttc"),
        Path("C:/Windows/Fonts/msyh.ttf"),
        Path("C:/Windows/Fonts/simhei.ttf"),
        Path("C:/Windows/Fonts/simsun.ttc"),
    ]
    for font in candidates:
        if font.exists():
            return font
    try:
        import subprocess

        output = subprocess.check_output(["fc-list", ":lang=zh", "file"], text=True, stderr=subprocess.DEVNULL)
        for line in output.splitlines():
            file_part = line.split(":", 1)[0].strip()
            if file_part and Path(file_part).exists():
                return Path(file_part)
    except Exception:
        pass
    return None


def write_pdf(path: Path, pages: list[str]) -> Path:
    from fpdf import FPDF

    pdf = FPDF()
    font_path = _find_cjk_font()
    use_cjk = font_path is not None
    if use_cjk:
        pdf.add_font("CJK", fname=str(font_path))
    for text in pages:
        pdf.add_page()
        if use_cjk:
            pdf.set_font("CJK", size=14)
        else:
            pdf.set_font("Helvetica", size=14)
        pdf.multi_cell(0, 10, text)
    pdf.output(str(path))
    return path


def write_rtf(path: Path, text: str) -> Path:
    # 简单 RTF，中文用 Unicode 转义
    body = []
    for ch in text:
        code = ord(ch)
        if ch == "\n":
            body.append(r"\par ")
        elif code < 128:
            body.append(ch if ch not in "\\{}" else "\\" + ch)
        else:
            body.append(rf"\u{code}?")
    content = r"{\rtf1\ansi\deff0 " + "".join(body) + "}"
    path.write_text(content, encoding="ascii")
    return path


def write_odt(path: Path, paragraphs: list[str]) -> Path:
    content = """<?xml version="1.0" encoding="UTF-8"?>
<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
 xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0">
 <office:body><office:text>
  {paras}
 </office:text></office:body>
</office:document-content>
""".format(
        paras="\n".join(f"<text:p>{_xml_escape(p)}</text:p>" for p in paragraphs)
    )
    with zipfile.ZipFile(path, "w") as zf:
        zf.writestr("mimetype", "application/vnd.oasis.opendocument.text")
        zf.writestr("content.xml", content)
        zf.writestr(
            "META-INF/manifest.xml",
            """<?xml version="1.0" encoding="UTF-8"?>
<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0">
 <manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.text"/>
 <manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>
</manifest:manifest>
""",
        )
    return path


def write_ods(path: Path, sheets: dict[str, list[list[str]]]) -> Path:
    tables = []
    for name, rows in sheets.items():
        row_xml = []
        for row in rows:
            cells = "".join(
                f'<table:table-cell office:value-type="string"><text:p>{_xml_escape(v)}</text:p></table:table-cell>'
                for v in row
            )
            row_xml.append(f"<table:table-row>{cells}</table:table-row>")
        tables.append(
            f'<table:table table:name="{_xml_escape(name)}">{"".join(row_xml)}</table:table>'
        )
    content = f"""<?xml version="1.0" encoding="UTF-8"?>
<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
 xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"
 xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0">
 <office:body><office:spreadsheet>
  {''.join(tables)}
 </office:spreadsheet></office:body>
</office:document-content>
"""
    with zipfile.ZipFile(path, "w") as zf:
        zf.writestr("mimetype", "application/vnd.oasis.opendocument.spreadsheet")
        zf.writestr("content.xml", content)
    return path


def write_odp(path: Path, slides: list[tuple[str, str]]) -> Path:
    pages = []
    for title, body in slides:
        pages.append(
            "<draw:page>"
            f"<draw:frame><draw:text-box><text:p>{_xml_escape(title)}</text:p>"
            f"<text:p>{_xml_escape(body)}</text:p></draw:text-box></draw:frame>"
            "</draw:page>"
        )
    content = f"""<?xml version="1.0" encoding="UTF-8"?>
<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
 xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"
 xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0">
 <office:body><office:presentation>
  {''.join(pages)}
 </office:presentation></office:body>
</office:document-content>
"""
    with zipfile.ZipFile(path, "w") as zf:
        zf.writestr("mimetype", "application/vnd.oasis.opendocument.presentation")
        zf.writestr("content.xml", content)
    return path


def write_xls(path: Path, sheets: dict[str, dict[tuple[int, int], object]]) -> Path:
    import xlwt

    book = xlwt.Workbook()
    for name, cells in sheets.items():
        sheet = book.add_sheet(name)
        for (r, c), value in cells.items():
            sheet.write(r, c, value)
    book.save(str(path))
    return path


def _xml_escape(text: str) -> str:
    return (
        text.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )


@pytest.fixture
def fixtures_dir(tmp_path: Path) -> Path:
    return tmp_path
