"""CSV / RTF / ODF / OLE 回退解析。"""

from __future__ import annotations

import csv
import io
import re
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

from snc_diff.models import (
    KIND_EXCEL,
    KIND_PPT,
    KIND_WORD,
    ContentBlock,
    ParsedDocument,
    SheetContent,
    SlideContent,
)


class ParseError(RuntimeError):
    """文档解析失败。"""


def parse_csv(path: Path) -> ParsedDocument:
    raw = path.read_bytes()
    text = _decode_bytes(raw)
    sample = text[:4096]
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=",\t;|")
    except csv.Error:
        dialect = csv.excel
    reader = csv.reader(io.StringIO(text), dialect)
    cells: dict[str, str] = {}
    max_row = 0
    max_col = 0
    for r_idx, row in enumerate(reader, start=1):
        max_row = max(max_row, r_idx)
        for c_idx, value in enumerate(row, start=1):
            max_col = max(max_col, c_idx)
            text_value = "" if value is None else str(value)
            if text_value != "":
                cells[_addr(r_idx, c_idx)] = text_value
    sheet = SheetContent(name="CSV", cells=cells, max_row=max_row, max_col=max_col)
    return ParsedDocument(
        path=str(path),
        kind=KIND_EXCEL,
        extension=path.suffix.lower(),
        sheets=[sheet],
        parser_name="csv",
    )


def parse_rtf(path: Path) -> ParsedDocument:
    raw = path.read_bytes()
    text = _decode_bytes(raw)
    try:
        from striprtf.striprtf import rtf_to_text

        plain = rtf_to_text(text)
    except Exception:
        plain = _naive_rtf_to_text(text)
    blocks = _paragraph_blocks(plain, prefix="段落")
    return ParsedDocument(
        path=str(path),
        kind=KIND_WORD,
        extension=path.suffix.lower(),
        blocks=blocks,
        parser_name="rtf",
    )


def parse_odt(path: Path) -> ParsedDocument:
    paragraphs = _odf_text_paragraphs(path, content_name="content.xml")
    blocks = [
        ContentBlock(index=i, location=f"段落 {i}", text=p, block_type="paragraph")
        for i, p in enumerate(paragraphs, start=1)
        if p.strip()
    ]
    return ParsedDocument(
        path=str(path),
        kind=KIND_WORD,
        extension=path.suffix.lower(),
        blocks=blocks,
        parser_name="odt",
    )


def parse_ods(path: Path) -> ParsedDocument:
    sheets = _ods_sheets(path)
    return ParsedDocument(
        path=str(path),
        kind=KIND_EXCEL,
        extension=path.suffix.lower(),
        sheets=sheets,
        parser_name="ods",
    )


def parse_odp(path: Path) -> ParsedDocument:
    slides = _odp_slides(path)
    return ParsedDocument(
        path=str(path),
        kind=KIND_PPT,
        extension=path.suffix.lower(),
        slides=slides,
        parser_name="odp",
    )


def parse_ole_fallback(path: Path, kind: str) -> ParsedDocument:
    """在没有 COM 时，尽量从 OLE 复合文档中提取可见文本。"""
    strings = extract_ole_strings(path)
    if not strings:
        raise ParseError(
            f"无法在无 WPS/Office 的情况下解析 {path.suffix} 文件。"
            "请安装 WPS Office 或 Microsoft Office 后重试，或先另存为 .docx/.xlsx/.pptx。"
        )
    warning = (
        f"{path.suffix} 为旧版/专有格式，当前使用文本回退提取，版式与表格可能不完整。"
        "安装 WPS 或 Microsoft Office 后可获得更准确的转换结果。"
    )
    if kind == KIND_EXCEL:
        cells = {f"A{i}": s for i, s in enumerate(strings, start=1)}
        sheet = SheetContent(name="提取内容", cells=cells, max_row=len(strings), max_col=1)
        return ParsedDocument(
            path=str(path),
            kind=KIND_EXCEL,
            extension=path.suffix.lower(),
            sheets=[sheet],
            warnings=[warning],
            parser_name="ole-fallback",
        )
    if kind == KIND_PPT:
        slides = [
            SlideContent(index=i, title=s[:40], body=s)
            for i, s in enumerate(strings, start=1)
        ]
        return ParsedDocument(
            path=str(path),
            kind=KIND_PPT,
            extension=path.suffix.lower(),
            slides=slides,
            warnings=[warning],
            parser_name="ole-fallback",
        )
    blocks = [
        ContentBlock(index=i, location=f"段落 {i}", text=s, block_type="paragraph")
        for i, s in enumerate(strings, start=1)
    ]
    return ParsedDocument(
        path=str(path),
        kind=KIND_WORD,
        extension=path.suffix.lower(),
        blocks=blocks,
        warnings=[warning],
        parser_name="ole-fallback",
    )


def extract_ole_strings(path: Path, min_len: int = 2) -> list[str]:
    data = path.read_bytes()
    found: list[str] = []
    # UTF-16LE 可见字符串
    utf16_chars: list[str] = []
    i = 0
    while i + 1 < len(data):
        code = data[i] | (data[i + 1] << 8)
        if _is_visible_code(code):
            utf16_chars.append(chr(code))
            i += 2
            continue
        if len(utf16_chars) >= min_len:
            text = "".join(utf16_chars).strip()
            if _keep_extracted(text):
                found.append(text)
        utf16_chars = []
        i += 1
    if len(utf16_chars) >= min_len:
        text = "".join(utf16_chars).strip()
        if _keep_extracted(text):
            found.append(text)

    # ANSI / UTF-8 可见串作为补充
    ascii_runs = re.findall(rb"[\x20-\x7e\x80-\xff]{%d,}" % max(min_len, 4), data)
    for run in ascii_runs:
        try:
            text = run.decode("utf-8")
        except UnicodeDecodeError:
            text = run.decode("latin-1", errors="ignore")
        text = text.strip()
        if _keep_extracted(text) and text not in found:
            found.append(text)

    # 去重保序
    unique: list[str] = []
    seen: set[str] = set()
    for item in found:
        key = item.strip()
        if key and key not in seen:
            seen.add(key)
            unique.append(key)
    return unique[:5000]


def is_zip_file(path: Path) -> bool:
    try:
        return zipfile.is_zipfile(path)
    except OSError:
        return False


def zip_looks_like_ooxml(path: Path, kind: str) -> bool:
    if not is_zip_file(path):
        return False
    try:
        with zipfile.ZipFile(path) as zf:
            names = set(zf.namelist())
    except zipfile.BadZipFile:
        return False
    if kind == KIND_WORD:
        return "word/document.xml" in names
    if kind == KIND_EXCEL:
        return "xl/workbook.xml" in names
    if kind == KIND_PPT:
        return "ppt/presentation.xml" in names
    return False


def _odf_text_paragraphs(path: Path, content_name: str) -> list[str]:
    xml_bytes = _read_zip_member(path, content_name)
    root = ET.fromstring(xml_bytes)
    paragraphs: list[str] = []
    for elem in root.iter():
        tag = _local(elem.tag)
        if tag in {"p", "h"}:
            text = "".join(elem.itertext()).strip()
            if text:
                paragraphs.append(text)
    return paragraphs


def _ods_sheets(path: Path) -> list[SheetContent]:
    xml_bytes = _read_zip_member(path, "content.xml")
    root = ET.fromstring(xml_bytes)
    ns_table = "urn:oasis:names:tc:opendocument:xmlns:table:1.0"
    sheets: list[SheetContent] = []
    for table in root.iter(f"{{{ns_table}}}table"):
        name = table.attrib.get(f"{{{ns_table}}}name") or f"Sheet{len(sheets)+1}"
        cells: dict[str, str] = {}
        row_idx = 0
        max_col = 0
        for row in table.findall(f"{{{ns_table}}}table-row"):
            repeat_row = int(row.attrib.get(f"{{{ns_table}}}number-rows-repeated", "1") or 1)
            row_values: list[str] = []
            for cell in list(row):
                if _local(cell.tag) not in {"table-cell", "covered-table-cell"}:
                    continue
                repeat = int(cell.attrib.get(f"{{{ns_table}}}number-columns-repeated", "1") or 1)
                value = _ods_cell_value(cell)
                for _ in range(min(repeat, 256)):
                    row_values.append(value)
            for _ in range(min(repeat_row, 1024)):
                row_idx += 1
                for c_idx, value in enumerate(row_values, start=1):
                    if value:
                        cells[_addr(row_idx, c_idx)] = value
                        max_col = max(max_col, c_idx)
        sheets.append(SheetContent(name=name, cells=cells, max_row=row_idx, max_col=max_col))
    if not sheets:
        sheets.append(SheetContent(name="Sheet1"))
    return sheets


def _ods_cell_value(cell: ET.Element) -> str:
    office = "urn:oasis:names:tc:opendocument:xmlns:office:1.0"
    for attr in ("value", "string-value", "date-value", "boolean-value"):
        key = f"{{{office}}}{attr}"
        if key in cell.attrib:
            text = "".join(cell.itertext()).strip()
            return text or cell.attrib[key]
    return "".join(cell.itertext()).strip()


def _odp_slides(path: Path) -> list[SlideContent]:
    xml_bytes = _read_zip_member(path, "content.xml")
    root = ET.fromstring(xml_bytes)
    draw = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"
    slides: list[SlideContent] = []
    for page in root.iter(f"{{{draw}}}page"):
        texts = [t.strip() for t in page.itertext() if t and t.strip()]
        title = texts[0] if texts else ""
        body = "\n".join(texts[1:]) if len(texts) > 1 else ""
        slides.append(
            SlideContent(index=len(slides) + 1, title=title, body=body, tables="", notes="")
        )
    return slides


def _read_zip_member(path: Path, name: str) -> bytes:
    try:
        with zipfile.ZipFile(path) as zf:
            return zf.read(name)
    except Exception as exc:  # noqa: BLE001
        raise ParseError(f"无法读取 {path.name} 中的 {name}：{exc}") from exc


def _paragraph_blocks(text: str, prefix: str) -> list[ContentBlock]:
    parts = [p.strip() for p in re.split(r"\n\s*\n|\r\n\r\n|\n", text) if p.strip()]
    return [
        ContentBlock(index=i, location=f"{prefix} {i}", text=p, block_type="paragraph")
        for i, p in enumerate(parts, start=1)
    ]


def _naive_rtf_to_text(rtf: str) -> str:
    text = re.sub(r"\\'[0-9a-fA-F]{2}", " ", rtf)
    text = re.sub(r"\\[a-zA-Z]+-?\d* ?", " ", text)
    text = text.replace("{", " ").replace("}", " ")
    return re.sub(r"\s+", " ", text).strip()


def _decode_bytes(raw: bytes) -> str:
    for enc in ("utf-8-sig", "utf-8", "gb18030", "utf-16", "latin-1"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", errors="replace")


def _addr(row: int, col: int) -> str:
    letters = ""
    n = col
    while n:
        n, rem = divmod(n - 1, 26)
        letters = chr(65 + rem) + letters
    return f"{letters}{row}"


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _is_visible_code(code: int) -> bool:
    if code in (9,):
        return True
    if 32 <= code <= 126:
        return True
    if 0x4E00 <= code <= 0x9FFF:
        return True
    if 0x3000 <= code <= 0x303F:
        return True
    if 0xFF00 <= code <= 0xFFEF:
        return True
    return False


def _keep_extracted(text: str) -> bool:
    if len(text) < 2:
        return False
    lowered = text.lower()
    noise = (
        "microsoft",
        "word.document",
        "workbook",
        "powerpoint",
        "normal.dot",
        "times new roman",
        "calibri",
        "root entry",
        "summaryinformation",
    )
    if any(token in lowered for token in noise) and len(text) < 40:
        return False
    if re.fullmatch(r"[\W_]+", text):
        return False
    return True
