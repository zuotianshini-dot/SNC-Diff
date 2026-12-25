"""PDF 文本与表格提取。"""

from __future__ import annotations

import re
from pathlib import Path

from snc_diff.models import KIND_PDF, ContentBlock, ParsedDocument
from snc_diff.parsers.text_parsers import ParseError


def parse_pdf(path: Path) -> ParsedDocument:
    blocks: list[ContentBlock] = []
    warnings: list[str] = []
    page_count = 0

    tables_by_page = _extract_tables(path, warnings)

    try:
        from pypdf import PdfReader

        reader = PdfReader(str(path))
        page_count = len(reader.pages)
        for page_no, page in enumerate(reader.pages, start=1):
            try:
                text = page.extract_text() or ""
            except Exception as exc:  # noqa: BLE001
                warnings.append(f"第 {page_no} 页文本提取失败：{exc}")
                text = ""
            paragraphs = _split_paragraphs(text)
            if not paragraphs and page_no in tables_by_page:
                paragraphs = []
            for para in paragraphs:
                blocks.append(
                    ContentBlock(
                        index=len(blocks) + 1,
                        location=f"第 {page_no} 页 · 段落",
                        text=para,
                        block_type="paragraph",
                    )
                )
            for t_idx, table in enumerate(tables_by_page.get(page_no, []), start=1):
                for r_idx, row in enumerate(table, start=1):
                    line = " | ".join(row).strip(" |")
                    if not line:
                        continue
                    blocks.append(
                        ContentBlock(
                            index=len(blocks) + 1,
                            location=f"第 {page_no} 页 · 表格 {t_idx} 第 {r_idx} 行",
                            text=line,
                            block_type="table",
                        )
                    )
    except Exception as exc:  # noqa: BLE001
        # 回退 pdfminer
        try:
            blocks = _pdfminer_blocks(path)
            page_count = max(( _page_from_location(b.location) for b in blocks), default=0)
        except Exception as fallback_exc:  # noqa: BLE001
            raise ParseError(f"无法解析 PDF {path.name}：{exc}") from fallback_exc

    if not blocks:
        warnings.append("PDF 未提取到文本，可能是扫描件或图片型 PDF。")

    # 重新编号 location 中的段落序号
    page_para: dict[int, int] = {}
    for block in blocks:
        if block.block_type != "paragraph":
            continue
        page = _page_from_location(block.location)
        page_para[page] = page_para.get(page, 0) + 1
        block.location = f"第 {page} 页 · 段落 {page_para[page]}"

    return ParsedDocument(
        path=str(path),
        kind=KIND_PDF,
        extension=".pdf",
        blocks=blocks,
        warnings=warnings,
        parser_name="pypdf",
        metadata={"pages": page_count},
    )


def _extract_tables(path: Path, warnings: list[str]) -> dict[int, list[list[list[str]]]]:
    result: dict[int, list[list[list[str]]]] = {}
    try:
        import pdfplumber
    except ImportError:
        return result
    try:
        with pdfplumber.open(str(path)) as pdf:
            for i, page in enumerate(pdf.pages, start=1):
                try:
                    tables = page.extract_tables() or []
                except Exception:  # noqa: BLE001
                    tables = []
                cleaned: list[list[list[str]]] = []
                for table in tables:
                    rows = []
                    for row in table or []:
                        rows.append([("" if c is None else str(c).strip()) for c in row])
                    if any(any(cell for cell in row) for row in rows):
                        cleaned.append(rows)
                if cleaned:
                    result[i] = cleaned
    except Exception as exc:  # noqa: BLE001
        warnings.append(f"PDF 表格提取失败：{exc}")
    return result


def _pdfminer_blocks(path: Path) -> list[ContentBlock]:
    from pdfminer.high_level import extract_pages
    from pdfminer.layout import LTTextContainer

    blocks: list[ContentBlock] = []
    for page_no, layout in enumerate(extract_pages(str(path)), start=1):
        for element in layout:
            if isinstance(element, LTTextContainer):
                for para in _split_paragraphs(element.get_text()):
                    blocks.append(
                        ContentBlock(
                            index=len(blocks) + 1,
                            location=f"第 {page_no} 页 · 段落",
                            text=para,
                            block_type="paragraph",
                        )
                    )
    return blocks


def _split_paragraphs(text: str) -> list[str]:
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    chunks = re.split(r"\n\s*\n", text)
    paragraphs: list[str] = []
    for chunk in chunks:
        lines = [ln.strip() for ln in chunk.split("\n") if ln.strip()]
        if not lines:
            continue
        # 合并被 PDF 折行拆开的短行
        merged = lines[0]
        for line in lines[1:]:
            if _should_join(merged, line):
                merged += line if _is_cjk_tail(merged) else " " + line
            else:
                paragraphs.append(merged)
                merged = line
        paragraphs.append(merged)
    return paragraphs


def _should_join(prev: str, nxt: str) -> bool:
    if not prev or not nxt:
        return False
    if prev.endswith(("。", "！", "？", ".", "!", "?", "；", ";")):
        return False
    return True


def _is_cjk_tail(text: str) -> bool:
    return bool(text) and "\u4e00" <= text[-1] <= "\u9fff"


def _page_from_location(location: str) -> int:
    match = re.search(r"第\s*(\d+)\s*页", location)
    return int(match.group(1)) if match else 1
