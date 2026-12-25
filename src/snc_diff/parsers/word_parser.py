"""Word / OOXML 文档解析。"""

from __future__ import annotations

from pathlib import Path

from snc_diff.models import KIND_WORD, ContentBlock, ParsedDocument
from snc_diff.parsers.text_parsers import ParseError


def parse_word(path: Path) -> ParsedDocument:
    try:
        from docx import Document
        from docx.oxml.ns import qn
        from docx.table import Table
        from docx.text.paragraph import Paragraph
    except ImportError as exc:
        raise ParseError("缺少 python-docx，无法解析 Word 文档。") from exc

    try:
        document = Document(str(path))
    except Exception as exc:  # noqa: BLE001
        raise ParseError(f"无法打开 Word 文档 {path.name}：{exc}") from exc

    blocks: list[ContentBlock] = []
    para_no = 0
    table_no = 0

    body = document.element.body
    for child in body.iterchildren():
        if child.tag == qn("w:p"):
            para = Paragraph(child, document)
            text = para.text.strip()
            if not text:
                continue
            para_no += 1
            style = ""
            try:
                style = para.style.name if para.style is not None else ""
            except Exception:  # noqa: BLE001
                style = ""
            block_type = "heading" if style.lower().startswith("heading") or "标题" in style else "paragraph"
            blocks.append(
                ContentBlock(
                    index=len(blocks) + 1,
                    location=f"段落 {para_no}",
                    text=text,
                    block_type=block_type,
                )
            )
        elif child.tag == qn("w:tbl"):
            table_no += 1
            table = Table(child, document)
            for r_idx, row in enumerate(table.rows, start=1):
                cells = [cell.text.strip().replace("\n", " ") for cell in row.cells]
                line = " | ".join(cells).strip(" |")
                if not line:
                    continue
                blocks.append(
                    ContentBlock(
                        index=len(blocks) + 1,
                        location=f"表格 {table_no} 第 {r_idx} 行",
                        text=line,
                        block_type="table",
                    )
                )

    # 页眉页脚
    for s_idx, section in enumerate(document.sections, start=1):
        header_text = " ".join(p.text.strip() for p in section.header.paragraphs if p.text.strip())
        footer_text = " ".join(p.text.strip() for p in section.footer.paragraphs if p.text.strip())
        if header_text:
            blocks.append(
                ContentBlock(
                    index=len(blocks) + 1,
                    location=f"第 {s_idx} 节页眉",
                    text=header_text,
                    block_type="header",
                )
            )
        if footer_text:
            blocks.append(
                ContentBlock(
                    index=len(blocks) + 1,
                    location=f"第 {s_idx} 节页脚",
                    text=footer_text,
                    block_type="footer",
                )
            )

    return ParsedDocument(
        path=str(path),
        kind=KIND_WORD,
        extension=path.suffix.lower(),
        blocks=blocks,
        parser_name="python-docx",
        metadata={"paragraphs": para_no, "tables": table_no},
    )
