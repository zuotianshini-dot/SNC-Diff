"""PowerPoint OOXML 解析。"""

from __future__ import annotations

from pathlib import Path

from snc_diff.models import KIND_PPT, ParsedDocument, SlideContent
from snc_diff.parsers.text_parsers import ParseError


def parse_ppt(path: Path) -> ParsedDocument:
    try:
        from pptx import Presentation
        from pptx.enum.shapes import MSO_SHAPE_TYPE
    except ImportError as exc:
        raise ParseError("缺少 python-pptx，无法解析 PowerPoint 文档。") from exc

    try:
        presentation = Presentation(str(path))
    except Exception as exc:  # noqa: BLE001
        raise ParseError(f"无法打开 PowerPoint 文档 {path.name}：{exc}") from exc

    slides: list[SlideContent] = []
    for idx, slide in enumerate(presentation.slides, start=1):
        title = ""
        body_parts: list[str] = []
        table_parts: list[str] = []
        try:
            if slide.shapes.title is not None and slide.shapes.title.text:
                title = slide.shapes.title.text.strip()
        except Exception:  # noqa: BLE001
            title = ""

        for shape in slide.shapes:
            try:
                if shape.has_table:
                    table_parts.append(_table_text(shape.table))
                    continue
            except Exception:  # noqa: BLE001
                pass
            if getattr(shape, "has_text_frame", False):
                text = (shape.text or "").strip()
                if not text:
                    continue
                if title and text == title:
                    continue
                body_parts.append(text)
            elif getattr(shape, "shape_type", None) == MSO_SHAPE_TYPE.GROUP:
                body_parts.extend(_group_texts(shape))

        notes = ""
        try:
            if slide.has_notes_slide and slide.notes_slide.notes_text_frame is not None:
                notes = (slide.notes_slide.notes_text_frame.text or "").strip()
        except Exception:  # noqa: BLE001
            notes = ""

        slides.append(
            SlideContent(
                index=idx,
                title=title,
                body="\n".join(body_parts).strip(),
                tables="\n".join(t for t in table_parts if t).strip(),
                notes=notes,
            )
        )

    return ParsedDocument(
        path=str(path),
        kind=KIND_PPT,
        extension=path.suffix.lower(),
        slides=slides,
        parser_name="python-pptx",
        metadata={"slides": len(slides)},
    )


def _table_text(table) -> str:
    rows = []
    for row in table.rows:
        cells = [cell.text.strip().replace("\n", " ") for cell in row.cells]
        rows.append(" | ".join(cells))
    return "\n".join(rows)


def _group_texts(shape) -> list[str]:
    texts: list[str] = []
    try:
        for child in shape.shapes:
            if getattr(child, "has_text_frame", False):
                text = (child.text or "").strip()
                if text:
                    texts.append(text)
    except Exception:  # noqa: BLE001
        pass
    return texts
