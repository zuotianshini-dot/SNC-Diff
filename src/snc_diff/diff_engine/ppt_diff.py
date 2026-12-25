"""PowerPoint 按幻灯片对比标题、正文、表格与备注。"""

from __future__ import annotations

from snc_diff.diff_engine.text_diff import inline_diff, normalize_text, summarize_items
from snc_diff.models import (
    STATUS_ADDED,
    STATUS_DELETED,
    STATUS_IDENTICAL,
    STATUS_MODIFIED,
    DiffItem,
    DiffResult,
    InlineSpan,
    ParsedDocument,
    SlideContent,
)

FIELDS = (
    ("title", "标题"),
    ("body", "正文"),
    ("tables", "表格"),
    ("notes", "备注"),
)


def diff_ppt(doc_a: ParsedDocument, doc_b: ParsedDocument) -> DiffResult:
    slides_a = {s.index: s for s in doc_a.slides}
    slides_b = {s.index: s for s in doc_b.slides}
    max_index = max([0, *slides_a.keys(), *slides_b.keys()])
    items: list[DiffItem] = []
    next_id = 1
    slide_summaries: list[dict] = []

    def push(status: str, location: str, left: str, right: str, extra: dict) -> None:
        nonlocal next_id
        left_spans: list[InlineSpan] = []
        right_spans: list[InlineSpan] = []
        if status == STATUS_MODIFIED:
            left_spans, right_spans = inline_diff(left, right)
        elif status == STATUS_IDENTICAL:
            left_spans = [InlineSpan(left, STATUS_IDENTICAL)] if left else []
            right_spans = [InlineSpan(right, STATUS_IDENTICAL)] if right else []
        elif status == STATUS_DELETED:
            left_spans = [InlineSpan(left, STATUS_DELETED)] if left else []
        elif status == STATUS_ADDED:
            right_spans = [InlineSpan(right, STATUS_ADDED)] if right else []
        items.append(
            DiffItem(
                item_id=next_id,
                status=status,
                location=location,
                left_text=left,
                right_text=right,
                left_spans=left_spans,
                right_spans=right_spans,
                extra=extra,
            )
        )
        next_id += 1

    for index in range(1, max_index + 1):
        slide_a = slides_a.get(index)
        slide_b = slides_b.get(index)
        if slide_a and not slide_b:
            slide_summaries.append({"index": index, "status": STATUS_DELETED})
            push(
                STATUS_DELETED,
                f"幻灯片 {index}",
                slide_a.combined_text() or "（空白幻灯片）",
                "",
                {"slide": index, "field": "slide"},
            )
            continue
        if slide_b and not slide_a:
            slide_summaries.append({"index": index, "status": STATUS_ADDED})
            push(
                STATUS_ADDED,
                f"幻灯片 {index}",
                "",
                slide_b.combined_text() or "（空白幻灯片）",
                {"slide": index, "field": "slide"},
            )
            continue
        assert slide_a is not None and slide_b is not None
        slide_status = STATUS_IDENTICAL
        any_content = False
        for field, label in FIELDS:
            left = getattr(slide_a, field) or ""
            right = getattr(slide_b, field) or ""
            if not left and not right:
                continue
            any_content = True
            if normalize_text(left) == normalize_text(right):
                status = STATUS_IDENTICAL
            else:
                status = STATUS_MODIFIED
                slide_status = STATUS_MODIFIED
            push(
                status,
                f"幻灯片 {index} · {label}",
                left,
                right,
                {"slide": index, "field": field},
            )
        if not any_content:
            push(
                STATUS_IDENTICAL,
                f"幻灯片 {index}",
                "（空白幻灯片）",
                "（空白幻灯片）",
                {"slide": index, "field": "slide"},
            )
        slide_summaries.append({"index": index, "status": slide_status})

    summary = summarize_items(items, doc_a.full_text, doc_b.full_text)
    return DiffResult(
        kind="ppt",
        summary=summary,
        items=items,
        file_a=doc_a.path,
        file_b=doc_b.path,
        warnings=list(doc_a.warnings) + list(doc_b.warnings),
        meta={"slides": slide_summaries, "count_a": len(doc_a.slides), "count_b": len(doc_b.slides)},
        doc_a=doc_a,
        doc_b=doc_b,
    )


def slide_text(slide: SlideContent) -> str:
    return slide.combined_text()
