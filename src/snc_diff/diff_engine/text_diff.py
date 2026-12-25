"""段落 / 页面级文本对比，含行内高亮。"""

from __future__ import annotations

import re
from difflib import SequenceMatcher

from snc_diff.models import (
    STATUS_ADDED,
    STATUS_DELETED,
    STATUS_IDENTICAL,
    STATUS_MODIFIED,
    ContentBlock,
    DiffItem,
    DiffResult,
    DiffSummary,
    InlineSpan,
    ParsedDocument,
)

TOKEN_RE = re.compile(r"[\u4e00-\u9fff]|[A-Za-z0-9_]+|\s+|.", re.UNICODE)


def tokenize(text: str) -> list[str]:
    return TOKEN_RE.findall(text or "")


def normalize_text(text: str) -> str:
    return re.sub(r"\s+", " ", (text or "").strip())


def inline_diff(left: str, right: str) -> tuple[list[InlineSpan], list[InlineSpan]]:
    left_tokens = tokenize(left)
    right_tokens = tokenize(right)
    matcher = SequenceMatcher(a=left_tokens, b=right_tokens, autojunk=False)
    left_spans: list[InlineSpan] = []
    right_spans: list[InlineSpan] = []
    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag == "equal":
            chunk_l = "".join(left_tokens[i1:i2])
            chunk_r = "".join(right_tokens[j1:j2])
            if chunk_l:
                left_spans.append(InlineSpan(chunk_l, STATUS_IDENTICAL))
            if chunk_r:
                right_spans.append(InlineSpan(chunk_r, STATUS_IDENTICAL))
        elif tag == "delete":
            chunk = "".join(left_tokens[i1:i2])
            if chunk:
                left_spans.append(InlineSpan(chunk, STATUS_DELETED))
        elif tag == "insert":
            chunk = "".join(right_tokens[j1:j2])
            if chunk:
                right_spans.append(InlineSpan(chunk, STATUS_ADDED))
        else:
            chunk_l = "".join(left_tokens[i1:i2])
            chunk_r = "".join(right_tokens[j1:j2])
            if chunk_l:
                left_spans.append(InlineSpan(chunk_l, STATUS_DELETED))
            if chunk_r:
                right_spans.append(InlineSpan(chunk_r, STATUS_ADDED))
    return left_spans, right_spans


def diff_blocks(doc_a: ParsedDocument, doc_b: ParsedDocument) -> DiffResult:
    blocks_a = doc_a.blocks
    blocks_b = doc_b.blocks
    seq_a = [normalize_text(b.text) for b in blocks_a]
    seq_b = [normalize_text(b.text) for b in blocks_b]
    matcher = SequenceMatcher(a=seq_a, b=seq_b, autojunk=False)

    items: list[DiffItem] = []
    next_id = 1

    def add_item(status: str, location: str, left: str, right: str, extra: dict | None = None) -> None:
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
                extra=extra or {},
            )
        )
        next_id += 1

    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag == "equal":
            for offset in range(i2 - i1):
                left_block = blocks_a[i1 + offset]
                right_block = blocks_b[j1 + offset]
                location = _pair_location(left_block, right_block)
                add_item(STATUS_IDENTICAL, location, left_block.text, right_block.text)
        elif tag == "delete":
            for block in blocks_a[i1:i2]:
                add_item(STATUS_DELETED, f"原文件 · {block.location}", block.text, "")
        elif tag == "insert":
            for block in blocks_b[j1:j2]:
                add_item(STATUS_ADDED, f"对比文件 · {block.location}", "", block.text)
        else:
            left_slice = blocks_a[i1:i2]
            right_slice = blocks_b[j1:j2]
            paired = min(len(left_slice), len(right_slice))
            for offset in range(paired):
                left_block = left_slice[offset]
                right_block = right_slice[offset]
                location = _pair_location(left_block, right_block)
                if normalize_text(left_block.text) == normalize_text(right_block.text):
                    add_item(STATUS_IDENTICAL, location, left_block.text, right_block.text)
                else:
                    add_item(STATUS_MODIFIED, location, left_block.text, right_block.text)
            for block in left_slice[paired:]:
                add_item(STATUS_DELETED, f"原文件 · {block.location}", block.text, "")
            for block in right_slice[paired:]:
                add_item(STATUS_ADDED, f"对比文件 · {block.location}", "", block.text)

    summary = summarize_items(items, doc_a.full_text, doc_b.full_text)
    kind = doc_a.kind if doc_a.kind == doc_b.kind else "word"
    return DiffResult(
        kind=kind,
        summary=summary,
        items=items,
        file_a=doc_a.path,
        file_b=doc_b.path,
        warnings=list(doc_a.warnings) + list(doc_b.warnings),
        meta={
            "blocks_a": len(blocks_a),
            "blocks_b": len(blocks_b),
            "pages_a": doc_a.metadata.get("pages"),
            "pages_b": doc_b.metadata.get("pages"),
        },
        doc_a=doc_a,
        doc_b=doc_b,
    )


def summarize_items(items: list[DiffItem], text_a: str, text_b: str) -> DiffSummary:
    identical = sum(1 for i in items if i.status == STATUS_IDENTICAL)
    modified = sum(1 for i in items if i.status == STATUS_MODIFIED)
    added = sum(1 for i in items if i.status == STATUS_ADDED)
    deleted = sum(1 for i in items if i.status == STATUS_DELETED)
    total = identical + modified + added + deleted
    if not text_a and not text_b:
        similarity = 100.0
    else:
        similarity = round(
            SequenceMatcher(a=normalize_text(text_a), b=normalize_text(text_b), autojunk=False).ratio()
            * 100,
            1,
        )
    return DiffSummary(
        similarity=similarity,
        identical=identical,
        modified=modified,
        added=added,
        deleted=deleted,
        total=total,
    )


def _pair_location(left: ContentBlock, right: ContentBlock) -> str:
    if left.location == right.location:
        return left.location
    return f"{left.location}  ↔  {right.location}"
