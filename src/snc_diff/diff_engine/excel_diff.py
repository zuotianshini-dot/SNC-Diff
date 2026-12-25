"""Excel 按工作表、单元格对比。"""

from __future__ import annotations

from snc_diff.diff_engine.text_diff import summarize_items
from snc_diff.models import (
    STATUS_ADDED,
    STATUS_DELETED,
    STATUS_IDENTICAL,
    STATUS_MODIFIED,
    DiffItem,
    DiffResult,
    InlineSpan,
    ParsedDocument,
    SheetContent,
    _cell_sort_key,
)


def diff_excel(doc_a: ParsedDocument, doc_b: ParsedDocument) -> DiffResult:
    sheets_a = {s.name: s for s in doc_a.sheets}
    sheets_b = {s.name: s for s in doc_b.sheets}
    names_a = [s.name for s in doc_a.sheets]
    names_b = [s.name for s in doc_b.sheets]
    all_names: list[str] = []
    for name in names_a + names_b:
        if name not in all_names:
            all_names.append(name)

    items: list[DiffItem] = []
    next_id = 1
    sheet_summaries: list[dict] = []

    def push(status: str, location: str, left: str, right: str, extra: dict) -> None:
        nonlocal next_id
        left_spans = [InlineSpan(left, status if status != STATUS_MODIFIED else STATUS_DELETED)] if left else []
        right_spans = [InlineSpan(right, status if status != STATUS_MODIFIED else STATUS_ADDED)] if right else []
        if status == STATUS_IDENTICAL:
            left_spans = [InlineSpan(left, STATUS_IDENTICAL)] if left else []
            right_spans = [InlineSpan(right, STATUS_IDENTICAL)] if right else []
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

    for name in all_names:
        in_a = name in sheets_a
        in_b = name in sheets_b
        if in_a and not in_b:
            sheet = sheets_a[name]
            sheet_summaries.append({"name": name, "status": STATUS_DELETED})
            if not sheet.cells:
                push(STATUS_DELETED, f"工作表「{name}」", "（空工作表）", "", {"sheet": name, "cell": ""})
            for addr in sorted(sheet.cells, key=_cell_sort_key):
                push(
                    STATUS_DELETED,
                    f"{name}!{addr}",
                    sheet.cells[addr],
                    "",
                    {"sheet": name, "cell": addr},
                )
            continue
        if in_b and not in_a:
            sheet = sheets_b[name]
            sheet_summaries.append({"name": name, "status": STATUS_ADDED})
            if not sheet.cells:
                push(STATUS_ADDED, f"工作表「{name}」", "", "（空工作表）", {"sheet": name, "cell": ""})
            for addr in sorted(sheet.cells, key=_cell_sort_key):
                push(
                    STATUS_ADDED,
                    f"{name}!{addr}",
                    "",
                    sheet.cells[addr],
                    {"sheet": name, "cell": addr},
                )
            continue

        sheet_a = sheets_a[name]
        sheet_b = sheets_b[name]
        addresses = set(sheet_a.cells) | set(sheet_b.cells)
        sheet_status = STATUS_IDENTICAL
        for addr in sorted(addresses, key=_cell_sort_key):
            left = sheet_a.cells.get(addr, "")
            right = sheet_b.cells.get(addr, "")
            if left == right:
                status = STATUS_IDENTICAL
            elif left and not right:
                status = STATUS_DELETED
            elif right and not left:
                status = STATUS_ADDED
            else:
                status = STATUS_MODIFIED
            if status != STATUS_IDENTICAL:
                sheet_status = STATUS_MODIFIED
            push(
                status,
                f"{name}!{addr}",
                left,
                right,
                {"sheet": name, "cell": addr},
            )
        if not addresses:
            push(
                STATUS_IDENTICAL,
                f"工作表「{name}」",
                "（空工作表）",
                "（空工作表）",
                {"sheet": name, "cell": ""},
            )
        sheet_summaries.append({"name": name, "status": sheet_status})

    summary = summarize_items(items, doc_a.full_text, doc_b.full_text)
    return DiffResult(
        kind="excel",
        summary=summary,
        items=items,
        file_a=doc_a.path,
        file_b=doc_b.path,
        warnings=list(doc_a.warnings) + list(doc_b.warnings),
        meta={
            "sheets": sheet_summaries,
            "sheets_a": names_a,
            "sheets_b": names_b,
        },
        doc_a=doc_a,
        doc_b=doc_b,
    )


def sheet_map(sheets: list[SheetContent]) -> dict[str, SheetContent]:
    return {s.name: s for s in sheets}
