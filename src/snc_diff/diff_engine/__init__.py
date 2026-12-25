"""对比引擎入口。"""

from __future__ import annotations

from snc_diff.diff_engine.excel_diff import diff_excel
from snc_diff.diff_engine.ppt_diff import diff_ppt
from snc_diff.diff_engine.text_diff import diff_blocks, inline_diff
from snc_diff.formats import comparison_kind
from snc_diff.models import KIND_EXCEL, KIND_PPT, DiffResult, ParsedDocument

__all__ = ["compare_documents", "diff_blocks", "diff_excel", "diff_ppt", "inline_diff"]


def compare_documents(doc_a: ParsedDocument, doc_b: ParsedDocument) -> DiffResult:
    kind = comparison_kind(doc_a.kind, doc_b.kind)
    if kind == KIND_EXCEL:
        return diff_excel(doc_a, doc_b)
    if kind == KIND_PPT:
        return diff_ppt(doc_a, doc_b)
    return diff_blocks(doc_a, doc_b)
