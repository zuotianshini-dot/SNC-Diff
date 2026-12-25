"""核心数据模型。"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any


STATUS_IDENTICAL = "identical"
STATUS_MODIFIED = "modified"
STATUS_ADDED = "added"
STATUS_DELETED = "deleted"

STATUS_LABELS_ZH = {
    STATUS_IDENTICAL: "相同",
    STATUS_MODIFIED: "修改",
    STATUS_ADDED: "新增",
    STATUS_DELETED: "删除",
}

KIND_WORD = "word"
KIND_EXCEL = "excel"
KIND_PPT = "ppt"
KIND_PDF = "pdf"

KIND_LABELS_ZH = {
    KIND_WORD: "Word 文档",
    KIND_EXCEL: "Excel 表格",
    KIND_PPT: "PowerPoint 演示文稿",
    KIND_PDF: "PDF 文档",
}


@dataclass
class ContentBlock:
    index: int
    location: str
    text: str
    block_type: str = "paragraph"


@dataclass
class SheetContent:
    name: str
    cells: dict[str, str] = field(default_factory=dict)
    max_row: int = 0
    max_col: int = 0


@dataclass
class SlideContent:
    index: int
    title: str = ""
    body: str = ""
    tables: str = ""
    notes: str = ""

    def combined_text(self) -> str:
        parts = [
            f"标题：{self.title}".strip(),
            f"正文：{self.body}".strip(),
            f"表格：{self.tables}".strip(),
            f"备注：{self.notes}".strip(),
        ]
        return "\n".join(p for p in parts if p.split("：", 1)[-1])


@dataclass
class ParsedDocument:
    path: str
    kind: str
    extension: str
    blocks: list[ContentBlock] = field(default_factory=list)
    sheets: list[SheetContent] = field(default_factory=list)
    slides: list[SlideContent] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    parser_name: str = ""
    used_com: bool = False
    metadata: dict[str, Any] = field(default_factory=dict)

    @property
    def full_text(self) -> str:
        if self.kind == KIND_EXCEL:
            lines: list[str] = []
            for sheet in self.sheets:
                lines.append(f"[{sheet.name}]")
                for addr in sorted(sheet.cells, key=_cell_sort_key):
                    lines.append(f"{addr}={sheet.cells[addr]}")
            return "\n".join(lines)
        if self.kind == KIND_PPT:
            return "\n\n".join(
                f"幻灯片 {slide.index}\n{slide.combined_text()}" for slide in self.slides
            )
        return "\n".join(block.text for block in self.blocks)


@dataclass
class InlineSpan:
    text: str
    status: str


@dataclass
class DiffItem:
    item_id: int
    status: str
    location: str
    left_text: str
    right_text: str
    left_spans: list[InlineSpan] = field(default_factory=list)
    right_spans: list[InlineSpan] = field(default_factory=list)
    extra: dict[str, Any] = field(default_factory=dict)

    @property
    def status_zh(self) -> str:
        return STATUS_LABELS_ZH.get(self.status, self.status)


@dataclass
class DiffSummary:
    similarity: float
    identical: int
    modified: int
    added: int
    deleted: int
    total: int

    @property
    def difference_count(self) -> int:
        return self.modified + self.added + self.deleted


@dataclass
class DiffResult:
    kind: str
    summary: DiffSummary
    items: list[DiffItem]
    file_a: str
    file_b: str
    warnings: list[str] = field(default_factory=list)
    meta: dict[str, Any] = field(default_factory=dict)
    doc_a: ParsedDocument | None = None
    doc_b: ParsedDocument | None = None


def _cell_sort_key(address: str) -> tuple[int, int]:
    col = 0
    row_digits = ""
    for ch in address:
        if ch.isalpha():
            col = col * 26 + (ord(ch.upper()) - 64)
        elif ch.isdigit():
            row_digits += ch
    row = int(row_digits) if row_digits else 0
    return (row, col)
