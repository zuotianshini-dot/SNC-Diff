"""文件格式识别与兼容性判断。"""

from __future__ import annotations

from pathlib import Path

from snc_diff.models import KIND_EXCEL, KIND_PDF, KIND_PPT, KIND_WORD

WORD_EXTENSIONS = {
    ".docx",
    ".doc",
    ".docm",
    ".dotx",
    ".dot",
    ".rtf",
    ".wps",
    ".odt",
}
EXCEL_EXTENSIONS = {
    ".xlsx",
    ".xls",
    ".xlsm",
    ".xlsb",
    ".csv",
    ".et",
    ".ods",
}
PPT_EXTENSIONS = {
    ".pptx",
    ".ppt",
    ".pptm",
    ".dps",
    ".odp",
}
PDF_EXTENSIONS = {".pdf"}

ALL_EXTENSIONS = WORD_EXTENSIONS | EXCEL_EXTENSIONS | PPT_EXTENSIONS | PDF_EXTENSIONS

OOXML_WORD = {".docx", ".docm", ".dotx"}
OOXML_EXCEL = {".xlsx", ".xlsm"}
OOXML_PPT = {".pptx", ".pptm"}

LEGACY_COM_WORD = {".doc", ".dot", ".wps"}
LEGACY_COM_EXCEL = {".xls", ".et"}
LEGACY_COM_PPT = {".ppt", ".dps"}
LEGACY_COM_EXTENSIONS = LEGACY_COM_WORD | LEGACY_COM_EXCEL | LEGACY_COM_PPT

MODERN_BUILTIN = {
    ".docx",
    ".docm",
    ".dotx",
    ".xlsx",
    ".xlsm",
    ".pptx",
    ".pptm",
    ".csv",
    ".pdf",
}

KIND_BY_EXTENSION: dict[str, str] = {}
for _ext in WORD_EXTENSIONS:
    KIND_BY_EXTENSION[_ext] = KIND_WORD
for _ext in EXCEL_EXTENSIONS:
    KIND_BY_EXTENSION[_ext] = KIND_EXCEL
for _ext in PPT_EXTENSIONS:
    KIND_BY_EXTENSION[_ext] = KIND_PPT
for _ext in PDF_EXTENSIONS:
    KIND_BY_EXTENSION[_ext] = KIND_PDF

FILE_DIALOG_FILTER = (
    "全部支持的文件 (*.docx *.doc *.docm *.dotx *.dot *.rtf *.wps *.odt "
    "*.xlsx *.xls *.xlsm *.xlsb *.csv *.et *.ods "
    "*.pptx *.ppt *.pptm *.dps *.odp *.pdf);;"
    "Word 文档 (*.docx *.doc *.docm *.dotx *.dot *.rtf *.wps *.odt);;"
    "Excel 表格 (*.xlsx *.xls *.xlsm *.xlsb *.csv *.et *.ods);;"
    "PowerPoint 演示文稿 (*.pptx *.ppt *.pptm *.dps *.odp);;"
    "PDF 文档 (*.pdf);;"
    "所有文件 (*.*)"
)


class FormatError(ValueError):
    """不支持或不兼容的文件格式。"""


def normalize_ext(path: str | Path) -> str:
    return Path(path).suffix.lower()


def kind_for_path(path: str | Path) -> str:
    ext = normalize_ext(path)
    kind = KIND_BY_EXTENSION.get(ext)
    if not kind:
        raise FormatError(f"不支持的文件格式：{ext or Path(path).name}")
    return kind


def is_supported(path: str | Path) -> bool:
    return normalize_ext(path) in ALL_EXTENSIONS


def kinds_compatible(kind_a: str, kind_b: str) -> bool:
    if kind_a == kind_b:
        return True
    pair = {kind_a, kind_b}
    return pair == {KIND_WORD, KIND_PDF}


def comparison_kind(kind_a: str, kind_b: str) -> str:
    if not kinds_compatible(kind_a, kind_b):
        raise FormatError(
            "只能对比同一类型的文档。Word 与 PDF 可做文本级对比；"
            "Excel 与 PowerPoint 需各自同类对比。"
        )
    if KIND_EXCEL in {kind_a, kind_b}:
        return KIND_EXCEL
    if KIND_PPT in {kind_a, kind_b}:
        return KIND_PPT
    if kind_a == KIND_PDF and kind_b == KIND_PDF:
        return KIND_PDF
    return KIND_WORD


def needs_com_conversion(path: str | Path) -> bool:
    return normalize_ext(path) in LEGACY_COM_EXTENSIONS


def modern_target_extension(path: str | Path) -> str:
    kind = kind_for_path(path)
    if kind == KIND_WORD:
        return ".docx"
    if kind == KIND_EXCEL:
        return ".xlsx"
    if kind == KIND_PPT:
        return ".pptx"
    return normalize_ext(path)


def office_app_kind(path: str | Path) -> str:
    kind = kind_for_path(path)
    if kind == KIND_PDF:
        return KIND_WORD
    return kind
