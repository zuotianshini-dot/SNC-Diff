"""文档解析入口：优先 COM 转换旧格式，失败则回退内置解析器。"""

from __future__ import annotations

from pathlib import Path

from snc_diff.com_bridge import ComBridge, ComError, ComUnavailableError
from snc_diff.formats import (
    LEGACY_COM_EXTENSIONS,
    OOXML_EXCEL,
    OOXML_PPT,
    OOXML_WORD,
    FormatError,
    kind_for_path,
    normalize_ext,
)
from snc_diff.models import KIND_EXCEL, KIND_PDF, KIND_PPT, KIND_WORD, ParsedDocument
from snc_diff.office_detector import ENGINE_AUTO, ENGINE_BUILTIN
from snc_diff.parsers.excel_parser import parse_excel
from snc_diff.parsers.pdf_parser import parse_pdf
from snc_diff.parsers.ppt_parser import parse_ppt
from snc_diff.parsers.text_parsers import (
    ParseError,
    is_zip_file,
    parse_csv,
    parse_odp,
    parse_ods,
    parse_odt,
    parse_ole_fallback,
    parse_rtf,
    zip_looks_like_ooxml,
)
from snc_diff.parsers.word_parser import parse_word

__all__ = ["parse_document", "ParseError"]


def parse_document(
    path: str | Path,
    *,
    com_bridge: ComBridge | None = None,
    engine: str = ENGINE_AUTO,
) -> ParsedDocument:
    file_path = Path(path)
    if not file_path.exists():
        raise ParseError(f"文件不存在：{file_path}")
    ext = normalize_ext(file_path)
    try:
        kind = kind_for_path(file_path)
    except FormatError as exc:
        raise ParseError(str(exc)) from exc

    warnings: list[str] = []
    used_com = False
    parse_path = file_path

    # WPS 专有扩展名有时实际是 OOXML 压缩包
    if ext in {".wps", ".et", ".dps"} and zip_looks_like_ooxml(file_path, kind):
        parse_path = file_path
        doc = _parse_builtin(parse_path, kind, force_ooxml=True)
        doc.path = str(file_path)
        doc.extension = ext
        return doc

    if (
        ext in LEGACY_COM_EXTENSIONS
        and engine != ENGINE_BUILTIN
        and com_bridge is not None
    ):
        try:
            converted = com_bridge.convert_to_modern(file_path, preferred_engine=engine)
            parse_path = converted
            used_com = True
        except (ComError, ComUnavailableError, OSError) as exc:
            warnings.append(f"COM 转换失败，改用内置解析：{exc}")

    try:
        doc = _parse_builtin(parse_path, kind, original_ext=ext)
    except ParseError:
        if ext in LEGACY_COM_EXTENSIONS or ext in {".wps", ".et", ".dps"}:
            doc = parse_ole_fallback(file_path, kind)
        else:
            raise

    doc.path = str(file_path)
    doc.extension = ext
    doc.used_com = used_com
    if used_com:
        doc.parser_name = f"com+{doc.parser_name}"
    doc.warnings = warnings + list(doc.warnings)
    return doc


def _parse_builtin(
    path: Path,
    kind: str,
    *,
    original_ext: str | None = None,
    force_ooxml: bool = False,
) -> ParsedDocument:
    ext = (original_ext or path.suffix.lower()).lower()
    actual_ext = path.suffix.lower()

    if kind == KIND_PDF or actual_ext == ".pdf":
        return parse_pdf(path)
    if ext == ".csv" or actual_ext == ".csv":
        return parse_csv(path)
    if ext == ".rtf" or actual_ext == ".rtf":
        return parse_rtf(path)
    if ext == ".odt":
        return parse_odt(path)
    if ext == ".ods":
        return parse_ods(path)
    if ext == ".odp":
        return parse_odp(path)
    if ext == ".xlsb" or actual_ext == ".xlsb":
        return parse_excel(path)
    if ext == ".xls" and actual_ext == ".xls":
        return parse_excel(path)

    if force_ooxml or actual_ext in OOXML_WORD | OOXML_EXCEL | OOXML_PPT or ext in OOXML_WORD | OOXML_EXCEL | OOXML_PPT:
        if kind == KIND_WORD or actual_ext in OOXML_WORD:
            return parse_word(path)
        if kind == KIND_EXCEL or actual_ext in OOXML_EXCEL:
            return parse_excel(path)
        if kind == KIND_PPT or actual_ext in OOXML_PPT:
            return parse_ppt(path)

    # COM 转换后的临时文件
    if actual_ext in {".docx", ".docm", ".dotx"}:
        return parse_word(path)
    if actual_ext in {".xlsx", ".xlsm"}:
        return parse_excel(path)
    if actual_ext in {".pptx", ".pptm"}:
        return parse_ppt(path)

    if kind == KIND_WORD:
        if is_zip_file(path) and zip_looks_like_ooxml(path, KIND_WORD):
            return parse_word(path)
        return parse_ole_fallback(path, KIND_WORD)
    if kind == KIND_EXCEL:
        if is_zip_file(path) and zip_looks_like_ooxml(path, KIND_EXCEL):
            return parse_excel(path)
        if actual_ext == ".xls":
            return parse_excel(path)
        return parse_ole_fallback(path, KIND_EXCEL)
    if kind == KIND_PPT:
        if is_zip_file(path) and zip_looks_like_ooxml(path, KIND_PPT):
            return parse_ppt(path)
        return parse_ole_fallback(path, KIND_PPT)

    raise ParseError(f"无法解析文件：{path.name}")
