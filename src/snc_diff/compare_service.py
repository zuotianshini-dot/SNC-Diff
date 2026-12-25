"""端到端对比服务：解析、对比、导出。"""

from __future__ import annotations

from pathlib import Path

from snc_diff.com_bridge import ComBridge
from snc_diff.diff_engine import compare_documents
from snc_diff.formats import FormatError, comparison_kind, kind_for_path
from snc_diff.models import DiffResult
from snc_diff.office_detector import ENGINE_AUTO, DetectionResult, detect_office
from snc_diff.parsers import ParseError, parse_document
from snc_diff.report_exporter import export_excel_report, export_html_report


class CompareService:
    def __init__(
        self,
        detection: DetectionResult | None = None,
        com_bridge: ComBridge | None = None,
        engine: str = ENGINE_AUTO,
    ) -> None:
        self.detection = detection or detect_office()
        self.com_bridge = com_bridge or ComBridge(detection=self.detection)
        self.engine = engine

    def refresh(self) -> DetectionResult:
        self.detection = detect_office()
        self.com_bridge.refresh_detection(self.detection)
        return self.detection

    def compare(self, file_a: str | Path, file_b: str | Path) -> DiffResult:
        path_a = Path(file_a)
        path_b = Path(file_b)
        if not path_a.exists():
            raise ParseError(f"原文件不存在：{path_a}")
        if not path_b.exists():
            raise ParseError(f"对比文件不存在：{path_b}")
        kind_a = kind_for_path(path_a)
        kind_b = kind_for_path(path_b)
        comparison_kind(kind_a, kind_b)
        doc_a = parse_document(path_a, com_bridge=self.com_bridge, engine=self.engine)
        doc_b = parse_document(path_b, com_bridge=self.com_bridge, engine=self.engine)
        result = compare_documents(doc_a, doc_b)
        result.meta["engine"] = self.engine
        result.meta["parser_a"] = doc_a.parser_name
        result.meta["parser_b"] = doc_b.parser_name
        result.meta["used_com_a"] = doc_a.used_com
        result.meta["used_com_b"] = doc_b.used_com
        return result

    def export_html(self, result: DiffResult, output: str | Path) -> Path:
        return export_html_report(result, output)

    def export_excel(self, result: DiffResult, output: str | Path) -> Path:
        return export_excel_report(result, output)

    def native_compare(self, file_a: str | Path, file_b: str | Path, output: str | Path | None = None) -> Path:
        kind_a = kind_for_path(file_a)
        kind_b = kind_for_path(file_b)
        if kind_a not in {"word", "pdf"} or kind_b not in {"word", "pdf"}:
            raise FormatError("原生对比目前仅支持 Word 类文档。")
        if kind_a == "pdf" or kind_b == "pdf":
            raise FormatError("PDF 无法直接调用 Word/WPS 原生修订对比，请先转为 Word 文档。")
        return self.com_bridge.native_word_compare(file_a, file_b, output, preferred_engine=self.engine)
