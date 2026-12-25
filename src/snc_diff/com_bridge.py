"""Windows COM 自动化：转换、原生对比、打开文件，并保证进程清理。"""

from __future__ import annotations

import gc
import os
import sys
import tempfile
import uuid
from contextlib import contextmanager
from pathlib import Path
from typing import Any, Iterator, Protocol

from snc_diff.formats import (
    KIND_BY_EXTENSION,
    modern_target_extension,
    normalize_ext,
    office_app_kind,
)
from snc_diff.models import KIND_EXCEL, KIND_PPT, KIND_WORD
from snc_diff.office_detector import (
    ENGINE_BUILTIN,
    ENGINE_MICROSOFT,
    ENGINE_WPS,
    DetectionResult,
    detect_office,
)


class ComError(RuntimeError):
    """COM 调用失败。"""


class ComUnavailableError(ComError):
    """当前环境无法使用 COM。"""


# Word / WPS 文字
WD_FORMAT_XML_DOCUMENT = 16  # .docx
WD_FORMAT_PDF = 17
WD_DO_NOT_SAVE_CHANGES = 0
WD_ALERTS_NONE = 0
WD_COMPARE_DESTINATION_NEW = 2

# Excel / WPS 表格
XL_OPENXML_WORKBOOK = 51  # .xlsx
XL_DO_NOT_SAVE = 0

# PowerPoint / WPS 演示
PP_SAVE_AS_OPENXML = 24  # .pptx
PP_ALERTS_NONE = 1


class ComBackend(Protocol):
    def available(self) -> bool: ...
    def convert(self, source: Path, target: Path, progid: str, kind: str) -> Path: ...
    def compare_word(self, original: Path, revised: Path, output: Path, progid: str) -> Path: ...
    def open_file(self, path: Path, progid: str | None, kind: str) -> None: ...


class WindowsComBackend:
    """基于 pywin32 的真实 COM 后端。"""

    def available(self) -> bool:
        if sys.platform != "win32":
            return False
        try:
            import pythoncom  # noqa: F401
            import win32com.client  # noqa: F401

            return True
        except ImportError:
            return False

    def convert(self, source: Path, target: Path, progid: str, kind: str) -> Path:
        with self._application(progid, kind) as app:
            if kind == KIND_EXCEL:
                self._convert_excel(app, source, target)
            elif kind == KIND_PPT:
                self._convert_ppt(app, source, target)
            else:
                self._convert_word(app, source, target)
        if not target.exists():
            raise ComError(f"转换失败，未生成目标文件：{target}")
        return target

    def compare_word(self, original: Path, revised: Path, output: Path, progid: str) -> Path:
        with self._application(progid, KIND_WORD) as app:
            orig_doc = None
            rev_doc = None
            compared = None
            try:
                orig_doc = app.Documents.Open(str(original), ReadOnly=True, Visible=False)
                rev_doc = app.Documents.Open(str(revised), ReadOnly=True, Visible=False)
                compared = app.CompareDocuments(
                    OriginalDocument=orig_doc,
                    RevisedDocument=rev_doc,
                    Destination=WD_COMPARE_DESTINATION_NEW,
                    Granularity=1,
                    CompareFormatting=True,
                    CompareCaseChanges=True,
                    CompareWhitespace=True,
                    CompareTables=True,
                    CompareHeaders=True,
                    CompareFootnotes=True,
                    CompareTextboxes=True,
                    CompareFields=True,
                    CompareComments=True,
                    CompareMoves=True,
                    RevisedAuthor="SNC Diff",
                    IgnoreAllComparisonWarnings=True,
                )
                compared.SaveAs(str(output), FileFormat=WD_FORMAT_XML_DOCUMENT)
            finally:
                _close_word_doc(compared, save=False)
                _close_word_doc(rev_doc, save=False)
                _close_word_doc(orig_doc, save=False)
        if not output.exists():
            raise ComError("原生对比未生成结果文件。")
        return output

    def open_file(self, path: Path, progid: str | None, kind: str) -> None:
        if progid and self.available():
            # 打开给用户看，因此 Visible=True，且不在此处 Quit（由用户关闭）。
            pythoncom, win32com_client = _import_com()
            pythoncom.CoInitialize()
            try:
                app = win32com_client.Dispatch(progid)
                app.Visible = True
                if kind == KIND_EXCEL:
                    app.Workbooks.Open(str(path))
                elif kind == KIND_PPT:
                    app.Presentations.Open(str(path), WithWindow=True)
                else:
                    app.Documents.Open(str(path))
            finally:
                pythoncom.CoUninitialize()
            return
        os.startfile(str(path))  # type: ignore[attr-defined]

    @contextmanager
    def _application(self, progid: str, kind: str) -> Iterator[Any]:
        if not self.available():
            raise ComUnavailableError("未安装 pywin32，无法调用 COM。")
        pythoncom, win32com_client = _import_com()
        pythoncom.CoInitialize()
        app = None
        try:
            app = win32com_client.DispatchEx(progid)
            _set_invisible(app, kind)
            yield app
        except Exception as exc:  # noqa: BLE001
            raise ComError(f"COM 调用失败（{progid}）：{exc}") from exc
        finally:
            _quit_app(app, kind)
            app = None
            gc.collect()
            try:
                pythoncom.CoUninitialize()
            except Exception:  # noqa: BLE001
                pass

    def _convert_word(self, app: Any, source: Path, target: Path) -> None:
        doc = None
        try:
            doc = app.Documents.Open(str(source), ReadOnly=True, Visible=False)
            target.parent.mkdir(parents=True, exist_ok=True)
            doc.SaveAs(str(target), FileFormat=WD_FORMAT_XML_DOCUMENT)
        finally:
            _close_word_doc(doc, save=False)

    def _convert_excel(self, app: Any, source: Path, target: Path) -> None:
        wb = None
        try:
            wb = app.Workbooks.Open(str(source), ReadOnly=True)
            target.parent.mkdir(parents=True, exist_ok=True)
            wb.SaveAs(str(target), FileFormat=XL_OPENXML_WORKBOOK)
        finally:
            if wb is not None:
                try:
                    wb.Close(SaveChanges=False)
                except Exception:  # noqa: BLE001
                    pass

    def _convert_ppt(self, app: Any, source: Path, target: Path) -> None:
        pres = None
        try:
            pres = app.Presentations.Open(str(source), WithWindow=False)
            target.parent.mkdir(parents=True, exist_ok=True)
            pres.SaveAs(str(target), FileFormat=PP_SAVE_AS_OPENXML)
        finally:
            if pres is not None:
                try:
                    pres.Close()
                except Exception:  # noqa: BLE001
                    pass


def _import_com():
    import pythoncom
    import win32com.client as win32com_client

    return pythoncom, win32com_client


def _set_invisible(app: Any, kind: str) -> None:
    try:
        app.Visible = False
    except Exception:  # noqa: BLE001
        pass
    try:
        if kind == KIND_PPT:
            app.DisplayAlerts = PP_ALERTS_NONE
        else:
            app.DisplayAlerts = False
    except Exception:  # noqa: BLE001
        try:
            app.DisplayAlerts = WD_ALERTS_NONE
        except Exception:  # noqa: BLE001
            pass
    if kind == KIND_EXCEL:
        try:
            app.AskToUpdateLinks = False
            app.ScreenUpdating = False
        except Exception:  # noqa: BLE001
            pass


def _quit_app(app: Any, kind: str) -> None:
    if app is None:
        return
    try:
        if kind == KIND_WORD:
            while app.Documents.Count:
                app.Documents(1).Close(SaveChanges=WD_DO_NOT_SAVE_CHANGES)
        elif kind == KIND_EXCEL:
            while app.Workbooks.Count:
                app.Workbooks(1).Close(SaveChanges=False)
        elif kind == KIND_PPT:
            while app.Presentations.Count:
                app.Presentations(1).Close()
    except Exception:  # noqa: BLE001
        pass
    try:
        app.Quit()
    except Exception:  # noqa: BLE001
        pass


def _close_word_doc(doc: Any, save: bool = False) -> None:
    if doc is None:
        return
    try:
        doc.Close(SaveChanges=-1 if save else WD_DO_NOT_SAVE_CHANGES)
    except Exception:  # noqa: BLE001
        pass


class ComBridge:
    """对外 COM 门面：选择引擎、转换、原生对比、打开文件。"""

    def __init__(
        self,
        detection: DetectionResult | None = None,
        backend: ComBackend | None = None,
        temp_dir: str | Path | None = None,
    ) -> None:
        self.detection = detection or detect_office()
        self.backend = backend or WindowsComBackend()
        self.temp_dir = Path(temp_dir) if temp_dir else Path(tempfile.gettempdir()) / "snc_diff"
        self.temp_dir.mkdir(parents=True, exist_ok=True)
        self._converted: list[Path] = []

    def refresh_detection(self, detection: DetectionResult) -> None:
        self.detection = detection

    def com_available(self) -> bool:
        return self.backend.available() and self.detection.any_suite

    def resolve_engine(self, preferred: str, file_path: str | Path | None = None) -> str:
        return self.detection.resolve_engine(preferred, str(file_path) if file_path else None)

    def can_use_engine(self, engine: str, kind: str) -> bool:
        if engine == ENGINE_BUILTIN:
            return False
        if not self.backend.available():
            return False
        progid = self.detection.progid_for(engine, kind)
        suite = self.detection.wps if engine == ENGINE_WPS else self.detection.microsoft
        if not suite.installed:
            return False
        app = suite.app_for_kind(kind)
        return bool(progid or app.available or suite.install_paths)

    def convert_to_modern(
        self,
        source: str | Path,
        preferred_engine: str = "auto",
    ) -> Path:
        source_path = Path(source)
        kind = KIND_BY_EXTENSION.get(normalize_ext(source_path), KIND_WORD)
        engine = self.resolve_engine(preferred_engine, source_path)
        if engine == ENGINE_BUILTIN or not self.can_use_engine(engine, kind):
            # 自动回退另一套件
            fallback = ENGINE_MICROSOFT if engine == ENGINE_WPS else ENGINE_WPS
            if self.can_use_engine(fallback, kind):
                engine = fallback
            else:
                raise ComUnavailableError("没有可用的 WPS/Office COM 引擎用于格式转换。")
        progid = self.detection.progid_for(engine, kind)
        if not progid:
            progid = _default_progid(engine, kind)
        target = self.temp_dir / f"{source_path.stem}_{uuid.uuid4().hex}{modern_target_extension(source_path)}"
        try:
            result = self.backend.convert(source_path, target, progid, kind)
        except ComError:
            raise
        except Exception as exc:  # noqa: BLE001
            raise ComError(f"转换失败：{exc}") from exc
        self._converted.append(Path(result))
        return Path(result)

    def native_word_compare(
        self,
        file_a: str | Path,
        file_b: str | Path,
        output: str | Path | None = None,
        preferred_engine: str = "auto",
    ) -> Path:
        path_a = Path(file_a)
        path_b = Path(file_b)
        engine = self.resolve_engine(preferred_engine, path_a)
        if not self.can_use_engine(engine, KIND_WORD):
            fallback = ENGINE_MICROSOFT if engine != ENGINE_MICROSOFT else ENGINE_WPS
            if self.can_use_engine(fallback, KIND_WORD):
                engine = fallback
            else:
                raise ComUnavailableError("未检测到可用于原生对比的 WPS 文字或 Microsoft Word。")
        progid = self.detection.progid_for(engine, KIND_WORD) or _default_progid(engine, KIND_WORD)
        if output is None:
            output_path = self.temp_dir / f"原生对比_{uuid.uuid4().hex}.docx"
        else:
            output_path = Path(output)
        return Path(self.backend.compare_word(path_a, path_b, output_path, progid))

    def open_in_office(
        self,
        path: str | Path,
        preferred_engine: str = "auto",
    ) -> None:
        file_path = Path(path)
        kind = office_app_kind(file_path) if file_path.suffix.lower() != ".pdf" else KIND_WORD
        engine = self.resolve_engine(preferred_engine, file_path)
        progid = None
        if engine != ENGINE_BUILTIN and self.can_use_engine(engine, kind):
            progid = self.detection.progid_for(engine, kind) or _default_progid(engine, kind)
        if sys.platform == "win32":
            self.backend.open_file(file_path, progid, kind)
            return
        # 开发环境：交给系统默认程序
        if sys.platform == "darwin":
            os.system(f'open "{file_path}"')
        else:
            os.system(f'xdg-open "{file_path}"')

    def cleanup(self) -> None:
        for path in list(self._converted):
            try:
                if path.exists():
                    path.unlink()
            except OSError:
                pass
        self._converted.clear()


def _default_progid(engine: str, kind: str) -> str:
    if engine == ENGINE_WPS:
        return {KIND_WORD: "KWPS.Application", KIND_EXCEL: "KET.Application", KIND_PPT: "KWPP.Application"}[kind]
    return {KIND_WORD: "Word.Application", KIND_EXCEL: "Excel.Application", KIND_PPT: "PowerPoint.Application"}[kind]
