from snc_diff.office_detector import (
    ENGINE_AUTO,
    ENGINE_BUILTIN,
    ENGINE_MICROSOFT,
    ENGINE_WPS,
    OfficeDetector,
)
from tests.fakes import FakeDetectionBackend


def test_non_windows_reports_builtin_only():
    result = OfficeDetector(FakeDetectionBackend(windows=False)).detect()
    assert result.is_windows is False
    assert result.any_suite is False
    assert "内置解析器" in result.status_text()
    assert result.resolve_engine(ENGINE_AUTO) == ENGINE_BUILTIN


def test_detect_microsoft_office_by_progid_and_path():
    backend = FakeDetectionBackend(
        progids={"Word.Application", "Excel.Application", "PowerPoint.Application"},
        paths={r"C:\Program Files\Microsoft Office\root\Office16\WINWORD.EXE"},
    )
    result = OfficeDetector(backend).detect()
    assert result.microsoft.installed
    assert result.microsoft.word.available
    assert result.microsoft.excel.available
    assert result.microsoft.powerpoint.available
    assert not result.wps.installed
    assert "Microsoft Office" in result.status_text()
    assert result.resolve_engine(ENGINE_AUTO) == ENGINE_MICROSOFT


def test_detect_wps_by_progid_and_glob_path():
    wps_exe = r"C:\Users\demo\AppData\Local\Kingsoft\WPS Office\12.1.0\office6\wps.exe"
    et_exe = r"C:\Users\demo\AppData\Local\Kingsoft\WPS Office\12.1.0\office6\et.exe"
    wpp_exe = r"C:\Users\demo\AppData\Local\Kingsoft\WPS Office\12.1.0\office6\wpp.exe"
    backend = FakeDetectionBackend(
        progids={"KWPS.Application", "KET.Application", "KWPP.Application"},
        paths={wps_exe, et_exe, wpp_exe},
    )
    result = OfficeDetector(backend).detect()
    assert result.wps.installed
    assert result.wps.word.progid == "KWPS.Application"
    assert result.wps.excel.available
    assert result.wps.powerpoint.available
    assert "WPS Office" in result.status_text()
    assert result.resolve_engine(ENGINE_AUTO) == ENGINE_WPS
    assert result.resolve_engine(ENGINE_AUTO, r"C:\a.wps") == ENGINE_WPS


def test_detect_both_suites_and_engine_switch():
    backend = FakeDetectionBackend(
        progids={
            "Word.Application",
            "Excel.Application",
            "KWPS.Application",
            "ET.Application",
        },
        paths={
            r"C:\Program Files\Microsoft Office\root\Office16\WINWORD.EXE",
            r"C:\Users\demo\AppData\Local\Kingsoft\WPS Office\12.1.0\office6\wps.exe",
        },
    )
    result = OfficeDetector(backend).detect()
    assert result.both_suites
    engines = result.available_engines()
    assert ENGINE_WPS in engines and ENGINE_MICROSOFT in engines
    assert result.resolve_engine(ENGINE_MICROSOFT) == ENGINE_MICROSOFT
    assert result.resolve_engine(ENGINE_WPS) == ENGINE_WPS
    assert "Microsoft Office" in result.status_text()
    assert "WPS Office" in result.status_text()


def test_registry_install_root_counts_as_installed():
    backend = FakeDetectionBackend(
        registry={("HKLM", r"SOFTWARE\Kingsoft\Office")},
    )
    result = OfficeDetector(backend).detect()
    assert result.wps.installed
    assert result.resolve_engine(ENGINE_WPS) == ENGINE_WPS


def test_preferred_engine_falls_back_when_missing():
    backend = FakeDetectionBackend(progids={"Word.Application"})
    result = OfficeDetector(backend).detect()
    assert result.resolve_engine(ENGINE_WPS) == ENGINE_MICROSOFT
    assert result.resolve_engine(ENGINE_BUILTIN) == ENGINE_BUILTIN
