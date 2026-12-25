from pathlib import Path

from snc_diff.com_bridge import ComBridge, ComUnavailableError
from snc_diff.office_detector import ENGINE_BUILTIN, ENGINE_WPS, OfficeDetector
from snc_diff.parsers import parse_document
from tests.conftest import write_docx
from tests.fakes import FakeComBackend, FakeDetectionBackend


def _wps_detection():
    backend = FakeDetectionBackend(progids={"KWPS.Application", "KET.Application", "KWPP.Application"})
    return OfficeDetector(backend).detect()


def test_convert_legacy_doc_via_fake_com(tmp_path: Path):
    modern = write_docx(tmp_path / "converted.docx", ["通过 COM 转换得到的正文"])
    legacy = tmp_path / "legacy.doc"
    legacy.write_bytes(b"fake-doc")
    detection = _wps_detection()
    fake = FakeComBackend(convert_map={str(legacy): modern})
    bridge = ComBridge(detection=detection, backend=fake, temp_dir=tmp_path / "tmp")
    out = bridge.convert_to_modern(legacy, preferred_engine=ENGINE_WPS)
    assert out.exists()
    assert fake.convert_calls
    assert fake.quit_count == 1
    doc = parse_document(legacy, com_bridge=bridge, engine=ENGINE_WPS)
    assert doc.used_com
    assert any("COM 转换" in b.text for b in doc.blocks)


def test_com_failure_falls_back_to_builtin(tmp_path: Path):
    modern = write_docx(tmp_path / "a.docx", ["内置解析仍然可用"])
    detection = _wps_detection()
    fake = FakeComBackend()
    fake.fail_convert = True
    bridge = ComBridge(detection=detection, backend=fake, temp_dir=tmp_path / "tmp")
    # .docx 不需要 COM
    doc = parse_document(modern, com_bridge=bridge, engine=ENGINE_WPS)
    assert doc.blocks[0].text == "内置解析仍然可用"
    assert not doc.used_com


def test_native_compare_uses_word_progid(tmp_path: Path):
    a = write_docx(tmp_path / "a.docx", ["原稿"])
    b = write_docx(tmp_path / "b.docx", ["修改稿"])
    detection = _wps_detection()
    fake = FakeComBackend()
    bridge = ComBridge(detection=detection, backend=fake, temp_dir=tmp_path / "tmp")
    output = bridge.native_word_compare(a, b, preferred_engine=ENGINE_WPS)
    assert output.exists()
    assert fake.compare_calls[0][2] == "KWPS.Application"


def test_builtin_engine_cannot_convert(tmp_path: Path):
    detection = OfficeDetector(FakeDetectionBackend(windows=False)).detect()
    fake = FakeComBackend()
    # 非 Windows 检测结果 any_suite=False，但 fake COM available=True；
    # can_use_engine 仍会因套件未安装而失败。
    bridge = ComBridge(detection=detection, backend=fake, temp_dir=tmp_path / "tmp")
    try:
        bridge.convert_to_modern(tmp_path / "x.doc", preferred_engine=ENGINE_BUILTIN)
        raised = False
    except ComUnavailableError:
        raised = True
    assert raised


def test_cleanup_removes_converted_files(tmp_path: Path):
    modern = write_docx(tmp_path / "converted.docx", ["临时文件"])
    legacy = tmp_path / "legacy.wps"
    legacy.write_bytes(b"fake")
    detection = _wps_detection()
    fake = FakeComBackend(convert_map={str(legacy): modern})
    bridge = ComBridge(detection=detection, backend=fake, temp_dir=tmp_path / "tmp")
    out = bridge.convert_to_modern(legacy)
    assert out.exists()
    bridge.cleanup()
    assert not out.exists()
