from pathlib import Path

from snc_diff.com_bridge import ComBridge
from snc_diff.office_detector import ENGINE_WPS, OfficeDetector
from snc_diff.parsers import parse_document
from tests.conftest import write_docx
from tests.fakes import FakeComBackend, FakeDetectionBackend


def test_wps_ooxml_disguised_as_wps(tmp_path: Path):
    docx = write_docx(tmp_path / "real.docx", ["WPS 实际是 OOXML"])
    wps = tmp_path / "file.wps"
    wps.write_bytes(docx.read_bytes())
    doc = parse_document(wps)
    assert doc.blocks[0].text == "WPS 实际是 OOXML"
    assert doc.extension == ".wps"


def test_com_convert_failure_falls_back(tmp_path: Path):
    # 构造一个无法被内置 OOXML 解析的伪 .doc，COM 失败后走 OLE 回退或给出明确错误。
    legacy = tmp_path / "broken.doc"
    # 写入一些 UTF-16 可见文本，便于 OLE 回退提取
    payload = "合同正文回退提取".encode("utf-16le")
    legacy.write_bytes(b"\xd0\xcf\x11\xe0" + payload + b"\x00\x00")
    detection = OfficeDetector(
        FakeDetectionBackend(progids={"KWPS.Application"})
    ).detect()
    fake = FakeComBackend()
    fake.fail_convert = True
    bridge = ComBridge(detection=detection, backend=fake, temp_dir=tmp_path / "tmp")
    doc = parse_document(legacy, com_bridge=bridge, engine=ENGINE_WPS)
    assert doc.warnings
    assert any("COM 转换失败" in w or "回退" in w for w in doc.warnings) or doc.blocks
