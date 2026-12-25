from pathlib import Path

import pytest

from snc_diff.compare_service import CompareService
from snc_diff.formats import FormatError
from snc_diff.office_detector import ENGINE_BUILTIN
from tests.conftest import write_docx, write_xlsx


def test_service_compare_and_export(tmp_path: Path):
    a = write_docx(tmp_path / "a.docx", ["版本一"])
    b = write_docx(tmp_path / "b.docx", ["版本二"])
    service = CompareService(engine=ENGINE_BUILTIN)
    result = service.compare(a, b)
    html = service.export_html(result, tmp_path / "out.html")
    xlsx = service.export_excel(result, tmp_path / "out.xlsx")
    assert html.exists() and xlsx.exists()
    assert result.summary.similarity < 100


def test_service_rejects_incompatible_types(tmp_path: Path):
    a = write_docx(tmp_path / "a.docx", ["文字"])
    b = write_xlsx(tmp_path / "b.xlsx", {"S": {"A1": 1}})
    with pytest.raises(FormatError):
        CompareService(engine=ENGINE_BUILTIN).compare(a, b)


def test_cli_compare(tmp_path: Path, capsys):
    from snc_diff.__main__ import main

    a = write_docx(tmp_path / "a.docx", ["CLI原文"])
    b = write_docx(tmp_path / "b.docx", ["CLI新文"])
    html = tmp_path / "cli.html"
    code = main(["--cli", str(a), str(b), "--html", str(html), "--engine", "builtin"])
    assert code == 0
    captured = capsys.readouterr()
    assert "相似度" in captured.out
    assert html.exists()
