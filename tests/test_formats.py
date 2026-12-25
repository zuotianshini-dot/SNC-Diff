from pathlib import Path

import pytest

from snc_diff.formats import (
    ALL_EXTENSIONS,
    FormatError,
    comparison_kind,
    kind_for_path,
    kinds_compatible,
    needs_com_conversion,
)


def test_all_required_extensions_are_supported():
    required = {
        ".docx", ".doc", ".docm", ".dotx", ".dot", ".rtf", ".wps", ".odt",
        ".xlsx", ".xls", ".xlsm", ".xlsb", ".csv", ".et", ".ods",
        ".pptx", ".ppt", ".pptm", ".dps", ".odp",
        ".pdf",
    }
    assert required <= ALL_EXTENSIONS


@pytest.mark.parametrize(
    "name,kind",
    [
        ("a.docx", "word"),
        ("a.DOC", "word"),
        ("a.wps", "word"),
        ("a.xlsx", "excel"),
        ("a.et", "excel"),
        ("a.csv", "excel"),
        ("a.pptx", "ppt"),
        ("a.dps", "ppt"),
        ("a.pdf", "pdf"),
    ],
)
def test_kind_for_path(name, kind):
    assert kind_for_path(name) == kind


def test_cross_format_word_pdf_compatible():
    assert kinds_compatible("word", "pdf")
    assert comparison_kind("word", "pdf") == "word"
    assert comparison_kind("excel", "excel") == "excel"


def test_incompatible_kinds():
    assert not kinds_compatible("word", "excel")
    with pytest.raises(FormatError):
        comparison_kind("ppt", "excel")


def test_legacy_needs_com():
    assert needs_com_conversion("old.doc")
    assert needs_com_conversion("book.et")
    assert not needs_com_conversion("new.docx")
    assert Path("x").suffix == ""
