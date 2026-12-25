import os
from pathlib import Path

import pytest

from tests.conftest import write_docx


def test_gui_compare_updates_summary_and_detail(tmp_path: Path):
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    pytest.importorskip("PySide6")
    try:
        from PySide6.QtWidgets import QApplication
        from snc_diff.gui.main_window import MainWindow
        from snc_diff.gui.styles import APP_STYLESHEET
    except ImportError as exc:
        pytest.skip(f"当前环境缺少 Qt 运行库：{exc}")

    app = QApplication.instance() or QApplication([])
    app.setStyleSheet(APP_STYLESHEET)
    a = write_docx(tmp_path / "a.docx", ["相同段落", "合同金额为人民币 100000 元"])
    b = write_docx(tmp_path / "b.docx", ["相同段落", "合同金额为人民币 120000 元"])
    window = MainWindow(file_a=str(a), file_b=str(b))
    window.service.engine = "builtin"
    result = window.service.compare(str(a), str(b))
    window._on_compare_finished(result)

    assert "SNC 星际导控" in window.windowTitle()
    assert window.metric_labels["similarity"].text().endswith("%")
    assert "对比完成" in window.status_label.text()
    assert window.table.rowCount() >= 2
    html = window.detail.toHtml()
    assert "相同段落" in html or "合同金额" in html

    window.goto_next_diff()
    detail = window.detail.toHtml()
    assert "100000" in detail or "120000" in detail
    window.close()
