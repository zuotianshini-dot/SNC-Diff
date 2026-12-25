import os

import pytest


def test_gui_modules_import_offscreen():
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    pytest.importorskip("PySide6")
    try:
        from snc_diff.gui.main_window import MainWindow
        from snc_diff.gui.styles import APP_STYLESHEET
    except ImportError as exc:
        pytest.skip(f"当前环境缺少 Qt 运行库，跳过 GUI 导入测试：{exc}")

    assert "Microsoft YaHei" in APP_STYLESHEET
    assert MainWindow is not None
