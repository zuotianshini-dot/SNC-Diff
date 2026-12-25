"""应用入口。"""

from __future__ import annotations

import sys

from PySide6.QtCore import QLibraryInfo, QTranslator
from PySide6.QtGui import QIcon
from PySide6.QtWidgets import QApplication

from snc_diff.branding import COMPANY_NAME, PRODUCT_NAME, icon_path
from snc_diff.gui.main_window import MainWindow
from snc_diff.gui.styles import APP_STYLESHEET


def run_app(
    argv: list[str] | None = None,
    file_a: str | None = None,
    file_b: str | None = None,
) -> int:
    app = QApplication(argv or sys.argv)
    app.setApplicationName(PRODUCT_NAME)
    app.setOrganizationName(COMPANY_NAME)
    app.setStyle("Fusion")
    _install_chinese_translator(app)
    app.setStyleSheet(APP_STYLESHEET)
    icon_file = icon_path()
    if icon_file is not None:
        app.setWindowIcon(QIcon(str(icon_file)))
    window = MainWindow(file_a=file_a, file_b=file_b)
    window.show()
    return app.exec()


def _install_chinese_translator(app: QApplication) -> None:
    translations = QLibraryInfo.path(QLibraryInfo.LibraryPath.TranslationsPath)
    loaded: list[QTranslator] = []
    for name in ("qtbase_zh_CN", "qt_zh_CN"):
        translator = QTranslator(app)
        if translator.load(name, translations):
            app.installTranslator(translator)
            loaded.append(translator)
    app._snc_translators = loaded  # keep alive
