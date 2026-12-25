"""界面样式：白 / 浅蓝色底，品牌蓝 RGB(3, 95, 165) 作为主强调色。"""

APP_STYLESHEET = """
QMainWindow, QWidget#central {
    background: #f4f8fc;
    color: #1f2933;
    font-family: "Microsoft YaHei", "PingFang SC", "Noto Sans CJK SC", sans-serif;
    font-size: 13px;
}
QLabel {
    color: #1f2933;
}
QFrame#header {
    background: #ffffff;
    border: 1px solid #d5e4f2;
    border-radius: 12px;
}
QLabel#brandLogo {
    background: transparent;
}
QLabel#appTitle {
    color: #035FA5;
    font-size: 22px;
    font-weight: 700;
}
QLabel#companyName {
    color: #035FA5;
    font-size: 14px;
    font-weight: 700;
}
QLabel#appSubtitle {
    color: #5b6b7c;
    font-size: 12px;
}
QFrame#dropA, QFrame#dropB, QFrame#summaryBar, QFrame#toolbar {
    background: #ffffff;
    border: 1px solid #d5e4f2;
    border-radius: 12px;
}
QFrame#dropA[dragOver="true"], QFrame#dropB[dragOver="true"] {
    border: 2px dashed #035FA5;
    background: #eaf3fb;
}
QLabel#dropTitle {
    font-size: 15px;
    font-weight: 700;
    color: #035FA5;
}
QLabel#dropHint {
    color: #5b6b7c;
}
QLabel#filePath {
    color: #243140;
}
QPushButton {
    background: #035FA5;
    color: #ffffff;
    border: none;
    border-radius: 8px;
    padding: 8px 14px;
    font-weight: 600;
}
QPushButton:hover { background: #0474c7; }
QPushButton:disabled { background: #c5d4e2; color: #6b7c8d; }
QPushButton[class="secondary"] {
    background: #eaf3fb;
    color: #035FA5;
    border: 1px solid #b7d0e6;
}
QPushButton[class="secondary"]:hover { background: #d9eaf8; }
QPushButton[class="ghost"] {
    background: #ffffff;
    color: #035FA5;
    border: 1px solid #b7d0e6;
}
QComboBox, QLineEdit {
    background: #ffffff;
    color: #1f2933;
    border: 1px solid #b7d0e6;
    border-radius: 8px;
    padding: 4px 28px 4px 10px;
    min-height: 30px;
    min-width: 108px;
    selection-background-color: #035FA5;
    selection-color: #ffffff;
}
QComboBox::drop-down {
    subcontrol-origin: padding;
    subcontrol-position: top right;
    width: 22px;
    border: none;
}
QComboBox QAbstractItemView {
    background: #ffffff;
    color: #1f2933;
    border: 1px solid #b7d0e6;
    selection-background-color: #d6e9f8;
    selection-color: #1f2933;
    outline: none;
    padding: 4px;
}
QComboBox QAbstractItemView::item {
    min-height: 26px;
    color: #1f2933;
    padding: 4px 8px;
}
QTableWidget {
    background: #ffffff;
    color: #1f2933;
    border: 1px solid #d5e4f2;
    border-radius: 10px;
    gridline-color: #e4eef6;
    selection-background-color: #d6e9f8;
    selection-color: #1f2933;
}
QHeaderView::section {
    background: #eaf3fb;
    color: #035FA5;
    padding: 8px;
    border: none;
    border-bottom: 1px solid #c5d9eb;
    font-weight: 700;
}
QTextBrowser {
    background: #ffffff;
    color: #1f2933;
    border: 1px solid #d5e4f2;
    border-radius: 10px;
    padding: 8px;
}
QStatusBar {
    background: #eaf3fb;
    color: #243140;
}
QStatusBar QLabel {
    color: #243140;
}
QLabel#metricValue {
    font-size: 22px;
    font-weight: 700;
}
QLabel#metricLabel {
    color: #5b6b7c;
    font-size: 12px;
}
QScrollBar:vertical {
    background: #f4f8fc;
    width: 12px;
    margin: 0;
}
QScrollBar::handle:vertical {
    background: #b7d0e6;
    border-radius: 6px;
    min-height: 24px;
}
QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {
    height: 0;
}
QMessageBox {
    background: #ffffff;
}
QMessageBox QLabel {
    color: #1f2933;
}
QSplitter::handle {
    background: #d5e4f2;
}
"""
