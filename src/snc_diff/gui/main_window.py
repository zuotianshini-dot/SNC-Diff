"""SNC Diff 主窗口。"""

from __future__ import annotations

import html
import sys
from pathlib import Path

from PySide6.QtCore import QObject, Qt, QThread, Signal, Slot
from PySide6.QtGui import QColor, QDragEnterEvent, QDropEvent, QFont, QIcon, QPixmap
from PySide6.QtWidgets import (
    QAbstractItemView,
    QComboBox,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QMainWindow,
    QMessageBox,
    QPushButton,
    QSplitter,
    QStatusBar,
    QTableWidget,
    QTableWidgetItem,
    QTextBrowser,
    QVBoxLayout,
    QWidget,
)

from snc_diff.branding import COMPANY_NAME, PRODUCT_NAME, icon_path, logo_path
from snc_diff.compare_service import CompareService
from snc_diff.formats import FILE_DIALOG_FILTER, is_supported
from snc_diff.models import (
    KIND_EXCEL,
    KIND_PPT,
    STATUS_ADDED,
    STATUS_DELETED,
    STATUS_IDENTICAL,
    STATUS_MODIFIED,
    DiffItem,
    DiffResult,
)
from snc_diff.office_detector import ENGINE_AUTO, ENGINE_LABELS_ZH, DetectionResult

STATUS_BG = {
    STATUS_IDENTICAL: QColor("#e5f6ec"),
    STATUS_MODIFIED: QColor("#fff4d6"),
    STATUS_ADDED: QColor("#e3f1fb"),
    STATUS_DELETED: QColor("#fde8e8"),
}
STATUS_FG = {
    STATUS_IDENTICAL: QColor("#1b7f4e"),
    STATUS_MODIFIED: QColor("#9a6b00"),
    STATUS_ADDED: QColor("#035FA5"),
    STATUS_DELETED: QColor("#c62828"),
}
ROW_FG = QColor("#1f2933")


class CompareWorker(QObject):
    finished = Signal(object)
    failed = Signal(str)

    def __init__(self, service: CompareService, file_a: str, file_b: str) -> None:
        super().__init__()
        self.service = service
        self.file_a = file_a
        self.file_b = file_b

    @Slot()
    def run(self) -> None:
        try:
            result = self.service.compare(self.file_a, self.file_b)
            self.finished.emit(result)
        except Exception as exc:  # noqa: BLE001
            self.failed.emit(str(exc))


class DropFrame(QFrame):
    fileDropped = Signal(str)

    def __init__(self, object_name: str, title: str, hint: str, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setObjectName(object_name)
        self.setAcceptDrops(True)
        self.setProperty("dragOver", False)
        self.path = ""

        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 14, 16, 14)
        self.title_label = QLabel(title)
        self.title_label.setProperty("class", "dropTitle")
        self.title_label.setObjectName("dropTitle")
        self.hint_label = QLabel(hint)
        self.hint_label.setObjectName("dropHint")
        self.path_label = QLabel("尚未选择文件")
        self.path_label.setWordWrap(True)
        self.path_label.setObjectName("filePath")
        self.browse_btn = QPushButton("浏览…")
        _style_button(self.browse_btn, "secondary")
        self.open_btn = QPushButton("用办公软件打开")
        _style_button(self.open_btn, "ghost")
        self.open_btn.setEnabled(False)

        btn_row = QHBoxLayout()
        btn_row.addWidget(self.browse_btn)
        btn_row.addWidget(self.open_btn)
        btn_row.addStretch()

        layout.addWidget(self.title_label)
        layout.addWidget(self.hint_label)
        layout.addWidget(self.path_label)
        layout.addLayout(btn_row)

        self.browse_btn.clicked.connect(self._browse)

    def set_path(self, path: str) -> None:
        self.path = path
        self.path_label.setText(path)
        self.open_btn.setEnabled(bool(path))

    def _browse(self) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self,
            "选择文件",
            "",
            FILE_DIALOG_FILTER,
            options=_file_dialog_options(),
        )
        if path:
            self.set_path(path)
            self.fileDropped.emit(path)

    def dragEnterEvent(self, event: QDragEnterEvent) -> None:
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
            self.setProperty("dragOver", True)
            self.style().unpolish(self)
            self.style().polish(self)
        else:
            event.ignore()

    def dragLeaveEvent(self, event) -> None:  # noqa: ANN001
        self.setProperty("dragOver", False)
        self.style().unpolish(self)
        self.style().polish(self)
        super().dragLeaveEvent(event)

    def dropEvent(self, event: QDropEvent) -> None:
        self.setProperty("dragOver", False)
        self.style().unpolish(self)
        self.style().polish(self)
        urls = event.mimeData().urls()
        if not urls:
            return
        path = urls[0].toLocalFile()
        if path:
            self.set_path(path)
            self.fileDropped.emit(path)
            event.acceptProposedAction()


class MainWindow(QMainWindow):
    def __init__(self, file_a: str | None = None, file_b: str | None = None) -> None:
        super().__init__()
        self.setWindowTitle(f"{PRODUCT_NAME} — {COMPANY_NAME}")
        self.resize(1360, 900)
        self.setMinimumSize(1100, 720)
        icon_file = icon_path()
        if icon_file is not None:
            self.setWindowIcon(QIcon(str(icon_file)))
        self.service = CompareService()
        self.result: DiffResult | None = None
        self.visible_items: list[DiffItem] = []
        self.diff_cursor = -1
        self._thread: QThread | None = None
        self._worker: CompareWorker | None = None

        central = QWidget()
        central.setObjectName("central")
        self.setCentralWidget(central)
        root = QVBoxLayout(central)
        root.setContentsMargins(16, 16, 16, 12)
        root.setSpacing(12)

        root.addWidget(self._build_header())
        root.addLayout(self._build_file_row())
        root.addWidget(self._build_toolbar())
        root.addWidget(self._build_summary())
        root.addWidget(self._build_views(), stretch=1)

        status = QStatusBar()
        self.setStatusBar(status)
        self.status_label = QLabel("")
        status.addWidget(self.status_label, 1)

        self.refresh_detection()
        if file_a:
            self.drop_a.set_path(file_a)
        if file_b:
            self.drop_b.set_path(file_b)

    def _build_header(self) -> QFrame:
        header = QFrame()
        header.setObjectName("header")
        layout = QHBoxLayout(header)
        layout.setContentsMargins(18, 12, 18, 12)
        layout.setSpacing(16)

        logo_label = QLabel()
        logo_label.setObjectName("brandLogo")
        logo_file = logo_path()
        if logo_file is not None:
            pixmap = QPixmap(str(logo_file))
            if not pixmap.isNull():
                logo_label.setPixmap(
                    pixmap.scaledToHeight(36, Qt.TransformationMode.SmoothTransformation)
                )
        logo_label.setMinimumHeight(36)
        layout.addWidget(logo_label)

        text_col = QVBoxLayout()
        title = QLabel(PRODUCT_NAME)
        title.setObjectName("appTitle")
        company = QLabel(COMPANY_NAME)
        company.setObjectName("companyName")
        subtitle = QLabel("对比 Word / Excel / PPT / PDF，清楚看到哪里一样、哪里不一样")
        subtitle.setObjectName("appSubtitle")
        text_col.addWidget(title)
        text_col.addWidget(company)
        text_col.addWidget(subtitle)
        layout.addLayout(text_col)
        layout.addStretch()
        return header

    def _build_file_row(self) -> QHBoxLayout:
        row = QHBoxLayout()
        self.drop_a = DropFrame("dropA", "原文件 / 基准文件", "拖放文件到此处，或点击浏览")
        self.drop_b = DropFrame("dropB", "对比文件 / 目标文件", "拖放文件到此处，或点击浏览")
        self.drop_a.open_btn.clicked.connect(lambda: self._open_path(self.drop_a.path))
        self.drop_b.open_btn.clicked.connect(lambda: self._open_path(self.drop_b.path))
        row.addWidget(self.drop_a)
        row.addWidget(self.drop_b)
        return row

    def _build_toolbar(self) -> QFrame:
        bar = QFrame()
        bar.setObjectName("toolbar")
        layout = QHBoxLayout(bar)
        layout.setContentsMargins(12, 10, 12, 10)

        layout.addWidget(QLabel("解析引擎"))
        self.engine_combo = QComboBox()
        self.engine_combo.setMinimumWidth(140)
        layout.addWidget(self.engine_combo)

        self.refresh_btn = QPushButton("重新检测办公软件")
        _style_button(self.refresh_btn, "secondary")
        self.refresh_btn.clicked.connect(self.refresh_detection)
        layout.addWidget(self.refresh_btn)

        self.compare_btn = QPushButton("开始对比")
        self.compare_btn.clicked.connect(self.start_compare)
        layout.addWidget(self.compare_btn)

        layout.addSpacing(12)
        layout.addWidget(QLabel("筛选"))
        self.filter_combo = QComboBox()
        self.filter_combo.setMinimumWidth(120)
        self.filter_combo.addItem("全部", "all")
        self.filter_combo.addItem("仅看差异", "diff")
        self.filter_combo.addItem("仅看相同", "same")
        self.filter_combo.currentIndexChanged.connect(self.apply_filter)
        layout.addWidget(self.filter_combo)

        self.prev_btn = QPushButton("上一处差异")
        _style_button(self.prev_btn, "secondary")
        self.next_btn = QPushButton("下一处差异")
        _style_button(self.next_btn, "secondary")
        self.prev_btn.clicked.connect(self.goto_prev_diff)
        self.next_btn.clicked.connect(self.goto_next_diff)
        layout.addWidget(self.prev_btn)
        layout.addWidget(self.next_btn)

        layout.addStretch()
        self.native_btn = QPushButton("用 WPS/Office 原生对比打开")
        _style_button(self.native_btn, "secondary")
        self.native_btn.clicked.connect(self.open_native_compare)
        layout.addWidget(self.native_btn)

        self.export_html_btn = QPushButton("导出 HTML 报告")
        self.export_xlsx_btn = QPushButton("导出 Excel 报告")
        _style_button(self.export_html_btn, "secondary")
        _style_button(self.export_xlsx_btn, "secondary")
        self.export_html_btn.clicked.connect(self.export_html)
        self.export_xlsx_btn.clicked.connect(self.export_excel)
        layout.addWidget(self.export_html_btn)
        layout.addWidget(self.export_xlsx_btn)
        return bar

    def _build_summary(self) -> QFrame:
        bar = QFrame()
        bar.setObjectName("summaryBar")
        layout = QHBoxLayout(bar)
        layout.setContentsMargins(16, 12, 16, 12)
        self.metric_labels: dict[str, QLabel] = {}
        metrics = [
            ("similarity", "相似度", "#035FA5"),
            ("identical", "相同", "#1b7f4e"),
            ("modified", "修改", "#9a6b00"),
            ("added", "新增", "#035FA5"),
            ("deleted", "删除", "#c62828"),
        ]
        for key, label, color in metrics:
            box = QVBoxLayout()
            value = QLabel("—")
            value.setObjectName("metricValue")
            value.setStyleSheet(f"color:{color}; font-size:22px; font-weight:700;")
            caption = QLabel(label)
            caption.setObjectName("metricLabel")
            box.addWidget(value)
            box.addWidget(caption)
            layout.addLayout(box)
            layout.addSpacing(24)
            self.metric_labels[key] = value
        layout.addStretch()
        return bar

    def _build_views(self) -> QSplitter:
        splitter = QSplitter(Qt.Orientation.Vertical)
        self.table = QTableWidget(0, 5)
        self.table.setHorizontalHeaderLabels(["位置", "状态", "原文件", "对比文件", "说明"])
        self.table.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)
        self.table.horizontalHeader().setSectionResizeMode(3, QHeaderView.ResizeMode.Stretch)
        self.table.horizontalHeader().setSectionResizeMode(4, QHeaderView.ResizeMode.ResizeToContents)
        self.table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.table.verticalHeader().setVisible(False)
        self.table.itemSelectionChanged.connect(self._sync_detail_from_table)

        self.detail = QTextBrowser()
        self.detail.setOpenExternalLinks(False)
        self.detail.setPlaceholderText("选择上方条目可查看行内高亮详情。绿色为相同/新增，红色为删除，黄色为修改。")

        splitter.addWidget(self.table)
        splitter.addWidget(self.detail)
        splitter.setStretchFactor(0, 4)
        splitter.setStretchFactor(1, 2)
        splitter.setSizes([520, 220])
        return splitter

    def refresh_detection(self) -> None:
        detection = self.service.refresh()
        self._fill_engines(detection)
        self.status_label.setText(detection.status_text())

    def _fill_engines(self, detection: DetectionResult) -> None:
        current = self.engine_combo.currentData() or ENGINE_AUTO
        self.engine_combo.blockSignals(True)
        self.engine_combo.clear()
        for engine in detection.available_engines():
            self.engine_combo.addItem(ENGINE_LABELS_ZH.get(engine, engine), engine)
        index = self.engine_combo.findData(current)
        self.engine_combo.setCurrentIndex(index if index >= 0 else 0)
        self.engine_combo.blockSignals(False)
        self.service.engine = self.engine_combo.currentData() or ENGINE_AUTO

    def start_compare(self) -> None:
        path_a = self.drop_a.path
        path_b = self.drop_b.path
        if not path_a or not path_b:
            QMessageBox.warning(self, "提示", "请先选择原文件和对比文件。")
            return
        if not Path(path_a).exists() or not Path(path_b).exists():
            QMessageBox.warning(self, "提示", "所选文件不存在，请重新选择。")
            return
        if not is_supported(path_a) or not is_supported(path_b):
            QMessageBox.warning(self, "提示", "存在不支持的文件格式。请选择 Word、Excel、PPT 或 PDF 文件。")
            return

        self.service.engine = self.engine_combo.currentData() or ENGINE_AUTO
        self.compare_btn.setEnabled(False)
        self.status_label.setText("正在对比，请稍候…")

        self._thread = QThread()
        self._worker = CompareWorker(self.service, path_a, path_b)
        self._worker.moveToThread(self._thread)
        self._thread.started.connect(self._worker.run)
        self._worker.finished.connect(self._on_compare_finished)
        self._worker.failed.connect(self._on_compare_failed)
        self._worker.finished.connect(self._thread.quit)
        self._worker.failed.connect(self._thread.quit)
        self._thread.finished.connect(self._cleanup_thread)
        self._thread.start()

    @Slot(object)
    def _on_compare_finished(self, result: DiffResult) -> None:
        self.result = result
        self.compare_btn.setEnabled(True)
        self._update_summary(result)
        extra = ""
        if result.warnings:
            extra = "  ·  " + "；".join(result.warnings[:2])
        self.status_label.setText(
            f"{self.service.detection.status_text()}  ·  对比完成，相似度 {result.summary.similarity:.1f}%"
            + extra
        )
        self.apply_filter()
        if result.warnings:
            QMessageBox.information(self, "对比完成", "对比已完成。\n\n" + "\n".join(result.warnings[:5]))

    @Slot(str)
    def _on_compare_failed(self, message: str) -> None:
        self.compare_btn.setEnabled(True)
        self.status_label.setText(self.service.detection.status_text())
        QMessageBox.critical(self, "对比失败", message)

    def _cleanup_thread(self) -> None:
        if self._worker is not None:
            self._worker.deleteLater()
            self._worker = None
        if self._thread is not None:
            self._thread.deleteLater()
            self._thread = None

    def _update_summary(self, result: DiffResult) -> None:
        self.metric_labels["similarity"].setText(f"{result.summary.similarity:.1f}%")
        self.metric_labels["identical"].setText(str(result.summary.identical))
        self.metric_labels["modified"].setText(str(result.summary.modified))
        self.metric_labels["added"].setText(str(result.summary.added))
        self.metric_labels["deleted"].setText(str(result.summary.deleted))

    def apply_filter(self) -> None:
        if self.result is None:
            return
        mode = self.filter_combo.currentData()
        items = self.result.items
        if mode == "diff":
            items = [i for i in items if i.status != STATUS_IDENTICAL]
        elif mode == "same":
            items = [i for i in items if i.status == STATUS_IDENTICAL]
        self.visible_items = items
        self._fill_table(items)
        self.diff_cursor = -1
        if items:
            self.table.selectRow(0)
            self._show_detail(items[0])
            self.table.viewport().update()

    def _fill_table(self, items: list[DiffItem]) -> None:
        self.table.setRowCount(len(items))
        kind = self.result.kind if self.result else ""
        if kind == KIND_EXCEL:
            self.table.setHorizontalHeaderLabels(["工作表 / 单元格", "状态", "原文件值", "对比文件值", "说明"])
        elif kind == KIND_PPT:
            self.table.setHorizontalHeaderLabels(["幻灯片位置", "状态", "原文件", "对比文件", "说明"])
        else:
            self.table.setHorizontalHeaderLabels(["位置", "状态", "原文件", "对比文件", "说明"])

        for row, item in enumerate(items):
            values = [
                item.location,
                item.status_zh,
                item.left_text,
                item.right_text,
                _item_note(item),
            ]
            bg = STATUS_BG.get(item.status, QColor("#ffffff"))
            status_fg = STATUS_FG.get(item.status, ROW_FG)
            for col, value in enumerate(values):
                cell = QTableWidgetItem(value)
                cell.setBackground(bg)
                cell.setForeground(status_fg if col == 1 else ROW_FG)
                if col == 1:
                    font = QFont()
                    font.setBold(True)
                    cell.setFont(font)
                self.table.setItem(row, col, cell)
            self.table.setRowHeight(row, 48)

    def _sync_detail_from_table(self) -> None:
        rows = self.table.selectionModel().selectedRows()
        if not rows:
            return
        index = rows[0].row()
        if 0 <= index < len(self.visible_items):
            self._show_detail(self.visible_items[index])

    def _show_detail(self, item: DiffItem) -> None:
        left = _spans_to_html(item.left_spans, item.left_text)
        right = _spans_to_html(item.right_spans, item.right_text)
        html_doc = f"""
        <html><body style="font-family:'Microsoft YaHei',sans-serif; font-size:13px; color:#1f2933; background:#ffffff;">
        <h3 style="margin:0 0 8px 0; color:#035FA5;">{html.escape(item.location)} · {html.escape(item.status_zh)}</h3>
        <table width="100%" cellspacing="8">
          <tr>
            <td width="50%" valign="top" style="background:#f4f8fc; padding:10px; border-radius:8px; color:#1f2933;">
              <b>原文件</b><div style="white-space:pre-wrap; margin-top:6px;">{left or "（空）"}</div>
            </td>
            <td width="50%" valign="top" style="background:#f4f8fc; padding:10px; border-radius:8px; color:#1f2933;">
              <b>对比文件</b><div style="white-space:pre-wrap; margin-top:6px;">{right or "（空）"}</div>
            </td>
          </tr>
        </table>
        </body></html>
        """
        self.detail.setHtml(html_doc)

    def _diff_indices(self) -> list[int]:
        return [i for i, item in enumerate(self.visible_items) if item.status != STATUS_IDENTICAL]

    def _current_row(self) -> int:
        rows = self.table.selectionModel().selectedRows()
        if rows:
            return rows[0].row()
        return self.table.currentRow()

    def _jump_to_row(self, row: int) -> None:
        self.table.selectRow(row)
        item = self.table.item(row, 0)
        if item is not None:
            self.table.scrollToItem(item)
        if 0 <= row < len(self.visible_items):
            self._show_detail(self.visible_items[row])

    def goto_next_diff(self) -> None:
        indices = self._diff_indices()
        if not indices:
            QMessageBox.information(self, "提示", "当前列表中没有差异项。")
            return
        current = self._current_row()
        row = next((i for i in indices if i > current), indices[0])
        self.diff_cursor = indices.index(row)
        self._jump_to_row(row)

    def goto_prev_diff(self) -> None:
        indices = self._diff_indices()
        if not indices:
            QMessageBox.information(self, "提示", "当前列表中没有差异项。")
            return
        current = self._current_row()
        previous = [i for i in indices if i < current]
        row = previous[-1] if previous else indices[-1]
        self.diff_cursor = indices.index(row)
        self._jump_to_row(row)

    def export_html(self) -> None:
        if self.result is None:
            QMessageBox.information(self, "提示", "请先完成对比再导出报告。")
            return
        path, _ = QFileDialog.getSaveFileName(
            self,
            "导出 HTML 报告",
            "SNC-Diff-报告.html",
            "HTML 文件 (*.html)",
            options=_file_dialog_options(),
        )
        if not path:
            return
        try:
            self.service.export_html(self.result, path)
            QMessageBox.information(self, "导出成功", f"已保存：{path}")
        except Exception as exc:  # noqa: BLE001
            QMessageBox.critical(self, "导出失败", str(exc))

    def export_excel(self) -> None:
        if self.result is None:
            QMessageBox.information(self, "提示", "请先完成对比再导出报告。")
            return
        path, _ = QFileDialog.getSaveFileName(
            self,
            "导出 Excel 报告",
            "SNC-Diff-报告.xlsx",
            "Excel 文件 (*.xlsx)",
            options=_file_dialog_options(),
        )
        if not path:
            return
        try:
            self.service.export_excel(self.result, path)
            QMessageBox.information(self, "导出成功", f"已保存：{path}")
        except Exception as exc:  # noqa: BLE001
            QMessageBox.critical(self, "导出失败", str(exc))

    def open_native_compare(self) -> None:
        path_a = self.drop_a.path
        path_b = self.drop_b.path
        if not path_a or not path_b:
            QMessageBox.warning(self, "提示", "请先选择两个 Word 文档。")
            return
        try:
            output = self.service.native_compare(path_a, path_b)
            self.service.com_bridge.open_in_office(output, preferred_engine=self.service.engine)
            QMessageBox.information(self, "已打开", f"已生成并打开原生对比文件：\n{output}")
        except Exception as exc:  # noqa: BLE001
            QMessageBox.critical(self, "无法进行原生对比", str(exc))

    def _open_path(self, path: str) -> None:
        if not path:
            return
        try:
            self.service.engine = self.engine_combo.currentData() or ENGINE_AUTO
            self.service.com_bridge.open_in_office(path, preferred_engine=self.service.engine)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.critical(self, "无法打开文件", str(exc))


def _file_dialog_options() -> QFileDialog.Option:
    # Windows 使用系统原生对话框，中文系统会显示中文按钮；其他平台用 Qt 对话框便于加载翻译。
    if sys.platform == "win32":
        return QFileDialog.Option(0)
    return QFileDialog.Option.DontUseNativeDialog


def _style_button(button: QPushButton, role: str) -> None:
    button.setProperty("class", role)
    button.style().unpolish(button)
    button.style().polish(button)
    button.update()


def _item_note(item: DiffItem) -> str:
    if item.status == STATUS_IDENTICAL:
        return "内容一致"
    if item.status == STATUS_MODIFIED:
        return "内容已修改"
    if item.status == STATUS_ADDED:
        return "对比文件新增"
    if item.status == STATUS_DELETED:
        return "原文件有、对比文件无"
    return ""


def _spans_to_html(spans, fallback: str) -> str:
    if not spans:
        return html.escape(fallback or "")
    colors = {
        STATUS_IDENTICAL: "color:#1f2933;",
        STATUS_DELETED: "background:#ffcdd2; color:#b71c1c; text-decoration:line-through;",
        STATUS_ADDED: "background:#c8e6c9; color:#1b5e20;",
        STATUS_MODIFIED: "background:#ffe082; color:#8a5a00;",
    }
    parts = []
    for span in spans:
        style = colors.get(span.status, "")
        parts.append(f"<span style='{style}'>{html.escape(span.text)}</span>")
    return "".join(parts)
