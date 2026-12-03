"""Desktop UI. Honeywell 1470g USB Keyboard sends text + Enter to the scan input."""
from __future__ import annotations

from decimal import Decimal
from pathlib import Path
import os

from PySide6.QtCore import Qt, QTimer, QUrl
from PySide6.QtGui import QColor, QDesktopServices, QKeySequence, QPixmap, QShortcut
from PySide6.QtWidgets import (
    QAbstractItemView, QApplication, QCheckBox, QComboBox, QFileDialog, QFrame, QGridLayout,
    QHBoxLayout, QHeaderView, QInputDialog, QLabel, QLineEdit, QMainWindow,
    QMessageBox, QPushButton, QScrollArea, QSizePolicy, QTableWidget, QTableWidgetItem,
    QTabWidget, QVBoxLayout, QWidget,
)

from .reader import load_sn_list
from .report import export_report
from .storage import BoxScope, ScanResult, WarehouseDB, case_label, serial_status

STATUS_VI = {
    'ACCEPTED': 'HỢP LỆ', 'DUPLICATE': 'QUÉT TRÙNG',
    'WRONG_CASE': 'SAI KIỆN', 'UNKNOWN': 'NGOÀI DANH SÁCH',
    'WRONG_BOX': 'SAI HỘP',
    'INVALID': 'MÃ KHÔNG HỢP LỆ',
}
STATUS_COLORS = {
    'ACCEPTED': ('#E6F6EC', '#176A3B'),
    'DUPLICATE': ('#FFF1E0', '#8A4B00'),
    'WRONG_CASE': ('#FFF1E0', '#8A4B00'),
    'WRONG_BOX': ('#FFF1E0', '#8A4B00'),
    'UNKNOWN': ('#FCE8E6', '#9B2828'),
    'INVALID': ('#FCE8E6', '#9B2828'),
}


class WarehouseWindow(QMainWindow):
    def __init__(self) -> None:
        super().__init__()
        self.db = WarehouseDB()
        self.shipment_id: int | None = None
        self.active_box: BoxScope | None = None
        self.active_box_has_serials = False
        self.setWindowTitle('Huawei Warehouse Checker | Kiểm hàng bằng SN LIST')
        self.resize(1300, 860)
        self.setMinimumSize(990, 650)
        self._build_ui()
        self._load_shipments()
        QTimer.singleShot(200, self.focus_box_scan)

    def _build_ui(self) -> None:
        scroll = QScrollArea()
        scroll.setFrameShape(QFrame.Shape.NoFrame)
        scroll.setWidgetResizable(True)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        root = QWidget()
        root.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
        scroll.setWidget(root)
        self.setCentralWidget(scroll)
        layout = QVBoxLayout(root)
        layout.setContentsMargins(24, 20, 24, 14)
        layout.setSpacing(14)

        toolbar = QHBoxLayout()
        header = QVBoxLayout()
        logo = QPixmap(str(Path(__file__).resolve().parents[1] / 'logo-blue.png'))
        if not logo.isNull():
            logo_label = QLabel()
            logo_label.setPixmap(logo.scaledToHeight(26, Qt.TransformationMode.SmoothTransformation))
            header.addWidget(logo_label, alignment=Qt.AlignmentFlag.AlignLeft)
        title = QLabel('HUAWEI WAREHOUSE CHECKER')
        title.setObjectName('title')
        subtitle = QLabel('Kiểm theo hộp và serial · Lưu offline trên máy tính')
        subtitle.setObjectName('muted')
        header.addWidget(title)
        header.addWidget(subtitle)
        toolbar.addLayout(header, 1)
        self.btn_import = QPushButton('＋  Nạp Packing List')
        self.btn_import.setObjectName('primary')
        self.btn_import.clicked.connect(self.import_file)
        self.btn_report = QPushButton('Xuất báo cáo Excel')
        self.btn_report.clicked.connect(self.export_file)
        self.btn_folder = QPushButton('Thư mục dữ liệu')
        self.btn_folder.clicked.connect(self.open_data_folder)
        toolbar.addWidget(self.btn_import)
        toolbar.addWidget(self.btn_report)
        toolbar.addWidget(self.btn_folder)
        layout.addLayout(toolbar)

        selectors = QFrame()
        selectors.setObjectName('panel')
        select_layout = QGridLayout(selectors)
        select_layout.setContentsMargins(16, 12, 16, 12)
        select_layout.setSpacing(10)
        select_layout.addWidget(QLabel('Lô hàng đang kiểm'), 0, 0)
        select_layout.addWidget(QLabel('Lọc theo SITE và CASE NO.'), 0, 1)
        self.shipment_combo = QComboBox()
        self.shipment_combo.currentIndexChanged.connect(self.select_shipment)
        self.case_combo = QComboBox()
        self.case_combo.currentIndexChanged.connect(self.change_case)
        select_layout.addWidget(self.shipment_combo, 1, 0)
        select_layout.addWidget(self.case_combo, 1, 1)
        select_layout.setColumnStretch(0, 2)
        select_layout.setColumnStretch(1, 1)
        layout.addWidget(selectors)

        counters = QHBoxLayout()
        self.stat_labels = {}
        for key, label in [
            ('boxes', 'SỐ HỘP'), ('expected_serials', 'DÒNG S/N DỰ KIẾN'),
            ('received', 'S/N ĐÃ QUÉT'), ('missing', 'S/N CHƯA QUÉT'),
            ('abnormal', 'LƯỢT QUÉT BẤT THƯỜNG'),
        ]:
            frame = QFrame()
            frame.setObjectName('kpi')
            panel = QVBoxLayout(frame)
            panel.setContentsMargins(15, 11, 15, 11)
            value = QLabel('—')
            value.setObjectName('kpiValue')
            caption = QLabel(label)
            caption.setObjectName('kpiLabel')
            panel.addWidget(value)
            panel.addWidget(caption)
            counters.addWidget(frame, 1)
            self.stat_labels[key] = value
        scan_panel = QFrame()
        scan_panel.setObjectName('panel')
        scan_layout = QVBoxLayout(scan_panel)
        scan_layout.setContentsMargins(18, 14, 18, 16)
        scan_layout.setSpacing(7)
        self.box_info = QLabel()
        self.box_info.setObjectName('activeBox')
        self.box_info.setTextFormat(Qt.TextFormat.PlainText)
        self.box_info.setWordWrap(True)
        scan_layout.addWidget(self.box_info)
        self.box_progress = QLabel()
        self.box_progress.setObjectName('muted')
        self.box_progress.setTextFormat(Qt.TextFormat.PlainText)
        self.box_progress.setWordWrap(True)
        scan_layout.addWidget(self.box_progress)
        self.test_mode = QCheckBox('Chế độ THỬ MÁY QUÉT (hiển thị dữ liệu QR, không ghi nhận đã nhận)')
        self.test_mode.toggled.connect(self.change_test_mode)
        scan_layout.addWidget(self.test_mode)
        input_bar = QGridLayout()
        self.box_input = QLineEdit()
        self.box_input.setObjectName('scanInput')
        self.box_input.setPlaceholderText('Quét hoặc nhập mã hộp')
        self.box_input.returnPressed.connect(self.perform_box_scan)
        self.btn_box = QPushButton('F3 · Chuyển hộp')
        self.btn_box.clicked.connect(self.focus_box_scan)
        self.btn_no_box = QPushButton('Mở nhóm thiếu BOX NAME')
        self.btn_no_box.clicked.connect(self.open_no_box_group)
        self.scan_input = QLineEdit()
        self.scan_input.setObjectName('scanInput')
        self.scan_input.setPlaceholderText('Quét hoặc nhập S/N')
        self.scan_input.returnPressed.connect(self.perform_scan)
        self.btn_focus = QPushButton('F2 · Quét S/N')
        self.btn_focus.clicked.connect(self.focus_scan)
        input_bar.addWidget(QLabel('Box Number'), 0, 0)
        input_bar.addWidget(self.box_input, 0, 1)
        input_bar.addWidget(self.btn_box, 0, 2)
        input_bar.addWidget(QLabel('S/N'), 0, 3)
        input_bar.addWidget(self.scan_input, 0, 4)
        input_bar.addWidget(self.btn_focus, 0, 5)
        input_bar.addWidget(self.btn_no_box, 1, 1, 1, 2)
        input_bar.setColumnStretch(1, 1)
        input_bar.setColumnStretch(4, 1)
        scan_layout.addLayout(input_bar)
        self.feedback = QLabel('Chưa có mã quét. Hãy nạp file Excel để bắt đầu.')
        self.feedback.setObjectName('feedback')
        self.feedback.setTextFormat(Qt.TextFormat.PlainText)
        self.feedback.setWordWrap(True)
        self.feedback.setMinimumHeight(48)
        scan_layout.addWidget(self.feedback)
        scan_layout.addWidget(self.build_scan_item_card())
        layout.addWidget(scan_panel)
        layout.addLayout(counters)

        self.tabs = QTabWidget()
        self.history_table = self._table(['Thời gian', 'Kết quả', 'Mã quét nguyên văn', 'Hộp đang kiểm', 'Hộp dự kiến', 'Thông báo'])
        self.serial_table = self._table(['CASE', 'Part Number', 'HW SERIAL NO.', 'Box Name', 'Tình trạng', 'Thời điểm quét'])
        self.case_table = self._table(['SITE', 'CASE NO.', 'Dòng dữ liệu', 'SN dự kiến', 'Đã quét', 'Chưa quét',
                                       'Số dòng đã kiểm QTY / tổng'])
        self.box_table = self._table(['SITE', 'CASE NO.', 'BOX NAME', 'S/N đã quét / tổng', 'S/N chưa kiểm', 'S/N xác nhận thiếu',
                                      'Dòng đã kiểm QTY / tổng', 'Trạng thái'])
        self.quantity_table = self._table(['Thao tác', 'Dòng Excel', 'Part Number', 'Mô tả', 'S/N', 'UOM',
                                           'QTY dự kiến', 'QTY thực nhận', 'Trạng thái'])
        self.quantity_table.verticalHeader().setDefaultSectionSize(36)

        serial_page = QWidget()
        sp = QVBoxLayout(serial_page)
        sp.setContentsMargins(8, 10, 8, 7)
        self.search_input = QLineEdit()
        self.search_input.setPlaceholderText('Tìm serial hoặc part number trong hộp đang kiểm')
        self.search_input.textChanged.connect(self.refresh_serials)
        serial_actions = QHBoxLayout()
        serial_actions.addWidget(self.search_input, 1)
        self.btn_missing = QPushButton('Xác nhận thiếu S/N')
        self.btn_missing.clicked.connect(lambda: self.set_missing(True))
        self.btn_unmark = QPushButton('Bỏ xác nhận thiếu')
        self.btn_unmark.clicked.connect(lambda: self.set_missing(False))
        serial_actions.addWidget(self.btn_missing)
        serial_actions.addWidget(self.btn_unmark)
        sp.addLayout(serial_actions)
        sp.addWidget(self.serial_table)
        self.tabs.addTab(serial_page, 'S/N trong hộp')

        quantity_page = QWidget()
        qp = QVBoxLayout(quantity_page)
        qp.setContentsMargins(8, 10, 8, 7)
        qa = QHBoxLayout()
        self.quantity_hint = QLabel('Nếu đếm hoặc đo đủ, bấm Xác nhận đủ trên dòng đó. Nếu lệch, chọn dòng rồi nhập số lượng thực tế.')
        self.quantity_hint.setObjectName('muted')
        self.quantity_hint.setWordWrap(True)
        qa.addWidget(self.quantity_hint, 1)
        self.btn_qty = QPushButton('Nhập số lượng thực tế')
        self.btn_qty.clicked.connect(self.set_quantity)
        qa.addWidget(self.btn_qty)
        qp.addLayout(qa)
        qp.addWidget(self.quantity_table)
        self.quantity_page = quantity_page
        self.serial_page = serial_page
        self.tabs.addTab(quantity_page, 'Kiểm số lượng')
        self.tabs.addTab(self.box_table, 'Tiến độ theo hộp')
        self.tabs.addTab(self.case_table, 'Theo SITE và CASE')
        self.tabs.addTab(self.history_table, 'Lịch sử quét')
        layout.addWidget(self.tabs, 1)
        self.statusBar().showMessage('F2: Quét S/N  ·  F3: Quét Box Number  ·  Esc: Hủy chuyển hộp')
        for key, callback in [('F2', self.focus_scan), ('F3', self.focus_box_scan), ('Esc', self.cancel_box_switch)]:
            shortcut = QShortcut(QKeySequence(key), self)
            shortcut.activated.connect(callback)

    @staticmethod
    def _table(headers: list[str]) -> QTableWidget:
        table = QTableWidget()
        table.setColumnCount(len(headers))
        table.setHorizontalHeaderLabels(headers)
        table.horizontalHeader().setStretchLastSection(True)
        table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        table.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        table.setAlternatingRowColors(True)
        table.setShowGrid(False)
        table.verticalHeader().setVisible(False)
        table.setWordWrap(False)
        table.setSortingEnabled(False)
        return table

    @staticmethod
    def _fill_table(table: QTableWidget, data: list[tuple]) -> None:
        table.setUpdatesEnabled(False)
        table.setRowCount(len(data))
        for row_idx, values in enumerate(data):
            for col_idx, value in enumerate(values):
                item = QTableWidgetItem('' if value is None else str(value))
                item.setToolTip('' if value is None else str(value))
                table.setItem(row_idx, col_idx, item)
        table.setUpdatesEnabled(True)

    def _load_shipments(self, target_id: int | None = None) -> None:
        self.shipment_combo.blockSignals(True)
        self.shipment_combo.clear()
        for row in self.db.shipments():
            name = row['file_name']
            if row['packing_no'] != Path(name).stem:
                name = f"{row['packing_no']} · {name}"
            self.shipment_combo.addItem(name, row['id'])
        if target_id:
            index = self.shipment_combo.findData(target_id)
            if index >= 0:
                self.shipment_combo.setCurrentIndex(index)
        self.shipment_combo.blockSignals(False)
        self.select_shipment()

    def select_shipment(self, *_args) -> None:
        self.shipment_id = self.shipment_combo.currentData()
        self.active_box = None
        self.active_box_has_serials = False
        self.show_scan_item(None)
        self.box_input.clear()
        self.scan_input.clear()
        self.search_input.clear()
        self.case_combo.blockSignals(True)
        self.case_combo.clear()
        self.case_combo.addItem('Tất cả kiện', None)
        if self.shipment_id is not None:
            for case in self.db.cases(self.shipment_id):
                self.case_combo.addItem(case_label(case['site'], case['case_no']), (case['site'], case['case_no']))
        self.case_combo.blockSignals(False)
        self.tabs.setCurrentWidget(self.box_table)
        self._feedback('TEST', 'Quét Box Number để bắt đầu kiểm hộp.' if self.shipment_id is not None
                       else 'Hãy nạp Packing List để bắt đầu.')
        self.refresh_all()
        self.focus_box_scan()

    def change_case(self, *_args) -> None:
        self.refresh_cases()
        self.update_scan_controls()
        self.focus_box_scan()

    def update_scan_controls(self) -> None:
        testing = self.test_mode.isChecked()
        can_open = self.shipment_id is not None
        self.box_input.setEnabled(can_open or testing)
        self.btn_box.setEnabled(can_open or testing)
        can_scan = testing or self.active_box_has_serials
        self.scan_input.setEnabled(can_scan)
        self.btn_focus.setEnabled(can_scan)
        self.btn_missing.setEnabled(self.active_box_has_serials and not testing)
        self.btn_unmark.setEnabled(self.active_box_has_serials and not testing)
        self.btn_qty.setEnabled(self.active_box is not None and not testing and self.quantity_table.rowCount() > 0)
        self.quantity_table.setEnabled(not testing)
        site, case_no = self.case_combo.currentData() or (None, None)
        has_no_box_group = can_open and case_no is not None and bool(
            self.db.find_boxes(self.shipment_id, '', case_no, site=site))
        self.btn_no_box.setVisible(has_no_box_group)
        self.btn_no_box.setEnabled(not testing)

    def change_test_mode(self, enabled: bool) -> None:
        self.show_scan_item(None)
        self.box_input.clear()
        self.scan_input.clear()
        self.update_scan_controls()
        if enabled:
            self._feedback('TEST', 'Chế độ thử: dùng F3 cho Box Number hoặc F2 cho S/N.')
        elif self.active_box:
            self._feedback('TEST', f'Tiếp tục kiểm hộp {self.active_box.label}.')
            self.focus_scan()
        else:
            self._feedback('TEST', 'Quét Box Number để bắt đầu kiểm hộp.')
            self.focus_box_scan()

    def focus_box_scan(self) -> None:
        if self.box_input.isEnabled():
            self.scan_input.clear()
            self.box_input.setFocus(Qt.FocusReason.ShortcutFocusReason)
            self.box_input.selectAll()

    def cancel_box_switch(self) -> None:
        self.box_input.clear()
        if self.active_box:
            self._feedback('TEST', f'Tiếp tục kiểm hộp {self.active_box.label}.')
        self.focus_scan()

    def perform_box_scan(self) -> None:
        raw = self.box_input.text()
        self.box_input.clear()
        if not raw:
            return
        if self.test_mode.isChecked():
            self._feedback('TEST', f'THỬ MÁY QUÉT (không lưu)\nBox Number nguyên văn: {raw}')
            return
        if self.shipment_id is None:
            return
        site, case_no = self.case_combo.currentData() or (None, None)
        matches = self.db.find_boxes(self.shipment_id, raw, case_no, site=site)
        if len(matches) == 1:
            self.activate_box(matches[0])
            return
        if matches:
            cases = ', '.join(box.case_label for box in matches)
            message = f'Mã hộp {raw} có ở {cases}. Hãy chọn đúng SITE và CASE NO. rồi quét lại.'
        elif case_no is not None and self.db.find_boxes(self.shipment_id, raw):
            message = f'Mã hộp {raw} thuộc nhóm khác. Hãy đổi bộ lọc SITE và CASE NO. hoặc chọn Tất cả kiện.'
        else:
            message = f'Không tìm thấy Box Number {raw} trong lô này.'
        self._feedback('UNKNOWN', message)
        self._beep(False)
        self.focus_box_scan()

    def open_no_box_group(self) -> None:
        site, case_no = self.case_combo.currentData() or (None, None)
        if not self.test_mode.isChecked() and self.shipment_id is not None and case_no is not None:
            self.activate_box(BoxScope(case_no, '', site))

    def activate_box(self, box: BoxScope) -> None:
        try:
            self.db.open_box(self.shipment_id, box)
        except Exception as exc:
            QMessageBox.critical(self, 'Không thể mở hộp', str(exc))
            return
        self.active_box = box
        self.show_scan_item(None)
        self.box_input.clear()
        self.scan_input.clear()
        self.search_input.clear()
        self.refresh_all()
        for table in (self.serial_table, self.quantity_table):
            table.clearSelection()
            table.setCurrentCell(-1, -1)
        self.tabs.setCurrentWidget(self.serial_page if self.active_box_has_serials else self.quantity_page)
        self._feedback('ACCEPTED', f'Đã mở hộp {box.label} · {box.case_label}.')
        self.focus_scan()

    def import_file(self) -> None:
        sample_dir = Path(__file__).resolve().parent.parent / 'sample_data'
        path, _ = QFileDialog.getOpenFileName(
            self, 'Chọn file Packing List Huawei', str(sample_dir if sample_dir.exists() else Path.home()),
            'Excel files (*.xls *.xlsx)')
        if not path:
            return
        QApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
        try:
            parsed = load_sn_list(path)
            shipment_id, new = self.db.import_shipment(path, parsed)
        except Exception as exc:
            QMessageBox.critical(self, 'Không thể nhập dữ liệu', str(exc))
            return
        finally:
            QApplication.restoreOverrideCursor()
        self._load_shipments(shipment_id)
        info = (f"{'Đã nhập mới' if new else 'Đã mở lô có sẵn (giữ nguyên kết quả quét)'}: {parsed.packing_no}\n"
                f"{parsed.box_count} hộp | {parsed.serial_count} dòng có S/N | "
                f"{parsed.nonserial_count} dòng không có SN")
        if parsed.warnings:
            info += '\n\nCảnh báo dữ liệu:\n' + '\n'.join(parsed.warnings[:8])
            if len(parsed.warnings) > 8:
                info += f'\n... và {len(parsed.warnings)-8} cảnh báo khác.'
        QMessageBox.information(self, 'Import thành công', info)
        self.focus_scan()

    def perform_scan(self) -> None:
        raw = self.scan_input.text()
        self.scan_input.clear()
        if self.test_mode.isChecked():
            if raw:
                self._feedback('TEST', f'THỬ MÁY QUÉT (không lưu)\nMã quét nguyên văn: {raw}')
            self.focus_scan()
            return
        if self.shipment_id is None or self.active_box is None or not self.active_box_has_serials:
            self.show_scan_item(None)
            self._feedback('INVALID', 'Hãy mở hộp có S/N trước khi quét.')
            self.focus_scan()
            return
        if not raw:
            self.focus_scan()
            return
        try:
            result = self.db.scan(self.shipment_id, raw, box=self.active_box)
        except Exception as exc:
            self.show_scan_item(None)
            QMessageBox.critical(self, 'Lỗi lưu dữ liệu', f'{exc}\n\nHãy kiểm tra file cơ sở dữ liệu và dung lượng ổ đĩa.')
            return
        self.show_scan_item(result)
        heading = f"{STATUS_VI.get(result.status, result.status)} | {result.serial}"
        message = result.message
        if result.status == 'ACCEPTED':
            message = 'Chờ kiểm số lượng thực nhận.' if result.quantity_item_id is not None else ''
        self._feedback(result.status, f'{heading}\n{message}' if message else heading)
        self._beep(result.status == 'ACCEPTED')
        if result.quantity_item_id is not None and self.prompt_quantity(result.quantity_item_id):
            self._feedback(result.status, f'{STATUS_VI[result.status]} | {result.serial}\nĐã lưu số lượng thực nhận.')
        self.refresh_all()
        self.focus_scan()

    def build_scan_item_card(self) -> QFrame:
        self.scan_item_card = QFrame()
        self.scan_item_card.setObjectName('scanItemCard')
        card = QVBoxLayout(self.scan_item_card)
        card.setContentsMargins(16, 10, 16, 12)
        card.setSpacing(5)

        title = QLabel('Tên hàng')
        title.setObjectName('scanFieldLabel')
        card.addWidget(title)
        self.scan_item_name = QLabel()
        self.scan_item_name.setObjectName('scanItemName')
        self.scan_item_name.setTextFormat(Qt.TextFormat.PlainText)
        self.scan_item_name.setWordWrap(True)
        card.addWidget(self.scan_item_name)

        fields = QGridLayout()
        fields.setHorizontalSpacing(18)
        fields.setVerticalSpacing(8)
        self.scan_item_fields: dict[str, QLabel] = {}
        for index, (key, caption) in enumerate((
            ('part_no', 'Part Number'), ('quantity', 'QTY dự kiến'), ('site', 'SITE'),
            ('box_name', 'Box Name'), ('case_no', 'CASE NO.'), ('ctn_no', 'CTNNO.'),
        )):
            field = QVBoxLayout()
            field.setSpacing(2)
            label = QLabel(caption)
            label.setObjectName('scanFieldLabel')
            value = QLabel()
            value.setObjectName('scanFieldValue')
            value.setTextFormat(Qt.TextFormat.PlainText)
            value.setWordWrap(True)
            self.scan_item_fields[key] = value
            field.addWidget(label)
            field.addWidget(value)
            row, column = divmod(index, 3)
            fields.addLayout(field, row, column, Qt.AlignmentFlag.AlignTop)
            fields.setColumnStretch(column, 1)
        card.addLayout(fields)
        self.scan_item_card.hide()
        return self.scan_item_card

    def show_scan_item(self, result: ScanResult | None) -> None:
        if result is None or result.expected_qty is None:
            self.scan_item_card.hide()
            self.scan_item_name.clear()
            for field in self.scan_item_fields.values():
                field.clear()
            return
        self.scan_item_name.setText(result.description or 'Chưa có mô tả trong Excel')
        details = {
            'part_no': result.part_no,
            'quantity': f'{result.expected_qty} {result.uom}'.rstrip(),
            'site': result.site,
            'box_name': result.box_name,
            'case_no': result.case_no,
            'ctn_no': result.ctn_no,
        }
        for key, value in details.items():
            self.scan_item_fields[key].setText(value or '—')
        self.scan_item_card.show()

    @staticmethod
    def _beep(success: bool) -> None:
        try:
            if os.name == 'nt':
                import winsound
                winsound.Beep(920 if success else 480, 90 if success else 180)
            else:
                QApplication.beep()
        except (RuntimeError, OSError, ImportError):
            pass

    def _feedback(self, status: str, text: str) -> None:
        bg, fg = STATUS_COLORS.get(status, ('#EAF0F5', '#23415A'))
        self.feedback.setText(text)
        self.feedback.setStyleSheet(
            f'QLabel#feedback {{ background: {bg}; color: {fg}; border-radius: 7px; '
            'padding: 10px 12px; font-size: 12pt; font-weight: 700; }')

    def focus_scan(self) -> None:
        if self.scan_input.isEnabled():
            self.scan_input.setFocus(Qt.FocusReason.ShortcutFocusReason)
        elif self.active_box:
            self.tabs.setCurrentWidget(self.quantity_page)
            self.quantity_table.setFocus(Qt.FocusReason.ShortcutFocusReason)
        else:
            self.focus_box_scan()

    def refresh_all(self) -> None:
        self.refresh_summary()
        self.refresh_history()
        self.refresh_cases()
        self.refresh_serials()
        self.refresh_quantities()
        self.refresh_boxes()
        self.update_scan_controls()

    def refresh_summary(self) -> None:
        stats = self.db.summary(self.shipment_id) if self.shipment_id is not None else {}
        for key, label in self.stat_labels.items():
            label.setText(f"{stats[key]:,}" if key in stats else '—')

    def refresh_history(self) -> None:
        if self.shipment_id is None:
            self.history_table.setRowCount(0)
            return
        logs = self.db.scan_history(self.shipment_id)
        data = [(x['scanned_at'].replace('T', ' '), STATUS_VI.get(x['status'], x['status']),
                 x['raw_payload'], x['selected_box'], x['actual_box'], x['message']) for x in logs]
        self._fill_table(self.history_table, data)
        self.history_table.setColumnWidth(0, 205)
        self.history_table.setColumnWidth(1, 155)
        self.history_table.setColumnWidth(2, 325)
        self.history_table.setColumnWidth(3, 150)
        self.history_table.setColumnWidth(4, 150)
        for r, record in enumerate(logs):
            status = record['status']
            if status in STATUS_COLORS:
                _, fg = STATUS_COLORS[status]
                self.history_table.item(r, 1).setForeground(QColor(fg))

    def refresh_cases(self) -> None:
        if self.shipment_id is None:
            self.case_table.setRowCount(0)
            return
        cases = self.db.cases(self.shipment_id)
        selected = self.case_combo.currentData()
        data = [(x['site'] or '—', x['case_no'], x['lines'], x['expected'] or 0, x['received'] or 0,
                 (x['expected'] or 0)-(x['received'] or 0),
                 f"{x['checked_rows']} / {x['quantity_rows']}") for x in cases
                if selected is None or selected == (x['site'], x['case_no'])]
        self._fill_table(self.case_table, data)
        for idx, width in enumerate((115, 120, 125, 125, 125, 125)):
            self.case_table.setColumnWidth(idx, width)
        # Refresh text without rebuilding the case selector (preserves active mode).
        self.case_combo.blockSignals(True)
        by_case = {(row['site'], row['case_no']): row for row in cases}
        for i in range(1, self.case_combo.count()):
            row = by_case.get(self.case_combo.itemData(i))
            if row:
                label = case_label(row['site'], row['case_no'])
                self.case_combo.setItemText(i, f"{label}  ·  SN {row['received'] or 0}/{row['expected'] or 0}")
        self.case_combo.blockSignals(False)

    def refresh_boxes(self) -> None:
        boxes = self.db.boxes(self.shipment_id) if self.shipment_id is not None else []
        self._fill_table(self.box_table, [
            (p.box.site or '—', p.box.case_no, p.box.label, f'{p.scanned} / {p.serials}', p.pending_serials, p.confirmed_missing,
             f'{p.quantity_checked} / {p.quantity_rows}', p.status) for p in boxes
        ])
        for col, width in enumerate((70, 90, 165, 137, 110, 132, 150)):
            self.box_table.setColumnWidth(col, width)
        active = next((progress for progress in boxes if progress.box == self.active_box), None)
        self.active_box_has_serials = bool(active and active.serials)
        if active:
            self.box_info.setText(
                f"HỘP ĐANG KIỂM · Box Name {active.box.label} · SITE {active.box.site or '—'} · CASE {active.box.case_no}"
            )
            self.box_progress.setText(
                f'{active.status} · '
                f'S/N đã quét {active.scanned}/{active.serials} · Chưa kiểm {active.pending_serials} · '
                f'Xác nhận thiếu {active.confirmed_missing} · Dòng đã kiểm QTY '
                f'{active.quantity_checked}/{active.quantity_rows} · Lệch QTY {active.quantity_discrepancies}'
            )
        else:
            self.box_info.setText('Chưa mở hộp. Dùng F3 để quét Box Number.')
            self.box_progress.clear()
        self.box_progress.setVisible(active is not None)

    def refresh_serials(self, *_args) -> None:
        if self.shipment_id is None or self.active_box is None:
            self.serial_table.setRowCount(0)
            return
        query = self.search_input.text().strip().casefold()
        items = [x for x in self.db.serials(self.shipment_id, self.active_box)
                 if not query or any(query in x[k].casefold() for k in ('serial', 'part_no', 'description'))]
        rows = [(x['case_no'], x['part_no'], x['serial'], x['box_name'],
                 serial_status(x), x['received_at'] or '') for x in items]
        self._fill_table(self.serial_table, rows)
        for idx, width in enumerate((85, 140, 240, 155, 215)):
            self.serial_table.setColumnWidth(idx,width)
        for idx, row in enumerate(rows):
            self.serial_table.item(idx, 0).setData(Qt.ItemDataRole.UserRole, items[idx]['id'])
            self.serial_table.item(idx, 4).setForeground(QColor('#176A3B' if row[4] == 'ĐÃ QUÉT' else '#A65511'))

    def set_missing(self, missing: bool) -> None:
        if self.shipment_id is None or self.active_box is None or self.test_mode.isChecked():
            return
        row = self.serial_table.currentRow()
        row_item = self.serial_table.item(row, 0)
        if row_item is None:
            QMessageBox.information(self, 'Chọn S/N', 'Hãy chọn một dòng S/N trong hộp đang kiểm.')
            return
        if missing:
            status = self.serial_table.item(row, 4).text()
            if status != 'CHƯA KIỂM':
                QMessageBox.information(self, 'Xác nhận thiếu', 'Hãy chọn một S/N có trạng thái CHƯA KIỂM.')
                return
            serial = self.serial_table.item(row, 2).text()
            answer = QMessageBox.question(self, 'Xác nhận thiếu S/N',
                                          f'Xác nhận đã kiểm thực tế và thiếu S/N {serial}?',
                                          QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                                          QMessageBox.StandardButton.No)
            if answer != QMessageBox.StandardButton.Yes:
                return
        try:
            self.db.set_serial_missing(self.shipment_id, row_item.data(Qt.ItemDataRole.UserRole),
                                       self.active_box, missing)
        except Exception as exc:
            QMessageBox.warning(self, 'Không thể cập nhật', str(exc))
            return
        self.refresh_all()
        self.focus_scan()

    def refresh_quantities(self) -> None:
        if self.shipment_id is None or self.active_box is None:
            self.quantity_table.setRowCount(0)
            return
        rows = self.db.quantity_items(self.shipment_id, self.active_box)
        data = []
        for x in rows:
            actual = x['actual_qty']
            if actual is None:
                status = 'CHƯA KIỂM'
            elif Decimal(actual) == Decimal(x['expected_qty']):
                status = 'KHỚP'
            else:
                status = 'CHÊNH LỆCH'
            data.append((None, x['source_row'], x['part_no'], x['description'], x['serial'], x['uom'] or '—',
                         x['expected_qty'], actual if actual is not None else '—', status))
        self._fill_table(self.quantity_table, data)
        for col, width in enumerate((118, 85, 135, 190, 150, 58, 95, 105)):
            self.quantity_table.setColumnWidth(col, width)
        for idx, record in enumerate(rows):
            self.quantity_table.item(idx, 1).setData(Qt.ItemDataRole.UserRole, record['id'])
            matches = data[idx][-1] == 'KHỚP'
            self.quantity_table.item(idx, 8).setForeground(QColor('#176A3B' if matches else '#A65511'))
            confirm = QPushButton('Xác nhận đủ')
            confirm.setObjectName('quantityConfirm')
            confirm.setEnabled(not matches)
            quantity = f"{record['expected_qty']} {record['uom']}".rstrip()
            confirm.setToolTip(f"Ghi nhận thực nhận {quantity} cho dòng Excel {record['source_row']}.")
            confirm.clicked.connect(
                lambda _checked, item_id=record['id'], expected=record['expected_qty'], source_row=record['source_row']:
                self.confirm_full_quantity(item_id, expected, source_row)
            )
            self.quantity_table.setCellWidget(idx, 0, confirm)

    def confirm_full_quantity(self, item_id: int, expected_qty: str, source_row: int) -> None:
        if self.shipment_id is None or self.active_box is None or self.test_mode.isChecked():
            return
        try:
            self.db.set_actual_qty(self.shipment_id, item_id, expected_qty, box=self.active_box)
        except Exception as exc:
            QMessageBox.critical(self, 'Lỗi lưu số lượng', str(exc))
            return
        self.refresh_all()
        self._feedback('ACCEPTED', f'Đã xác nhận đủ số lượng cho dòng Excel {source_row}.')
        self.quantity_table.setFocus(Qt.FocusReason.OtherFocusReason)

    def set_quantity(self) -> None:
        if self.shipment_id is None or self.active_box is None or self.test_mode.isChecked():
            return
        row = self.quantity_table.currentRow()
        if row < 0:
            QMessageBox.information(self, 'Chọn vật tư', 'Chọn một dòng vật tư trong bảng để nhập số lượng thực tế.')
            return
        item = self.quantity_table.item(row, 1)
        if item is None:
            return
        if self.prompt_quantity(item.data(Qt.ItemDataRole.UserRole)):
            self.refresh_all()
        self.quantity_table.setFocus(Qt.FocusReason.OtherFocusReason)

    def prompt_quantity(self, item_id: int) -> bool:
        shipment_id, box = self.shipment_id, self.active_box
        if shipment_id is None or box is None:
            return False
        item = next((row for row in self.db.quantity_items(shipment_id, box) if row['id'] == item_id), None)
        if item is None:
            return False
        unit = f" {item['uom']}" if item['uom'] else ''
        context = f"Hộp {box.label} · {box.case_label} · Dòng Excel {item['source_row']} · Part {item['part_no']}"
        if item['serial']:
            context += f"\nS/N {item['serial']}"
        if item['description']:
            context += f"\nTên hàng · {item['description']}"
        prompt = f"{context}\nQTY dự kiến {item['expected_qty']}{unit}\nNhập số lượng thực nhận:"
        entered = item['actual_qty'] or ''
        while True:
            entered, ok = QInputDialog.getText(self, 'Số lượng thực nhận', prompt, text=entered)
            if not ok:
                return False
            try:
                self.db.set_actual_qty(shipment_id, item_id, entered, box=box)
            except ValueError as exc:
                QMessageBox.warning(self, 'Số lượng không hợp lệ', str(exc))
            except Exception as exc:
                QMessageBox.critical(self, 'Lỗi lưu số lượng', str(exc))
                return False
            else:
                return True

    def export_file(self) -> None:
        if self.shipment_id is None:
            QMessageBox.warning(self,'Chưa có dữ liệu','Hãy nạp Packing List trước.')
            return
        info = self.db.shipment(self.shipment_id)
        default = f"Bao_cao_kiem_hang_{info['packing_no']}.xlsx"
        path, _ = QFileDialog.getSaveFileName(self,'Lưu báo cáo kiểm hàng',str(Path.home() / default),
                                               'Excel workbook (*.xlsx)')
        if not path:
            return
        if not path.lower().endswith('.xlsx'):
            path += '.xlsx'
        try:
            export_report(self.db,self.shipment_id,path)
        except PermissionError:
            QMessageBox.critical(self,'Không thể lưu','File báo cáo có thể đang mở trong Excel. Hãy đóng file rồi thử lại.')
            return
        except Exception as exc:
            QMessageBox.critical(self,'Không thể xuất báo cáo',str(exc))
            return
        QMessageBox.information(self,'Xuất thành công',f'Đã xuất báo cáo:\n{path}')
        self.focus_scan()

    def open_data_folder(self) -> None:
        QDesktopServices.openUrl(QUrl.fromLocalFile(str(self.db.db_path.parent)))
        self.focus_scan()

    def closeEvent(self, event) -> None:
        self.db.close()
        event.accept()


APP_STYLE = '''
QMainWindow, QWidget { background: #F5F8FC; color: #23364A; font-family: 'Segoe UI'; font-size: 10pt; }
QLabel#title { font-size: 20pt; font-weight: 750; color: #12314F; }
QLabel#muted { color: #697A8E; font-size: 9pt; }
QLabel#sectionTitle { font-size: 11pt; font-weight: 750; color: #1D3B58; }
QFrame#panel QLabel#activeBox { background: #E8F1FA; color: #153A61; border-radius: 6px; padding: 6px 10px; font-weight: 700; }
QFrame#scanItemCard { background: #F1F6FC; border: 1px solid #CEDDED; border-radius: 8px; }
QLabel#scanItemName { font-size: 20pt; font-weight: 700; color: #12314F; }
QLabel#scanFieldLabel { font-size: 10pt; font-weight: 600; color: #466078; }
QLabel#scanFieldValue { font-size: 15pt; font-weight: 650; color: #173753; }
QLabel#kpiValue { font-size: 24pt; font-weight: 750; color: #153A61; }
QLabel#kpiLabel { font-size: 8pt; font-weight: 600; color: #718396; }
QFrame#panel, QFrame#kpi { background: white; border: 1px solid #DDE6F0; border-radius: 11px; }
QFrame#panel QLabel, QFrame#kpi QLabel { background: transparent; border: none; }
QPushButton { background: white; border: 1px solid #CEDAE6; border-radius: 7px; padding: 9px 14px; font-weight: 600; }
QPushButton:hover { background: #EDF4FA; border-color: #8EAACA; }
QPushButton#quantityConfirm { padding: 4px 8px; }
QPushButton#quantityConfirm:disabled { color: #718396; }
QPushButton#primary { background: #195B96; color: white; border-color: #195B96; }
QPushButton#primary:hover { background: #124A7C; }
QLineEdit, QComboBox { background: white; border: 1px solid #CFDCE8; border-radius: 7px; padding: 8px 10px; selection-background-color: #1C68A9; }
QLineEdit:focus, QComboBox:focus { border: 2px solid #277EC4; }
QLineEdit#scanInput { font-size: 13pt; font-weight: 600; min-height: 33px; }
QLabel#feedback { background: #EAF0F5; color: #23415A; border-radius: 7px; padding: 10px 12px; font-weight: 600; }
QTabWidget::pane { background: white; border: 1px solid #DBE5EF; border-radius: 7px; }
QTabBar::tab { background: #E9F0F7; border: 1px solid #D8E2ED; border-bottom: none; padding: 10px 15px; margin-right: 3px; }
QTabBar::tab:selected { background: white; color: #155A99; font-weight: 700; }
QTableWidget { background: white; alternate-background-color: #F7FAFD; border: none; color: #304356; gridline-color: #E8EDF3; }
QTableWidget::item:selected { background: #D8EAF9; color: #183B5C; }
QHeaderView::section { background: #EBF1F7; color: #2E4E69; padding: 8px 7px; border: none; border-right: 1px solid #DCE5EE; font-weight: 700; }
QStatusBar { background: #E7EFF7; color: #4B657B; }
'''
