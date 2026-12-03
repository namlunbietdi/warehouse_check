import os
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

from openpyxl import Workbook
from PySide6.QtCore import Qt
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication

from warehouse_checker import ui
from warehouse_checker.reader import load_sn_list
from warehouse_checker.storage import WarehouseDB


class ScanDisplayTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        with patch.dict(os.environ, {'QT_QPA_PLATFORM': 'offscreen'}):
            cls.app = QApplication.instance() or QApplication([])

    @staticmethod
    def scan(widget, code):
        widget.setText(code)
        QTest.keyClick(widget, Qt.Key.Key_Return)

    def test_active_box_stays_visible_and_item_details_follow_each_serial(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        folder = Path(temp.name)
        source = folder / 'sample.xlsx'
        book = Workbook()
        sheet = book.active
        sheet.title = 'SN LIST'
        sheet.append(['SITE', 'CASE NO.', 'BOX NAME', 'PART NUMBER', 'DESCRIPTION', 'QTY', 'HW SERIAL NO.', 'UOM', 'CTNNO.'])
        sheet.append(['BN', 1, 'BOX-BN', 'PART-A', 'Nguồn điện', 1, 'SERIAL-A', 'PCS', 'CTN-A'])
        sheet.append(['LC', 1, 'BOX-LC', 'PART-B', 'Bo mạch', 0.6, 'SERIAL-B', 'SET', 'CTN-B'])
        book.save(source)
        book.close()

        db = WarehouseDB(folder / 'test.db')
        self.addCleanup(db.close)
        shipment_id, _ = db.import_shipment(source, load_sn_list(source))
        with patch.object(ui, 'WarehouseDB', return_value=db):
            window = ui.WarehouseWindow()
        self.addCleanup(window.close)
        window.show()

        with patch.object(window, '_beep'):
            self.scan(window.box_input, 'BOX-BN')
            active_box = window.box_info.text()
            self.assertIn('Box Name BOX-BN', active_box)
            self.assertIn('SITE BN', active_box)

            self.scan(window.scan_input, 'SERIAL-A')
            self.assertEqual(window.box_info.text(), active_box)
            self.assertTrue(window.scan_item_card.isVisible())
            self.assertIn('Nguồn điện', window.scan_item_name.text())
            self.assertEqual(window.scan_item_fields['part_no'].text(), 'PART-A')
            self.assertEqual(window.scan_item_fields['quantity'].text(), '1 PCS')
            self.assertEqual(window.scan_item_fields['ctn_no'].text(), 'CTN-A')

            self.scan(window.scan_input, 'SERIAL-B')
            self.assertEqual(window.box_info.text(), active_box)
            self.assertIn('SAI HỘP', window.feedback.text())
            self.assertIn('Bo mạch', window.scan_item_name.text())
            self.assertEqual(window.scan_item_fields['site'].text(), 'LC')
            self.assertEqual(db.summary(shipment_id)['received'], 1)

            self.scan(window.scan_input, 'UNKNOWN')
            self.assertEqual(window.box_info.text(), active_box)
            self.assertTrue(window.scan_item_card.isHidden())
            self.assertEqual(window.scan_item_name.text(), '')

            self.scan(window.box_input, 'BOX-LC')
            with patch.object(ui.QInputDialog, 'getText', return_value=('0.6', True)) as prompt:
                self.scan(window.scan_input, 'SERIAL-B')
            self.assertIn('Bo mạch', prompt.call_args.args[2])
            self.assertIn('Bo mạch', window.scan_item_name.text())
            self.assertEqual(window.scan_item_fields['quantity'].text(), '0.6 SET')
            self.assertIn('SITE LC', window.box_info.text())
            self.assertEqual(db.summary(shipment_id)['qty_checked'], 1)
