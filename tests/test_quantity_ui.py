import os
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

from openpyxl import Workbook
from PySide6.QtWidgets import QApplication

from warehouse_checker import ui
from warehouse_checker.reader import load_sn_list
from warehouse_checker.storage import BoxScope, WarehouseDB


class QuantityTableTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        with patch.dict(os.environ, {'QT_QPA_PLATFORM': 'offscreen'}):
            cls.app = QApplication.instance() or QApplication([])

    def test_confirm_enough_updates_only_the_clicked_excel_row(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        folder = Path(temp.name)
        source = folder / 'sample.xlsx'
        book = Workbook()
        sheet = book.active
        sheet.title = 'SN LIST'
        sheet.append(['CASE NO.', 'PART NUMBER', 'QTY', 'HW SERIAL NO.', 'BOX NAME', 'UOM'])
        sheet.append([1, 'PART-A', 1, None, 'BOX-A', 'PCS'])
        sheet.append([1, 'PART-A', 100, None, 'BOX-A', 'PCS'])
        sheet.append([2, 'PART-A', 200, None, 'BOX-B', 'PCS'])
        book.save(source)
        book.close()

        db = WarehouseDB(folder / 'test.db')
        self.addCleanup(db.close)
        shipment_id, _ = db.import_shipment(source, load_sn_list(source))
        box = BoxScope('1', 'BOX-A')
        with patch.object(ui, 'WarehouseDB', return_value=db):
            window = ui.WarehouseWindow()
        self.addCleanup(window.close)
        window.box_input.setText(box.box_name)
        window.perform_box_scan()
        self.assertEqual(window.tabs.currentWidget(), window.quantity_page)

        window.quantity_table.selectRow(0)
        window.test_mode.setChecked(True)
        confirm = window.quantity_table.cellWidget(1, 0)
        self.assertFalse(confirm.isEnabled())
        confirm.click()
        self.assertEqual(db.summary(shipment_id)['qty_checked'], 0)

        window.test_mode.setChecked(False)
        confirm.click()
        self.assertEqual([row['actual_qty'] for row in db.quantity_items(shipment_id)],
                         [None, '100', None])
        self.assertFalse(window.quantity_table.cellWidget(1, 0).isEnabled())
        self.assertEqual(db.summary(shipment_id)['qty_checked'], 1)

        window.quantity_table.selectRow(0)
        with patch.object(ui.QInputDialog, 'getText', return_value=('0', True)):
            window.btn_qty.click()
        self.assertEqual([row['actual_qty'] for row in db.quantity_items(shipment_id)],
                         ['0', '100', None])
