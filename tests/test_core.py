import tempfile
import unittest
from dataclasses import replace
from pathlib import Path

from openpyxl import Workbook, load_workbook

from warehouse_checker.reader import load_sn_list
from warehouse_checker.storage import BoxScope, WarehouseDB
from warehouse_checker.report import export_report


class WarehouseTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.folder = Path(self.tmp.name)
        self.xlsfile = self.folder / 'sample.xlsx'
        self.create_xlsx()
        self.db = WarehouseDB(self.folder / 'warehouse.db')
        self.addCleanup(self.db.close)
        self.data = load_sn_list(self.xlsfile)
        self.shipment_id, created = self.db.import_shipment(self.xlsfile, self.data)
        self.assertTrue(created)

    def create_xlsx(self):
        wb = Workbook()
        ws = wb.active
        ws.title = 'SN LIST'
        ws.append(['CASE NO.', 'CTNNO.', 'PART NUMBER', 'DESCRIPTION', 'QTY',
                   'HW SERIAL NO.', 'BOX NAME', 'Contract No.', 'P/L No.', 'P/O No.'])
        ws.append([1,'1-C1','02314SGS','Rectifier',1,'2102314SGS10SB103199','70411A27153','CTR', 'PACK-1', 'PO-1'])
        ws.append([1,'1-C1','..02313XMA','Rectifier',1,'BT2661008023','70411A27153','CTR', 'PACK-1', 'PO-1'])
        ws.append([2,None,'21155054','Support Kit',1,'2121155054ECSA000134','70411A27181','CTR','PACK-1','PO-1'])
        ws.append([2,None,'14170780','Connector',8,None,'70411A27181','CTR','PACK-1','PO-1'])
        wb.save(self.xlsfile)
        wb.close()

    def test_import(self):
        self.assertEqual(self.data.packing_no, 'PACK-1')
        self.assertEqual(self.data.serial_count, 3)
        self.assertEqual(self.data.nonserial_count, 1)
        self.assertEqual(self.data.case_count, 2)
        self.assertEqual(self.data.items[1].part_no, '..02313XMA')
        self.assertEqual(self.data.items[-1].qty, '8')

    def test_repeat_import_keeps_progress(self):
        self.db.scan(self.shipment_id, 'BT2661008023')
        id2, was_created = self.db.import_shipment(self.xlsfile, self.data)
        self.assertFalse(was_created)
        self.assertEqual(id2, self.shipment_id)
        self.assertEqual(self.db.summary(id2)['received'], 1)

    def test_reimport_restores_site_without_resetting_box_progress(self):
        workbook = load_workbook(self.xlsfile)
        sheet = workbook['SN LIST']
        sheet['K1'] = 'SITE'
        for row, site in enumerate(('BN', 'BN', 'LC', 'LC'), 2):
            sheet.cell(row, 11, site)
            sheet.cell(row, 1, 1)
        workbook.save(self.xlsfile)
        workbook.close()
        parsed = load_sn_list(self.xlsfile)
        legacy = replace(parsed, items=[replace(item, site='') for item in parsed.items])
        shipment_id, _ = self.db.import_shipment(self.xlsfile, legacy)
        old_box = BoxScope('1', '70411A27153')
        self.db.open_box(shipment_id, old_box)
        self.db.scan(shipment_id, 'BT2661008023', box=old_box)
        opening_time = self.db.boxes(shipment_id)[0].opened_at
        self.assertEqual(len(self.db.cases(shipment_id)), 1)
        self.assertEqual(self.db.import_shipment(self.xlsfile, parsed), (shipment_id, False))

        cases = {(row['site'], row['case_no']): row['received'] for row in self.db.cases(shipment_id)}
        self.assertEqual(cases, {('BN', '1'): 1, ('LC', '1'): 0})
        bn_box = BoxScope('1', old_box.box_name, 'BN')
        self.assertEqual(self.db.find_boxes(shipment_id, bn_box.box_name, '1', site='LC'), [])
        self.assertEqual(self.db.boxes(shipment_id)[0].opened_at, opening_time)
        self.assertEqual(self.db.scan(shipment_id, 'BT2661008023', box=bn_box).status, 'DUPLICATE')
        report = export_report(self.db, shipment_id, self.folder / 'sites.xlsx')
        exported = load_workbook(report, read_only=True)
        try:
            self.assertEqual([exported['SUMMARY'][cell].value for cell in ('G20', 'G21', 'G22')],
                             ['SITE', 'BN', 'LC'])
            self.assertEqual(exported['SCAN_LOG']['K2'].value, 'BN')
        finally:
            exported.close()

    def test_scan_valid_duplicate_wrong_case_unknown(self):
        valid = self.db.scan(self.shipment_id, '2102314SGS10SB103199', '1')
        self.assertEqual(valid.status, 'ACCEPTED')
        dup = self.db.scan(self.shipment_id, '2102314SGS10SB103199', '1')
        self.assertEqual(dup.status, 'DUPLICATE')
        wrong = self.db.scan(self.shipment_id, '2121155054ECSA000134', '1')
        self.assertEqual(wrong.status, 'WRONG_CASE')
        self.assertEqual(wrong.case_no, '2')
        self.assertEqual(self.db.summary(self.shipment_id)['received'], 1)
        valid2 = self.db.scan(self.shipment_id, '2121155054ECSA000134', '2')
        self.assertEqual(valid2.status, 'ACCEPTED')
        unknown = self.db.scan(self.shipment_id, 'SN=ABSENT000000001')
        self.assertEqual(unknown.status, 'UNKNOWN')
        self.assertEqual(self.db.summary(self.shipment_id)['received'], 2)
        self.assertEqual(self.db.summary(self.shipment_id)['abnormal'], 3)
        self.assertEqual(len(self.db.all_events(self.shipment_id)), 5)

    def test_scan_compares_and_stores_the_entire_input(self):
        serial = 'BT2661008023'
        scans = [f'SN:{serial}', f'PN=ABC;SN={serial}/123', f'PN=ABC\x1dSN={serial}',
                 f' {serial} ', serial.lower(), f'{serial}\x00']
        for raw in scans:
            with self.subTest(raw=raw):
                result = self.db.scan(self.shipment_id, raw)
                self.assertEqual(result.status, 'UNKNOWN')
                self.assertEqual(result.serial, raw)
        self.assertEqual(self.db.summary(self.shipment_id)['received'], 0)
        self.assertEqual(self.db.scan(self.shipment_id, serial).status, 'ACCEPTED')
        self.assertEqual([event['raw_payload'] for event in self.db.all_events(self.shipment_id)],
                         [*scans, serial])

    def test_quantity_check(self):
        item = self.db.nonserial_items(self.shipment_id)[0]
        self.db.set_actual_qty(self.shipment_id, item['id'], '8')
        self.assertEqual(self.db.summary(self.shipment_id)['qty_checked'], 1)
        self.assertEqual(self.db.nonserial_items(self.shipment_id)[0]['actual_qty'], '8')
        with self.assertRaises(ValueError):
            self.db.set_actual_qty(self.shipment_id, item['id'], '-10')

    def test_persistence_after_reopening(self):
        self.db.scan(self.shipment_id, 'BT2661008023')
        another = WarehouseDB(self.folder / 'warehouse.db')
        try:
            self.assertEqual(another.summary(self.shipment_id)['received'], 1)
            self.assertEqual(another.scan(self.shipment_id, 'BT2661008023').status, 'DUPLICATE')
        finally:
            another.close()

    def test_export(self):
        self.db.scan(self.shipment_id, 'BT2661008023')
        self.db.scan(self.shipment_id, 'UNKNOWN_SN')
        filename = self.folder / 'report.xlsx'
        export_report(self.db, self.shipment_id, filename)
        wb = load_workbook(filename, read_only=True)
        try:
            self.assertEqual(wb.sheetnames,
                ['SUMMARY', 'RECEIVED', 'MISSING', 'UNKNOWN', 'DUPLICATE', 'WRONG_CASE', 'SCAN_LOG',
                 'NO_SERIAL', 'SERIAL_QTY', 'WRONG_BOX', 'BOX_PROGRESS'])
            self.assertEqual(wb['SUMMARY']['B12'].value, 3)
            self.assertEqual(wb['SUMMARY']['B13'].value, 1)
            self.assertEqual(wb['RECEIVED'].max_row, 2)
            self.assertEqual(wb['MISSING'].max_row, 3)
            self.assertEqual(wb['UNKNOWN'].max_row, 2)
        finally:
            wb.close()

    def test_export_preserves_scanned_text(self):
        scans = ['000001', '=1+1', ' SN:ABC/123 ', 'PN=ABC\x1dSN=000001', 'A\x00B']
        for raw in scans:
            self.db.scan(self.shipment_id, raw)
        filename = self.folder / 'scans.xlsx'
        export_report(self.db, self.shipment_id, filename)
        wb = load_workbook(filename, read_only=True)
        try:
            for name in ('SCAN_LOG', 'UNKNOWN'):
                sheet = wb[name]
                self.assertEqual(sheet['C1'].value, 'Mã quét nguyên văn')
                cells = [row[0] for row in sheet.iter_rows(min_row=2, min_col=3, max_col=3)]
                self.assertEqual([cell.value for cell in cells],
                                 ['000001', '=1+1', ' SN:ABC/123 ', r'PN=ABC\x1DSN=000001', r'A\x00B'])
                self.assertTrue(all(cell.data_type == 's' for cell in cells))
        finally:
            wb.close()

    def test_open_box_rejects_wrong_box_and_resumes_progress(self):
        box_a = BoxScope('1', '70411A27153')
        box_b = BoxScope('2', '70411A27181')
        serial_a = 'BT2661008023'
        serial_b = '2121155054ECSA000134'
        self.assertEqual(self.db.scan(self.shipment_id, serial_a, box=box_a).status, 'INVALID')
        self.assertEqual(self.db.find_boxes(self.shipment_id, box_a.box_name), [box_a])
        self.assertEqual(self.db.find_boxes(self.shipment_id, box_a.box_name.lower()), [])
        self.db.open_box(self.shipment_id, box_a)
        self.assertEqual(self.db.scan(self.shipment_id, serial_a, box=box_a).status, 'ACCEPTED')
        wrong = self.db.scan(self.shipment_id, serial_b, box=box_a)
        self.assertEqual((wrong.status, wrong.case_no, wrong.box_name), ('WRONG_BOX', '2', box_b.box_name))
        self.db.open_box(self.shipment_id, box_b)
        self.assertEqual(self.db.scan(self.shipment_id, serial_b, box=box_b).status, 'ACCEPTED')
        self.assertEqual(self.db.scan(self.shipment_id, serial_a, box=box_b).status, 'WRONG_BOX')

        reopened = WarehouseDB(self.folder / 'warehouse.db')
        self.addCleanup(reopened.close)
        reopened.open_box(self.shipment_id, box_a)
        progress = {p.box: p for p in reopened.boxes(self.shipment_id)}
        self.assertEqual((progress[box_a].scanned, progress[box_a].pending_serials, progress[box_a].status),
                         (1, 1, 'KIỂM DỞ'))
        self.assertEqual(progress[box_b].quantity_rows, 1)
        self.assertEqual(progress[box_b].quantity_checked, 0)
        self.assertEqual(reopened.summary(self.shipment_id)['abnormal'], 2)

    def test_confirm_missing_is_distinct_from_unchecked_and_finding_it(self):
        box = BoxScope('1', '70411A27153')
        self.db.open_box(self.shipment_id, box)
        first, second = self.db.serials(self.shipment_id, box)
        self.db.scan(self.shipment_id, first['serial'], box=box)
        self.db.set_serial_missing(self.shipment_id, second['id'], box, True)
        progress = self.db.boxes(self.shipment_id)[0]
        self.assertEqual((progress.confirmed_missing, progress.pending_serials, progress.status),
                         (1, 0, 'CÓ CHÊNH LỆCH'))
        report = export_report(self.db, self.shipment_id, self.folder / 'missing.xlsx')
        wb = load_workbook(report, read_only=True)
        try:
            self.assertEqual(wb['MISSING']['H2'].value, 'THIẾU XÁC NHẬN')
        finally:
            wb.close()

        self.db.set_serial_missing(self.shipment_id, second['id'], box, False)
        self.assertEqual(self.db.boxes(self.shipment_id)[0].pending_serials, 1)
        self.db.set_serial_missing(self.shipment_id, second['id'], box, True)
        self.db.scan(self.shipment_id, second['serial'], box=box)
        self.assertEqual(self.db.boxes(self.shipment_id)[0].status, 'HOÀN TẤT')

    def test_rejects_wrong_box_in_same_case_and_supports_rows_without_box(self):
        wb = load_workbook(self.xlsfile)
        wb['SN LIST']['G3'] = 'BOX-SECOND'
        wb['SN LIST']['G5'] = None
        wb.save(self.xlsfile)
        wb.close()
        shipment_id, _ = self.db.import_shipment(self.xlsfile, load_sn_list(self.xlsfile))
        first = BoxScope('1', '70411A27153')
        second = BoxScope('1', 'BOX-SECOND')
        unlabelled = BoxScope('2', '')
        serial = 'BT2661008023'
        self.db.open_box(shipment_id, first)
        self.assertEqual(self.db.scan(shipment_id, serial, box=first).status, 'WRONG_BOX')
        self.db.open_box(shipment_id, second)
        self.assertEqual(self.db.scan(shipment_id, serial, box=second).status, 'ACCEPTED')
        self.assertEqual(self.db.find_boxes(shipment_id, '', '2'), [unlabelled])
        item, = self.db.quantity_items(shipment_id, unlabelled)
        with self.assertRaises(ValueError):
            self.db.set_actual_qty(shipment_id, item['id'], '8', box=unlabelled)
        self.db.open_box(shipment_id, unlabelled)
        self.db.set_actual_qty(shipment_id, item['id'], '8', box=unlabelled)
        progress = {p.box: p.status for p in self.db.boxes(shipment_id)}
        self.assertEqual(progress[unlabelled], 'HOÀN TẤT')

    def test_duplicate_box_name_and_serial_with_independent_quantity(self):
        wb = load_workbook(self.xlsfile)
        sheet = wb['SN LIST']
        sheet['G4'] = '70411A27153'
        sheet['E4'] = 5
        packing = wb.create_sheet('PACKING LIST')
        packing.append(['CASE NO.', 'BOX NAME', 'PART NUMBER', 'UOM'])
        packing.append([2, '70411A27153', '21155054', 'PCS'])
        wb.save(self.xlsfile)
        wb.close()
        shipment_id, _ = self.db.import_shipment(self.xlsfile, load_sn_list(self.xlsfile))
        box_a = BoxScope('1', '70411A27153')
        box_b = BoxScope('2', '70411A27153')
        self.assertEqual(self.db.find_boxes(shipment_id, box_a.box_name), [box_a, box_b])
        self.assertEqual(self.db.find_boxes(shipment_id, box_a.box_name, '2'), [box_b])
        self.db.open_box(shipment_id, box_a)
        self.db.open_box(shipment_id, box_b)
        item, = self.db.quantity_items(shipment_id, box_b)
        self.assertEqual(item['uom'], 'PCS')
        self.assertEqual(self.db.scan(shipment_id, item['serial'], box=box_a).status, 'WRONG_BOX')
        self.assertEqual(self.db.scan(shipment_id, item['serial'], box=box_b).status, 'ACCEPTED')
        self.assertEqual(self.db.summary(shipment_id)['qty_checked'], 0)
        with self.assertRaises(ValueError):
            self.db.set_actual_qty(shipment_id, item['id'], '3', box=box_a)
        self.db.set_actual_qty(shipment_id, item['id'], '3', box=box_b)
        progress = {p.box: p for p in self.db.boxes(shipment_id)}[box_b]
        self.assertEqual((progress.scanned, progress.quantity_checked, progress.status),
                         (1, 1, 'CÓ CHÊNH LỆCH'))
        report = export_report(self.db, shipment_id, self.folder / 'box.xlsx')
        wb = load_workbook(report, read_only=True)
        try:
            self.assertEqual(wb['WRONG_BOX']['D2'].value, '1')
            self.assertEqual(wb['WRONG_BOX']['E2'].value, '2')
            self.assertEqual(wb['WRONG_BOX']['H2'].value, box_a.box_name)
            self.assertEqual(wb['WRONG_BOX']['I2'].value, box_b.box_name)
            self.assertEqual(wb['SERIAL_QTY']['H2'].value, -2)
            self.assertEqual(wb['SERIAL_QTY']['L2'].value, 'PCS')
            self.assertEqual(wb['SERIAL_QTY']['N2'].value, 'ĐÃ QUÉT')
        finally:
            wb.close()

    def test_duplicate_serial_in_same_box_blocks_import(self):
        wb = load_workbook(self.xlsfile)
        wb['SN LIST'].append([1, None, 'X', 'Duplicated', 1, 'BT2661008023', '70411A27153', 'CTR', 'PACK-1', 'PO-1'])
        wb.save(self.xlsfile)
        wb.close()
        with self.assertRaisesRegex(ValueError, 'Serial trùng trong cùng BOX NAME'):
            load_sn_list(self.xlsfile)

    def test_existing_database_can_add_multiple_packing_numbers_and_split_serials(self):
        box_a = BoxScope('1', '70411A27153')
        box_b = BoxScope('2', '70411A27181')
        serial = 'BT2661008023'
        self.db.open_box(self.shipment_id, box_a)
        self.db.scan(self.shipment_id, serial, box=box_a)
        with self.db.conn:
            self.db.conn.execute("DROP INDEX idx_box_serial_unique")
            self.db.conn.execute("""
                CREATE UNIQUE INDEX idx_serial_unique
                ON expected_items(shipment_id, serial_key) WHERE serial_key <> ''
            """)
        reopened = WarehouseDB(self.folder / 'warehouse.db')
        self.addCleanup(reopened.close)
        self.assertEqual(reopened.scan(self.shipment_id, serial, box=box_a).status, 'DUPLICATE')

        wb = load_workbook(self.xlsfile)
        sheet = wb['SN LIST']
        sheet['E3'] = 0.6
        sheet['E4'] = 0.4
        sheet['F4'] = serial
        sheet['I4'] = 'PACK-2'
        wb.save(self.xlsfile)
        wb.close()
        parsed = load_sn_list(self.xlsfile)
        self.assertEqual(parsed.packing_no, 'sample')
        self.assertEqual({item.packing_no for item in parsed.items}, {'PACK-1', 'PACK-2'})
        shipment_id, _ = reopened.import_shipment(self.xlsfile, parsed)
        self.assertEqual(reopened.scan(shipment_id, serial).status, 'INVALID')
        for box, expected in ((box_a, '0.6'), (box_b, '0.4')):
            reopened.open_box(shipment_id, box)
            result = reopened.scan(shipment_id, serial, box=box)
            self.assertEqual(result.status, 'ACCEPTED')
            item, = [row for row in reopened.quantity_items(shipment_id, box)
                     if row['id'] == result.quantity_item_id]
            self.assertEqual(item['expected_qty'], expected)
            self.assertIsNone(item['actual_qty'])
            repeated = reopened.scan(shipment_id, serial, box=box)
            self.assertEqual((repeated.status, repeated.quantity_item_id), ('DUPLICATE', item['id']))
            reopened.set_actual_qty(shipment_id, item['id'], expected, box=box)
            completed = reopened.scan(shipment_id, serial, box=box)
            self.assertEqual((completed.status, completed.quantity_item_id), ('DUPLICATE', None))
        self.assertEqual(reopened.summary(shipment_id)['received'], 2)
        self.assertEqual(reopened.summary(shipment_id)['qty_checked'], 2)
        self.assertEqual(reopened.import_shipment(self.xlsfile, parsed), (shipment_id, False))
        self.assertEqual(reopened.summary(self.shipment_id)['received'], 1)


if __name__ == '__main__':
    unittest.main()
