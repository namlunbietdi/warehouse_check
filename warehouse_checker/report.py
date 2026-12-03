"""Readable XLSX audit report; leaves the original Packing List untouched."""
from __future__ import annotations
from decimal import Decimal
from pathlib import Path
import re

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

from .storage import WarehouseDB, serial_status, timestamp

NAVY = '17324D'
BLUE = 'E8F1FA'
WHITE = 'FFFFFF'
GREEN = 'E9F7EF'
RED = 'FDEDEC'


EXCEL_UNSUPPORTED_CHARS = re.compile(r'[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]')


def set_report_value(cell, value):
    if isinstance(value, str):
        cell.value = EXCEL_UNSUPPORTED_CHARS.sub(lambda m: f'\\x{ord(m[0]):02X}', value)
        # Keep scanner input as literal text, including leading zeros and formula-like values.
        cell.data_type = 's'
    else:
        cell.value = value


def add_table(wb: Workbook, name: str, headers: list[str], rows: list[tuple], widths=None):
    ws = wb.create_sheet(name)
    ws.append(headers)
    for row_no, row in enumerate(rows, 2):
        for col_no, value in enumerate(row, 1):
            set_report_value(ws.cell(row_no, col_no), value)
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = f'A1:{get_column_letter(len(headers))}{max(2,ws.max_row)}'
    for cell in ws[1]:
        cell.fill = PatternFill('solid', fgColor=NAVY)
        cell.font = Font(name='Aptos', size=11, color=WHITE, bold=True)
        cell.alignment = Alignment(vertical='center', wrap_text=True)
    ws.row_dimensions[1].height = 28
    for i, width in enumerate(widths or [], 1):
        ws.column_dimensions[get_column_letter(i)].width = width
    if not widths:
        for i, h in enumerate(headers, 1):
            ws.column_dimensions[get_column_letter(i)].width = min(38, max(15, len(h)+4))
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.font = Font(name='Aptos', size=10)
            c.alignment = Alignment(vertical='top')
            if c.row % 2 == 0:
                c.fill = PatternFill('solid', fgColor='F4F7FA')
    return ws


def export_report(db: WarehouseDB, shipment_id: int, destination: str | Path) -> Path:
    info = db.shipment(shipment_id)
    counts = db.summary(shipment_id)
    serials = db.serials(shipment_id)
    quantities = db.quantity_items(shipment_id)
    cases = db.cases(shipment_id)
    boxes = db.boxes(shipment_id)
    events = db.all_events(shipment_id)

    wb = Workbook()
    ws = wb.active
    ws.title = 'SUMMARY'
    ws.merge_cells('A1:G2')
    ws['A1'] = 'HUAWEI | BÁO CÁO KIỂM HÀNG'
    ws['A1'].font = Font(name='Aptos Display', size=18, bold=True, color=WHITE)
    ws['A1'].fill = PatternFill('solid', fgColor=NAVY)
    ws['A1'].alignment = Alignment(vertical='center')
    labels = [
        ('Lô hàng', info['packing_no']),
        ('File gốc', info['file_name']),
        ('Thời gian nhập file', info['imported_at']),
        ('Thời gian xuất báo cáo', timestamp()),
        ('Ghi chú', 'Đối chiếu S/N và kiểm số lượng được theo dõi riêng theo từng hộp.'),
    ]
    for i, (label, value) in enumerate(labels, 4):
        ws.cell(i, 1, label).font = Font(bold=True, color=NAVY)
        set_report_value(ws.cell(i, 2), value)
    kpis = [
        ('Tổng hộp', counts['boxes']),
        ('Dòng S/N dự kiến', counts['expected_serials']),
        ('S/N đã quét', counts['received']),
        ('S/N chưa quét', counts['missing']),
        ('Lượt quét bất thường', counts['abnormal']),
        ('Dòng cần kiểm số lượng', counts['quantity_rows']),
        ('Dòng đã kiểm số lượng', counts['qty_checked']),
        ('S/N xác nhận thiếu', counts['confirmed_missing']),
        ('S/N chưa kiểm', counts['missing'] - counts['confirmed_missing']),
    ]
    for i, (label, value) in enumerate(kpis, 11):
        ws.cell(i, 1, label).font = Font(bold=True, color=NAVY)
        ws.cell(i, 2, value).font = Font(bold=True, size=12)
        ws.cell(i, 2).fill = PatternFill('solid', fgColor=GREEN if label in ('S/N đã quét', 'Dòng đã kiểm số lượng') else BLUE)
    hdr_row = 20
    columns = ['CASE NO.', 'Dòng dữ liệu', 'SN dự kiến', 'SN đã quét', 'SN chưa quét', 'Dòng đã kiểm QTY / tổng', 'SITE']
    for j, h in enumerate(columns, 1):
        cell = ws.cell(hdr_row, j, h)
        cell.fill = PatternFill('solid', fgColor=NAVY)
        cell.font = Font(color=WHITE, bold=True)
    for i, item in enumerate(cases, hdr_row + 1):
        case_values = (item['case_no'], item['lines'], item['expected'], item['received'],
                       item['expected'] - item['received'], f"{item['checked_rows']}/{item['quantity_rows']}", item['site'])
        for column, value in enumerate(case_values, 1):
            set_report_value(ws.cell(i, column), value)
        if i % 2 == 0:
            for c in ws[i]:c.fill=PatternFill('solid', fgColor='F4F7FA')
    for k, w in {'A':24,'B':20,'C':19,'D':19,'E':18,'F':38,'G':16}.items():
        ws.column_dimensions[k].width = w
    ws.freeze_panes = 'A21'
    ws.auto_filter.ref = f'A20:G{ws.max_row}'

    serial_headers = ['CASE NO.', 'PART NUMBER', 'HW SERIAL NO.', 'BOX NAME', 'DESCRIPTION', 'Dòng nguồn',
                      'Thời gian quét', 'Trạng thái S/N', 'Ngày xác nhận thiếu', 'SITE']
    serial_row = lambda item: (item['case_no'], item['part_no'], item['serial'], item['box_name'],
                               item['description'], item['source_row'], item['received_at'] or '',
                               serial_status(item), item['missing_at'] or '', item['site'])
    serial_widths = [17, 22, 29, 22, 58, 17, 28, 30, 28, 16]
    add_table(wb, 'RECEIVED', serial_headers, [serial_row(x) for x in serials if x['received_at']], serial_widths)
    add_table(wb, 'MISSING', serial_headers, [serial_row(x) for x in serials if not x['received_at']], serial_widths)

    event_headers = ['Thời gian', 'Trạng thái', 'Mã quét nguyên văn', 'Kiện đang chọn', 'Kiện dự kiến',
                     'PART NUMBER', 'Thông báo', 'Hộp đang kiểm', 'Hộp dự kiến', 'SITE đang kiểm', 'SITE dự kiến']
    event_row = lambda x: (x['scanned_at'], x['status'], x['raw_payload'],
                           x['selected_case'], x['actual_case'], x['part_no'], x['message'],
                           '(Không có mã hộp)' if x['selected_box'] == '' else x['selected_box'],
                           '(Không có mã hộp)' if x['actual_box'] == '' else x['actual_box'],
                           x['selected_site'], x['actual_site'])
    event_widths = [29, 18, 55, 18, 18, 22, 70, 25, 25, 19, 19]
    for status in ('UNKNOWN', 'DUPLICATE', 'WRONG_CASE'):
        add_table(wb, status, event_headers,
                  [event_row(x) for x in events if x['status'] == status], event_widths)
    add_table(wb, 'SCAN_LOG', event_headers, [event_row(x) for x in events], event_widths)

    quantity_headers = ['CASE NO.', 'PART NUMBER', 'DESCRIPTION', 'BOX NAME', 'CTNNO.', 'QTY dự kiến',
                        'SL thực nhận', 'Chênh lệch', 'Trạng thái QTY', 'Dòng nguồn', 'Ngày kiểm', 'UOM']
    quantity_widths = [17, 24, 52, 22, 17, 20, 20, 18, 20, 17, 28, 12]
    no_sn_rows = []
    serial_qty_rows = []
    for item in quantities:
        expected = Decimal(item['expected_qty'])
        actual = Decimal(item['actual_qty']) if item['actual_qty'] is not None else None
        difference = actual - expected if actual is not None else None
        status = 'CHƯA KIỂM' if difference is None else ('KHỚP' if difference == 0 else 'CHÊNH LỆCH')
        row = (item['case_no'], item['part_no'], item['description'], item['box_name'], item['ctn_no'],
               expected, actual, difference, status, item['source_row'], item['checked_at'] or '', item['uom'])
        if item['serial_key']:
            serial_qty_rows.append((*row, item['serial'], serial_status(item), item['site']))
        else:
            no_sn_rows.append((*row, item['site']))
    add_table(wb, 'NO_SERIAL', [*quantity_headers, 'SITE'], no_sn_rows, [*quantity_widths, 16])
    add_table(wb, 'SERIAL_QTY', [*quantity_headers, 'HW SERIAL NO.', 'Trạng thái S/N', 'SITE'],
              serial_qty_rows, [*quantity_widths, 29, 30, 16])
    add_table(wb, 'WRONG_BOX', event_headers,
              [event_row(x) for x in events if x['status'] == 'WRONG_BOX'], event_widths)
    add_table(wb, 'BOX_PROGRESS', ['CASE NO.', 'BOX NAME', 'S/N dự kiến', 'S/N đã quét', 'S/N chưa kiểm',
              'S/N xác nhận thiếu', 'Dòng cần kiểm QTY', 'Dòng đã kiểm QTY', 'Dòng lệch QTY', 'Trạng thái', 'Mở hộp lần đầu', 'SITE'],
              [(b.box.case_no, b.box.label, b.serials, b.scanned, b.pending_serials, b.confirmed_missing,
                b.quantity_rows, b.quantity_checked, b.quantity_discrepancies, b.status, b.opened_at, b.box.site) for b in boxes],
              [16, 24, 17, 17, 17, 22, 22, 22, 18, 23, 30, 16])

    output = Path(destination)
    output.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output)
    wb.close()
    return output
