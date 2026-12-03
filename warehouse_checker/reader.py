"""Import Huawei's SN LIST sheet from legacy .xls and modern .xlsx workbooks.

The original workbook is never modified. Header lookup is name-based, and all
identifiers are kept as strings so leading zeros and part-number punctuation survive.
"""
from __future__ import annotations

from dataclasses import dataclass, field
from decimal import Decimal, InvalidOperation
from pathlib import Path
import re
from typing import Iterator


@dataclass(frozen=True)
class ExpectedItem:
    source_row: int
    case_no: str
    ctn_no: str
    part_no: str
    description: str
    qty: str
    serial: str
    box_name: str
    contract_no: str
    packing_no: str
    po_no: str
    uom: str = ""
    site: str = ""

    @property
    def serial_key(self) -> str:
        return normalize_serial(self.serial)


@dataclass
class ImportData:
    items: list[ExpectedItem]
    packing_no: str
    warnings: list[str] = field(default_factory=list)

    @property
    def serial_count(self) -> int:
        return sum(bool(item.serial_key) for item in self.items)

    @property
    def nonserial_count(self) -> int:
        return sum(not item.serial_key for item in self.items)

    @property
    def case_count(self) -> int:
        return len({(item.site, item.case_no) for item in self.items})

    @property
    def box_count(self) -> int:
        return len({(item.site, item.case_no, item.box_name) for item in self.items if item.box_name})


def to_text(value: object) -> str:
    if value is None:
        return ""
    if isinstance(value, bool):
        return str(value)
    if isinstance(value, float):
        if value.is_integer():
            return str(int(value))
        return format(value, '.15g')
    return str(value).strip()


def normalize_case(value: object) -> str:
    return to_text(value).strip().upper()


def normalize_serial(value: object) -> str:
    """Ignore case/outer whitespace only; NEVER discard internal characters."""
    return to_text(value).replace("\x00", "").strip().upper()


def parse_decimal(value: object, row: int) -> str:
    text = to_text(value).replace(",", "")
    if not text:
        raise ValueError(f"Dòng {row}: thiếu QTY.")
    try:
        d = Decimal(text)
    except InvalidOperation as exc:
        raise ValueError(f"Dòng {row}: QTY không hợp lệ: {text!r}.") from exc
    if not d.is_finite() or d < 0:
        raise ValueError(f"Dòng {row}: QTY không được âm/NaN.")
    return format(d.normalize(), "f")


def _header_key(value: object) -> str:
    return re.sub(r"[^A-Z0-9]", "", to_text(value).upper())


def _iter_workbook_rows(path: Path, sheet_name: str = "SN LIST") -> Iterator[tuple]:
    if path.suffix.lower() == ".xls":
        try:
            import xlrd
        except ImportError as exc:
            raise RuntimeError("Chưa cài xlrd. Trong PyCharm chạy: pip install -r requirements.txt") from exc
        book = xlrd.open_workbook(str(path), on_demand=True)
        try:
            names = {name.strip().upper(): name for name in book.sheet_names()}
            if sheet_name not in names:
                if sheet_name == "SN LIST":
                    raise ValueError("Không tìm thấy sheet 'SN LIST' trong file Excel.")
                return
            sheet = book.sheet_by_name(names[sheet_name])
            for index in range(sheet.nrows):
                yield tuple(sheet.row_values(index))
        finally:
            book.release_resources()
    elif path.suffix.lower() == ".xlsx":
        from openpyxl import load_workbook
        wb = load_workbook(path, read_only=True, data_only=True)
        try:
            names = {name.strip().upper(): name for name in wb.sheetnames}
            if sheet_name not in names:
                if sheet_name == "SN LIST":
                    raise ValueError("Không tìm thấy sheet 'SN LIST' trong file Excel.")
                return
            yield from wb[names[sheet_name]].iter_rows(values_only=True)
        finally:
            wb.close()
    else:
        raise ValueError("Chỉ hỗ trợ file Excel .xls hoặc .xlsx.")


def _packing_units(path: Path) -> dict[tuple[str, str, str], str]:
    columns = ('CASENO', 'BOXNAME', 'PARTNUMBER', 'UOM')
    units: dict[tuple[str, str, str], set[str]] = {}
    last_case = ''
    rows = _iter_workbook_rows(path, 'PACKING LIST')
    column_indexes = None
    for row_no, values in enumerate(rows, 1):
        headers = {_header_key(v): i for i, v in enumerate(values)}
        if all(column in headers for column in columns):
            column_indexes = tuple(headers[column] for column in columns)
            break
        if row_no >= 30:
            break
    if column_indexes is None:
        rows.close()
        return {}
    for values in rows:
        case, box, part, unit = (to_text(values[i]) if i < len(values) else '' for i in column_indexes)
        last_case = normalize_case(case) or last_case
        if last_case and box and part:
            units.setdefault((last_case, box, part), set()).add(unit.upper())
    return {key: next(iter(values)) for key, values in units.items() if len(values) == 1}


def load_sn_list(path: str | Path) -> ImportData:
    p = Path(path)
    if not p.is_file():
        raise FileNotFoundError(f"Không tìm thấy file: {p}")

    iterator = iter(_iter_workbook_rows(p))
    headers: dict[str, int] | None = None
    header_row = 0
    for row_num, values in enumerate(iterator, start=1):
        keys = {_header_key(value): idx for idx, value in enumerate(values) if _header_key(value)}
        if {"CASENO", "PARTNUMBER", "HWSERIALNO", "QTY"}.issubset(keys):
            headers = keys
            header_row = row_num
            break
        if row_num >= 30:
            break
    if headers is None:
        raise ValueError("Không nhận diện được tiêu đề SN LIST: cần CASE NO., PART NUMBER, QTY, HW SERIAL NO.")
    packing_units = _packing_units(p)

    def get(row: tuple, column: str) -> object:
        idx = headers.get(column)
        return row[idx] if idx is not None and idx < len(row) else ""

    results: list[ExpectedItem] = []
    warnings: list[str] = []
    seen_box_serials: dict[tuple[str, str], int] = {}
    last_case = ""
    for row_num, values in enumerate(iterator, start=header_row + 1):
        raw_case = get(values, "CASENO")
        raw_part = get(values, "PARTNUMBER")
        raw_serial = get(values, "HWSERIALNO")
        case_no = normalize_case(raw_case) or last_case
        part_no = to_text(raw_part)
        serial = to_text(raw_serial)
        if not part_no and not serial:
            # Skip empty lines, totals, and report footers. Never count them as items.
            continue
        if not case_no:
            raise ValueError(f"Dòng {row_num}: có vật tư nhưng thiếu CASE NO.")
        if not part_no:
            raise ValueError(f"Dòng {row_num}: có serial nhưng thiếu PART NUMBER.")
        last_case = case_no
        qty = parse_decimal(get(values, "QTY"), row_num)
        box_name = to_text(get(values, "BOXNAME"))
        if not box_name:
            warnings.append(f"Dòng {row_num}: thiếu BOX NAME; mở nhóm không có mã hộp theo kiện để kiểm.")
        if raw_serial is not None and isinstance(raw_serial, (float, int)) and not isinstance(raw_serial, bool):
            warnings.append(f"Dòng {row_num}: serial đang ở định dạng số; có thể mất số 0 đầu.")
        serial_key = normalize_serial(serial)
        if serial_key:
            box_serial = (box_name, serial_key)
            if box_serial in seen_box_serials:
                raise ValueError(
                    f"Serial trùng trong cùng BOX NAME {box_name or '(trống)'!r}: "
                    f"{serial!r} (dòng {seen_box_serials[box_serial]} và {row_num})."
                )
            seen_box_serials[box_serial] = row_num
            if Decimal(qty) != 1:
                warnings.append(f"Dòng {row_num}: có serial và QTY={qty}; cần quét S/N và xác nhận số lượng riêng.")
        results.append(ExpectedItem(
            source_row=row_num,
            case_no=case_no,
            ctn_no=to_text(get(values, "CTNNO")),
            part_no=part_no,
            description=to_text(get(values, "DESCRIPTION")),
            qty=qty,
            serial=serial,
            box_name=box_name,
            contract_no=to_text(get(values, "CONTRACTNO")),
            packing_no=to_text(get(values, "PLNO")),
            po_no=to_text(get(values, "PONO")),
            uom=to_text(get(values, "UOM")).upper() or packing_units.get((case_no, box_name, part_no), ''),
            site=to_text(get(values, "SITE")),
        ))

    if not results:
        raise ValueError("Sheet SN LIST không có dòng dữ liệu hợp lệ.")
    packing_nos = {item.packing_no for item in results if item.packing_no}
    packing_no = next(iter(packing_nos)) if len(packing_nos) == 1 else p.stem
    if not packing_nos:
        warnings.append("Không có P/L No. trong SN LIST; dùng tên file làm tên lô.")
    return ImportData(items=results, packing_no=packing_no, warnings=warnings)
