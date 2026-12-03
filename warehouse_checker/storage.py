"""SQLite source of truth. Each scan is committed atomically and remains auditable."""
from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime
from decimal import Decimal, InvalidOperation
from hashlib import sha256
from pathlib import Path
import os
import sqlite3

from .reader import ImportData, normalize_case, normalize_serial


def app_data_directory() -> Path:
    if os.name == 'nt':
        parent = Path(os.environ.get('LOCALAPPDATA') or (Path.home() / 'AppData' / 'Local'))
    else:
        parent = Path.home() / '.local' / 'share'
    directory = parent / 'HuaweiWarehouseChecker'
    directory.mkdir(parents=True, exist_ok=True)
    return directory


def timestamp() -> str:
    return datetime.now().astimezone().isoformat(timespec='seconds')


@dataclass(frozen=True)
class BoxScope:
    case_no: str
    box_name: str
    site: str = ""

    @property
    def label(self) -> str:
        return self.box_name or '(Không có mã hộp)'

    @property
    def case_label(self) -> str:
        return case_label(self.site, self.case_no)


def case_label(site: str, case_no: str) -> str:
    label = f'Kiện {case_no}'
    return f'{site} · {label}' if site else label


@dataclass(frozen=True)
class BoxProgress:
    box: BoxScope
    serials: int
    scanned: int
    confirmed_missing: int
    quantity_rows: int
    quantity_checked: int
    quantity_discrepancies: int
    opened_at: str | None

    @property
    def pending_serials(self) -> int:
        return self.serials - self.scanned - self.confirmed_missing

    @property
    def status(self) -> str:
        if self.pending_serials == 0 and self.quantity_checked == self.quantity_rows:
            return 'CÓ CHÊNH LỆCH' if self.confirmed_missing or self.quantity_discrepancies else 'HOÀN TẤT'
        if self.opened_at or self.scanned or self.confirmed_missing or self.quantity_checked:
            return 'KIỂM DỞ'
        return 'CHƯA KIỂM'


@dataclass(frozen=True)
class ScanResult:
    status: str
    message: str
    serial: str
    case_no: str = ""
    part_no: str = ""
    box_name: str = ""
    quantity_item_id: int | None = None
    description: str = ""
    site: str = ""
    expected_qty: str | None = None
    uom: str = ""
    ctn_no: str = ""


REQUIRES_QUANTITY = "(e.serial_key = '' OR e.expected_qty <> '1')"


def serial_status(item: sqlite3.Row) -> str:
    if not item['serial_key']:
        return ''
    if item['received_at']:
        if item['expected_qty'] != '1' and item['checked_at'] is None:
            return 'ĐÃ QUÉT · CHỜ KIỂM QTY'
        return 'ĐÃ QUÉT'
    return 'THIẾU XÁC NHẬN' if item['missing_at'] else 'CHƯA KIỂM'


class WarehouseDB:
    def __init__(self, db_path: str | Path | None = None) -> None:
        path = Path(db_path) if db_path else app_data_directory() / 'warehouse.db'
        path.parent.mkdir(parents=True, exist_ok=True)
        self.db_path = path
        self.conn = sqlite3.connect(path)
        self.conn.row_factory = sqlite3.Row
        self.conn.execute('PRAGMA foreign_keys = ON')
        self.conn.execute('PRAGMA busy_timeout = 5000')
        self.conn.execute('PRAGMA journal_mode = WAL')
        self.conn.execute('PRAGMA synchronous = FULL')
        self._create_schema()

    def close(self) -> None:
        self.conn.close()

    def _create_schema(self) -> None:
        self.conn.executescript('''
        CREATE TABLE IF NOT EXISTS shipments (
            id INTEGER PRIMARY KEY,
            packing_no TEXT NOT NULL,
            file_name TEXT NOT NULL,
            file_hash TEXT NOT NULL UNIQUE,
            imported_at TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS expected_items (
            id INTEGER PRIMARY KEY,
            shipment_id INTEGER NOT NULL REFERENCES shipments(id),
            source_row INTEGER NOT NULL,
            case_no TEXT NOT NULL,
            ctn_no TEXT NOT NULL,
            part_no TEXT NOT NULL,
            description TEXT NOT NULL,
            expected_qty TEXT NOT NULL,
            serial TEXT NOT NULL,
            serial_key TEXT NOT NULL,
            box_name TEXT NOT NULL,
            contract_no TEXT NOT NULL,
            packing_no TEXT NOT NULL,
            po_no TEXT NOT NULL,
            uom TEXT NOT NULL DEFAULT '',
            site TEXT NOT NULL DEFAULT '',
            UNIQUE(shipment_id, source_row)
        );
        CREATE INDEX IF NOT EXISTS idx_expected_case ON expected_items(shipment_id, case_no);
        CREATE INDEX IF NOT EXISTS idx_expected_box ON expected_items(shipment_id, box_name, case_no);
        CREATE TABLE IF NOT EXISTS scan_events (
            id INTEGER PRIMARY KEY,
            shipment_id INTEGER NOT NULL REFERENCES shipments(id),
            item_id INTEGER REFERENCES expected_items(id),
            raw_payload TEXT NOT NULL,
            parsed_serial TEXT NOT NULL,
            selected_case TEXT NOT NULL,
            status TEXT NOT NULL,
            message TEXT NOT NULL,
            scanned_at TEXT NOT NULL,
            selected_box TEXT,
            selected_site TEXT
        );
        CREATE INDEX IF NOT EXISTS idx_scan_shipment ON scan_events(shipment_id, id DESC);
        CREATE TABLE IF NOT EXISTS receipts (
            item_id INTEGER PRIMARY KEY REFERENCES expected_items(id),
            scan_event_id INTEGER NOT NULL UNIQUE REFERENCES scan_events(id),
            received_at TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS quantity_checks (
            item_id INTEGER PRIMARY KEY REFERENCES expected_items(id),
            actual_qty TEXT NOT NULL,
            checked_at TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS missing_serials (
            item_id INTEGER PRIMARY KEY REFERENCES expected_items(id),
            confirmed_at TEXT NOT NULL
        );
        ''')
        with self.conn:
            self.conn.execute('BEGIN IMMEDIATE')
            event_columns = {row['name'] for row in self.conn.execute('PRAGMA table_info(scan_events)')}
            if 'selected_box' not in event_columns:
                self.conn.execute('ALTER TABLE scan_events ADD COLUMN selected_box TEXT')
            if 'selected_site' not in event_columns:
                self.conn.execute('ALTER TABLE scan_events ADD COLUMN selected_site TEXT')
            item_columns = {row['name'] for row in self.conn.execute('PRAGMA table_info(expected_items)')}
            if 'uom' not in item_columns:
                self.conn.execute("ALTER TABLE expected_items ADD COLUMN uom TEXT NOT NULL DEFAULT ''")
            if 'site' not in item_columns:
                self.conn.execute("ALTER TABLE expected_items ADD COLUMN site TEXT NOT NULL DEFAULT ''")
            self.conn.execute('''
                CREATE INDEX IF NOT EXISTS idx_expected_site_case
                ON expected_items(shipment_id, site, case_no)
            ''')
            self._migrate_box_openings()
            self.conn.execute('''
                CREATE UNIQUE INDEX IF NOT EXISTS idx_box_serial_unique
                ON expected_items(shipment_id, serial_key, box_name) WHERE serial_key <> ''
            ''')
            self.conn.execute('DROP INDEX IF EXISTS idx_serial_unique')

    def _migrate_box_openings(self) -> None:
        columns = {row['name'] for row in self.conn.execute('PRAGMA table_info(box_openings)')}
        legacy = bool(columns) and 'site' not in columns
        if legacy:
            self.conn.execute('ALTER TABLE box_openings RENAME TO box_openings_legacy')
        self.conn.execute('''
            CREATE TABLE IF NOT EXISTS box_openings (
                shipment_id INTEGER NOT NULL REFERENCES shipments(id),
                site TEXT NOT NULL DEFAULT '',
                case_no TEXT NOT NULL,
                box_name TEXT NOT NULL,
                opened_at TEXT NOT NULL,
                PRIMARY KEY(shipment_id, site, case_no, box_name)
            )
        ''')
        if legacy:
            self.conn.execute('''
                INSERT INTO box_openings(shipment_id, case_no, box_name, opened_at)
                SELECT shipment_id, case_no, box_name, opened_at FROM box_openings_legacy
            ''')
            self.conn.execute('DROP TABLE box_openings_legacy')

    def import_shipment(self, source_path: str | Path, data: ImportData) -> tuple[int, bool]:
        p = Path(source_path)
        digest = sha256(p.read_bytes()).hexdigest()
        with self.conn:
            self.conn.execute('BEGIN IMMEDIATE')
            previous = self.conn.execute('SELECT id FROM shipments WHERE file_hash=?', (digest,)).fetchone()
            if previous:
                shipment_id = previous['id']
                self.conn.executemany('''
                    UPDATE expected_items
                    SET uom=COALESCE(NULLIF(uom,''), ?), site=COALESCE(NULLIF(site,''), ?)
                    WHERE shipment_id=? AND source_row=? AND (uom='' OR site='')
                ''', [(item.uom, item.site, shipment_id, item.source_row) for item in data.items if item.uom or item.site])
                self._restore_opened_box_sites(shipment_id)
                return shipment_id, False
            cur = self.conn.execute(
                'INSERT INTO shipments(packing_no, file_name, file_hash, imported_at) VALUES (?,?,?,?)',
                (data.packing_no, p.name, digest, timestamp()),
            )
            shipment_id = int(cur.lastrowid)
            self.conn.executemany('''
                INSERT INTO expected_items(shipment_id, source_row, case_no, ctn_no, part_no, description,
                    expected_qty, serial, serial_key, box_name, contract_no, packing_no, po_no, uom, site)
                VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
            ''', [
                (shipment_id, item.source_row, item.case_no, item.ctn_no, item.part_no,
                 item.description, item.qty, item.serial, item.serial_key, item.box_name,
                 item.contract_no, item.packing_no, item.po_no, item.uom, item.site)
                for item in data.items
            ])
        return shipment_id, True

    def _restore_opened_box_sites(self, shipment_id: int) -> None:
        # A legacy opening can be assigned only when the original box maps to one site.
        self.conn.execute('''
            INSERT INTO box_openings(shipment_id, site, case_no, box_name, opened_at)
            SELECT b.shipment_id, MIN(e.site), b.case_no, b.box_name, b.opened_at
            FROM box_openings b JOIN expected_items e
                ON e.shipment_id=b.shipment_id AND e.case_no=b.case_no AND e.box_name=b.box_name
            WHERE b.shipment_id=? AND b.site=''
            GROUP BY b.shipment_id, b.case_no, b.box_name
            HAVING COUNT(DISTINCT e.site)=1 AND MIN(e.site)<>''
            ON CONFLICT DO NOTHING
        ''', (shipment_id,))
        self.conn.execute('''
            DELETE FROM box_openings AS b WHERE b.shipment_id=? AND b.site=''
                AND NOT EXISTS (
                    SELECT 1 FROM expected_items e
                    WHERE e.shipment_id=b.shipment_id AND e.site=b.site
                        AND e.case_no=b.case_no AND e.box_name=b.box_name
                )
        ''', (shipment_id,))

    def shipments(self) -> list[sqlite3.Row]:
        return self.conn.execute('SELECT * FROM shipments ORDER BY imported_at DESC, id DESC').fetchall()

    def shipment(self, shipment_id: int) -> sqlite3.Row:
        row = self.conn.execute('SELECT * FROM shipments WHERE id=?', (shipment_id,)).fetchone()
        if row is None:
            raise ValueError('Không tìm thấy lô hàng.')
        return row

    def summary(self, shipment_id: int) -> dict:
        row = self.conn.execute(f'''
            WITH case_boxes AS (
                SELECT DISTINCT site, case_no, box_name FROM expected_items WHERE shipment_id=?
            )
            SELECT COUNT(*) AS total_items,
                SUM(CASE WHEN e.serial_key <> '' THEN 1 ELSE 0 END) AS expected_serials,
                SUM(CASE WHEN e.serial_key = '' THEN 1 ELSE 0 END) AS nonserial_rows,
                (SELECT COUNT(*) FROM (SELECT DISTINCT site, case_no FROM case_boxes)) AS cases,
                (SELECT COUNT(*) FROM case_boxes WHERE box_name<>'') AS boxes,
                SUM(CASE WHEN r.item_id IS NOT NULL THEN 1 ELSE 0 END) AS received,
                SUM({REQUIRES_QUANTITY}) AS quantity_rows,
                COUNT(q.item_id) AS qty_checked,
                COUNT(m.item_id) AS confirmed_missing
            FROM expected_items e
            LEFT JOIN receipts r ON r.item_id=e.id
            LEFT JOIN quantity_checks q ON q.item_id=e.id
            LEFT JOIN missing_serials m ON m.item_id=e.id
            WHERE e.shipment_id=?
        ''', (shipment_id, shipment_id)).fetchone()
        counts = dict(row)
        for k, v in counts.items():
            counts[k] = int(v or 0)
        counts['missing'] = counts['expected_serials'] - counts['received']
        counts['abnormal'] = int(self.conn.execute(
            "SELECT COUNT(*) FROM scan_events WHERE shipment_id=? AND status IN ('UNKNOWN','WRONG_CASE','WRONG_BOX','INVALID','DUPLICATE')",
            (shipment_id,),
        ).fetchone()[0])
        return counts

    def cases(self, shipment_id: int) -> list[sqlite3.Row]:
        return self.conn.execute(f'''
            SELECT e.site, e.case_no, COUNT(*) AS lines,
                SUM(CASE WHEN e.serial_key <> '' THEN 1 ELSE 0 END) AS expected,
                SUM(CASE WHEN r.item_id IS NOT NULL THEN 1 ELSE 0 END) AS received,
                SUM(CASE WHEN e.serial_key = '' THEN 1 ELSE 0 END) AS nonserial_rows,
                SUM({REQUIRES_QUANTITY}) AS quantity_rows,
                COUNT(q.item_id) AS checked_rows
            FROM expected_items e
            LEFT JOIN receipts r ON r.item_id=e.id
            LEFT JOIN quantity_checks q ON q.item_id=e.id
            WHERE e.shipment_id=? GROUP BY e.site, e.case_no
            ORDER BY e.site, CASE WHEN e.case_no GLOB '[0-9]*' THEN CAST(e.case_no AS INTEGER) END, e.case_no
        ''', (shipment_id,)).fetchall()

    def find_boxes(self, shipment_id: int, box_name: str, case_no: str | None = None,
                   *, site: str | None = None) -> list[BoxScope]:
        rows = self.conn.execute('''
            SELECT DISTINCT case_no, box_name, site FROM expected_items
            WHERE shipment_id=? AND box_name=? AND (? IS NULL OR case_no=?) AND (? IS NULL OR site=?)
            ORDER BY site, case_no
        ''', (shipment_id, box_name, case_no, case_no, site, site))
        return [BoxScope(row['case_no'], row['box_name'], row['site']) for row in rows]

    def open_box(self, shipment_id: int, box: BoxScope) -> None:
        if not self.find_boxes(shipment_id, box.box_name, box.case_no, site=box.site):
            raise ValueError('Không tìm thấy hộp trong lô hàng.')
        with self.conn:
            self.conn.execute('''
                INSERT INTO box_openings(shipment_id, site, case_no, box_name, opened_at) VALUES (?, ?, ?, ?, ?)
                ON CONFLICT(shipment_id, site, case_no, box_name) DO NOTHING
            ''', (shipment_id, box.site, box.case_no, box.box_name, timestamp()))

    def is_box_opened(self, shipment_id: int, box: BoxScope) -> bool:
        return self.conn.execute('''
            SELECT 1 FROM box_openings WHERE shipment_id=? AND site=? AND case_no=? AND box_name=?
        ''', (shipment_id, box.site, box.case_no, box.box_name)).fetchone() is not None

    def boxes(self, shipment_id: int) -> list[BoxProgress]:
        rows = self.conn.execute(f'''
            SELECT e.site, e.case_no, e.box_name, SUM(e.serial_key <> '') AS serials,
                COUNT(r.item_id) AS scanned, COUNT(m.item_id) AS confirmed_missing,
                SUM({REQUIRES_QUANTITY}) AS quantity_rows, COUNT(q.item_id) AS quantity_checked,
                SUM(q.actual_qty IS NOT NULL AND q.actual_qty <> e.expected_qty) AS quantity_discrepancies,
                b.opened_at
            FROM expected_items e
            LEFT JOIN receipts r ON r.item_id=e.id
            LEFT JOIN quantity_checks q ON q.item_id=e.id
            LEFT JOIN missing_serials m ON m.item_id=e.id
            LEFT JOIN box_openings b ON b.shipment_id=e.shipment_id AND b.site=e.site
                AND b.case_no=e.case_no AND b.box_name=e.box_name
            WHERE e.shipment_id=? GROUP BY e.site, e.case_no, e.box_name
            ORDER BY e.site, CAST(e.case_no AS INTEGER), e.case_no, e.box_name
        ''', (shipment_id,))
        return [BoxProgress(BoxScope(row['case_no'], row['box_name'], row['site']), row['serials'], row['scanned'],
                            row['confirmed_missing'], row['quantity_rows'], row['quantity_checked'],
                            row['quantity_discrepancies'], row['opened_at']) for row in rows]

    def scan(self, shipment_id: int, raw: str, selected_case: str | None = None,
             *, box: BoxScope | None = None) -> ScanResult:
        raw = str(raw or '')
        if not raw:
            return ScanResult('INVALID', 'Không có dữ liệu quét.', raw)
        selected = box.case_no if box else normalize_case(selected_case)
        with self.conn:
            self.conn.execute('BEGIN IMMEDIATE')
            if box and not self.is_box_opened(shipment_id, box):
                return ScanResult('INVALID', 'Hãy mở Box Number trước khi quét S/N.', raw)
            # The serial key locates the row via the index. The raw scan must also match exactly.
            matches = self.conn.execute('''
                SELECT e.*, r.received_at, q.checked_at FROM expected_items e
                LEFT JOIN receipts r ON r.item_id=e.id
                LEFT JOIN quantity_checks q ON q.item_id=e.id
                WHERE e.shipment_id=? AND e.serial_key=? AND e.serial_key <> '' AND e.serial=?
                ORDER BY e.source_row
            ''', (shipment_id, normalize_serial(raw), raw)).fetchall()
            scoped = next((item for item in matches if box == BoxScope(item['case_no'], item['box_name'], item['site'])), None)
            row = scoped if scoped is not None else (matches[0] if len(matches) == 1 else None)
            actual_case = row['case_no'] if row else ''
            part = row['part_no'] if row else ''
            actual_box = row['box_name'] if row else ''
            if not matches:
                status, message = 'UNKNOWN', 'Serial không có trong SN LIST.'
            elif box and scoped is None:
                locations = ', '.join(
                    f"{item['box_name'] or '(Không có mã hộp)'} ({case_label(item['site'], item['case_no'])})"
                    for item in matches
                )
                status = 'WRONG_BOX'
                message = f'S/N thuộc hộp {locations}. Hãy mở đúng hộp.'
            elif row is None:
                status, message = 'INVALID', 'S/N có ở nhiều hộp. Hãy mở Box Number trước khi quét.'
            elif row['received_at']:
                status = 'DUPLICATE'
                message = f'S/N đã quét trong hộp {actual_box or "—"} ({case_label(row["site"], actual_case)}).'
            elif selected and selected != actual_case:
                status, message = 'WRONG_CASE', f'Sai kiện: đang chọn {selected}, S/N thuộc kiện {actual_case}.'
            else:
                status = 'ACCEPTED'
                message = f'Đã đối chiếu S/N: {case_label(row["site"], actual_case)} | Part {part} | Hộp {actual_box or "—"}.'
            quantity_item_id = None
            if status in ('ACCEPTED', 'DUPLICATE') and row['expected_qty'] != '1' and row['checked_at'] is None:
                quantity_item_id = row['id']
                message += ' Chờ kiểm số lượng thực nhận.'
            now = timestamp()
            # Keep the legacy NOT NULL column so existing databases can still be opened.
            cur = self.conn.execute('''
                INSERT INTO scan_events(shipment_id,item_id,raw_payload,parsed_serial,selected_case,selected_box,
                    selected_site,status,message,scanned_at) VALUES (?,?,?,?,?,?,?,?,?,?)
            ''', (shipment_id, row['id'] if row else None, raw, raw, selected,
                  box.box_name if box else None, box.site if box else None, status, message, now))
            if status == 'ACCEPTED':
                self.conn.execute('INSERT INTO receipts(item_id, scan_event_id, received_at) VALUES (?,?,?)',
                                  (row['id'], cur.lastrowid, now))
                self.conn.execute('DELETE FROM missing_serials WHERE item_id=?', (row['id'],))
        if row is None:
            return ScanResult(status, message, raw)
        return ScanResult(
            status, message, raw, actual_case, part, actual_box, quantity_item_id,
            description=row['description'], site=row['site'], expected_qty=row['expected_qty'],
            uom=row['uom'], ctn_no=row['ctn_no'],
        )

    def scan_history(self, shipment_id: int, limit: int = 300) -> list[sqlite3.Row]:
        return self.conn.execute('''
            SELECT s.*, e.box_name AS actual_box, e.site AS actual_site, COALESCE(e.case_no,'') AS actual_case,
                COALESCE(e.part_no,'') AS part_no
            FROM scan_events s LEFT JOIN expected_items e ON e.id=s.item_id
            WHERE s.shipment_id=? ORDER BY s.id DESC LIMIT ?
        ''', (shipment_id, limit)).fetchall()

    def serials(self, shipment_id: int, box: BoxScope | None = None) -> list[sqlite3.Row]:
        return self.conn.execute('''
            SELECT e.*, r.received_at, q.checked_at, m.confirmed_at AS missing_at
            FROM expected_items e
            LEFT JOIN receipts r ON r.item_id=e.id
            LEFT JOIN quantity_checks q ON q.item_id=e.id
            LEFT JOIN missing_serials m ON m.item_id=e.id
            WHERE e.shipment_id=? AND e.serial_key<>'' AND (? IS NULL OR (e.site=? AND e.case_no=? AND e.box_name=?))
            ORDER BY e.site, CAST(e.case_no AS INTEGER), e.case_no, e.source_row
        ''', (shipment_id, box.site if box else None, box.site if box else None, box.case_no if box else None,
              box.box_name if box else None)).fetchall()

    def nonserial_items(self, shipment_id: int) -> list[sqlite3.Row]:
        return [row for row in self.quantity_items(shipment_id) if not row['serial_key']]

    def quantity_items(self, shipment_id: int, box: BoxScope | None = None) -> list[sqlite3.Row]:
        return self.conn.execute(f'''
            SELECT e.*, q.actual_qty, q.checked_at, r.received_at, m.confirmed_at AS missing_at
            FROM expected_items e
            LEFT JOIN quantity_checks q ON q.item_id=e.id
            LEFT JOIN receipts r ON r.item_id=e.id
            LEFT JOIN missing_serials m ON m.item_id=e.id
            WHERE e.shipment_id=? AND {REQUIRES_QUANTITY} AND (? IS NULL OR (e.site=? AND e.case_no=? AND e.box_name=?))
            ORDER BY e.site, CAST(e.case_no AS INTEGER), e.case_no, e.source_row
        ''', (shipment_id, box.site if box else None, box.site if box else None, box.case_no if box else None,
              box.box_name if box else None)).fetchall()

    def set_actual_qty(self, shipment_id: int, item_id: int, quantity: str, *, box: BoxScope | None = None) -> None:
        if box and not self.is_box_opened(shipment_id, box):
            raise ValueError('Hãy mở Box Number trước khi kiểm số lượng.')
        row = self.conn.execute(f'''
            SELECT e.case_no, e.box_name, e.site FROM expected_items e WHERE e.id=? AND e.shipment_id=? AND {REQUIRES_QUANTITY}
        ''', (item_id, shipment_id)).fetchone()
        if row is None or (box and box != BoxScope(row['case_no'], row['box_name'], row['site'])):
            raise ValueError('Dòng này không thuộc danh sách kiểm số lượng của hộp đang mở.')
        try:
            qty = Decimal(str(quantity).strip().replace(',', '.'))
        except InvalidOperation as exc:
            raise ValueError('Số lượng không hợp lệ.') from exc
        if not qty.is_finite() or qty < 0:
            raise ValueError('Số lượng phải lớn hơn hoặc bằng 0.')
        with self.conn:
            self.conn.execute('''
                INSERT INTO quantity_checks(item_id,actual_qty,checked_at) VALUES (?,?,?)
                ON CONFLICT(item_id) DO UPDATE SET actual_qty=excluded.actual_qty,checked_at=excluded.checked_at
            ''', (item_id, format(qty.normalize(), 'f'), timestamp()))

    def set_serial_missing(self, shipment_id: int, item_id: int, box: BoxScope, missing: bool) -> None:
        with self.conn:
            self.conn.execute('BEGIN IMMEDIATE')
            if not self.is_box_opened(shipment_id, box):
                raise ValueError('Hãy mở Box Number trước khi xác nhận thiếu.')
            row = self.conn.execute('''
                SELECT 1 FROM expected_items e LEFT JOIN receipts r ON r.item_id=e.id
                WHERE e.id=? AND e.shipment_id=? AND e.site=? AND e.case_no=? AND e.box_name=?
                    AND e.serial_key<>'' AND r.item_id IS NULL
            ''', (item_id, shipment_id, box.site, box.case_no, box.box_name)).fetchone()
            if not row:
                raise ValueError('Chỉ có thể xác nhận thiếu S/N chưa quét thuộc hộp đang mở.')
            if missing:
                self.conn.execute('INSERT OR IGNORE INTO missing_serials VALUES (?, ?)', (item_id, timestamp()))
            else:
                self.conn.execute('DELETE FROM missing_serials WHERE item_id=?', (item_id,))

    def events_by_status(self, shipment_id: int, status: str) -> list[sqlite3.Row]:
        return self.conn.execute('''
            SELECT s.*, e.box_name AS actual_box, e.site AS actual_site, COALESCE(e.case_no,'') AS actual_case,
                COALESCE(e.part_no,'') AS part_no
            FROM scan_events s LEFT JOIN expected_items e ON e.id=s.item_id
            WHERE s.shipment_id=? AND s.status=? ORDER BY s.id
        ''', (shipment_id, status)).fetchall()

    def all_events(self, shipment_id: int) -> list[sqlite3.Row]:
        return self.conn.execute('''
            SELECT s.*, e.box_name AS actual_box, e.site AS actual_site, COALESCE(e.case_no,'') AS actual_case,
                COALESCE(e.part_no,'') AS part_no
            FROM scan_events s LEFT JOIN expected_items e ON e.id=s.item_id
            WHERE s.shipment_id=? ORDER BY s.id
        ''', (shipment_id,)).fetchall()
