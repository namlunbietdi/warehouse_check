"""Run this file in PyCharm after installing requirements.txt."""
from pathlib import Path
import sys


def main() -> int:
    try:
        from PySide6.QtGui import QIcon
        from PySide6.QtWidgets import QApplication
        from warehouse_checker.ui import APP_STYLE, WarehouseWindow
    except ModuleNotFoundError as exc:
        print('Thiếu thư viện:', exc)
        print('Hãy mở Terminal trong PyCharm và chạy: pip install -r requirements.txt')
        return 1

    app = QApplication(sys.argv)
    icon_path = Path(__file__).resolve().with_name('logo-blue.ico')
    if not icon_path.is_file():
        icon_path = icon_path.with_suffix('.png')
    app.setWindowIcon(QIcon(str(icon_path)))
    app.setStyle('Fusion')
    app.setStyleSheet(APP_STYLE)
    window = WarehouseWindow()
    window.show()
    return app.exec()


if __name__ == '__main__':
    raise SystemExit(main())
