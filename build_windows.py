"""Build the standalone Windows executable from the project directory."""
from pathlib import Path
import subprocess
import sys

from PIL import Image


def main() -> None:
    project = Path(__file__).resolve().parent
    build = project / 'build'
    build.mkdir(exist_ok=True)
    logo_path = project / 'logo-blue.png'
    icon_path = build / 'logo-blue.ico'

    with Image.open(logo_path) as original:
        logo = original.convert('RGBA')
    logo.thumbnail((240, 240), Image.Resampling.LANCZOS)
    icon = Image.new('RGBA', (256, 256))
    icon.alpha_composite(logo, ((256 - logo.width) // 2, (256 - logo.height) // 2))
    icon.save(icon_path, sizes=[(size, size) for size in (16, 24, 32, 48, 64, 128, 256)])

    subprocess.run(
        [sys.executable, '-m', 'PyInstaller', '--noconfirm', '--onefile', '--windowed',
         '--name', 'HuaweiWarehouseChecker', '--icon', str(icon_path),
         '--add-data', f'{logo_path}:.', '--add-data', f'{icon_path}:.',
         '--specpath', str(build), '--workpath', str(build / 'pyinstaller'), 'main.py'],
        cwd=project,
        check=True,
    )


if __name__ == '__main__':
    main()
