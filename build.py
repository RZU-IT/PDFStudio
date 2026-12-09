import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
OUTPUT = ROOT / "dist"
RESOURCES = ROOT / 'scripts/images/app_icon.ico'
ICON = RESOURCES if RESOURCES.is_file() else RESOURCES / "app_icon.ico"
command = [sys.executable, "-m", "PyInstaller", "--noconfirm", "--onefile",
           "--noconsole", "--noupx", "--name", 'RZU_PDFStudio',
           "--icon", str(ICON), "--add-data", str(RESOURCES) + ";" + '.',
           "--distpath", str(OUTPUT), "--workpath", str(ROOT / "build"),
           "--specpath", str(ROOT / "build"), *[], str(ROOT / 'scripts/run.py')]
subprocess.run(command, cwd=ROOT, check=True)
print(OUTPUT / ('RZU_PDFStudio' + ".exe"))
