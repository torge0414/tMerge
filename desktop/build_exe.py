import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent

def main() -> None:
    cmd = [
        sys.executable,
        "-m",
        "PyInstaller",
        "--noconfirm",
        "--clean",
        "--onefile",
        "--windowed",
        "--name",
        "tMerge",
        "--icon",
        str(ROOT / "desktop" / "tmerge.ico"),
        "--add-data",
        f"{ROOT / 'dist' / 'index.html'};dist",
        "--add-data",
        f"{ROOT / 'desktop' / 'tmerge.ico'};desktop",
        "--collect-all",
        "webview",
        "--collect-all",
        "pythonnet",
        "--collect-all",
        "clr_loader",
        "--distpath",
        str(ROOT / "release"),
        "--workpath",
        str(ROOT / "build_pyi"),
        "--specpath",
        str(ROOT / "build_pyi"),
        str(ROOT / "desktop" / "main.py"),
    ]
    subprocess.run(cmd, check=True, cwd=str(ROOT))

if __name__ == "__main__":
    main()
