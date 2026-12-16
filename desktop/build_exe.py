import json
import re
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent


def read_app_version() -> str:
    pkg = json.loads((ROOT / "package.json").read_text(encoding="utf-8"))
    pkg_version = str(pkg["version"]).strip()

    updater_src = (ROOT / "desktop" / "updater.py").read_text(encoding="utf-8")
    match = re.search(r'^APP_VERSION\s*=\s*"([^"]+)"', updater_src, re.MULTILINE)
    if not match:
        raise RuntimeError("Could not find APP_VERSION in desktop/updater.py")
    updater_version = match.group(1).strip()

    if pkg_version != updater_version:
        raise RuntimeError(
            f"Version mismatch: package.json={pkg_version!r} vs desktop/updater.py={updater_version!r}"
        )
    return pkg_version


def parse_quad_version(version: str) -> tuple[int, int, int, int]:
    core = re.split(r"[-+]", version.lstrip("vV"), maxsplit=1)[0]
    nums = [int(part) for part in re.findall(r"\d+", core)[:4]]
    while len(nums) < 4:
        nums.append(0)
    return nums[0], nums[1], nums[2], nums[3]


def write_version_info(version: str, target_path: Path) -> Path:
    quad = parse_quad_version(version)
    quad_str = ".".join(str(n) for n in quad)
    content = f"""# UTF-8
VSVersionInfo(
  ffi=FixedFileInfo(
    filevers={quad},
    prodvers={quad},
    mask=0x3f,
    flags=0x0,
    OS=0x40004,
    fileType=0x1,
    subtype=0x0,
    date=(0, 0)
  ),
  kids=[
    StringFileInfo([
      StringTable(
        '040904B0',
        [
          StringStruct('CompanyName', 'torge0414'),
          StringStruct('FileDescription', 'tMerge - Desktop Excel Diff & Merge Tool'),
          StringStruct('FileVersion', '{quad_str}'),
          StringStruct('InternalName', 'tMerge'),
          StringStruct('LegalCopyright', 'Copyright (c) 2026 torge0414 (MIT License)'),
          StringStruct('OriginalFilename', 'tMerge.exe'),
          StringStruct('ProductName', 'tMerge'),
          StringStruct('ProductVersion', '{version}'),
        ]
      )
    ]),
    VarFileInfo([VarStruct('Translation', [1033, 1200])])
  ]
)
"""
    target_path.parent.mkdir(parents=True, exist_ok=True)
    target_path.write_text(content, encoding="utf-8")
    return target_path


def main() -> None:
    version = read_app_version()
    version_file = write_version_info(version, ROOT / "build_pyi" / "version_info.txt")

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
        "--version-file",
        str(version_file),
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
