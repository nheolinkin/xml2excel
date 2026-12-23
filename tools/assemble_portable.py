"""Hoàn thiện thư mục portable sau khi PyInstaller build.

- Kiểm tra ``dist/XML2Excel_Portable/XML2Excel.exe`` tồn tại.
- Sao chép ``template.xlsx`` và ``packaging/README.txt`` vào cạnh file .exe.
- Tạo ``dist/XML2Excel_Portable.zip`` để tiện chia sẻ (trừ khi dùng ``--no-zip``).
"""

from __future__ import annotations

import argparse
import shutil
import sys
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DIST = ROOT / "dist"
PORTABLE_DIR = DIST / "XML2Excel_Portable"
ZIP_PATH = DIST / "XML2Excel_Portable.zip"


def _format_size(num_bytes: int) -> str:
    value = float(num_bytes)
    for unit in ("B", "KB", "MB", "GB"):
        if value < 1024 or unit == "GB":
            return f"{value:.0f} {unit}" if unit == "B" else f"{value:.1f} {unit}"
        value /= 1024
    return f"{num_bytes} B"


def _directory_size(path: Path) -> int:
    return sum(item.stat().st_size for item in path.rglob("*") if item.is_file())


def _configure_console() -> None:
    """Tránh lỗi UnicodeEncodeError trên console Windows dùng bảng mã cũ (cp1252...)."""
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(errors="replace")  # type: ignore[union-attr]
        except Exception:
            pass


def assemble(copy_readme: bool = True) -> None:
    exe = PORTABLE_DIR / "XML2Excel.exe"
    if not exe.is_file():
        print(f"[assemble] ERROR: missing {exe}", file=sys.stderr)
        print(
            "[assemble] Run 'python -m PyInstaller --noconfirm --clean XML2Excel.spec' first.",
            file=sys.stderr,
        )
        raise SystemExit(1)

    template_src = ROOT / "template.xlsx"
    readme_src = ROOT / "packaging" / "README.txt"
    if not template_src.is_file():
        print(f"[assemble] ERROR: missing template file: {template_src}", file=sys.stderr)
        raise SystemExit(1)
    if copy_readme and not readme_src.is_file():
        print(f"[assemble] ERROR: missing readme file: {readme_src}", file=sys.stderr)
        raise SystemExit(1)

    shutil.copyfile(template_src, PORTABLE_DIR / "template.xlsx")
    if copy_readme:
        shutil.copyfile(readme_src, PORTABLE_DIR / "README.txt")

    print(f"[assemble] Copied template.xlsx and README.txt into {PORTABLE_DIR}")


def create_zip() -> Path:
    if ZIP_PATH.exists():
        ZIP_PATH.unlink()

    files = sorted(
        (item for item in PORTABLE_DIR.rglob("*") if item.is_file()),
        key=lambda p: p.relative_to(DIST).as_posix().casefold(),
    )
    with zipfile.ZipFile(ZIP_PATH, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=9) as archive:
        for file_path in files:
            arcname = (Path(PORTABLE_DIR.name) / file_path.relative_to(PORTABLE_DIR)).as_posix()
            archive.write(file_path, arcname)
    return ZIP_PATH


def main(argv: list[str] | None = None) -> int:
    _configure_console()
    parser = argparse.ArgumentParser(description="Assemble the portable XML2Excel folder after PyInstaller build.")
    parser.add_argument("--no-zip", action="store_true", help="Do not create the .zip archive")
    parser.add_argument("--no-readme", action="store_true", help="Do not copy README.txt (testing only)")
    args = parser.parse_args(argv)

    assemble(copy_readme=not args.no_readme)
    print(f"[assemble] Portable folder: {PORTABLE_DIR} ({_format_size(_directory_size(PORTABLE_DIR))})")
    if not args.no_zip:
        zip_path = create_zip()
        print(f"[assemble] Zip archive: {zip_path} ({_format_size(zip_path.stat().st_size)})")
    print(f"[assemble] Ready: {PORTABLE_DIR / 'XML2Excel.exe'}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
