# -*- mode: python ; coding: utf-8 -*-
"""Cấu hình PyInstaller cho XML2Excel (Windows, dạng onedir).

Kết quả: dist/XML2Excel_Portable/XML2Excel.exe cùng thư mục _internal.
Sau khi build, chạy tools/assemble_portable.py (hoặc build_portable.bat / build.ps1)
để sao chép template.xlsx, README.txt và tạo file zip.
"""

from pathlib import Path

from PyInstaller.utils.hooks import collect_all

project_root = Path(SPECPATH)

datas = [(str(project_root / "assets" / "app.ico"), "assets")]
binaries = []
hiddenimports = ["xml2excel.gui", "xml2excel.cli", "xml2excel.paths", "xml2excel.pdf_parser"]

# openpyxl là thư viện thuần Python; gom toàn bộ module con để tránh thiếu import động.
openpyxl_datas, openpyxl_binaries, openpyxl_hiddenimports = collect_all("openpyxl")
datas += openpyxl_datas
binaries += openpyxl_binaries
hiddenimports += openpyxl_hiddenimports

# pdfplumber + pdfminer.six có nhiều import động (font, cmap, encoding, thư viện mã hóa).
pdfplumber_datas, pdfplumber_binaries, pdfplumber_hiddenimports = collect_all("pdfplumber")
datas += pdfplumber_datas
binaries += pdfplumber_binaries
hiddenimports += pdfplumber_hiddenimports

pdfminer_datas, pdfminer_binaries, pdfminer_hiddenimports = collect_all("pdfminer")
datas += pdfminer_datas
binaries += pdfminer_binaries
hiddenimports += pdfminer_hiddenimports

a = Analysis(
    [str(project_root / "main.py")],
    pathex=[str(project_root)],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    # Chỉ trích xuất văn bản PDF, không render ảnh và không dùng các thư viện khoa học/đồ thị;
    # loại bỏ các gói nặng không cần thiết để giảm dung lượng bản portable.
    excludes=[
        "tests",
        "tools",
        "PIL",
        "pypdfium2",
        "matplotlib",
        "numpy",
        "scipy",
        "pandas",
        "sympy",
        "pytest",
        "IPython",
        "tkinter.test",
        "unittest",
        "doctest",
    ],
    noarchive=False,
    optimize=0,
)

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name="XML2Excel",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=str(project_root / "assets" / "app.ico"),
    version=str(project_root / "packaging" / "version_info.txt"),
)

coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=False,
    upx_exclude=[],
    name="XML2Excel_Portable",
)
