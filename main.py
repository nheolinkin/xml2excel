"""Entry point cho PyInstaller và khi chạy trực tiếp ``python main.py``."""

from xml2excel.cli import main

if __name__ == "__main__":
    raise SystemExit(main())
