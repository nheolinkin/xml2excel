"""Cho phép chạy ``python -m xml2excel``."""

from .cli import main

if __name__ == "__main__":
    raise SystemExit(main())
