"""Các đường dẫn mặc định của ứng dụng (hoạt động cả khi chạy nguồn và khi đóng gói)."""

from __future__ import annotations

import sys
from pathlib import Path


def get_app_dir() -> Path:
    """Thư mục chứa file thực thi (frozen) hoặc thư mục gốc dự án (khi chạy nguồn)."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent.parent


def get_resource_path(relative_path: str) -> Path:
    """Đường dẫn tới tài nguyên đi kèm (trong bản PyInstaller onedir là ``_internal``)."""
    base = getattr(sys, "_MEIPASS", None)
    if base:
        return Path(base) / relative_path
    return Path(__file__).resolve().parent.parent / relative_path


def default_template_path() -> Path:
    """``template.xlsx`` đặt cạnh ``.exe`` (hoặc ở thư mục gốc dự án khi chạy nguồn)."""
    return get_app_dir() / "template.xlsx"


def default_input_dir() -> Path | None:
    """Thư mục ``Input`` cạnh ứng dụng nếu có."""
    candidate = get_app_dir() / "Input"
    return candidate if candidate.is_dir() else None


def default_output_dir() -> Path:
    """Thư mục ``Output`` cạnh ứng dụng (sẽ được tạo khi ghi kết quả nếu chưa có)."""
    return get_app_dir() / "Output"
