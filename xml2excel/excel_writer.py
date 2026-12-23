"""Ghi dữ liệu hóa đơn vào bản sao ``template.xlsx`` (Sheet1, từ dòng 2)."""

from __future__ import annotations

import os
import tempfile
from copy import copy
from dataclasses import dataclass
from pathlib import Path
from typing import Sequence

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.workbook.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from .xml_parser import Invoice, InvoiceTypeCatalog, build_type_catalog

DATA_SHEET_NAME = "Sheet1"
LOOKUP_SHEET_NAME = "Sheet2"
FIRST_DATA_ROW = 2
MAX_EXCEL_ROW = 1_048_576
TABLE_COLUMNS = 8  # A..H
TOTAL_NUMBER_FORMAT = "#,##0"
TEXT_NUMBER_FORMAT = "@"

COLUMN_NUMBER_FORMATS: dict[int, str] = {
    1: "0",  # STT
    2: TEXT_NUMBER_FORMAT,  # Ngày hóa đơn (DD/MM/YYYY, dạng text)
    3: TEXT_NUMBER_FORMAT,  # Số hóa đơn (giữ số 0 dẫn đầu)
    4: TEXT_NUMBER_FORMAT,  # Ký hiệu hóa đơn
    5: TEXT_NUMBER_FORMAT,  # MST người bán
    6: TEXT_NUMBER_FORMAT,  # Loại hóa đơn
    8: TOTAL_NUMBER_FORMAT,  # Tổng cộng (VND)
}

# Định dạng cho các dòng dữ liệu mới khi template chưa có dòng dữ liệu nào để kế thừa.
_THIN_SIDE = Side(style="thin", color="FF000000")
_DATA_BORDER = Border(left=_THIN_SIDE, right=_THIN_SIDE, top=_THIN_SIDE, bottom=_THIN_SIDE)
_DATA_FONT = Font(name="Calibri", size=11, color="FF000000")
_DATA_ALIGNMENTS: dict[int, Alignment] = {
    1: Alignment(horizontal="center", vertical="center"),
    2: Alignment(horizontal="center", vertical="center"),
    3: Alignment(horizontal="center", vertical="center"),
    4: Alignment(horizontal="center", vertical="center"),
    5: Alignment(horizontal="center", vertical="center"),
    6: Alignment(horizontal="center", vertical="center"),
    7: Alignment(horizontal="left", vertical="center"),
    8: Alignment(horizontal="right", vertical="center"),
}


class TemplateError(Exception):
    """Không mở được file mẫu hoặc file mẫu không đúng cấu trúc."""


class OutputWriteError(Exception):
    """Không thể ghi file Excel kết quả."""


@dataclass(frozen=True)
class WriteSummary:
    """Thông tin tóm tắt sau khi ghi dữ liệu vào Excel."""

    output_path: Path
    rows_written: int
    start_row: int
    last_row: int
    first_stt: int
    existing_rows: int


# ---------------------------------------------------------------------------
# Đọc template
# ---------------------------------------------------------------------------

def _open_workbook(template_path: Path) -> Workbook:
    if not template_path.exists():
        raise TemplateError(f"Không tìm thấy file mẫu: {template_path}")
    if not template_path.is_file():
        raise TemplateError(f"Đường dẫn file mẫu không phải là file: {template_path}")
    try:
        return load_workbook(filename=str(template_path))
    except Exception as exc:  # openpyxl ném nhiều loại lỗi khác nhau với file hỏng
        raise TemplateError(
            f"Không mở được file Excel mẫu '{template_path.name}': {exc}"
        ) from exc


def _get_data_sheet(workbook: Workbook) -> Worksheet:
    if DATA_SHEET_NAME not in workbook.sheetnames:
        raise TemplateError(
            f"File mẫu không có sheet '{DATA_SHEET_NAME}'. "
            "Vui lòng dùng đúng file template.xlsx của ứng dụng."
        )
    return workbook[DATA_SHEET_NAME]


def _catalog_from_workbook(workbook: Workbook) -> InvoiceTypeCatalog:
    rows: list[tuple[object, object]] = []
    if LOOKUP_SHEET_NAME in workbook.sheetnames:
        lookup_sheet = workbook[LOOKUP_SHEET_NAME]
        # Cột D = Mã, cột E = Loại hóa đơn; dữ liệu bắt đầu từ dòng 2.
        for row in lookup_sheet.iter_rows(min_row=2, min_col=4, max_col=5, values_only=True):
            if not row:
                continue
            code = row[0] if len(row) > 0 else None
            description = row[1] if len(row) > 1 else None
            if code is not None and description is not None:
                rows.append((code, description))
    return build_type_catalog(rows)


def load_type_catalog(template_path: str | Path) -> InvoiceTypeCatalog:
    """Mở template, kiểm tra hợp lệ và nạp bảng mã loại hóa đơn từ Sheet2."""
    workbook = _open_workbook(Path(template_path))
    try:
        _get_data_sheet(workbook)
        return _catalog_from_workbook(workbook)
    finally:
        workbook.close()


# ---------------------------------------------------------------------------
# Xác định vị trí dòng trống / số thứ tự
# ---------------------------------------------------------------------------

def _has_value(value: object) -> bool:
    if value is None:
        return False
    if isinstance(value, str):
        return bool(value.strip())
    return True


def _collect_occupied_rows(sheet: Worksheet) -> set[int]:
    """Tập hợp các dòng >= 2 đã có ít nhất một giá trị trong cột A..H.

    Chỉ ô có giá trị mới được tính; các ô chỉ có định dạng (như H20 trong template)
    không bị coi là dữ liệu. Dùng cache ô của openpyxl để không phải duyệt tới max_row
    (template có thể có max_row = 1.048.576).
    """
    occupied: set[int] = set()
    cached_cells = getattr(sheet, "_cells", None)
    if cached_cells is not None:
        for (row_idx, col_idx), cell in cached_cells.items():
            if row_idx >= FIRST_DATA_ROW and 1 <= col_idx <= TABLE_COLUMNS and _has_value(cell.value):
                occupied.add(row_idx)
        return occupied

    # Phương án dự phòng nếu openpyxl đổi cấu trúc nội bộ.
    for row in sheet.iter_rows(min_row=FIRST_DATA_ROW, max_col=TABLE_COLUMNS):
        if any(_has_value(cell.value) for cell in row):
            occupied.add(row[0].row)
    return occupied


def _next_serial_number(sheet: Worksheet, occupied: set[int]) -> int:
    """STT tiếp theo = max STT đã có + 1; nếu không có STT số thì = số dòng dữ liệu + 1."""
    max_stt = 0
    for row_idx in occupied:
        value = sheet.cell(row=row_idx, column=1).value
        number: int | None = None
        if isinstance(value, bool):
            number = None
        elif isinstance(value, int):
            number = value
        elif isinstance(value, float) and value.is_integer():
            number = int(value)
        elif isinstance(value, str) and value.strip().isdigit():
            number = int(value.strip())
        if number is not None and number > max_stt:
            max_stt = number
    return max_stt + 1 if max_stt > 0 else len(occupied) + 1


def _apply_fresh_style(cell, column: int) -> None:
    cell.font = copy(_DATA_FONT)
    cell.border = copy(_DATA_BORDER)
    cell.alignment = copy(_DATA_ALIGNMENTS[column])
    if column in COLUMN_NUMBER_FORMATS:
        cell.number_format = COLUMN_NUMBER_FORMATS[column]


def _save_atomically(workbook: Workbook, output_path: Path) -> None:
    """Lưu ra file tạm cùng thư mục rồi thay thế, tránh làm hỏng file đích khi lỗi giữa chừng."""
    tmp_path: Path | None = None
    try:
        output_path.parent.mkdir(parents=True, exist_ok=True)
        fd, tmp_name = tempfile.mkstemp(
            prefix=f".{output_path.stem}_", suffix=".tmp.xlsx", dir=str(output_path.parent)
        )
        os.close(fd)
        tmp_path = Path(tmp_name)
        workbook.save(str(tmp_path))
        # mkstemp tạo file quyền 0600; nới quyền đọc theo mặc định để file kết quả dễ chia sẻ.
        if os.name != "nt":
            try:
                os.chmod(tmp_path, 0o644)
            except OSError:
                pass
        os.replace(str(tmp_path), str(output_path))
        tmp_path = None
    except PermissionError as exc:
        raise OutputWriteError(
            f"Không thể ghi '{output_path.name}'. File có thể đang được mở trong Excel "
            "hoặc thư mục không có quyền ghi. Hãy đóng file rồi thử lại."
        ) from exc
    except FileExistsError as exc:
        raise OutputWriteError(f"Không thể tạo thư mục/file kết quả '{output_path}': {exc}") from exc
    except OSError as exc:
        raise OutputWriteError(f"Không thể ghi file kết quả '{output_path}': {exc}") from exc
    finally:
        if tmp_path is not None:
            try:
                tmp_path.unlink(missing_ok=True)
            except OSError:
                pass


# ---------------------------------------------------------------------------
# Ghi dữ liệu
# ---------------------------------------------------------------------------

def write_invoices(
    template_path: str | Path,
    output_path: str | Path,
    invoices: Sequence[Invoice],
    *,
    overwrite: bool = False,
) -> WriteSummary:
    """Ghi ``invoices`` vào Sheet1 của bản sao template, bắt đầu từ dòng trống đầu tiên sau dòng 1.

    - Giữ nguyên dòng 1 (header), định dạng/border/font của template và toàn bộ Sheet2.
    - Không ghi đè các dòng đã có dữ liệu: mỗi hóa đơn được đặt vào dòng trống kế tiếp.
    - STT tiếp nối theo giá trị lớn nhất đang có trong cột A.
    - Ghi nguyên tử qua file tạm rồi ``os.replace``.
    """
    template_path = Path(template_path)
    output_path = Path(output_path)
    invoices = list(invoices)
    if not invoices:
        raise ValueError("Không có hóa đơn nào để ghi")

    if output_path.exists() and not overwrite:
        raise OutputWriteError(
            f"File kết quả đã tồn tại: {output_path}. Bật ghi đè nếu bạn muốn thay thế."
        )

    workbook = _open_workbook(template_path)
    try:
        sheet = _get_data_sheet(workbook)
        occupied = _collect_occupied_rows(sheet)
        existing_count = len(occupied)

        next_row = FIRST_DATA_ROW
        while next_row in occupied:
            next_row += 1
        if next_row > MAX_EXCEL_ROW:
            raise OutputWriteError("Sheet1 đã đầy, không còn dòng trống để ghi.")

        start_row = next_row
        next_stt = _next_serial_number(sheet, occupied)

        # Nếu template đã có dữ liệu, kế thừa định dạng của dòng dữ liệu cuối cùng.
        prototype_styles: dict[int, object | None] = {}
        if occupied:
            prototype_row = max(occupied)
            for column in range(1, TABLE_COLUMNS + 1):
                proto_cell = sheet.cell(row=prototype_row, column=column)
                prototype_styles[column] = copy(proto_cell._style) if proto_cell.has_style else None
        else:
            prototype_styles = {column: None for column in range(1, TABLE_COLUMNS + 1)}

        last_row = start_row - 1
        row_idx = next_row
        stt = next_stt
        for invoice in invoices:
            while row_idx in occupied:
                row_idx += 1
            if row_idx > MAX_EXCEL_ROW:
                raise OutputWriteError(
                    f"Không đủ dòng trống trong Sheet1 để ghi {len(invoices)} hóa đơn."
                )

            values = (
                stt,
                invoice.issued_date,
                invoice.invoice_number,
                invoice.invoice_symbol,
                invoice.seller_tax_code,
                invoice.invoice_type,
                invoice.seller_name,
                invoice.total_amount,
            )
            for column, value in enumerate(values, start=1):
                cell = sheet.cell(row=row_idx, column=column)
                style = prototype_styles.get(column)
                cell.value = value
                if style is not None:
                    cell._style = copy(style)
                    if column in COLUMN_NUMBER_FORMATS:
                        cell.number_format = COLUMN_NUMBER_FORMATS[column]
                else:
                    _apply_fresh_style(cell, column)

            occupied.add(row_idx)
            last_row = row_idx
            row_idx += 1
            stt += 1

        _save_atomically(workbook, output_path)
        return WriteSummary(
            output_path=output_path,
            rows_written=len(invoices),
            start_row=start_row,
            last_row=last_row,
            first_stt=next_stt,
            existing_rows=existing_count,
        )
    finally:
        workbook.close()
