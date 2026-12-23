"""Điều phối quét file XML/PDF, trích xuất hóa đơn và ghi kết quả Excel."""

from __future__ import annotations

import os
import re
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Callable

from .excel_writer import (
    OutputWriteError,
    TemplateError,
    WriteSummary,
    load_type_catalog,
    write_invoices,
)
from .pdf_parser import (
    MAX_DIAGNOSTIC_CHARS,
    PdfParseError,
    PdfParseResult,
    parse_invoice_pdf_with_info,
)
from .xml_parser import (
    Invoice,
    InvoiceParseError,
    NotInvoiceError,
    parse_invoice_xml,
)

AUTO_NAME_PREFIX = "HoaDon_GTGT_"
AUTO_NAME_FORMAT = "%Y%m%d_%H%M%S"

INPUT_EXTENSIONS = (".xml", ".pdf")

_INVALID_FILENAME_CHARS = set('<>:"/\\|?*')
_RESERVED_WINDOWS_NAMES = {
    "CON", "PRN", "AUX", "NUL",
    *(f"COM{i}" for i in range(1, 10)),
    *(f"LPT{i}" for i in range(1, 10)),
}

EventCallback = Callable[[dict], None]
LogLevel = str


class ExtractionError(Exception):
    """Lỗi ở mức phiên trích xuất (không thể bắt đầu hoặc không thể hoàn tất)."""


@dataclass(frozen=True)
class ExtractionRequest:
    """Tham số một phiên trích xuất."""

    input_dir: Path
    template_path: Path
    output_dir: Path | None = None
    output_name: str | None = None  # None = tự đặt tên HoaDon_GTGT_YYYYMMDD_HHMMSS.xlsx
    recursive: bool = False
    overwrite_template: bool = False  # ghi đè trực tiếp vào file mẫu
    overwrite_existing: bool = False  # cho phép ghi đè file kết quả đã tồn tại (khi đặt tên thủ công)
    deduplicate: bool = True  # bỏ qua hóa đơn trùng (ưu tiên giữ bản XML)


@dataclass(frozen=True)
class LogEntry:
    level: LogLevel  # info | success | warning | error | skip
    message: str


@dataclass(frozen=True)
class FileOutcome:
    path: Path
    relative_path: str
    status: str  # ok | skipped | duplicate | error
    message: str
    invoice: Invoice | None = None


@dataclass
class ExtractionResult:
    output_path: Path | None
    template_path: Path
    total_files: int = 0
    xml_files: int = 0
    pdf_files: int = 0
    parsed_files: int = 0
    xml_parsed_files: int = 0
    pdf_parsed_files: int = 0
    duplicate_files: int = 0
    skipped_files: int = 0
    error_files: int = 0
    written: int = 0
    start_row: int | None = None
    last_row: int | None = None
    existing_rows: int = 0
    messages: list[LogEntry] = field(default_factory=list)
    outcomes: list[FileOutcome] = field(default_factory=list)


@dataclass(frozen=True)
class _ParsedFile:
    path: Path
    relative_path: str
    kind: str  # xml | pdf
    invoice: Invoice
    pdf_result: PdfParseResult | None = None


# ---------------------------------------------------------------------------
# Quét file
# ---------------------------------------------------------------------------

def scan_input_files(input_dir: str | Path, recursive: bool = False) -> list[Path]:
    """Liệt kê file ``*.xml`` và ``*.pdf`` (không phân biệt hoa/thường) theo thứ tự ổn định.

    - ``recursive=False``: chỉ file nằm trực tiếp trong ``input_dir``.
    - ``recursive=True``: quét cả thư mục con; sắp xếp theo đường dẫn tương đối.
    """
    root = Path(input_dir).expanduser()
    if not root.exists():
        raise ExtractionError(f"Thư mục Input không tồn tại: {root}")
    if not root.is_dir():
        raise ExtractionError(f"Đường dẫn Input không phải là thư mục: {root}")
    root = root.resolve()

    def is_supported(name: str) -> bool:
        lower = name.lower()
        return lower.endswith(INPUT_EXTENSIONS)

    collected: list[Path] = []
    try:
        if recursive:
            for dirpath, dirnames, filenames in os.walk(root, followlinks=False):
                # Sắp xếp tại chỗ để thứ tự duyệt ổn định trên mọi hệ điều hành.
                dirnames.sort(key=lambda name: (name.casefold(), name))
                for name in filenames:
                    if not is_supported(name):
                        continue
                    candidate = Path(dirpath) / name
                    try:
                        if candidate.is_file():
                            collected.append(candidate)
                    except OSError:
                        continue
        else:
            with os.scandir(root) as entries:
                for entry in entries:
                    if not is_supported(entry.name):
                        continue
                    try:
                        if entry.is_file():
                            collected.append(Path(entry.path))
                    except OSError:
                        continue
    except OSError as exc:
        raise ExtractionError(f"Không thể đọc thư mục Input '{root}': {exc}") from exc

    def sort_key(path: Path):
        rel = path.relative_to(root).as_posix()
        return (rel.casefold(), rel)

    collected.sort(key=sort_key)
    return collected


def scan_xml_files(input_dir: str | Path, recursive: bool = False) -> list[Path]:
    """Tên hàm cũ được giữ để tương thích; nay quét cả ``.xml`` và ``.pdf``."""
    return scan_input_files(input_dir, recursive=recursive)


# ---------------------------------------------------------------------------
# Đặt tên file kết quả
# ---------------------------------------------------------------------------

def normalize_output_filename(name: str) -> str:
    """Kiểm tra và chuẩn hóa tên file kết quả do người dùng nhập (tự thêm ``.xlsx``)."""
    raw = (name or "").strip()
    if not raw or raw in {".", ".."}:
        raise ExtractionError("Tên file kết quả không được để trống.")

    if any(ch in _INVALID_FILENAME_CHARS or ord(ch) < 32 for ch in raw):
        raise ExtractionError(
            'Tên file kết quả chứa ký tự không hợp lệ (không được dùng < > : " / \\ | ? *).'
        )

    if not raw.lower().endswith(".xlsx"):
        raw += ".xlsx"

    stem = raw[:-5].strip()
    if not stem or stem in {".", ".."}:
        raise ExtractionError("Tên file kết quả không hợp lệ.")
    if stem.endswith(".") or stem.endswith(" "):
        raise ExtractionError("Tên file kết quả không được kết thúc bằng dấu chấm hoặc khoảng trắng.")
    if stem.split(".")[0].upper() in _RESERVED_WINDOWS_NAMES:
        raise ExtractionError(f"Tên file kết quả '{stem}' là tên dành riêng của Windows, vui lòng chọn tên khác.")
    if len(raw) > 255:
        raise ExtractionError("Tên file kết quả quá dài (tối đa 255 ký tự).")
    return f"{stem}.xlsx"


def auto_output_filename(now: datetime | None = None) -> str:
    """Tên file tự động dạng ``HoaDon_GTGT_YYYYMMDD_HHMMSS.xlsx``."""
    now = now or datetime.now()
    return f"{AUTO_NAME_PREFIX}{now.strftime(AUTO_NAME_FORMAT)}.xlsx"


def unique_output_path(output_dir: str | Path, now: datetime | None = None) -> Path:
    """Đường dẫn tự động chưa tồn tại; nếu trùng giây sẽ thêm hậu tố ``_2``, ``_3``..."""
    directory = Path(output_dir)
    base_name = auto_output_filename(now)
    stem = base_name[:-5]  # bỏ .xlsx
    candidate = directory / base_name
    counter = 2
    while candidate.exists():
        candidate = directory / f"{stem}_{counter}.xlsx"
        counter += 1
    return candidate


# ---------------------------------------------------------------------------
# Ghi log / sự kiện
# ---------------------------------------------------------------------------

def _emit(callback: EventCallback | None, event: dict) -> None:
    if callback is None:
        return
    try:
        callback(event)
    except Exception:
        # Lỗi hiển thị log không được phép làm dừng việc trích xuất.
        pass


def _format_amount(value: int | float) -> str:
    if isinstance(value, int):
        return f"{value:,}".replace(",", ".")
    text = f"{value:,.2f}".rstrip("0").rstrip(".")
    integer_part, _, decimal_part = text.partition(".")
    integer_part = integer_part.replace(",", ".")
    return f"{integer_part},{decimal_part}" if decimal_part else integer_part


def invoice_dedup_key(invoice: Invoice) -> tuple[str, str, str]:
    """Khóa nhận diện hóa đơn trùng: ``(MST NCC, Ký hiệu hóa đơn, Số hóa đơn)``."""
    return (
        re.sub(r"\s+", "", invoice.seller_tax_code).upper(),
        re.sub(r"\s+", "", invoice.invoice_symbol).upper(),
        re.sub(r"\s+", "", invoice.invoice_number),
    )


def _summary_counts(result: ExtractionResult) -> str:
    """Chuỗi tổng kết số lượng riêng cho XML, PDF, trùng, bỏ qua và lỗi."""
    return (
        f"XML đạt {result.xml_parsed_files}/{result.xml_files}, "
        f"PDF đạt {result.pdf_parsed_files}/{result.pdf_files}, "
        f"bỏ qua trùng {result.duplicate_files}, "
        f"bỏ qua không phải hóa đơn {result.skipped_files}, "
        f"lỗi {result.error_files}"
    )


# ---------------------------------------------------------------------------
# Trích xuất
# ---------------------------------------------------------------------------

def _plan_output(request: ExtractionRequest, template_path: Path, now: datetime) -> tuple[Path, bool]:
    """Xác định đường dẫn kết quả và có được phép ghi đè hay không (chưa tạo thư mục)."""
    if request.overwrite_template:
        return template_path, True

    if request.output_dir is not None:
        if str(request.output_dir).strip() == "":
            raise ExtractionError("Thư mục Output không được để trống.")
        output_dir = Path(request.output_dir).expanduser().resolve()
    else:
        output_dir = template_path.parent

    if output_dir.exists() and not output_dir.is_dir():
        raise ExtractionError(f"Đường dẫn Output không phải là thư mục: {output_dir}")

    if request.output_name is None:
        # Tự đặt tên: luôn chọn tên chưa tồn tại, không bao giờ ghi đè.
        return unique_output_path(output_dir, now), False

    filename = normalize_output_filename(request.output_name)
    output_path = output_dir / filename
    if output_path.exists() and not output_path.is_file():
        raise ExtractionError(f"Đường dẫn kết quả đã tồn tại và không phải là file: {output_path}")
    if output_path.exists() and not request.overwrite_existing:
        raise ExtractionError(
            f"File kết quả đã tồn tại: {output_path}. "
            "Hãy chọn tên khác hoặc xác nhận ghi đè."
        )
    return output_path, request.overwrite_existing


def _resolve_duplicates(
    parsed_entries: list[_ParsedFile],
    deduplicate: bool,
) -> tuple[list[_ParsedFile], dict[Path, _ParsedFile]]:
    """Xác định hóa đơn giữ lại và hóa đơn trùng bị bỏ qua.

    Khi bật chống trùng, mỗi khóa ``(MST NCC, ký hiệu, số hóa đơn)`` chỉ giữ một hóa đơn:
    ưu tiên bản XML (đầu tiên theo thứ tự file) nếu có, nếu không có XML thì giữ bản PDF đầu tiên.
    Trả về ``(danh sách giữ lại theo thứ tự file, map file_trùng -> file_được_giữ)``.
    """
    if not deduplicate or len(parsed_entries) < 2:
        return list(parsed_entries), {}

    first_xml_by_key: dict[tuple[str, str, str], _ParsedFile] = {}
    for entry in parsed_entries:
        if entry.kind == "xml":
            first_xml_by_key.setdefault(invoice_dedup_key(entry.invoice), entry)

    kept: list[_ParsedFile] = []
    first_pdf_by_key: dict[tuple[str, str, str], _ParsedFile] = {}
    duplicate_of: dict[Path, _ParsedFile] = {}

    for entry in parsed_entries:
        key = invoice_dedup_key(entry.invoice)
        xml_owner = first_xml_by_key.get(key)

        if entry.kind == "xml":
            if xml_owner is not None and xml_owner is not entry:
                duplicate_of[entry.path] = xml_owner
                continue
            kept.append(entry)
            continue

        # entry là PDF
        if xml_owner is not None:
            duplicate_of[entry.path] = xml_owner
            continue
        pdf_owner = first_pdf_by_key.get(key)
        if pdf_owner is not None:
            duplicate_of[entry.path] = pdf_owner
            continue
        first_pdf_by_key[key] = entry
        kept.append(entry)

    return kept, duplicate_of


def _short_diagnostic(text: str, limit: int = MAX_DIAGNOSTIC_CHARS) -> str:
    """Rút gọn dòng chẩn đoán PDF còn tối đa ``limit`` ký tự đã làm sạch."""
    cleaned = re.sub(r"\s+", " ", str(text or "")).strip()
    if len(cleaned) <= limit:
        return cleaned
    return cleaned[: max(1, limit - 1)].rstrip() + "…"


def run_extraction(
    request: ExtractionRequest,
    on_event: EventCallback | None = None,
    *,
    now: datetime | None = None,
) -> ExtractionResult:
    """Chạy một phiên trích xuất hoàn chỉnh.

    Mỗi file XML/PDF được xử lý độc lập: file không phải hóa đơn bị bỏ qua, file lỗi được ghi log
    và không làm dừng cả lô. Chỉ tạo file Excel khi có ít nhất một hóa đơn hợp lệ.

    Raises:
        ExtractionError: lỗi ở mức phiên (Input không hợp lệ, template hỏng, không ghi được file...).
    """
    now = now or datetime.now()
    messages: list[LogEntry] = []

    def log(level: LogLevel, message: str) -> None:
        messages.append(LogEntry(level, message))
        _emit(on_event, {"type": "log", "level": level, "message": message})

    input_dir = Path(request.input_dir).expanduser()
    template_path = Path(request.template_path).expanduser()
    input_ok = input_dir.exists() and input_dir.is_dir()
    template_ok = template_path.exists() and template_path.is_file()
    if not input_ok:
        if not input_dir.exists():
            raise ExtractionError(f"Thư mục Input không tồn tại: {input_dir}")
        raise ExtractionError(f"Đường dẫn Input không phải là thư mục: {input_dir}")
    if not template_ok:
        if not template_path.exists():
            raise ExtractionError(f"Không tìm thấy file Excel mẫu: {template_path}")
        raise ExtractionError(f"Đường dẫn file mẫu không phải là file: {template_path}")

    input_dir = input_dir.resolve()
    template_path = template_path.resolve()

    # Kiểm tra template và nạp bảng mã loại hóa đơn từ Sheet2 trước khi xử lý file.
    try:
        type_catalog = load_type_catalog(template_path)
    except TemplateError as exc:
        raise ExtractionError(str(exc)) from exc

    try:
        output_path, overwrite_allowed = _plan_output(request, template_path, now)
    except ExtractionError:
        raise
    except OSError as exc:
        raise ExtractionError(f"Không thể xác định đường dẫn kết quả: {exc}") from exc

    files = scan_input_files(input_dir, recursive=request.recursive)
    total = len(files)
    xml_total = sum(1 for path in files if path.suffix.lower() == ".xml")
    pdf_total = total - xml_total
    scope_text = "có quét thư mục con" if request.recursive else "chỉ trong thư mục trực tiếp"
    log(
        "info",
        f"Tìm thấy {total} file .xml/.pdf trong '{input_dir}' "
        f"({scope_text}; .xml: {xml_total}, .pdf: {pdf_total}).",
    )

    result = ExtractionResult(
        output_path=None,
        template_path=template_path,
        total_files=total,
        xml_files=xml_total,
        pdf_files=pdf_total,
        messages=messages,
    )

    if total == 0:
        log("warning", "Không tìm thấy file .xml hoặc .pdf nào để xử lý. Chưa tạo file kết quả.")
        return result

    parsed_entries: list[_ParsedFile] = []
    outcomes_by_path: dict[Path, FileOutcome] = {}

    for index, file_path in enumerate(files, start=1):
        relative = file_path.relative_to(input_dir).as_posix()
        kind = "pdf" if file_path.suffix.lower() == ".pdf" else "xml"
        _emit(on_event, {
            "type": "progress", "current": index - 1, "total": total,
            "index": index, "relative": relative,
        })
        log("info", f"Đang đọc [{index}/{total}]: {relative}")

        pdf_result: PdfParseResult | None = None
        try:
            if kind == "pdf":
                pdf_result = parse_invoice_pdf_with_info(file_path)
                invoice = pdf_result.invoice
            else:
                invoice = parse_invoice_xml(file_path, type_catalog)
        except NotInvoiceError as exc:
            result.skipped_files += 1
            message = str(exc)
            log("skip", f"Bỏ qua '{relative}' (không phải hóa đơn): {message}")
            outcomes_by_path[file_path] = FileOutcome(file_path, relative, "skipped", message)
        except (InvoiceParseError, PdfParseError) as exc:
            result.error_files += 1
            message = str(exc)
            log("error", f"Lỗi '{relative}': {message}")
            if kind == "pdf":
                diagnostic = getattr(exc, "diagnostic", None) or message
                log("info", f"[Chẩn đoán PDF] {_short_diagnostic(diagnostic)}")
            outcomes_by_path[file_path] = FileOutcome(file_path, relative, "error", message)
        except Exception as exc:  # lỗi bất ngờ ở một file không được làm dừng cả lô
            result.error_files += 1
            message = f"{type(exc).__name__}: {exc}"
            log("error", f"Lỗi không mong đợi ở '{relative}': {message}")
            if kind == "pdf":
                log("info", f"[Chẩn đoán PDF] {_short_diagnostic(message)}")
            outcomes_by_path[file_path] = FileOutcome(file_path, relative, "error", message)
        else:
            parsed_entries.append(_ParsedFile(file_path, relative, kind, invoice, pdf_result))
            if pdf_result is not None:
                for warning in pdf_result.warnings:
                    log("warning", f"{warning} ({relative})")

        _emit(on_event, {
            "type": "progress", "current": index, "total": total,
            "index": index, "relative": relative,
        })

    kept_entries, duplicate_of = _resolve_duplicates(parsed_entries, request.deduplicate)
    kept_paths = {entry.path for entry in kept_entries}
    invoices: list[Invoice] = []

    # Ghi log kết quả đọc theo đúng thứ tự file đã sắp xếp.
    for entry in parsed_entries:
        if entry.path not in kept_paths:
            owner = duplicate_of.get(entry.path)
            owner_text = f"'{owner.relative_path}'" if owner else "file khác"
            message = (
                f"Trùng với hóa đơn {owner_text} "
                f"(MST {entry.invoice.seller_tax_code}, ký hiệu {entry.invoice.invoice_symbol}, "
                f"số {entry.invoice.invoice_number})"
            )
            result.duplicate_files += 1
            log("skip", f"Bỏ qua '{entry.relative_path}' (trùng hóa đơn): {message}")
            outcomes_by_path[entry.path] = FileOutcome(
                entry.path, entry.relative_path, "duplicate", message, entry.invoice
            )
            continue

        if entry.kind == "xml":
            result.xml_parsed_files += 1
        else:
            result.pdf_parsed_files += 1
        result.parsed_files += 1
        invoices.append(entry.invoice)
        kind_label = "XML" if entry.kind == "xml" else "PDF"
        log(
            "success",
            f"Đã đọc '{entry.relative_path}' [{kind_label}]: số {entry.invoice.invoice_number} "
            f"| ngày {entry.invoice.issued_date} | ký hiệu {entry.invoice.invoice_symbol} "
            f"| MST {entry.invoice.seller_tax_code} | loại {entry.invoice.invoice_type} "
            f"| tổng {_format_amount(entry.invoice.total_amount)}",
        )
        if entry.kind == "pdf" and entry.pdf_result is not None and entry.pdf_result.page_count > 1:
            log(
                "info",
                f"[PDF {entry.pdf_result.page_count} trang] "
                f"Lấy Tổng cộng tại trang {entry.pdf_result.total_page}",
            )
        outcomes_by_path[entry.path] = FileOutcome(entry.path, entry.relative_path, "ok", "", entry.invoice)

    result.outcomes = [outcomes_by_path[path] for path in files if path in outcomes_by_path]

    if not invoices:
        log("warning", "Không có hóa đơn hợp lệ nào để ghi. Chưa tạo file kết quả.")
        log("info", f"Tổng kết: {_summary_counts(result)}; đã ghi 0 hóa đơn.")
        return result

    log("info", f"Đang ghi {len(invoices)} hóa đơn vào '{output_path.name}'...")
    try:
        summary: WriteSummary = write_invoices(
            template_path, output_path, invoices, overwrite=overwrite_allowed or request.overwrite_template
        )
    except (TemplateError, OutputWriteError) as exc:
        log("error", f"Không thể ghi file Excel: {exc}")
        raise ExtractionError(str(exc)) from exc
    except Exception as exc:
        message = f"Không thể ghi file Excel: {type(exc).__name__}: {exc}"
        log("error", message)
        raise ExtractionError(message) from exc

    result.output_path = output_path
    result.written = summary.rows_written
    result.start_row = summary.start_row
    result.last_row = summary.last_row
    result.existing_rows = summary.existing_rows

    existing_note = (
        f" Giữ nguyên {summary.existing_rows} dòng dữ liệu cũ trong Sheet1."
        if summary.existing_rows
        else ""
    )
    log(
        "success",
        f"Đã ghi {summary.rows_written} hóa đơn vào '{output_path}' "
        f"(Sheet1, từ dòng {summary.start_row} đến dòng {summary.last_row}).{existing_note}",
    )
    log(
        "success" if not (result.skipped_files or result.error_files) else "warning",
        f"Hoàn tất: {_summary_counts(result)}; đã ghi {result.written} hóa đơn.",
    )
    return result


def format_log_line(entry: LogEntry) -> str:
    """Định dạng một dòng log dạng văn bản thuần (dùng cho CLI)."""
    prefix = {
        "info": "[..]",
        "success": "[OK]",
        "warning": "[!] ",
        "error": "[LỖI]",
        "skip": "[BỎ QUA]",
    }.get(entry.level, "[..]")
    return f"{prefix} {entry.message}"
