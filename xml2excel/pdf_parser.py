"""Đọc và chuẩn hóa dữ liệu hóa đơn điện tử từ file PDF (lớp văn bản, không OCR).

Module dùng ``pdfplumber`` (thuần Python, đóng gói được bằng PyInstaller) để lấy văn bản
theo từng trang của PDF có lớp text, sau đó trích xuất các trường bằng biểu thức chính quy
hỗ trợ cả mẫu tiếng Việt và song ngữ Việt - Anh, kể cả hóa đơn nhiều trang (2, 3, ... trang)
với bảng hàng hóa kéo dài và tổng tiền nằm ở trang cuối. PDF dạng ảnh scan không có lớp văn
bản sẽ báo lỗi rõ ràng để người dùng dùng file XML hoặc OCR.
"""

from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass
from datetime import datetime
from decimal import Decimal
from pathlib import Path
from typing import Sequence

from .xml_parser import Invoice, InvoiceError, normalize_text, parse_total_amount

# Giới hạn kích thước tương tự XML để tránh đọc nhầm file quá lớn vào bộ nhớ.
MAX_PDF_BYTES = 128 * 1024 * 1024

# Văn bản ngắn hơn ngưỡng này được coi là PDF không có lớp văn bản (ảnh scan).
MIN_PDF_TEXT_CHARS = 80

SCANNED_PDF_MESSAGE = "File PDF dạng ảnh scan hoặc không có lớp văn bản, cần dùng XML hoặc OCR"

FILENAME_FALLBACK_WARNING = "[CẢNH BÁO - FALLBACK TÊN FILE]"

DEFAULT_PDF_INVOICE_TYPE = "01GTKT"

# Độ dài tối đa của dòng chẩn đoán ngắn khi một PDF bị lỗi.
MAX_DIAGNOSTIC_CHARS = 180

# Mốc phân trang trong ``full_text`` (mỗi trang bắt đầu bằng một dòng đánh dấu riêng).
PAGE_MARKER_TEMPLATE = "<<<PDF_PAGE {page}>>>"
_PAGE_MARKER_RE = re.compile(r"^<<<PDF_PAGE (\d+)>>>$", re.MULTILINE)


class PdfError(InvoiceError):
    """Lỗi cơ sở khi xử lý một file PDF hóa đơn."""


class PdfParseError(PdfError):
    """PDF hỏng, không có lớp văn bản hoặc thiếu/sai dữ liệu bắt buộc."""

    def __init__(self, message: str, diagnostic: str | None = None) -> None:
        super().__init__(message)
        self.diagnostic = diagnostic


@dataclass
class PdfDocumentText:
    """Văn bản PDF theo trang: ``pages_text = [(page_idx, text), ...]`` (page_idx bắt đầu từ 1)."""

    pages_text: list[tuple[int, str]]
    full_text: str

    @property
    def page_count(self) -> int:
        return len(self.pages_text)


@dataclass(frozen=True)
class PdfParseResult:
    """Kết quả phân tích PDF kèm thông tin trang chứa tổng tiền để ghi log."""

    invoice: Invoice
    page_count: int
    total_page: int | None
    total_method: str
    warnings: tuple[str, ...] = ()


# ---------------------------------------------------------------------------
# Biểu thức chính quy trích xuất (hỗ trợ nhãn tiếng Việt và song ngữ)
# ---------------------------------------------------------------------------

PDF_DATE_RE = re.compile(
    r"Ngày\s*(?:\(Date\))?\s*[:|]?\s*(\d{1,2})\s*tháng\s*(?:\(month\))?\s*"
    r"[:|]?\s*(\d{1,2})\s*năm\s*(?:\(year\))?\s*[:|]?\s*(\d{4})",
    re.IGNORECASE,
)

# Ngày dạng số thuần: DD/MM/YYYY, DD-MM-YYYY (hỗ trợ thêm DD.MM.YYYY).
PDF_SEPARATED_DATE_RE = re.compile(
    r"(?<!\d)(\d{1,2})\s*([/\-.])\s*(\d{1,2})\s*\2\s*(\d{4})(?!\d)"
)

# Mẫu ký hiệu có thể ở dạng gộp (1C26THA) hoặc đã tách mẫu số (C26TLH).
_SYMBOL_TOKEN_PATTERN = r"(?:[1-6][A-Z0-9]{5,7}|[A-Z][A-Z0-9]{5,6})"
PDF_SYMBOL_RE = re.compile(
    r"Ký\s*hiệu\s*(?:hóa\s*đơn|hoá\s*đơn)?\s*(?:\([^)]{0,40}\))?\s*[:|]?\s*"
    r"(" + _SYMBOL_TOKEN_PATTERN + r")(?![A-Z0-9])",
    re.IGNORECASE,
)

# Số hóa đơn: Số / Số hóa đơn / Số (No.) / Số (Invoice No.).
# Không dùng ``0*(\d+)`` vì phải giữ nguyên số 0 dẫn đầu để ghi Excel.
PDF_NUMBER_RE = re.compile(
    r"(?<!\w)Số\s*(?:"
    r"(?:hóa|hoá)\s*đơn\s*[:|]?"
    r"|\((?:No\.?|Invoice\s*No\.?|Số[^)]*)\)\s*[:|]?"
    r"|[:|]"
    r")\s*(\d{1,15})(?![A-Za-z0-9])",
    re.IGNORECASE,
)
PDF_BARE_NUMBER_RE = re.compile(r"^\s*Số\s+(\d{1,15})\s*$", re.IGNORECASE)
_NUMBER_LABEL_ONLY_RE = re.compile(
    r"^\s*Số\s*(?:(?:hóa|hoá)\s*đơn)?\s*(?:\([^)]{1,40}\))?\s*[:|]?\s*$",
    re.IGNORECASE,
)
_SOLE_NUMBER_LINE_RE = re.compile(r"^\s*(\d{1,15})\s*$")
_NUMBER_PREFIX_SKIP_WORDS = {"mau", "ma"}

# Bắt đầu khối người mua: từ đây trở đi không còn là thông tin người bán.
_BUYER_MARKER_RE = re.compile(
    r"(?:Họ\s+(?:và\s+)?tên\s+người\s+mua(?:\s+hàng)?"
    r"|Tên\s+(?:đơn\s+vị|khách\s+hàng)"
    r"|Đơn\s+vị\s+mua\s+hàng"
    r"|Người\s+mua\s+hàng"
    r"|Tên\s+người\s+mua(?:\s+hàng)?"
    r"|Company[’']?s\s+name)\b",
    re.IGNORECASE,
)

# Mốc kết thúc dự phòng khi không tìm thấy nhãn người mua (chữ ký, footer nhà cung cấp...).
_SELLER_FOOTER_RE = re.compile(
    r"(?:Người\s+mua\s+hàng|Người\s+bán\s+hàng|Signature\s+Valid|Phát\s+hành\s+bởi|"
    r"Đơn\s+vị\s+cung\s+cấp\s+giải\s+pháp|Giải\s+pháp\s+Hóa\s+đơn\s+điện\s+tử)\b",
    re.IGNORECASE,
)

_SELLER_LABEL_RE = re.compile(
    r"Đơn\s+vị\s+bán\s+hàng(?:\s*\([^)]*\))?\s*[:|]?\s*(.*)$",
    re.IGNORECASE,
)

_MST_LABEL_RE = re.compile(
    r"(?<!\w)(?:Mã\s*số\s*thuế|MST|Tax\s*code)(?:\s*\([^)]*\))?\s*[:|]?",
    re.IGNORECASE,
)
# 10 chữ số (có thể có khoảng trắng giữa các chữ số do vỡ layout) + mã chi nhánh -XXX.
_MST_CANDIDATE_RE = re.compile(
    r"(?<!\d)(?:(?:\d[ \t]*){10}(?:[ \t]*[-–—][ \t]*\d{3})?)(?!\d)"
)
# Các MST người mua thường gặp trong lô hóa đơn; chỉ ưu tiên tránh khi có ứng viên khác.
_KNOWN_BUYER_MSTS = {"0800287552", "0800296243"}

_NUMBER_LINE_RE = re.compile(
    r"^\s*Số\s*(?:\(No\.?\))?\s*[:|]?\s*(.*)$", re.IGNORECASE
)
_SYMBOL_TOKEN_RE = re.compile(
    r"(?<![A-Z0-9])(" + _SYMBOL_TOKEN_PATTERN + r")(?![A-Z0-9])",
    re.IGNORECASE,
)
_SYMBOL_LINE_RE = re.compile(r"Ký\s*hiệu|\(Serial\)|\(Series\)|\bSerial\b", re.IGNORECASE)

_FIELD_LABEL_PREFIXES = (
    "ma so thue",
    "tax code",
    "dia chi",
    "address",
    "dien thoai",
    "so tai khoan",
    "tai khoan",
    "hinh thuc",
    "ho ten",
    "ten don vi",
    "nguoi mua",
    "so no",
    "ky hieu",
    "don vi ban hang",
    "tong",
)

_COMPANY_KEYWORDS_NORMALIZED = ("cong ty", "doanh nghiep", "ho kinh doanh", "chi nhanh")


# ---------------------------------------------------------------------------
# Chuẩn hóa văn bản, tách trang và biểu thức tiền/tổng tiền
# ---------------------------------------------------------------------------

def _normalize_pdf_text(text: object) -> str:
    """Chuẩn hóa Unicode/khoảng trắng nhưng vẫn giữ cấu trúc dòng của PDF."""
    if not text:
        return ""
    value = unicodedata.normalize("NFC", str(text))
    value = (
        value.replace("\r\n", "\n")
        .replace("\r", "\n")
        .replace("\u00a0", " ")
        .replace("\u200b", "")
        .replace("\ufeff", "")
    )
    lines = [re.sub(r"[ \t]+", " ", line).strip() for line in value.split("\n")]
    return "\n".join(lines).strip()


def _fold_vietnamese(text: object) -> str:
    """Bỏ dấu tiếng Việt + chữ thường nhưng giữ nguyên vị trí ký tự và xuống dòng.

    Nhờ giữ nguyên độ dài (mỗi ký tự tiếng Việt dựng sẵn khi NFD rồi bỏ dấu trở về
    đúng 1 ký tự), ta có thể so khớp nhãn không dấu trên bản đã bỏ dấu rồi vẫn lấy
    đúng số tiền từ chuỗi gốc/đã bỏ dấu.
    """
    if not text:
        return ""
    value = str(text).replace("Đ", "D").replace("đ", "d")
    decomposed = unicodedata.normalize("NFD", value)
    folded = "".join(ch for ch in decomposed if unicodedata.category(ch) != "Mn")
    return folded.lower()


# Số tiền kiểu Việt Nam/Anh - Mỹ: 541.020.396 | 1.234.567,89 | 541,020,396 | 541 020 396
_AMOUNT_NUMBER_PATTERN = (
    r"(?:\d{1,3}(?:\.\d{3})+(?:,\d{1,2})?"
    r"|\d{1,3}(?:,\d{3})+(?:\.\d{1,2})?"
    r"|\d{1,3}(?:[ \t]\d{3})+(?:,\d{1,2})?"
    r"|\d+(?:[.,]\d{1,2})?)"
)

# Token số tiền có dấu âm/dương hoặc đặt trong ngoặc đơn, kèm ký hiệu tiền tệ phía sau.
# Chạy trên văn bản đã bỏ dấu nên VND/VNĐ/đ/đồng trở thành vnd/dong/d/₫.
_AMOUNT_TOKEN = (
    r"(?<![\w.,])(?P<sign>[-+]\s*)?(?P<open>\()?"
    r"(?P<num>" + _AMOUNT_NUMBER_PATTERN + r")"
    r"(?P<close>\))?"
    r"(?:\s*(?:vnd|dong|₫|d)(?![a-z]))?"
    r"(?!\w|[.,]\d)"
)

_AMOUNT_TOKEN_RE = re.compile(_AMOUNT_TOKEN, re.IGNORECASE)

# Các nhãn tổng tiền (bản đã bỏ dấu): Tổng cộng/Tổng tiền thanh toán, Total payment, Grand total...
_TOTAL_WORD_SEP = r"[\s|]+"
_TOTAL_LABEL_WORDS: tuple[tuple[str, ...], ...] = (
    ("tong", "cong", "tien", "thanh", "toan"),
    ("tong", "cong", "tien", "phai", "thanh", "toan"),
    ("tong", "tien", "thanh", "toan"),
    ("tong", "tien", "phai", "thanh", "toan"),
    ("tong", "cong", "thanh", "toan"),
    ("tong", "thanh", "toan"),
    ("cong", "tien", "thanh", "toan"),
    ("so", "tien", "thanh", "toan"),
    ("total", "payment"),
    ("grand", "total"),
)
_TOTAL_LABEL_PATTERN = "(?:" + "|".join(
    sorted(
        {_TOTAL_WORD_SEP.join(words) for words in _TOTAL_LABEL_WORDS},
        key=len,
        reverse=True,
    )
) + ")"

# Cho phép cả phần trong ngoặc song ngữ bị tách dòng/chưa đóng, ví dụ
# "Tổng cộng tiền thanh toán (Total\n334.221.360\npayment):".
_TAIL_SEGMENT = (
    r"(?:[ \t|:=.]|-(?=[ \t])|\([^)\n]{0,80}\)?"
    r"|\d{1,3}(?:[.,]\d{1,3})*\s*%)*"
)
_LABEL_TAIL = _TAIL_SEGMENT + r"(?:\n" + _TAIL_SEGMENT + r"){0,3}"
_BEFORE_GAP_SEP = r"[ \t|:=\-–—.]*"

_AFTER_LABEL_TOTAL_RE = re.compile(
    r"(?<![a-z])(?:" + _TOTAL_LABEL_PATTERN + r")(?![a-z])" + _LABEL_TAIL + _AMOUNT_TOKEN,
    re.IGNORECASE,
)
# Chỉ nhận số tiền đứng trước nhãn trên CÙNG dòng; tránh nhặt nhầm "Tiền thuế GTGT"
# hoặc "Cộng tiền hàng" ở dòng ngay phía trên nhãn tổng.
_BEFORE_LABEL_TOTAL_RE = re.compile(
    _AMOUNT_TOKEN
    + _BEFORE_GAP_SEP
    + r"(?<![a-z])(?:"
    + _TOTAL_LABEL_PATTERN
    + r")(?![a-z])",
    re.IGNORECASE,
)
_TOTAL_LABEL_ONLY_RE = re.compile(
    r"(?<![a-z])(?:" + _TOTAL_LABEL_PATTERN + r")(?![a-z])",
    re.IGNORECASE,
)

# Mốc vùng chứa tổng tiền dự phòng khi nhãn tổng tiền bị lỗi/không nhận dạng được.
_REGION_ANCHOR_RE = re.compile(
    r"so\s+tien\s+viet\s+bang\s+chu"
    r"|amount\s+in\s+words"
    r"|ma\s+cqt"
    r"|ma\s+cua\s+co\s+quan\s+thue"
    r"|tax\s+authority\s+code"
    r"|chu\s+ky\s+so"
    r"|signature\s+valid"
    r"|ky\s+boi",
    re.IGNORECASE,
)

# Các nhãn trường khác không được nhầm là tổng tiền khi quét vùng lân cận.
_OTHER_FIELD_RE = re.compile(
    r"\b(?:cong\s+tien\s+hang|sub\s*total|subtotal|tong\s+cong\s+tien\s+hang|tong\s+tien\s+hang|"
    r"tien\s+thue|thue\s+gtgt|thue\s+gia\s+tri\s+gia\s+tang|thue\s+suat|"
    r"vat\s+amount|vat\s+rate|chiet\s+khau|discount|giam\s+gia|"
    r"so\s+luong|don\s+gia|thanh\s+tien|ma\s+so\s+thue|tax\s+code|mst|"
    r"dien\s+thoai|tel|tai\s+khoan|a/c|ngay|date|ky\s+ngay|"
    r"ma\s+cqt|ma\s+cua\s+co\s+quan\s+thue|tax\s+authority|tra\s+cuu|trang|page|"
    r"ky\s+hieu|serial)\b",
    re.IGNORECASE,
)


def _build_labeled_amount_regex(label_words: Sequence[Sequence[str]]) -> re.Pattern[str]:
    # Dấu phẩy được phép giữa các từ để nhận "Tổng cộng tiền hàng hóa, dịch vụ".
    label_sep = r"[\s|,]+"
    phrase = "(?:" + "|".join(
        sorted({label_sep.join(words) for words in label_words}, key=len, reverse=True)
    ) + ")"
    return re.compile(
        r"(?<![a-z])(?:" + phrase + r")(?![a-z])" + _LABEL_TAIL + _AMOUNT_TOKEN,
        re.IGNORECASE,
    )


_SUBTOTAL_LABEL_RE = _build_labeled_amount_regex(
    (
        ("cong", "tien", "hang", "hoa", "dich", "vu"),
        ("tong", "cong", "tien", "hang", "hoa", "dich", "vu"),
        ("tong", "cong", "tien", "hang"),
        ("cong", "tien", "hang"),
        ("sub", "total"),
        ("subtotal",),
        ("tong", "tien", "hang"),
        ("tien", "hang"),
    )
)
_VAT_LABEL_RE = _build_labeled_amount_regex(
    (
        ("tien", "thue", "gia", "tri", "gia", "tang"),
        ("tien", "thue", "gtgt"),
        ("vat", "amount"),
        ("thue", "gtgt"),
        ("tien", "thue"),
    )
)
_DISCOUNT_LABEL_RE = _build_labeled_amount_regex(
    (
        ("tong", "chiet", "khau"),
        ("chiet", "khau", "thuong", "mai"),
        ("chiet", "khau"),
        ("total", "discount"),
        ("discount",),
        ("giam", "gia"),
    )
)


# ---------------------------------------------------------------------------
# Đọc văn bản PDF
# ---------------------------------------------------------------------------

def _validate_pdf_path(path: Path) -> int:
    try:
        size = path.stat().st_size
    except OSError as exc:
        raise PdfParseError(f"Không đọc được file PDF: {exc}") from exc

    if size == 0:
        raise PdfParseError("File PDF rỗng (0 byte)")
    if size > MAX_PDF_BYTES:
        raise PdfParseError(
            f"File PDF quá lớn ({size:,} byte; giới hạn {MAX_PDF_BYTES:,} byte)".replace(",", ".")
        )
    return size


def build_pdf_full_text(pages_text: Sequence[tuple[int, str]]) -> str:
    """Ghép các trang thành ``full_text`` có mốc phân trang rõ ràng."""
    parts: list[str] = []
    for page_idx, text in pages_text:
        parts.append(PAGE_MARKER_TEMPLATE.format(page=page_idx))
        if text:
            parts.append(text)
    return "\n".join(parts).strip()


def _split_marked_pdf_text(text: str) -> list[tuple[int, str]]:
    """Tách văn bản có mốc ``<<<PDF_PAGE n>>>`` trở lại danh sách trang."""
    normalized = _normalize_pdf_text(text)
    if not normalized:
        return [(1, "")]
    matches = list(_PAGE_MARKER_RE.finditer(normalized))
    if not matches:
        return [(1, normalized)]

    pages: list[tuple[int, str]] = []
    for index, match in enumerate(matches):
        end = matches[index + 1].start() if index + 1 < len(matches) else len(normalized)
        body = normalized[match.end():end].strip("\n")
        pages.append((int(match.group(1)), body))
    return pages


def _extract_pdf_layout_text(page: object) -> str:
    """Dựng lại văn bản theo tọa độ (từng dòng, sắp xếp theo x) từ ``pdfplumber``.

    Cách này xử lý các mẫu bị vỡ thứ tự đọc như EasyInvoice (nhãn và giá trị nằm
    cùng hàng nhưng ``extract_text`` đẩy nhãn xuống cuối trang) hoặc bảng nhiều cột.
    """
    try:
        words = page.extract_words(  # type: ignore[attr-defined]
            x_tolerance=1.5,
            y_tolerance=2.5,
            keep_blank_chars=False,
            use_text_flow=False,
        )
    except Exception:
        words = []
    horizontal = []
    for word in words or []:
        if not word.get("upright", True):
            continue
        if word.get("direction") not in (None, "ltr"):
            continue
        horizontal.append(word)
    if not horizontal:
        # Dự phòng: vẫn thử chế độ layout của pdfplumber nếu extract_words rỗng/lỗi.
        try:
            layout = page.extract_text(layout=True, x_tolerance=1.5, y_tolerance=2.5)  # type: ignore[attr-defined]
        except Exception:
            layout = ""
        return _normalize_pdf_text(layout or "")

    horizontal.sort(key=lambda word: (float(word.get("top", 0.0)), float(word.get("x0", 0.0))))
    rows: list[tuple[float, float, list[dict]]] = []
    for word in horizontal:
        top = float(word.get("top", 0.0))
        height = float(word.get("height", 10.0) or 10.0)
        if rows:
            ref_top, ref_height, items = rows[-1]
            tolerance = max(2.5, min(4.5, min(height, ref_height) * 0.45))
            if abs(top - ref_top) <= tolerance:
                items.append(word)
                continue
        rows.append((top, height, [word]))

    lines: list[str] = []
    for _top, _height, items in rows:
        items.sort(key=lambda word: float(word.get("x0", 0.0)))
        line = " ".join(str(item.get("text", "")).strip() for item in items).strip()
        if line:
            lines.append(line)
    return _normalize_pdf_text("\n".join(lines))


def _combine_page_texts(line_text: str, layout_text: str) -> str:
    """Kết hợp văn bản theo dòng và văn bản theo tọa độ để không mất dữ liệu ở cả hai."""
    line_text = _normalize_pdf_text(line_text)
    layout_text = _normalize_pdf_text(layout_text)
    if not layout_text:
        return line_text
    if not line_text:
        return layout_text
    if layout_text == line_text:
        return line_text
    return layout_text + "\n" + line_text


def extract_pdf_document(path: str | Path) -> PdfDocumentText:
    """Đọc toàn bộ các trang PDF theo thứ tự, trả về ``pages_text`` và ``full_text``.

    Mỗi trang kết hợp cả văn bản theo dòng (``extract_text``) lẫn văn bản theo
    tọa độ/layout (``extract_words``/``layout``) để xử lý các bảng bị vỡ cột.

    Raises:
        PdfParseError: file không đọc được, PDF hỏng, có mật khẩu hoặc thiếu thư viện.
    """
    path = Path(path)
    _validate_pdf_path(path)

    try:
        import pdfplumber
    except Exception as exc:  # pragma: no cover - chỉ xảy ra khi thiếu thư viện
        raise PdfParseError(f"Thiếu thư viện đọc PDF (pdfplumber): {exc}") from exc

    try:
        with pdfplumber.open(str(path)) as pdf:
            pages_text: list[tuple[int, str]] = []
            for page_idx, page in enumerate(pdf.pages, start=1):
                try:
                    line_text = _normalize_pdf_text(page.extract_text() or "")
                except Exception:
                    line_text = ""
                layout_text = _extract_pdf_layout_text(page)
                pages_text.append((page_idx, _combine_page_texts(line_text, layout_text)))
    except Exception as exc:
        message = str(exc).strip() or type(exc).__name__
        raise PdfParseError(f"Không đọc được nội dung PDF: {message}") from exc

    return PdfDocumentText(
        pages_text=pages_text,
        full_text=build_pdf_full_text(pages_text),
    )


def extract_pdf_pages(path: str | Path) -> list[tuple[int, str]]:
    """Trả về ``[(page_idx, text), ...]`` cho toàn bộ các trang PDF (page_idx từ 1)."""
    return extract_pdf_document(path).pages_text


def extract_pdf_text(path: str | Path) -> str:
    """Lấy toàn bộ văn bản PDF (có mốc phân trang ``<<<PDF_PAGE n>>>``)."""
    return extract_pdf_document(path).full_text


def _ensure_pages_text_layer(pages_text: Sequence[tuple[int, str]]) -> None:
    combined = _normalize_pdf_text("\n".join(text for _, text in pages_text))
    compact = re.sub(r"\s+", "", combined)
    if len(combined) < MIN_PDF_TEXT_CHARS or len(compact) < MIN_PDF_TEXT_CHARS // 2:
        raise PdfParseError(SCANNED_PDF_MESSAGE)


# ---------------------------------------------------------------------------
# Trích xuất từng trường
# ---------------------------------------------------------------------------

def _format_valid_date(day: int, month: int, year: int, raw: str) -> str:
    try:
        parsed = datetime(year, month, day)
    except ValueError as exc:
        raise PdfParseError(f"Ngày hóa đơn trên PDF không hợp lệ: {raw!r}") from exc
    return parsed.strftime("%d/%m/%Y")


def parse_pdf_date(text: str) -> str:
    """Trả về ngày hóa đơn dạng ``DD/MM/YYYY``.

    Hỗ trợ ``Ngày ... tháng ... năm ...`` (kể cả song ngữ) và ``DD/MM/YYYY``,
    ``DD-MM-YYYY`` (thêm ``DD.MM.YYYY``).
    """
    text = _normalize_pdf_text(text)
    match = PDF_DATE_RE.search(text)
    if match:
        day, month, year = (int(group) for group in match.groups())
        return _format_valid_date(day, month, year, match.group(0).strip())

    separated = PDF_SEPARATED_DATE_RE.search(text)
    if separated:
        day_text, _sep, month_text, year_text = separated.groups()
        return _format_valid_date(
            int(day_text), int(month_text), int(year_text), separated.group(0).strip()
        )

    raise PdfParseError("Không tìm thấy ngày hóa đơn trên PDF (Ngày ... tháng ... năm ...)")


def _symbol_token_ok(token: str) -> bool:
    return bool(re.search(r"[A-Z]", token)) and bool(re.search(r"\d", token))


def normalize_pdf_symbol(raw: object) -> str:
    """Chuẩn hóa ký hiệu hóa đơn.

    - ``1C26THA`` / ``1C26TYY`` (khớp ``^[1-6][A-Z0-9]{5,7}$``): bỏ đúng 1 ký tự đầu.
    - ``C26TLH`` (đã tách mẫu số, khớp ``^[A-Z0-9]{6,7}$``): giữ nguyên.
    """
    token = re.sub(r"\s+", "", _normalize_pdf_text(raw)).upper().strip("|:;,.")
    if not token:
        raise PdfParseError("Không tìm thấy ký hiệu hóa đơn trên PDF (Ký hiệu/Serial)")
    if not _symbol_token_ok(token):
        raise PdfParseError(f"Ký hiệu hóa đơn trên PDF không hợp lệ: {raw!r}")
    if re.fullmatch(r"[1-6][A-Z0-9]{5,7}", token):
        normalized = token[1:]
    elif re.fullmatch(r"[A-Z0-9]{6,7}", token):
        normalized = token
    else:
        raise PdfParseError(f"Ký hiệu hóa đơn trên PDF không hợp lệ: {raw!r}")
    if not _symbol_token_ok(normalized):
        raise PdfParseError(f"Ký hiệu hóa đơn trên PDF không hợp lệ: {raw!r}")
    return normalized


def _symbol_from_lines(text: str) -> str | None:
    """Dự phòng khi bảng PDF tách nhãn và giá trị ký hiệu thành các dòng/cột riêng."""
    lines = text.splitlines()
    for index, line in enumerate(lines):
        if not _SYMBOL_LINE_RE.search(line):
            continue
        candidates = [line, *lines[index + 1:index + 4]]
        if index > 0:
            # Một số mẫu đặt giá trị ngay phía trên nhãn "Ký hiệu:".
            candidates.append(lines[index - 1])
        for chunk in candidates:
            for match in _SYMBOL_TOKEN_RE.finditer(chunk):
                try:
                    return normalize_pdf_symbol(match.group(1))
                except PdfParseError:
                    continue
    return None


def parse_pdf_symbol(text: str) -> str:
    """Trích xuất ký hiệu hóa đơn và chuẩn hóa theo quy tắc mẫu số/ký hiệu."""
    text = _normalize_pdf_text(text)
    for match in PDF_SYMBOL_RE.finditer(text):
        try:
            return normalize_pdf_symbol(match.group(1))
        except PdfParseError:
            continue
    from_lines = _symbol_from_lines(text)
    if from_lines:
        return from_lines
    raise PdfParseError("Không tìm thấy ký hiệu hóa đơn trên PDF (Ký hiệu/Serial)")


def _strict_number_match(text: str) -> str | None:
    for match in PDF_NUMBER_RE.finditer(text):
        prefix = text[max(0, match.start() - 16):match.start()]
        preceding_word = re.search(r"([^\W\d_]+)\s*$", prefix, re.UNICODE)
        if preceding_word and normalize_text(preceding_word.group(1)) in _NUMBER_PREFIX_SKIP_WORDS:
            # "Mẫu số: 1" / "Mã số thuế: ..." không phải số hóa đơn.
            continue
        return match.group(1)
    return None


def _number_from_lines(text: str) -> str | None:
    """Dự phòng khi bảng PDF tách nhãn ``Số`` và giá trị thành các dòng khác nhau."""
    lines = text.splitlines()
    for index, line in enumerate(lines):
        # 1) Nhãn và giá trị cùng dòng (Số hóa đơn: 00000502, Số (No.): 5806...).
        match = PDF_NUMBER_RE.search(line)
        if match:
            prefix = line[:match.start()]
            preceding = re.search(r"([^\W\d_]+)\s*$", prefix, re.UNICODE)
            if not (
                preceding
                and normalize_text(preceding.group(1)) in _NUMBER_PREFIX_SKIP_WORDS
            ):
                return match.group(1)

        # 2) Dòng chỉ có "Số 00012345" (không có nhãn khác đi kèm).
        bare = PDF_BARE_NUMBER_RE.match(line)
        if bare:
            return bare.group(1)

        # 3) Nhãn "Số:" / "Số hóa đơn" đứng riêng; giá trị có thể ở dòng ngay trên
        # (mẫu EasyInvoice đặt số phía trên nhãn) hoặc ngay dưới.
        if not _NUMBER_LABEL_ONLY_RE.match(line):
            continue
        for candidate_line in list(reversed(lines[max(0, index - 2):index])) + lines[index + 1:index + 3]:
            candidate = _SOLE_NUMBER_LINE_RE.match(candidate_line)
            if candidate:
                return candidate.group(1)
    return None


def parse_pdf_invoice_number(text: str) -> str:
    """Trích xuất số hóa đơn, giữ nguyên số 0 dẫn đầu (``00000502``, ``00001572``)."""
    text = _normalize_pdf_text(text)
    strict = _strict_number_match(text)
    if strict:
        return strict
    fallback = _number_from_lines(text)
    if fallback:
        return fallback
    raise PdfParseError("Không tìm thấy số hóa đơn trên PDF (Số/No.)")


def parse_pdf_amount(raw: object) -> int | float:
    """Chuyển chuỗi tiền kiểu Việt Nam (``541.020.396``, ``1.234.567,89``, ``... VND``) thành số."""
    value = _normalize_pdf_text(raw).strip(" \t|")
    if not value:
        raise PdfParseError("Thiếu tổng tiền thanh toán trên PDF")

    negative = False
    if value.startswith("(") and value.endswith(")"):
        negative = True
        value = value[1:-1].strip()

    # Bỏ ký hiệu tiền tệ ở hai đầu (có thể lặp lại: "VND 541.000 đ").
    previous = None
    while previous != value:
        previous = value
        value = re.sub(r"(?i)^\s*(?:vnd|vnđ|₫|đồng|dong|đ)\s*", "", value)
        value = re.sub(r"(?i)\s*(?:vnd|vnđ|₫|đồng|dong|đ)\s*$", "", value)
        value = value.strip(" \t|:=")

    if not value:
        raise PdfParseError(f"Tổng tiền thanh toán trên PDF không hợp lệ: {raw!r}")
    if negative and not value.startswith(("-", "+")):
        value = "-" + value

    # Trong hóa đơn PDF, dạng chỉ có dấu chấm nhóm 3 chữ số (760.000, 1.234.567)
    # là phân tách hàng nghìn kiểu Việt Nam chứ không phải dấu thập phân.
    sign_prefix = ""
    unsigned = value
    if unsigned.startswith(("-", "+")):
        sign_prefix, unsigned = unsigned[0], unsigned[1:]
    if re.fullmatch(r"\d{1,3}(?:\.\d{3})+", unsigned):
        value = sign_prefix + unsigned.replace(".", "")
    elif re.fullmatch(r"\d{1,3}(?:,\d{3})+", unsigned):
        value = sign_prefix + unsigned.replace(",", "")

    try:
        amount = parse_total_amount(value)
    except InvoiceError as exc:
        raise PdfParseError(f"Tổng tiền thanh toán trên PDF không hợp lệ: {raw!r}") from exc

    if amount == 0:
        raise PdfParseError(f"Tổng tiền thanh toán trên PDF không hợp lệ (phải khác 0): {raw!r}")
    return amount


# ---------------------------------------------------------------------------
# Tìm tổng tiền theo trang (ưu tiên trang cuối) và các phương án dự phòng
# ---------------------------------------------------------------------------

def _derive_amount_from_match(match: re.Match[str]) -> int | float:
    raw = match.group("num")
    sign = (match.group("sign") or "").strip()
    open_paren = match.group("open")
    close_paren = match.group("close")
    if sign.startswith("-"):
        raw = "-" + raw
    elif sign.startswith("+"):
        raw = "+" + raw
    elif open_paren and close_paren:
        raw = "-" + raw
    return parse_pdf_amount(raw)


def _valid_amount_matches(pattern: re.Pattern[str], folded_text: str) -> list[tuple[int | float, int, int]]:
    results: list[tuple[int | float, int, int]] = []
    for match in pattern.finditer(folded_text):
        try:
            amount = _derive_amount_from_match(match)
        except PdfParseError:
            continue
        results.append((amount, match.start(), match.end()))
    return results


def _line_amount_candidates(line: str) -> list[int | float]:
    folded = _fold_vietnamese(line)
    amounts: list[int | float] = []
    for match in _AMOUNT_TOKEN_RE.finditer(folded):
        try:
            amount = _derive_amount_from_match(match)
        except PdfParseError:
            continue
        amounts.append(amount)
    return amounts


def _line_is_numeric_only(folded_line: str) -> bool:
    """Dòng chỉ gồm số tiền, dấu phân cách, ký hiệu tiền tệ (không có nhãn chữ khác)."""
    letters = re.sub(r"\b(?:vnd|dong|d)\b|₫", "", folded_line)
    return not re.search(r"[a-z]", letters)


def _window_total_from_line(line: str, folded_line: str) -> int | float | None:
    if not folded_line.strip():
        return None
    if _OTHER_FIELD_RE.search(folded_line):
        return None
    numeric_only = _line_is_numeric_only(folded_line)
    amounts = _line_amount_candidates(line)
    if not amounts:
        return None
    if numeric_only:
        return amounts[-1]
    # Dòng có chữ: chỉ chấp nhận số tiền có dấu phân tách hàng nghìn/thập phân rõ ràng.
    strong: list[int | float] = []
    for match in _AMOUNT_TOKEN_RE.finditer(folded_line):
        num = match.group("num")
        if any(sep in num for sep in ".,"):
            try:
                strong.append(_derive_amount_from_match(match))
            except PdfParseError:
                continue
    return strong[-1] if strong else None


def _window_find_total(text: str) -> int | float | None:
    """Quét cửa sổ dòng quanh nhãn tổng tiền khi nhãn/giá trị bị tách dòng/cột."""
    folded_text = _fold_vietnamese(text)
    lines = text.splitlines()
    if not lines:
        return None
    folded_lines = [_fold_vietnamese(line) for line in lines]
    label_matches = list(_TOTAL_LABEL_ONLY_RE.finditer(folded_text))
    if not label_matches:
        return None

    # Ưu tiên nhãn nằm gần cuối trang/bảng tổng kết.
    for label_match in reversed(label_matches):
        start_line = folded_text.count("\n", 0, label_match.start())
        end_line = folded_text.count("\n", 0, label_match.end())
        if start_line >= len(lines):
            continue
        end_line = min(end_line, len(lines) - 1)

        candidate_indices: list[int] = []
        for index in range(start_line, end_line + 1):
            candidate_indices.append(index)
        for distance in range(1, 4):
            index = end_line + distance
            if index < len(lines):
                candidate_indices.append(index)
        for distance in range(1, 3):
            index = start_line - distance
            if index >= 0:
                candidate_indices.append(index)

        seen: set[int] = set()
        for index in candidate_indices:
            if index in seen:
                continue
            seen.add(index)
            if index not in (start_line, end_line) and _OTHER_FIELD_RE.search(folded_lines[index]):
                continue
            if index not in (start_line, end_line) and not _line_is_numeric_only(folded_lines[index]):
                # Dòng kế tiếp có nhãn khác (thuế, cộng tiền hàng, số tiền viết bằng chữ...) -> bỏ qua.
                continue
            amount = _window_total_from_line(lines[index], folded_lines[index])
            if amount is not None:
                return amount
    return None


def _find_total_in_text(
    text: str,
    *,
    require_cross_split: int | None = None,
) -> tuple[int | float, str, int, int] | None:
    """Tìm tổng tiền trong một khối văn bản; trả về (số tiền, cách tìm, vị trí đầu/cuối)."""
    folded = _fold_vietnamese(text)
    for method, pattern in (
        ("label", _AFTER_LABEL_TOTAL_RE),
        ("before-label", _BEFORE_LABEL_TOTAL_RE),
    ):
        candidates = _valid_amount_matches(pattern, folded)
        if require_cross_split is not None:
            candidates = [
                item for item in candidates
                if item[1] < require_cross_split < item[2]
            ]
        if candidates:
            amount, start, end = candidates[-1]
            return amount, method, start, end

    if require_cross_split is not None:
        return None

    amount = _window_find_total(text)
    if amount is not None:
        return amount, "window", 0, len(folded)
    return None


def _page_tail(text: str, max_lines: int = 30) -> str:
    lines = text.splitlines()
    return "\n".join(lines[-max_lines:]) if lines else ""


def _page_head(text: str, max_lines: int = 30) -> str:
    lines = text.splitlines()
    return "\n".join(lines[:max_lines]) if lines else ""


def _line_total_region(line: str, folded_line: str) -> int | float | None:
    """Lấy số tiền ứng viên trong một dòng thuộc vùng dự phòng gần mốc."""
    if not folded_line.strip():
        return None
    if _OTHER_FIELD_RE.search(folded_line):
        return None
    numeric_only = _line_is_numeric_only(folded_line)
    amounts: list[int | float] = []
    strong_amounts: list[int | float] = []
    for match in _AMOUNT_TOKEN_RE.finditer(folded_line):
        num = match.group("num")
        try:
            amount = _derive_amount_from_match(match)
        except PdfParseError:
            continue
        amounts.append(amount)
        if any(sep in num for sep in ".,"):
            strong_amounts.append(amount)
    if not amounts:
        return None
    if numeric_only:
        return amounts[-1]
    return strong_amounts[-1] if strong_amounts else None


def _find_total_near_anchors(
    pages: Sequence[tuple[int, str]],
) -> tuple[int | float, int, str] | None:
    """Dự phòng: tìm số tiền gần 'Số tiền viết bằng chữ' / 'Mã CQT' / 'Chữ ký số'."""
    for page_idx, page_text in reversed(pages):
        lines = page_text.splitlines()
        if not lines:
            continue

        for anchor_index, line in enumerate(lines):
            folded = _fold_vietnamese(line)
            anchor_match = _REGION_ANCHOR_RE.search(folded)
            if not anchor_match:
                continue

            # 1) Cùng dòng với mốc (ví dụ số tiền đứng trước "Số tiền viết bằng chữ").
            for segment in (line[:anchor_match.start()], line[anchor_match.end():]):
                folded_segment = _fold_vietnamese(segment)
                amount = _line_total_region(segment, folded_segment)
                if amount is not None:
                    return amount, page_idx, "near-anchor"

            # 2) Các dòng ngay phía trên mốc (tổng tiền thường nằm ngay trước dòng chữ).
            for distance in range(1, 9):
                index = anchor_index - distance
                if index < 0:
                    break
                amount = _line_total_region(lines[index], _fold_vietnamese(lines[index]))
                if amount is not None:
                    return amount, page_idx, "near-anchor"

            # 3) Dòng ngay dưới mốc nếu giá trị bị tách xuống dưới.
            for distance in range(1, 3):
                index = anchor_index + distance
                if index >= len(lines):
                    break
                amount = _line_total_region(lines[index], _fold_vietnamese(lines[index]))
                if amount is not None:
                    return amount, page_idx, "near-anchor"
    return None


def _last_labeled_amount(
    pattern: re.Pattern[str],
    text: str,
) -> int | float | None:
    folded = _fold_vietnamese(text)
    candidates = _valid_amount_matches(pattern, folded)
    if not candidates:
        return None
    return candidates[-1][0]


def _find_labeled_amount_with_page(
    pages: Sequence[tuple[int, str]],
    pattern: re.Pattern[str],
) -> tuple[int | float | None, int | None]:
    # Ưu tiên từng trang theo thứ tự ngược để biết trang cung cấp giá trị.
    for page_idx, page_text in reversed(pages):
        amount = _last_labeled_amount(pattern, page_text)
        if amount is not None:
            return amount, page_idx
    # Dự phòng trường hợp nhãn/giá trị bị tách qua ranh giới trang.
    combined = "\n".join(text for _, text in pages)
    amount = _last_labeled_amount(pattern, combined)
    if amount is not None and pages:
        return amount, pages[-1][0]
    return None, None


def _reconcile_total_from_summary(
    pages: Sequence[tuple[int, str]],
) -> tuple[int | float, int, str] | None:
    subtotal, subtotal_page = _find_labeled_amount_with_page(pages, _SUBTOTAL_LABEL_RE)
    if subtotal is None:
        return None
    vat, _vat_page = _find_labeled_amount_with_page(pages, _VAT_LABEL_RE)
    if vat is None:
        return None
    discount, _discount_page = _find_labeled_amount_with_page(pages, _DISCOUNT_LABEL_RE)
    discount = discount or 0

    total_dec = Decimal(str(subtotal)) + Decimal(str(vat)) - Decimal(str(discount))
    if total_dec == 0:
        return None
    result: int | float = int(total_dec) if total_dec == total_dec.to_integral_value() else float(total_dec)
    return result, subtotal_page or (pages[-1][0] if pages else 1), "reconcile"


def _total_not_found_message(page_count: int) -> str:
    return (
        f"Không tìm thấy tổng tiền thanh toán trên PDF sau khi quét {page_count} trang "
        "(đã thử các nhãn Tổng cộng/Tổng tiền thanh toán/Total payment/Grand total, "
        "cửa sổ dòng lân cận, vùng Số tiền viết bằng chữ/Mã CQT/Chữ ký số và "
        "đối chiếu Cộng tiền hàng + Tiền thuế GTGT - Chiết khấu)"
    )


def _extract_total_with_info(
    pages: Sequence[tuple[int, str]],
) -> tuple[int | float, int, str]:
    """Tìm tổng tiền: quét trang theo thứ tự ngược, kèm cửa sổ chuyển trang và dự phòng."""
    for position in range(len(pages) - 1, -1, -1):
        page_idx, page_text = pages[position]
        found = _find_total_in_text(page_text)
        if found is not None:
            amount, method, _start, _end = found
            return amount, page_idx, method

        if position > 0:
            previous_text = pages[position - 1][1]
            tail = _page_tail(previous_text)
            head = _page_head(page_text)
            if tail and head:
                boundary_text = tail + "\n" + head
                found = _find_total_in_text(boundary_text, require_cross_split=len(tail))
                if found is not None:
                    amount, method, _start, _end = found
                    return amount, page_idx, f"cross-page-{method}"

    near_anchor = _find_total_near_anchors(pages)
    if near_anchor is not None:
        return near_anchor

    reconciled = _reconcile_total_from_summary(pages)
    if reconciled is not None:
        return reconciled

    raise PdfParseError(_total_not_found_message(len(pages)))


def parse_pdf_total(text: str) -> int | float:
    """Trích xuất tổng tiền thanh toán từ văn bản PDF (hỗ trợ nhiều trang có mốc phân trang)."""
    normalized = _normalize_pdf_text(text)
    pages = _split_marked_pdf_text(normalized)
    amount, _page_idx, _method = _extract_total_with_info(pages)
    return amount


def split_seller_block(text: str) -> str:
    """Cắt phần văn bản trước khi bắt đầu khối người mua (bỏ MST người mua và footer)."""
    text = _normalize_pdf_text(text)
    marker = _BUYER_MARKER_RE.search(text)
    if marker:
        return text[:marker.start()].rstrip()
    footer = _SELLER_FOOTER_RE.search(text)
    if footer:
        return text[:footer.start()].rstrip()
    return text


# Dòng/ngữ cảnh của nhà cung cấp giải pháp hoặc footer, không phải MST người bán.
_NON_SELLER_MST_CONTEXT_RE = re.compile(
    r"(?:giải\s+pháp|phần\s+mềm|phát\s+hành|nhà\s+cung\s+cấp|cung\s+cấp\s+giải\s+pháp|"
    r"hotline|acman|misa|vnpt|softdreams|easyinvoice|vinvoice|hóa\s+đơn\s+điện\s+tử\s+[A-Z])",
    re.IGNORECASE,
)


def _normalize_mst(raw: str) -> str:
    cleaned = re.sub(r"[ \t\u00a0]+", "", raw)
    cleaned = re.sub(r"[–—‑]", "-", cleaned)
    return cleaned


def _mst_context_skipped(text: str, start: int, end: int) -> bool:
    """Bỏ qua MST nằm trên dòng của nhà cung cấp giải pháp/footer."""
    line_start = text.rfind("\n", 0, start) + 1
    line_end = text.find("\n", end)
    if line_end < 0:
        line_end = len(text)
    line = text[line_start:line_end]
    if _NON_SELLER_MST_CONTEXT_RE.search(line) and not _SELLER_LABEL_RE.search(line):
        return True
    return False


def _mst_is_known_buyer(normalized: str) -> bool:
    return normalized.split("-", 1)[0] in _KNOWN_BUYER_MSTS


def parse_pdf_seller_tax_code(seller_block: str) -> str:
    """Lấy MST người bán trong khối người bán.

    Ưu tiên MST có nhãn (``Mã số thuế``/``MST``/``Tax code``) kể cả khi các chữ số
    bị ngắt bởi khoảng trắng hoặc giá trị nằm ở dòng kế tiếp. Bỏ qua MST người mua
    và MST của đơn vị cung cấp giải pháp/footer.
    """
    seller_block = _normalize_pdf_text(seller_block)
    if not seller_block:
        raise PdfParseError("Không tìm thấy mã số thuế người bán trên PDF")

    # Nếu người gọi truyền cả văn bản, cắt tại nhãn người mua (không cắt theo footer
    # vì một số mẫu VNPT nhắc tới "giải pháp hóa đơn điện tử" ngay đầu trang).
    buyer_marker = _BUYER_MARKER_RE.search(seller_block)
    scoped = seller_block[:buyer_marker.start()].rstrip() if buyer_marker else seller_block

    lines = scoped.split("\n")
    line_offsets: list[int] = []
    cursor = 0
    for line in lines:
        line_offsets.append(cursor)
        cursor += len(line) + 1

    for label_match in _MST_LABEL_RE.finditer(scoped):
        label_line = scoped.count("\n", 0, label_match.start())
        if label_line >= len(lines):
            continue
        # 1) Cùng dòng với nhãn.
        line = lines[label_line]
        line_start = line_offsets[label_line]
        for match in _MST_CANDIDATE_RE.finditer(line[label_match.end() - line_start:]):
            start = label_match.end() + match.start()
            end = label_match.end() + match.end()
            normalized = _normalize_mst(match.group(0))
            if _mst_is_known_buyer(normalized):
                continue
            if _mst_context_skipped(scoped, start, end):
                continue
            return normalized
        # 2) Giá trị nằm ở dòng kế tiếp (tối đa 2 dòng, dừng nếu gặp nhãn trường khác).
        for offset in range(1, 3):
            index = label_line + offset
            if index >= len(lines):
                break
            candidate_line = lines[index]
            stripped = candidate_line.strip()
            if not stripped:
                continue
            folded = _fold_vietnamese(stripped)
            if _MST_LABEL_RE.match(stripped) is None and re.match(
                r"^(?:địa\s*chỉ|address|điện\s*thoại|tel|fax|số\s*tài\s*khoản|"
                r"ngân\s*hàng|hình\s*thức|người\s*mua|tên\s|đơn\s*vị|họ\s)",
                folded,
            ):
                break
            for match in _MST_CANDIDATE_RE.finditer(candidate_line):
                start = line_offsets[index] + match.start()
                end = line_offsets[index] + match.end()
                normalized = _normalize_mst(match.group(0))
                if _mst_is_known_buyer(normalized):
                    continue
                if _mst_context_skipped(scoped, start, end):
                    continue
                return normalized

    # Không có MST gắn nhãn: quét ứng viên 10 chữ số trong khối người bán.
    for match in _MST_CANDIDATE_RE.finditer(scoped):
        normalized = _normalize_mst(match.group(0))
        if _mst_is_known_buyer(normalized):
            continue
        if _mst_context_skipped(scoped, match.start(), match.end()):
            continue
        return normalized
    raise PdfParseError("Không tìm thấy mã số thuế người bán trên PDF")


def _clean_seller_name(value: str) -> str:
    return re.sub(r"\s+", " ", value).strip(" :|.-")


def _is_plausible_seller_name(value: str) -> bool:
    cleaned = _clean_seller_name(value)
    if len(cleaned) < 2:
        return False
    normalized = normalize_text(cleaned)
    if not normalized:
        return False
    if normalized.startswith(_FIELD_LABEL_PREFIXES):
        return False
    return True


def _looks_like_field_label(value: str) -> bool:
    normalized = normalize_text(value)
    return not normalized or normalized.startswith(_FIELD_LABEL_PREFIXES)


def _seller_name_from_label(lines: list[str]) -> tuple[str, int] | None:
    """Tìm tên người bán theo nhãn ``Đơn vị bán hàng (Seller):`` (cùng dòng hoặc dòng kế tiếp)."""
    for index, line in enumerate(lines):
        match = _SELLER_LABEL_RE.search(line)
        if not match:
            continue
        same_line = _clean_seller_name(match.group(1))
        if _is_plausible_seller_name(same_line):
            return same_line, index

        inspected = 0
        for candidate_line in lines[index + 1:]:
            candidate = candidate_line.strip()
            if not candidate:
                continue
            inspected += 1
            if inspected > 3:
                break
            if _looks_like_field_label(candidate):
                continue
            if _is_plausible_seller_name(candidate):
                return _clean_seller_name(candidate), index
    return None


def _is_upper_company_line(line: str) -> bool:
    text = line.strip()
    if not text:
        return False
    # isupper() bỏ qua chữ số/dấu câu; yêu cầu có ít nhất một chữ cái viết hoa.
    return text.isupper()


def _seller_name_above_mst(lines: list[str], seller_block: str, mst: str) -> tuple[str, int] | None:
    """Mẫu MISA không có nhãn người bán: lấy dòng công ty viết hoa ngay trên dòng MST."""
    position = seller_block.find(mst)
    if position < 0:
        return None
    mst_line = seller_block[:position].count("\n")
    start = min(mst_line, len(lines) - 1)

    # Ưu tiên dòng công ty viết hoa hoàn toàn, sau đó mới chấp nhận chữ thường/hoa xen kẽ.
    for upper_only in (True, False):
        for index in range(start - 1, max(-1, start - 15), -1):
            candidate = lines[index].strip()
            if not candidate:
                continue
            normalized = normalize_text(candidate)
            if not any(keyword in normalized for keyword in _COMPANY_KEYWORDS_NORMALIZED):
                continue
            if upper_only and not _is_upper_company_line(candidate):
                continue
            if _is_plausible_seller_name(candidate):
                return _clean_seller_name(candidate), index
    return None


def parse_pdf_seller_name(seller_block: str, seller_tax_code: str) -> tuple[str, int | None]:
    """Trả về ``(tên người bán, chỉ số dòng bắt đầu khối người bán)``."""
    seller_block = _normalize_pdf_text(seller_block)
    lines = seller_block.splitlines()

    from_label = _seller_name_from_label(lines)
    if from_label:
        return from_label

    above_mst = _seller_name_above_mst(lines, seller_block, seller_tax_code)
    if above_mst:
        return above_mst

    raise PdfParseError("Không tìm thấy tên người bán trên PDF (Đơn vị bán hàng/Tên công ty)")


def _detect_pdf_invoice_type(title_text: str) -> str | None:
    normalized = normalize_text(title_text)
    if not normalized:
        return None

    # Kiểm tra các cụm đặc thù trước để tránh nhầm với "bán hàng".
    if "gui ban hang dai ly" in normalized:
        return "04HGDL"
    if (
        "xuat kho kiem van chuyen" in normalized
        or "kiem van chuyen hang hoa noi bo" in normalized
        or "van chuyen hang hoa noi bo" in normalized
    ):
        return "03XKNB"
    if "gia tri gia tang" in normalized or "vat invoice" in normalized or "gtgt" in normalized:
        return "01GTKT"
    if "ban hang" in normalized:
        return "02GTTT"
    return None


def resolve_pdf_invoice_type(title_text: str) -> str:
    """Xác định mã loại hóa đơn từ tiêu đề PDF (mặc định ``01GTKT``)."""
    return _detect_pdf_invoice_type(title_text) or DEFAULT_PDF_INVOICE_TYPE


# ---------------------------------------------------------------------------
# Trích xuất theo trang: trường chung ưu tiên trang đầu, tổng tiền ưu tiên trang cuối
# ---------------------------------------------------------------------------

def _join_pages(pages: Sequence[tuple[int, str]]) -> str:
    return "\n".join(text for _, text in pages)


def _normalize_pages(pages_text: Sequence[tuple[int, str]]) -> list[tuple[int, str]]:
    normalized: list[tuple[int, str]] = []
    for index, (page_idx, text) in enumerate(pages_text, start=1):
        try:
            idx = int(page_idx)
        except (TypeError, ValueError):
            idx = index
        normalized.append((idx, _normalize_pdf_text(text)))
    return normalized


def _parse_date_with_fallback(pages: Sequence[tuple[int, str]]) -> str:
    last_error: PdfParseError | None = None
    for candidate in (_join_pages(pages[:2]), _join_pages(pages)):
        try:
            return parse_pdf_date(candidate)
        except PdfParseError as exc:
            last_error = exc
    assert last_error is not None
    raise last_error


def _parse_symbol_with_fallback(pages: Sequence[tuple[int, str]]) -> str:
    last_error: PdfParseError | None = None
    for candidate in (_join_pages(pages[:2]), _join_pages(pages)):
        try:
            return parse_pdf_symbol(candidate)
        except PdfParseError as exc:
            last_error = exc
    assert last_error is not None
    raise last_error


def _parse_number_with_fallback(pages: Sequence[tuple[int, str]]) -> str:
    last_error: PdfParseError | None = None
    for candidate in (_join_pages(pages[:2]), _join_pages(pages)):
        try:
            return parse_pdf_invoice_number(candidate)
        except PdfParseError as exc:
            last_error = exc
    assert last_error is not None
    raise last_error


def _parse_seller_with_fallback(
    pages: Sequence[tuple[int, str]],
) -> tuple[str, str, str, list[str]]:
    """Trả về (MST, tên người bán, khối người bán, các văn bản tiêu đề ứng viên)."""
    early_text = _join_pages(pages[:2])
    all_text = _join_pages(pages)
    early_block = split_seller_block(early_text)
    all_block = split_seller_block(all_text)

    mst: str | None = None
    mst_from_early = False
    mst_error: PdfParseError | None = None
    for block, is_early in ((early_block, True), (all_block, False)):
        try:
            mst = parse_pdf_seller_tax_code(block)
            mst_from_early = is_early
            break
        except PdfParseError as exc:
            mst_error = exc
    if mst is None:
        raise mst_error or PdfParseError("Không tìm thấy mã số thuế người bán trên PDF")

    # Tìm tên người bán: ưu tiên phạm vi trang đầu (1-2), dự phòng toàn bộ tài liệu.
    search_order = (
        [(early_block, early_text), (all_block, all_text)]
        if mst_from_early
        else [(all_block, all_text), (early_block, early_text)]
    )
    seller_name: str | None = None
    name_start_line: int | None = None
    seller_block_used = ""
    name_error: PdfParseError | None = None
    for block, _scope_text in search_order:
        try:
            seller_name, name_start_line = parse_pdf_seller_name(block, mst)
            seller_block_used = block
            break
        except PdfParseError as exc:
            name_error = exc
    if seller_name is None:
        raise name_error or PdfParseError("Không tìm thấy tên người bán trên PDF (Đơn vị bán hàng/Tên công ty)")

    title_candidates: list[str] = []
    if seller_block_used and name_start_line is not None:
        seller_lines = seller_block_used.splitlines()
        title_candidates.append("\n".join(seller_lines[:name_start_line]))
    # Dự phòng lấy tiêu đề từ khối trang đầu và toàn bộ văn bản (nếu tên người bán ở trang sau).
    early_lines = early_block.splitlines()
    early_name = _seller_name_from_label(early_lines)
    if early_name is not None:
        title_candidates.append("\n".join(early_lines[:early_name[1]]))
    else:
        title_candidates.append(early_block)
    title_candidates.extend([early_text, all_text])
    return mst, seller_name, seller_block_used, title_candidates


def _source_basename(source: str | Path) -> str:
    text = str(source or "").strip()
    if not text or text.startswith("<"):
        return ""
    name = re.split(r"[\\/]", text)[-1]
    if "." in name:
        name = name.rsplit(".", 1)[0]
    return name


def _filename_fallback(source: str | Path) -> tuple[str | None, str | None]:
    """Suy ra ký hiệu/số hóa đơn từ tên file khi lớp văn bản PDF bị vỡ.

    Ví dụ: ``1_001_C26THA_1502_8212.pdf`` -> ``("C26THA", "1502")``,
    ``20. 1C26TAB_00003105_0800287552.pdf`` -> ``("C26TAB", "00003105")``.
    """
    stem = _source_basename(source)
    if not stem:
        return None, None
    matches = list(re.finditer(r"[A-Za-z0-9]+", stem))
    tokens = [match.group(0) for match in matches]
    symbol: str | None = None
    symbol_index: int | None = None
    for index, token in enumerate(tokens):
        upper = token.upper()
        if not _symbol_token_ok(upper):
            continue
        if not re.fullmatch(r"(?:[1-6][A-Z0-9]{5,7}|[A-Z][A-Z0-9]{5,6})", upper):
            continue
        try:
            symbol = normalize_pdf_symbol(upper)
        except PdfParseError:
            continue
        symbol_index = index
        break

    def _is_branch_suffix(index: int) -> bool:
        """Bỏ qua ``001`` trong MST chi nhánh ``0106939537-001``."""
        if index <= 0 or len(tokens[index - 1]) != 10:
            return False
        gap = stem[matches[index - 1].end():matches[index].start()]
        return bool(re.search(r"-", gap)) and len(tokens[index]) == 3

    number: str | None = None
    if symbol_index is not None:
        for index in range(symbol_index + 1, len(tokens)):
            candidate = tokens[index]
            if not candidate.isdigit():
                continue
            # Bỏ qua MST 10 số và mã chi nhánh nếu đứng ngay sau ký hiệu.
            if len(candidate) == 10 or _is_branch_suffix(index):
                continue
            number = candidate
            break
        if number is None:
            # Mẫu ``2602_1C26TAB_<MST>.pdf``: số hóa đơn đứng trước ký hiệu.
            for index in range(symbol_index - 1, -1, -1):
                candidate = tokens[index]
                if candidate.isdigit() and len(candidate) != 10 and not _is_branch_suffix(index):
                    number = candidate
                    break
    else:
        # Không có ký hiệu trong tên file: chỉ nhận số có số 0 dẫn đầu (dạng 00000502).
        for token in reversed(tokens):
            if re.fullmatch(r"0\d{4,}", token):
                number = token
                break
    return symbol, number


def _truncate_diagnostic(text: str) -> str:
    cleaned = re.sub(r"\s+", " ", _normalize_pdf_text(text)).strip()
    if len(cleaned) <= MAX_DIAGNOSTIC_CHARS:
        return cleaned
    return cleaned[: MAX_DIAGNOSTIC_CHARS - 1].rstrip() + "…"


def _diagnostic_excerpt(
    pages: Sequence[tuple[int, str]],
    keywords: Sequence[str],
    probed_labels: Sequence[str] = (),
) -> str:
    """Tạo dòng chẩn đoán ngắn (<= ~180 ký tự) quanh vùng lỗi hoặc danh sách nhãn đã thử."""
    for _page_idx, page_text in reversed(pages):
        cleaned = re.sub(r"\s+", " ", _normalize_pdf_text(page_text)).strip()
        if not cleaned:
            continue
        folded = _fold_vietnamese(cleaned)
        for keyword in keywords:
            folded_keyword = _fold_vietnamese(keyword)
            index = folded.find(folded_keyword)
            if index >= 0:
                start = max(0, index - 50)
                return _truncate_diagnostic(cleaned[start:start + MAX_DIAGNOSTIC_CHARS])
    if probed_labels:
        return _truncate_diagnostic("Nhãn đã thử: " + ", ".join(probed_labels))
    joined = " ".join(text for _idx, text in pages)
    return _truncate_diagnostic(joined or "Không có văn bản")


def _raise_with_diagnostic(
    exc: PdfParseError,
    pages: Sequence[tuple[int, str]],
    keywords: Sequence[str],
    probed_labels: Sequence[str] = (),
) -> PdfParseError:
    if not exc.diagnostic:
        exc.diagnostic = _diagnostic_excerpt(pages, keywords, probed_labels)
    return exc


def _parse_invoice_pages(
    pages_text: Sequence[tuple[int, str]],
    source: str | Path = "<pdf>",
) -> PdfParseResult:
    pages = _normalize_pages(pages_text)
    if not pages:
        raise PdfParseError(
            SCANNED_PDF_MESSAGE,
            diagnostic="File PDF không có trang nào hoặc không có lớp văn bản",
        )
    try:
        _ensure_pages_text_layer(pages)
    except PdfParseError as exc:
        if not exc.diagnostic:
            exc.diagnostic = "Văn bản PDF quá ngắn hoặc không có lớp văn bản (nghi ảnh scan)"
        raise

    fallback_symbol, fallback_number = _filename_fallback(source)
    warnings: list[str] = []

    try:
        issued_date = _parse_date_with_fallback(pages)
    except PdfParseError as exc:
        raise _raise_with_diagnostic(
            exc, pages, ("ngày", "date"),
            ("Ngày ... tháng ... năm ...", "DD/MM/YYYY", "DD-MM-YYYY"),
        )

    try:
        invoice_symbol = _parse_symbol_with_fallback(pages)
    except PdfParseError as exc:
        if fallback_symbol is None:
            raise _raise_with_diagnostic(
                exc, pages, ("ký hiệu", "mẫu số", "serial", "series"),
                ("Ký hiệu / Ký hiệu (Serial) / Ký hiệu (Series)", "Mẫu số"),
            )
        invoice_symbol = fallback_symbol
        warnings.append(
            f"{FILENAME_FALLBACK_WARNING} Ký hiệu lấy từ tên file: {fallback_symbol}"
        )

    try:
        invoice_number = _parse_number_with_fallback(pages)
    except PdfParseError as exc:
        if fallback_number is None:
            raise _raise_with_diagnostic(
                exc, pages, ("số hóa đơn", "số (no", "số (invoice", "số:"),
                ("Số / Số hóa đơn / Số (No.) / Số (Invoice No.)",),
            )
        invoice_number = fallback_number
        warnings.append(
            f"{FILENAME_FALLBACK_WARNING} Số hóa đơn lấy từ tên file: {fallback_number}"
        )

    try:
        total_amount, total_page, total_method = _extract_total_with_info(pages)
    except PdfParseError as exc:
        raise _raise_with_diagnostic(
            exc, pages, ("tổng cộng", "tổng tiền", "thanh toán", "total", "số tiền viết bằng chữ"),
            ("Tổng cộng/Tổng tiền thanh toán", "Total payment", "Grand total", "Số tiền viết bằng chữ"),
        )

    try:
        seller_tax_code, seller_name, _seller_block, title_candidates = _parse_seller_with_fallback(pages)
    except PdfParseError as exc:
        raise _raise_with_diagnostic(
            exc, pages, ("mã số thuế", "mst", "tax code", "đơn vị bán hàng", "người bán"),
            ("Mã số thuế/MST/Tax code", "Đơn vị bán hàng (Seller)"),
        )

    invoice_type = DEFAULT_PDF_INVOICE_TYPE
    for title_candidate in title_candidates:
        detected = _detect_pdf_invoice_type(title_candidate)
        if detected is not None:
            invoice_type = detected
            break

    return PdfParseResult(
        invoice=Invoice(
            source=Path(source),
            issued_date=issued_date,
            invoice_number=invoice_number,
            invoice_symbol=invoice_symbol,
            seller_tax_code=seller_tax_code,
            invoice_type=invoice_type,
            seller_name=seller_name,
            total_amount=total_amount,
        ),
        page_count=len(pages),
        total_page=total_page,
        total_method=total_method,
        warnings=tuple(warnings),
    )


# ---------------------------------------------------------------------------
# Đọc file PDF và trả về Invoice
# ---------------------------------------------------------------------------

def parse_invoice_pdf_pages_with_info(
    pages_text: Sequence[tuple[int, str]],
    source: str | Path = "<pdf>",
) -> PdfParseResult:
    """Phân tích danh sách trang ``[(page_idx, text), ...]`` và trả về cả thông tin tổng tiền."""
    return _parse_invoice_pages(pages_text, source=source)


def parse_invoice_pdf_pages(
    pages_text: Sequence[tuple[int, str]],
    source: str | Path = "<pdf>",
) -> Invoice:
    """Phân tích danh sách trang ``[(page_idx, text), ...]`` thành :class:`Invoice`."""
    return _parse_invoice_pages(pages_text, source=source).invoice


def parse_invoice_pdf_text(text: str, source: str | Path = "<pdf>") -> Invoice:
    """Phân tích văn bản PDF đã trích xuất thành :class:`Invoice` (dùng cho kiểm thử).

    Chấp nhận văn bản một trang hoặc ``full_text`` có mốc ``<<<PDF_PAGE n>>>``.
    """
    normalized = _normalize_pdf_text(text)
    pages = _split_marked_pdf_text(normalized)
    return _parse_invoice_pages(pages, source=source).invoice


def parse_invoice_pdf_with_info(path: str | Path) -> PdfParseResult:
    """Đọc một file PDF nhiều trang và trả về :class:`PdfParseResult`."""
    path = Path(path)
    document = extract_pdf_document(path)
    return _parse_invoice_pages(document.pages_text, source=path)


def parse_invoice_pdf(path: str | Path) -> Invoice:
    """Đọc một file PDF hóa đơn và trả về :class:`Invoice`.

    Raises:
        PdfParseError: PDF hỏng, là ảnh scan/không có lớp văn bản hoặc thiếu trường bắt buộc.
    """
    return parse_invoice_pdf_with_info(path).invoice
