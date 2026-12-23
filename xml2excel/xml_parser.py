"""Đọc và chuẩn hóa dữ liệu hóa đơn điện tử từ file XML.

Module chỉ dùng thư viện chuẩn (không phụ thuộc openpyxl/tkinter) để có thể kiểm thử độc lập.
Mọi truy vấn phần tử đều so khớp theo *local name* nên hoạt động với XML có hoặc không có namespace.
"""

from __future__ import annotations

import re
import unicodedata
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from datetime import datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Iterable, Mapping

# Giới hạn kích thước để tránh đọc nhầm file quá lớn vào bộ nhớ.
MAX_XML_BYTES = 64 * 1024 * 1024

DEFAULT_INVOICE_TYPE = "01GTKT"

# Mã loại hóa đơn theo mẫu số (KHMSHDon) khi THDon không có/không nhận diện được.
TYPE_BY_TEMPLATE_NUMBER: dict[str, str] = {
    "1": "01GTKT",  # Hóa đơn giá trị gia tăng
    "2": "02GTTT",  # Hóa đơn bán hàng
    "3": "03XKNB",  # Phiếu xuất kho kiêm vận chuyển hàng hóa nội bộ
    "4": "04HGDL",  # Phiếu xuất kho gửi bán hàng đại lý
}

# Mô tả fallback (đã bỏ dấu, chữ thường) dùng khi Sheet2 thiếu hoặc không đọc được.
FALLBACK_TYPE_DESCRIPTIONS: dict[str, str] = {
    "hoa don gtgt": "01GTKT",
    "hoa don gia tri gia tang": "01GTKT",
    "hoa don ban hang": "02GTTT",
    "pxk kiem van chuyen hang hoa noi bo": "03XKNB",
    "phieu xuat kho kiem van chuyen hang hoa noi bo": "03XKNB",
    "pxk gui ban hang dai ly": "04HGDL",
    "phieu xuat kho gui ban hang dai ly": "04HGDL",
}

class InvoiceError(Exception):
    """Lỗi cơ sở khi xử lý một file XML hóa đơn."""


class NotInvoiceError(InvoiceError):
    """File XML hợp lệ nhưng không phải hóa đơn điện tử (cần bỏ qua)."""


class InvoiceParseError(InvoiceError):
    """File là hóa đơn nhưng XML hỏng hoặc thiếu/sai dữ liệu bắt buộc."""


@dataclass(frozen=True)
class Invoice:
    """Một dòng dữ liệu hóa đơn đã chuẩn hóa, sẵn sàng ghi vào Sheet1."""

    source: Path
    issued_date: str  # DD/MM/YYYY
    invoice_number: str  # giữ nguyên chuỗi, kể cả số 0 dẫn đầu
    invoice_symbol: str  # đã bỏ ký tự mẫu số đầu tiên, ví dụ C26TYY
    seller_tax_code: str
    invoice_type: str  # 01GTKT / 02GTTT / 03XKNB / 04HGDL ...
    seller_name: str
    total_amount: int | float  # 541020396 (int) hoặc số lẻ (float)


@dataclass(frozen=True)
class InvoiceTypeCatalog:
    """Bảng ánh xạ mô tả/nhóm mẫu số -> mã loại hóa đơn (nạp từ Sheet2 của template)."""

    by_description: Mapping[str, str]
    by_template_number: Mapping[str, str] = field(default_factory=lambda: dict(TYPE_BY_TEMPLATE_NUMBER))


# ---------------------------------------------------------------------------
# Chuẩn hóa văn bản
# ---------------------------------------------------------------------------

def normalize_text(value: object) -> str:
    """Bỏ dấu tiếng Việt, chữ thường, gom khoảng trắng và bỏ ký tự không phải chữ/số."""
    if value is None:
        return ""
    text = str(value).replace("Đ", "D").replace("đ", "d")
    text = unicodedata.normalize("NFD", text)
    text = "".join(ch for ch in text if unicodedata.category(ch) != "Mn")
    text = text.lower()
    text = re.sub(r"[^a-z0-9]+", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def _clean_text(value: object) -> str:
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value).replace("\u00a0", " ")).strip()


def _strip_all_space(value: object) -> str:
    if value is None:
        return ""
    return re.sub(r"\s+", "", str(value).replace("\u00a0", " "))


# ---------------------------------------------------------------------------
# Các hàm chuẩn hóa từng trường (thuần túy, dễ kiểm thử)
# ---------------------------------------------------------------------------

def normalize_invoice_symbol(khmsh_don: object, khh_don: object) -> str:
    """Ghép mẫu số + ký hiệu và bỏ đúng 1 ký tự đầu bên trái khi khớp dạng ``1C...``/``2C...``.

    Ví dụ:
      - ``KHMSHDon='1'``, ``KHHDon='C26TYY'`` -> ``1C26TYY`` -> ``C26TYY``
      - ``KHMSHDon='2'``, ``KHHDon='C26TYY'`` -> ``2C26TYY`` -> ``C26TYY``
      - ``KHMSHDon='1'``, ``KHHDon='1C26TYY'`` -> không ghép trùng -> ``1C26TYY`` -> ``C26TYY``
      - ``KHMSHDon=''``,  ``KHHDon='C26TYY'`` -> giữ nguyên ``C26TYY``
    """
    ms = _strip_all_space(khmsh_don)
    kh = _strip_all_space(khh_don)

    if not ms and not kh:
        return ""
    if not ms:
        raw = kh
    elif not kh:
        raw = ms
    elif kh.startswith(ms):
        # Một số nhà cung cấp đã ghi sẵn mẫu số trong KHHDon (ví dụ KHHDon='1C26TYY').
        raw = kh
    elif ms.startswith(kh):
        raw = ms
    else:
        raw = ms + kh

    # Chỉ cắt khi chuỗi có dạng <mẫu số><ký tự chữ>... (1C..., 2C..., 1K...).
    # Nhờ vậy ký hiệu vốn không có mẫu số (C26TYY) sẽ không bị cắt nhầm.
    if len(raw) > 1 and raw[0].isdigit() and raw[1].isalpha():
        raw = raw[1:]
    return raw


def normalize_invoice_date(value: object) -> str:
    """Chuẩn hóa ngày lập hóa đơn về ``DD/MM/YYYY``.

    Hỗ trợ ``YYYY-MM-DD`` (kèm giờ nếu có) và một số định dạng phổ biến khác.
    """
    text = _clean_text(value)
    if not text:
        raise InvoiceParseError("Thiếu ngày lập hóa đơn (NLap)")

    candidate = text
    # Dạng ISO có giờ: 2026-12-09T15:48:07 hoặc 2026-12-09 15:48:07
    iso_match = re.match(r"^(\d{4}-\d{2}-\d{2})(?:[T\s].*)?$", text)
    if iso_match:
        candidate = iso_match.group(1)

    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%Y/%m/%d", "%d-%m-%Y", "%d.%m.%Y"):
        try:
            parsed = datetime.strptime(candidate, fmt)
        except ValueError:
            continue
        return parsed.strftime("%d/%m/%Y")

    raise InvoiceParseError(f"Ngày lập hóa đơn (NLap) không hợp lệ: {text!r}")


def parse_total_amount(value: object) -> int | float:
    """Chuyển ``TgTTTBSo`` thành số; trả về ``int`` nếu là số nguyên, ngược lại ``float``.

    Hỗ trợ chuỗi số chuẩn XML (dấu chấm thập phân), số có phân tách hàng nghìn kiểu
    Việt Nam (``541.020.396`` / ``541.020.396,00``) hoặc kiểu Anh - Mỹ (``541,020,396.00``).
    """
    if value is None:
        raise InvoiceParseError("Thiếu tổng tiền thanh toán (TgTTTBSo)")

    raw = _clean_text(value)
    if not raw:
        raise InvoiceParseError("Thiếu tổng tiền thanh toán (TgTTTBSo)")

    # Bỏ ký hiệu tiền tệ ở đầu/cuối nếu có.
    s = re.sub(r"(?i)^(?:vnd|vnđ|₫)\s*", "", raw)
    s = re.sub(r"(?i)\s*(?:vnd|vnđ|₫|đồng|dong)$", "", s).strip()
    s = _strip_all_space(s)
    if not s:
        raise InvoiceParseError(f"Tổng tiền thanh toán (TgTTTBSo) không hợp lệ: {raw!r}")

    if not re.fullmatch(r"[+-]?[0-9][0-9.,eE+\-]*", s):
        raise InvoiceParseError(f"Tổng tiền thanh toán (TgTTTBSo) không hợp lệ: {raw!r}")

    normalized = s
    try:
        if "," not in s:
            try:
                dec = Decimal(s)
            except InvalidOperation:
                # Dạng 541.020.396 (dấu chấm phân tách hàng nghìn).
                if re.fullmatch(r"[+-]?\d{1,3}(?:\.\d{3})+", s):
                    dec = Decimal(s.replace(".", ""))
                else:
                    raise
        else:
            if "." in s:
                if s.rfind(",") > s.rfind("."):
                    # 1.234.567,89 -> dấu chấm hàng nghìn, dấu phẩy thập phân
                    normalized = s.replace(".", "").replace(",", ".")
                else:
                    # 1,234,567.89 -> dấu phẩy hàng nghìn, dấu chấm thập phân
                    normalized = s.replace(",", "")
            else:
                if re.fullmatch(r"[+-]?\d{1,3}(?:,\d{3})+", s):
                    # 541,020,396 -> hàng nghìn kiểu Anh - Mỹ
                    normalized = s.replace(",", "")
                elif s.count(",") == 1:
                    # 123,45 -> thập phân kiểu Việt Nam
                    normalized = s.replace(",", ".")
                else:
                    raise InvalidOperation
            dec = Decimal(normalized)
    except (InvalidOperation, ValueError) as exc:
        raise InvoiceParseError(f"Tổng tiền thanh toán (TgTTTBSo) không hợp lệ: {raw!r}") from exc

    if not dec.is_finite():
        raise InvoiceParseError(f"Tổng tiền thanh toán (TgTTTBSo) không hợp lệ: {raw!r}")

    if dec == dec.to_integral_value():
        return int(dec)
    return float(dec)


# ---------------------------------------------------------------------------
# Ánh xạ loại hóa đơn
# ---------------------------------------------------------------------------

def build_type_catalog(sheet_rows: Iterable[tuple[object, object]] | None = None) -> InvoiceTypeCatalog:
    """Tạo bảng ánh xạ loại hóa đơn từ các cặp ``(mã, mô tả)`` đọc từ Sheet2."""
    by_description = dict(FALLBACK_TYPE_DESCRIPTIONS)
    if sheet_rows:
        for code, description in sheet_rows:
            code_text = _strip_all_space(code).upper()
            desc_norm = normalize_text(description)
            if code_text and desc_norm:
                by_description[desc_norm] = code_text
    return InvoiceTypeCatalog(by_description=by_description)


DEFAULT_TYPE_CATALOG = build_type_catalog()


def _resolve_description(normalized_description: str, catalog: Mapping[str, str]) -> str | None:
    if not normalized_description:
        return None
    if normalized_description in catalog:
        return catalog[normalized_description]

    # Ưu tiên các cụm đặc thù trước "bán hàng" để tránh nhầm "gửi bán hàng đại lý".
    if "gui ban hang" in normalized_description or "dai ly" in normalized_description:
        return "04HGDL"
    if (
        "kiem van chuyen" in normalized_description
        or "van chuyen hang hoa noi bo" in normalized_description
        or "xuat kho" in normalized_description
        or "xknb" in normalized_description
    ):
        return "03XKNB"
    if "gia tri gia tang" in normalized_description or "gtgt" in normalized_description:
        return "01GTKT"
    if "ban hang" in normalized_description:
        return "02GTTT"

    # Thử so khớp tương đối với các mô tả đã biết (ví dụ có thêm chữ "điện tử").
    for desc, code in catalog.items():
        if desc and (desc in normalized_description or normalized_description in desc):
            return code
    return None


def resolve_invoice_type(
    th_don: object,
    khmsh_don: object,
    catalog: InvoiceTypeCatalog | None = None,
) -> str:
    """Xác định mã loại hóa đơn (ưu tiên ``THDon``, sau đó ``KHMSHDon``, mặc định ``01GTKT``)."""
    catalog = catalog or DEFAULT_TYPE_CATALOG
    desc_norm = normalize_text(th_don)
    code = _resolve_description(desc_norm, catalog.by_description)
    if code:
        return code

    ms = _strip_all_space(khmsh_don)
    number_match = re.match(r"^(\d+)", ms)
    if number_match:
        code = catalog.by_template_number.get(number_match.group(1))
        if not code:
            code = TYPE_BY_TEMPLATE_NUMBER.get(number_match.group(1))
        if code:
            return code

    return DEFAULT_INVOICE_TYPE


# ---------------------------------------------------------------------------
# Truy vấn XML theo local name (bỏ qua namespace)
# ---------------------------------------------------------------------------

def _local_name(tag: object) -> str:
    if not isinstance(tag, str):
        return ""
    if "}" in tag:
        tag = tag.rsplit("}", 1)[-1]
    if ":" in tag:
        tag = tag.rsplit(":", 1)[-1]
    return tag


def _child(element: ET.Element, name: str) -> ET.Element | None:
    for child in element:
        if _local_name(child.tag) == name:
            return child
    return None


def _descendants(element: ET.Element):
    """Duyệt phần tử con theo chiều sâu (không đệ quy để tránh giới hạn độ sâu)."""
    stack = list(reversed(list(element)))
    while stack:
        node = stack.pop()
        yield node
        stack.extend(reversed(list(node)))


def _find_first(element: ET.Element, name: str) -> ET.Element | None:
    for node in _descendants(element):
        if _local_name(node.tag) == name:
            return node
    return None


def _find_path(element: ET.Element | None, *names: str) -> ET.Element | None:
    """Đi theo đường dẫn local-name, ví dụ ``('TTChung', 'SHDon')``."""
    current: ET.Element | None = element
    for name in names:
        if current is None:
            return None
        current = _child(current, name)
    return current


def _find_with_fallback(start: ET.Element | None, *names: str) -> ET.Element | None:
    """Tìm theo đường dẫn; nếu không thấy thì tìm phần tử cuối trong toàn bộ nhánh."""
    if start is None:
        return None
    found = _find_path(start, *names)
    if found is not None:
        return found
    return _find_first(start, names[-1])


def _element_text(element: ET.Element | None) -> str:
    if element is None:
        return ""
    return _clean_text("".join(element.itertext()))


# ---------------------------------------------------------------------------
# Đọc file XML và trích xuất hóa đơn
# ---------------------------------------------------------------------------

def _parse_xml_root(path: Path) -> ET.Element:
    try:
        size = path.stat().st_size
    except OSError as exc:
        raise InvoiceParseError(f"Không đọc được file: {exc}") from exc

    if size == 0:
        raise InvoiceParseError("File rỗng (0 byte)")
    if size > MAX_XML_BYTES:
        raise InvoiceParseError(
            f"File quá lớn ({size:,} byte; giới hạn {MAX_XML_BYTES:,} byte)".replace(",", ".")
        )

    try:
        data = path.read_bytes()
    except OSError as exc:
        raise InvoiceParseError(f"Không đọc được file: {exc}") from exc

    # Từ chối DTD/ENTITY (phòng chống XXE và "billion laughs"). Hóa đơn HĐĐT không dùng DTD.
    # Loại bỏ byte NUL để nhận diện cả XML mã hóa UTF-16/UTF-32. Quét toàn bộ nội dung
    # (không chỉ phần đầu) để không thể lách bằng comment/khoảng trắng kéo dài.
    probe = data.replace(b"\x00", b"") if b"\x00" in data else data
    if re.search(rb"<!\s*(?:DOCTYPE|ENTITY)\b", probe, re.IGNORECASE):
        raise InvoiceParseError("XML chứa khai báo DTD/ENTITY không được phép vì lý do an toàn")

    try:
        return ET.fromstring(data)
    except ET.ParseError as exc:
        raise InvoiceParseError(f"XML không hợp lệ: {exc}") from exc


def parse_invoice_xml(
    path: str | Path,
    type_catalog: InvoiceTypeCatalog | None = None,
) -> Invoice:
    """Đọc một file XML hóa đơn và trả về :class:`Invoice`.

    Raises:
        NotInvoiceError: XML hợp lệ nhưng không phải hóa đơn (bỏ qua, không tính lỗi).
        InvoiceParseError: XML hỏng, thiếu trường bắt buộc hoặc dữ liệu sai.
    """
    path = Path(path)
    root = _parse_xml_root(path)

    # Xác định khối DLHDon (chấp nhận root là HDon, DLHDon, hoặc có namespace).
    dl = root if _local_name(root.tag) == "DLHDon" else _find_first(root, "DLHDon")
    if dl is None:
        raise NotInvoiceError("Không tìm thấy khối DLHDon của hóa đơn điện tử")

    tt_chung = _find_path(dl, "TTChung")
    if tt_chung is None:
        tt_chung = _find_first(dl, "TTChung")
    nd_hdon = _find_path(dl, "NDHDon")
    if nd_hdon is None:
        nd_hdon = _find_first(dl, "NDHDon")
    if tt_chung is None or nd_hdon is None:
        raise NotInvoiceError("Không phải file hóa đơn điện tử (thiếu TTChung hoặc NDHDon)")

    th_don = _element_text(_find_with_fallback(tt_chung, "THDon"))
    khmsh_don = _element_text(_find_with_fallback(tt_chung, "KHMSHDon"))
    khh_don = _element_text(_find_with_fallback(tt_chung, "KHHDon"))
    sh_don = _element_text(_find_with_fallback(tt_chung, "SHDon"))
    n_lap = _element_text(_find_with_fallback(tt_chung, "NLap"))

    n_ban = _find_with_fallback(nd_hdon, "NBan")
    seller_name = _element_text(_find_with_fallback(n_ban, "Ten"))
    seller_tax_code = _strip_all_space(_element_text(_find_with_fallback(n_ban, "MST")))

    t_toan = _find_with_fallback(nd_hdon, "TToan")
    total_raw = _element_text(_find_with_fallback(t_toan, "TgTTTBSo"))
    if not total_raw:
        # Một số file đặt TToan trực tiếp dưới DLHDon thay vì trong NDHDon.
        total_raw = _element_text(_find_with_fallback(dl, "TToan", "TgTTTBSo"))

    missing: list[str] = []
    if not sh_don:
        missing.append("SHDon (số hóa đơn)")
    if not n_lap:
        missing.append("NLap (ngày lập)")
    if not khmsh_don and not khh_don:
        missing.append("KHHDon (ký hiệu hóa đơn)")
    if not seller_tax_code:
        missing.append("NBan/MST (mã số thuế người bán)")
    if not seller_name:
        missing.append("NBan/Ten (tên người bán)")
    if not total_raw:
        missing.append("TgTTTBSo (tổng tiền thanh toán)")
    if missing:
        raise InvoiceParseError("Thiếu trường bắt buộc: " + "; ".join(missing))

    issued_date = normalize_invoice_date(n_lap)
    symbol = normalize_invoice_symbol(khmsh_don, khh_don)
    total_amount = parse_total_amount(total_raw)
    invoice_type = resolve_invoice_type(th_don, khmsh_don, type_catalog)

    return Invoice(
        source=path,
        issued_date=issued_date,
        invoice_number=sh_don,
        invoice_symbol=symbol,
        seller_tax_code=seller_tax_code,
        invoice_type=invoice_type,
        seller_name=seller_name,
        total_amount=total_amount,
    )
