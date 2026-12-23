"""Kiểm thử trích xuất hóa đơn từ PDF (pdfplumber + biểu thức chính quy)."""

from __future__ import annotations

import unittest
from pathlib import Path

from tests import (
    SAMPLE_PDF_1,
    SAMPLE_PDF_2,
    SAMPLE_PDF_3PAGES,
    SAMPLE_PDF_ACMAN,
    SAMPLE_PDF_EASYINVOICE_TAP,
    SAMPLE_PDF_EASYINVOICE_TYY,
    SAMPLE_PDF_VNPT_BRANCH,
    SAMPLE_PDF_VNPT_SERIES,
    SAMPLE_SCANNED_PDF,
)
from xml2excel.pdf_parser import (
    FILENAME_FALLBACK_WARNING,
    SCANNED_PDF_MESSAGE,
    PdfParseError,
    build_pdf_full_text,
    extract_pdf_document,
    extract_pdf_pages,
    normalize_pdf_symbol,
    parse_invoice_pdf,
    parse_invoice_pdf_pages,
    parse_invoice_pdf_pages_with_info,
    parse_invoice_pdf_text,
    parse_invoice_pdf_with_info,
    parse_pdf_amount,
    parse_pdf_date,
    parse_pdf_invoice_number,
    parse_pdf_seller_name,
    parse_pdf_seller_tax_code,
    parse_pdf_symbol,
    parse_pdf_total,
    resolve_pdf_invoice_type,
    split_seller_block,
)


def make_layout(
    *,
    title: str = "HÓA ĐƠN GIÁ TRỊ GIA TĂNG Ký hiệu (Serial): 1C26ABC",
    number_line: str = "Số (No.): 00123",
    date_line: str = "Ngày (Date) 05 tháng (month) 01 năm (year) 2026",
    seller_label: str = "Đơn vị bán hàng (Seller):",
    seller_name: str = "CÔNG TY TNHH BÁN HÀNG MẪU",
    seller_tax_line: str = "Mã số thuế (Tax code): 0312345678",
    total_line: str = "Tổng cộng tiền thanh toán (Total payment): 1.234.567,89",
) -> str:
    return "\n".join(
        [
            title,
            number_line,
            date_line,
            "Mã CQT:00FF31C52C431A4DD7987A72579921F0BE",
            seller_label,
            seller_name,
            seller_tax_line,
            "Địa chỉ (Address): Số 1 Đường Mẫu, Phường Mẫu, Thành phố Hồ Chí Minh, Việt Nam",
            "Họ tên người mua hàng (Buyer):",
            "Tên đơn vị (Company's name): CÔNG TY TNHH MUA HÀNG MẪU",
            "Mã số thuế (Tax code): 0987654321",
            total_line,
            "Đơn vị cung cấp giải pháp: Công ty Phần mềm Mẫu, MST: 0105987432",
        ]
    )


class RealPdfLayoutTests(unittest.TestCase):
    def test_misa_meinvoice_layout_without_seller_label(self) -> None:
        invoice = parse_invoice_pdf(SAMPLE_PDF_1)
        self.assertEqual(invoice.issued_date, "09/12/2026")
        self.assertEqual(invoice.invoice_number, "00007194")
        self.assertEqual(invoice.invoice_symbol, "C26TYY")
        self.assertEqual(invoice.seller_tax_code, "0202244337")
        self.assertEqual(invoice.invoice_type, "01GTKT")
        self.assertEqual(invoice.seller_name, "CÔNG TY TNHH TM GIA BẢO CHÂU")
        self.assertEqual(invoice.total_amount, 541020396)
        self.assertEqual(invoice.source, Path(SAMPLE_PDF_1))

    def test_bilingual_easyinvoice_layout_with_seller_label(self) -> None:
        invoice = parse_invoice_pdf(SAMPLE_PDF_2)
        self.assertEqual(invoice.issued_date, "17/12/2026")
        self.assertEqual(invoice.invoice_number, "5806")
        self.assertEqual(invoice.invoice_symbol, "C26THC")
        self.assertEqual(invoice.seller_tax_code, "0100953567")
        self.assertEqual(invoice.invoice_type, "01GTKT")
        self.assertEqual(invoice.seller_name, "CÔNG TY CỔ PHẦN THƯƠNG MẠI HIỆP HƯƠNG")
        self.assertEqual(invoice.total_amount, 595926122)
        self.assertEqual(invoice.source, Path(SAMPLE_PDF_2))


class RealPdfV13LayoutTests(unittest.TestCase):
    def test_acman_split_sample_and_serial_with_leading_zero_number(self) -> None:
        result = parse_invoice_pdf_with_info(SAMPLE_PDF_ACMAN)
        invoice = result.invoice
        self.assertEqual(invoice.invoice_symbol, "C26TLH")
        self.assertEqual(invoice.invoice_number, "00000502")
        self.assertEqual(invoice.issued_date, "29/07/2026")
        self.assertEqual(invoice.seller_tax_code, "0700242396")
        self.assertEqual(invoice.seller_name, "CÔNG TY CỔ PHẦN KHOÁNG SẢN LỘC HÀ")
        self.assertEqual(invoice.invoice_type, "01GTKT")
        self.assertEqual(invoice.total_amount, 209458260)
        self.assertEqual(result.total_method, "label")
        self.assertEqual(result.warnings, ())

    def test_vnpt_branch_mst_with_broken_table_columns(self) -> None:
        result = parse_invoice_pdf_with_info(SAMPLE_PDF_VNPT_BRANCH)
        invoice = result.invoice
        self.assertEqual(invoice.invoice_symbol, "C26THA")
        self.assertEqual(invoice.invoice_number, "00001502")
        self.assertEqual(invoice.issued_date, "04/08/2026")
        self.assertEqual(invoice.seller_tax_code, "0106939537-001")
        self.assertEqual(
            invoice.seller_name,
            "CHI NHÁNH NHỰA ĐƯỜNG PETROLIMEX HẢI PHÒNG - CÔNG TY TNHH NHỰA ĐƯỜNG PETROLIMEX",
        )
        self.assertEqual(invoice.total_amount, 296799660)
        self.assertEqual(result.total_method, "label")
        self.assertEqual(result.warnings, ())

    def test_vnpt_series_split_total_label_and_spaced_mst(self) -> None:
        result = parse_invoice_pdf_with_info(SAMPLE_PDF_VNPT_SERIES)
        invoice = result.invoice
        self.assertEqual(invoice.invoice_symbol, "C26TDP")
        self.assertEqual(invoice.invoice_number, "00000547")
        self.assertEqual(invoice.issued_date, "11/07/2026")
        self.assertEqual(invoice.seller_tax_code, "0800997087")
        self.assertEqual(invoice.seller_name, "CÔNG TY CỔ PHẦN ĐỨC PHÚC 368")
        self.assertEqual(invoice.total_amount, 334221360)
        self.assertEqual(result.total_method, "label")
        self.assertEqual(result.warnings, ())

    def test_easyinvoice_c26tap_and_c26tyy_samples(self) -> None:
        cases = [
            (
                SAMPLE_PDF_EASYINVOICE_TAP,
                "75", "14/09/2026", "C26TAP", "0107874931",
                "CÔNG TY CỔ PHẦN CÔNG NGHIỆP VÀ NĂNG LƯỢNG APEC", 292639909,
            ),
            (
                SAMPLE_PDF_EASYINVOICE_TYY,
                "234", "28/05/2026", "C26TYY", "0106655863",
                "CÔNG TY TNHH HỖ TRỢ & PHÁT TRIỂN KHOA HỌC CÔNG NGHỆ NGỌC MINH CHÂU",
                354361956,
            ),
        ]
        for path, number, date, symbol, mst, name, total in cases:
            with self.subTest(path=path.name):
                result = parse_invoice_pdf_with_info(path)
                invoice = result.invoice
                self.assertEqual(invoice.invoice_number, number)
                self.assertEqual(invoice.issued_date, date)
                self.assertEqual(invoice.invoice_symbol, symbol)
                self.assertEqual(invoice.seller_tax_code, mst)
                self.assertEqual(invoice.seller_name, name)
                self.assertEqual(invoice.total_amount, total)
                self.assertEqual(result.total_method, "label")
                self.assertEqual(result.warnings, ())


class PdfFieldRegexTests(unittest.TestCase):
    def test_date_vietnamese_and_bilingual(self) -> None:
        self.assertEqual(parse_pdf_date("Ngày09tháng12năm2026"), "09/12/2026")
        self.assertEqual(parse_pdf_date("Ngày 9 tháng 12 năm 2026"), "09/12/2026")
        self.assertEqual(
            parse_pdf_date("Ngày (Date) 17 tháng (month) 12 năm (year) 2026"),
            "17/12/2026",
        )
        self.assertEqual(
            parse_pdf_date("Ngày (Date): 1 tháng (month): 2 năm (year): 2026"),
            "01/02/2026",
        )

    def test_date_invalid_or_missing_raises(self) -> None:
        with self.assertRaises(PdfParseError):
            parse_pdf_date("Không có ngày hóa đơn")
        with self.assertRaises(PdfParseError):
            parse_pdf_date("Ngày 31 tháng 02 năm 2026")

    def test_symbol_strips_first_character_and_handles_split_cells(self) -> None:
        self.assertEqual(parse_pdf_symbol("Ký hiệu:1C26TYY"), "C26TYY")
        self.assertEqual(parse_pdf_symbol("Ký hiệu (Serial): 1C26THC"), "C26THC")
        self.assertEqual(parse_pdf_symbol("Ký hiệu (Serial):\n1C26THC"), "C26THC")
        # Bảng PDF có thể tách nhãn và giá trị thành các dòng/cột khác thứ tự.
        self.assertEqual(
            parse_pdf_symbol("Ký hiệu (Serial):\nSố (No.):\n1C26THC\n5806"),
            "C26THC",
        )
        self.assertEqual(parse_pdf_symbol("Ký hiệu: 2C25ABC"), "C25ABC")

    def test_symbol_missing_raises(self) -> None:
        with self.assertRaises(PdfParseError):
            parse_pdf_symbol("Không có ký hiệu hóa đơn")

    def test_invoice_number_preserves_leading_zeros(self) -> None:
        self.assertEqual(parse_pdf_invoice_number("Số: 00007194"), "00007194")
        self.assertEqual(parse_pdf_invoice_number("Số (No.): 5806"), "5806")
        self.assertEqual(parse_pdf_invoice_number("Số (No.):\n00001234"), "00001234")
        self.assertEqual(
            parse_pdf_invoice_number("Mã số thuế: 0202244337\nSố tài khoản: 123\nSố (No.):\n5806"),
            "5806",
        )
        with self.assertRaises(PdfParseError):
            parse_pdf_invoice_number("Mã số thuế: 0202244337")

    def test_date_numeric_formats(self) -> None:
        self.assertEqual(parse_pdf_date("Ngày lập: 05/01/2026"), "05/01/2026")
        self.assertEqual(parse_pdf_date("Ngày lập: 05-01-2026"), "05/01/2026")
        self.assertEqual(parse_pdf_date("Ngày 5 tháng 1 năm 2026"), "05/01/2026")
        with self.assertRaises(PdfParseError):
            parse_pdf_date("Ngày 31/02/2026")

    def test_symbol_split_groups_and_series_label(self) -> None:
        self.assertEqual(normalize_pdf_symbol("1C26THA"), "C26THA")
        self.assertEqual(normalize_pdf_symbol("1C26TYY"), "C26TYY")
        self.assertEqual(normalize_pdf_symbol("C26TLH"), "C26TLH")
        self.assertEqual(normalize_pdf_symbol("C26TDP"), "C26TDP")
        self.assertEqual(
            parse_pdf_symbol("Mẫu số: 1\nKý hiệu: C26TLH\nSố hóa đơn: 00000502"),
            "C26TLH",
        )
        self.assertEqual(parse_pdf_symbol("Ký hiệu (Series): C26TLH"), "C26TLH")
        self.assertEqual(parse_pdf_symbol("Ký hiệu (Serial): C26TLH"), "C26TLH")

    def test_invoice_number_split_labels_and_address_false_positive(self) -> None:
        self.assertEqual(
            parse_pdf_invoice_number("Số hóa đơn: 00000502"), "00000502"
        )
        self.assertEqual(
            parse_pdf_invoice_number("(ELECTRONIC INVOICE DISPLAY) Số (Invoice No.): 00000547"),
            "00000547",
        )
        self.assertEqual(
            parse_pdf_invoice_number(
                "Địa chỉ: Số 127A, Ngõ 173/63/17, Phường Ngọc Hà\n"
                "Số hóa đơn: 00000502"
            ),
            "00000502",
        )
        with self.assertRaises(PdfParseError):
            parse_pdf_invoice_number("Địa chỉ: Số 127A, Phường Ngọc Hà")

    def test_seller_mst_branch_spaced_digits_and_non_seller_filtering(self) -> None:
        self.assertEqual(
            parse_pdf_seller_tax_code("Mã số thuế: 0106939537-001\nĐiện thoại: 0912345678"),
            "0106939537-001",
        )
        self.assertEqual(
            parse_pdf_seller_tax_code(
                "Đơn vị bán hàng: CÔNG TY A\nMã số thuế : 0 1 0 7 8 7 4 9 3 1\n"
                "Điện thoại : 024 3972 4984"
            ),
            "0107874931",
        )
        self.assertEqual(
            parse_pdf_seller_tax_code(
                "Mã số thuế (Tax code):\n0 8 0 0 9 9 7 0 8 7"
            ),
            "0800997087",
        )
        full_text = "\n".join(
            [
                "Đơn vị bán hàng: CÔNG TY BÁN",
                "Mã số thuế: 0700242396 Điện thoại: 0888585669",
                "Người mua hàng:",
                "Mã số thuế: 0800287552",
                "Tổng tiền thanh toán: 209.458.260",
                "- Giải pháp Hóa đơn điện tử ACMAN - MST : 0104908371",
            ]
        )
        self.assertEqual(parse_pdf_seller_tax_code(full_text), "0700242396")

    def test_total_regex_and_vietnamese_amount_parsing(self) -> None:
        self.assertEqual(parse_pdf_total("Tổng tiền thanh toán: 541.020.396"), 541020396)
        self.assertEqual(
            parse_pdf_total("Tổng cộng tiền thanh toán (Total payment): 595.926.122"),
            595926122,
        )
        self.assertEqual(
            parse_pdf_total("Tổng cộng tiền thanh toán (Total payment):\n1.234.567,89"),
            1234567.89,
        )
        self.assertEqual(parse_pdf_amount("541.020.396"), 541020396)
        self.assertEqual(parse_pdf_amount("308.538.720"), 308538720)
        self.assertEqual(parse_pdf_amount("209.458.260"), 209458260)
        self.assertEqual(parse_pdf_amount("1.376.109.000"), 1376109000)
        self.assertEqual(parse_pdf_amount("1.234.567,89"), 1234567.89)
        self.assertIsInstance(parse_pdf_amount("541.020.396"), int)
        with self.assertRaises(PdfParseError):
            parse_pdf_total("Không có tổng tiền")
        with self.assertRaises(PdfParseError):
            parse_pdf_amount("abc")

    def test_seller_mst_and_name_come_from_block_before_buyer(self) -> None:
        text = "\n".join(
            [
                "HÓA ĐƠN GIÁ TRỊ GIA TĂNG Ký hiệu: 1C26TYY",
                "Số: 00007194",
                "Ngày 09 tháng 12 năm 2026",
                "CÔNG TY TNHH TM GIA BẢO CHÂU",
                "Mã số thuế: 0202244337",
                "Số tài khoản: 2255992299",
                "Họ tên người mua hàng:",
                "Tên đơn vị: CÔNG TY MUA HÀNG",
                "Mã số thuế: 0800296243",
                "Tổng tiền thanh toán: 541.020.396",
                "Phát hành bởi phần mềm MISA - MST 0101243150",
                "Đơn vị cung cấp giải pháp: SOFTDREAMS, MST: 0105987432",
            ]
        )
        seller_block = split_seller_block(text)
        self.assertNotIn("0800296243", seller_block)
        self.assertNotIn("0101243150", seller_block)
        self.assertNotIn("0105987432", seller_block)
        self.assertEqual(parse_pdf_seller_tax_code(seller_block), "0202244337")
        name, _line = parse_pdf_seller_name(seller_block, "0202244337")
        self.assertEqual(name, "CÔNG TY TNHH TM GIA BẢO CHÂU")

    def test_seller_label_uses_same_line_or_next_non_label_line(self) -> None:
        same_line = "Đơn vị bán hàng (Seller): CÔNG TY CỔ PHẦN THƯƠNG MẠI HIỆP HƯƠNG"
        self.assertEqual(
            parse_pdf_seller_name(same_line, "0100953567"),
            ("CÔNG TY CỔ PHẦN THƯƠNG MẠI HIỆP HƯƠNG", 0),
        )
        next_line = "\n".join(
            [
                "Đơn vị bán hàng (Seller):",
                "Mã số thuế (Tax code):",
                "CÔNG TY TNHH MỘT THÀNH VIÊN MẪU",
                "0312345678",
            ]
        )
        self.assertEqual(
            parse_pdf_seller_name(next_line, "0312345678")[0],
            "CÔNG TY TNHH MỘT THÀNH VIÊN MẪU",
        )

    def test_invoice_type_from_title(self) -> None:
        self.assertEqual(resolve_pdf_invoice_type("HÓA ĐƠN GIÁ TRỊ GIA TĂNG"), "01GTKT")
        self.assertEqual(resolve_pdf_invoice_type("HÓA ĐƠN (VAT INVOICE)"), "01GTKT")
        self.assertEqual(resolve_pdf_invoice_type("HÓA ĐƠN BÁN HÀNG"), "02GTTT")
        self.assertEqual(
            resolve_pdf_invoice_type("PHIẾU XUẤT KHO KIÊM VẬN CHUYỂN HÀNG HÓA NỘI BỘ"),
            "03XKNB",
        )
        self.assertEqual(
            resolve_pdf_invoice_type("PHIẾU XUẤT KHO GỬI BÁN HÀNG ĐẠI LÝ"),
            "04HGDL",
        )
        self.assertEqual(resolve_pdf_invoice_type(""), "01GTKT")
        self.assertEqual(resolve_pdf_invoice_type("Chứng từ khác"), "01GTKT")


class PdfTextExtractionTests(unittest.TestCase):
    def test_full_text_layout_variants(self) -> None:
        sales_invoice = parse_invoice_pdf_text(
            make_layout(
                title="HÓA ĐƠN BÁN HÀNG Ký hiệu (Serial): 2C26ABC",
                number_line="Số (No.): 00123",
                date_line="Ngày (Date) 05 tháng (month) 01 năm (year) 2026",
                seller_label="Đơn vị bán hàng (Seller):",
                seller_name="CÔNG TY TNHH BÁN HÀNG MẪU",
                total_line="Tổng cộng tiền thanh toán (Total payment): 1.234.567,89",
            )
        )
        self.assertEqual(sales_invoice.issued_date, "05/01/2026")
        self.assertEqual(sales_invoice.invoice_number, "00123")
        self.assertEqual(sales_invoice.invoice_symbol, "C26ABC")
        self.assertEqual(sales_invoice.seller_tax_code, "0312345678")
        self.assertEqual(sales_invoice.invoice_type, "02GTTT")
        self.assertEqual(sales_invoice.seller_name, "CÔNG TY TNHH BÁN HÀNG MẪU")
        self.assertEqual(sales_invoice.total_amount, 1234567.89)

        stock_transfer = parse_invoice_pdf_text(
            make_layout(
                title="PHIẾU XUẤT KHO KIÊM VẬN CHUYỂN HÀNG HÓA NỘI BỘ Ký hiệu: 1C26XKB",
                seller_name="CÔNG TY TNHH KHO VẬN MẪU",
            )
        )
        self.assertEqual(stock_transfer.invoice_type, "03XKNB")
        self.assertEqual(stock_transfer.invoice_symbol, "C26XKB")

        consignment = parse_invoice_pdf_text(
            make_layout(
                title="PHIẾU XUẤT KHO GỬI BÁN HÀNG ĐẠI LÝ Ký hiệu: 1C26DLY",
                seller_name="CÔNG TY TNHH ĐẠI LÝ MẪU",
            )
        )
        self.assertEqual(consignment.invoice_type, "04HGDL")

        vat_only = parse_invoice_pdf_text(
            make_layout(
                title="HÓA ĐƠN (VAT INVOICE) Ký hiệu: 1C26VAT",
                seller_name="CÔNG TY TNHH VAT MẪU",
            )
        )
        self.assertEqual(vat_only.invoice_type, "01GTKT")

    def test_scanned_pdf_or_missing_text_layer_reports_clear_error(self) -> None:
        with self.assertRaises(PdfParseError) as ctx:
            parse_invoice_pdf(SAMPLE_SCANNED_PDF)
        self.assertEqual(str(ctx.exception), SCANNED_PDF_MESSAGE)

        with self.assertRaises(PdfParseError) as ctx:
            parse_invoice_pdf_text("")
        self.assertEqual(str(ctx.exception), SCANNED_PDF_MESSAGE)

        with self.assertRaises(PdfParseError) as ctx:
            parse_invoice_pdf_text("HÓA ĐƠN GTGT")
        self.assertEqual(str(ctx.exception), SCANNED_PDF_MESSAGE)

    def test_corrupt_or_empty_pdf_files(self) -> None:
        import tempfile

        with tempfile.TemporaryDirectory() as tmp:
            broken = Path(tmp) / "broken.pdf"
            broken.write_bytes(b"%PDF-1.4\nnot really a pdf")
            with self.assertRaises(PdfParseError):
                parse_invoice_pdf(broken)
            empty = Path(tmp) / "empty.pdf"
            empty.write_bytes(b"")
            with self.assertRaises(PdfParseError):
                parse_invoice_pdf(empty)
            missing = Path(tmp) / "missing.pdf"
            with self.assertRaises(PdfParseError):
                parse_invoice_pdf(missing)

    def test_missing_required_fields_raise_pdf_parse_error(self) -> None:
        with self.assertRaises(PdfParseError) as ctx:
            parse_invoice_pdf_text(
                "\n".join(
                    [
                        "HÓA ĐƠN GIÁ TRỊ GIA TĂNG",
                        "Ký hiệu: 1C26TYY",
                        "Số: 00007194",
                        "Ngày 09 tháng 12 năm 2026",
                        "CÔNG TY TNHH TM GIA BẢO CHÂU",
                        "Mã số thuế: 0202244337",
                        "Họ tên người mua hàng:",
                        "Tên đơn vị: CÔNG TY MUA HÀNG",
                        "Mã số thuế: 0800296243",
                        "Địa chỉ: Một địa chỉ đủ dài để vượt qua ngưỡng văn bản tối thiểu của PDF",
                    ]
                )
            )
        self.assertIn("tổng tiền", str(ctx.exception).lower())


class MultiPagePdfTests(unittest.TestCase):
    HEADER = "\n".join(
        [
            "HÓA ĐƠN GIÁ TRỊ GIA TĂNG Ký hiệu (Serial): 1C26XYZ",
            "Số (No.): 00012345",
            "Ngày (Date) 05 tháng (month) 01 năm (year) 2026",
            "Đơn vị bán hàng (Seller): CÔNG TY TNHH BÁN HÀNG MẪU",
            "Mã số thuế (Tax code): 0312345678",
            "Họ tên người mua hàng (Buyer):",
            "Tên đơn vị (Company name): CÔNG TY MUA HÀNG",
            "Mã số thuế (Tax code): 0987654321",
        ]
    )

    def _long_table_pages(self) -> list[tuple[int, str]]:
        page1 = "\n".join(
            [
                self.HEADER,
                "STT Tên hàng hóa Đơn vị tính Số lượng Đơn giá Thành tiền",
                *(
                    f"{i} Hàng hóa mẫu số {i} Cái 1 {i}.000.000 {i}.000.000"
                    for i in range(1, 31)
                ),
                "trang 1/3",
            ]
        )
        page2 = "\n".join(
            [
                self.HEADER,
                *(
                    f"{i} Hàng hóa mẫu số {i} Cái 1 {i}.000.000 {i}.000.000"
                    for i in range(31, 61)
                ),
                "Cộng tiền hàng (Sub total): 10.000.000",
                "Tiền thuế GTGT (VAT amount): 800.000",
                "trang 2/3",
            ]
        )
        page3 = "\n".join(
            [
                self.HEADER,
                "61 Hàng hóa mẫu số 61 Cái 1 2.000.000 2.000.000",
                "Cộng tiền hàng (Sub total): 12.000.000",
                "Thuế suất GTGT (VAT rate): 8% Tiền thuế GTGT (VAT amount): 960.000",
                "Tổng cộng tiền thanh toán (Total payment): 12.960.000",
                "Số tiền viết bằng chữ (Amount in words): Mười hai triệu chín trăm sáu mươi nghìn đồng.",
                "trang 3/3",
            ]
        )
        return [(1, page1), (2, page2), (3, page3)]

    def test_three_page_long_table_finds_total_on_page_3_and_keeps_full_text_markers(self) -> None:
        pages = self._long_table_pages()
        result = parse_invoice_pdf_pages_with_info(pages, source="hoa-don-3-trang.pdf")
        self.assertEqual(result.page_count, 3)
        self.assertEqual(result.total_page, 3)
        self.assertEqual(result.total_method, "label")
        self.assertEqual(result.invoice.issued_date, "05/01/2026")
        self.assertEqual(result.invoice.invoice_number, "00012345")
        self.assertEqual(result.invoice.invoice_symbol, "C26XYZ")
        self.assertEqual(result.invoice.seller_tax_code, "0312345678")
        self.assertEqual(result.invoice.invoice_type, "01GTKT")
        self.assertEqual(result.invoice.seller_name, "CÔNG TY TNHH BÁN HÀNG MẪU")
        self.assertEqual(result.invoice.total_amount, 12960000)

        # Hàm tương thích trả Invoice và văn bản có mốc phân trang cũng phân tích đúng.
        self.assertEqual(parse_invoice_pdf_pages(pages).total_amount, 12960000)
        full_text = build_pdf_full_text(pages)
        self.assertIn("<<<PDF_PAGE 1>>>", full_text)
        self.assertIn("<<<PDF_PAGE 2>>>", full_text)
        self.assertIn("<<<PDF_PAGE 3>>>", full_text)
        self.assertEqual(parse_invoice_pdf_text(full_text).total_amount, 12960000)

    def test_real_three_page_pdf_extracts_total_from_last_page(self) -> None:
        document = extract_pdf_document(SAMPLE_PDF_3PAGES)
        self.assertEqual(document.page_count, 3)
        self.assertEqual([idx for idx, _ in document.pages_text], [1, 2, 3])
        self.assertIn("<<<PDF_PAGE 3>>>", document.full_text)
        self.assertEqual(len(extract_pdf_pages(SAMPLE_PDF_3PAGES)), 3)

        result = parse_invoice_pdf_with_info(SAMPLE_PDF_3PAGES)
        self.assertEqual(result.page_count, 3)
        self.assertEqual(result.total_page, 3)
        self.assertEqual(result.invoice.issued_date, "28/10/2026")
        self.assertEqual(result.invoice.invoice_number, "2602")
        self.assertEqual(result.invoice.invoice_symbol, "C26TAB")
        self.assertEqual(result.invoice.seller_tax_code, "0200566804")
        self.assertEqual(result.invoice.invoice_type, "01GTKT")
        self.assertEqual(result.invoice.seller_name, "CÔNG TY TNHH AN BIÊN HẢI PHÒNG")
        self.assertEqual(result.invoice.total_amount, 597272400)
        self.assertEqual(parse_invoice_pdf(SAMPLE_PDF_3PAGES), result.invoice)

    def test_split_label_on_page_2_and_value_on_page_3(self) -> None:
        pages = [
            (1, self.HEADER + "\n1 Hàng hóa 10.000.000\nCộng tiền hàng: 10.000.000\nTiền thuế GTGT: 800.000"),
            (
                2,
                self.HEADER
                + "\n2 Hàng hóa 2.000.000\nTổng cộng tiền thanh toán (Total payment)",
            ),
            (
                3,
                "12.960.000\nSố tiền viết bằng chữ: Mười hai triệu chín trăm sáu mươi nghìn đồng.\n"
                + "Ghi chú thêm cho đủ dài.\n" * 5,
            ),
        ]
        result = parse_invoice_pdf_pages_with_info(pages)
        self.assertEqual(result.invoice.total_amount, 12960000)
        self.assertEqual(result.total_page, 3)
        self.assertEqual(result.total_method, "cross-page-label")

    def test_reverse_value_before_label_without_diacritics(self) -> None:
        text = "\n".join(
            [
                "HOA DON GIA TRI GIA TANG Ky hieu: 1C26XYZ",
                "So: 00012345",
                "Ngay 05 thang 01 nam 2026",
                "DON VI BAN HANG: CONG TY TNHH BAN HANG MAU",
                "Ma so thue: 0312345678",
                "Hang hoa 1 1.000.000",
                "12.960.000 Tong cong tien thanh toan",
                "So tien viet bang chu: abc",
            ]
        )
        # Văn bản không dấu hoàn toàn: chỉ kiểm tra nhận dạng tổng tiền không dấu.
        self.assertEqual(parse_pdf_total(text), 12960000)
        # Với phần đầu có dấu, toàn bộ hóa đơn vẫn phân tích được.
        accented_header = text.replace(
            "HOA DON GIA TRI GIA TANG Ky hieu: 1C26XYZ\nSo: 00012345\nNgay 05 thang 01 nam 2026\n"
            "DON VI BAN HANG: CONG TY TNHH BAN HANG MAU\nMa so thue: 0312345678",
            "HÓA ĐƠN GIÁ TRỊ GIA TĂNG Ký hiệu: 1C26XYZ\nSố: 00012345\nNgày 05 tháng 01 năm 2026\n"
            "Đơn vị bán hàng: CÔNG TY TNHH BÁN HÀNG MẪU\nMã số thuế: 0312345678",
        )
        self.assertEqual(parse_invoice_pdf_text(accented_header).total_amount, 12960000)

    def test_total_labels_bilingual_no_diacritics_pipes_and_line_breaks(self) -> None:
        labels = [
            "Tổng cộng tiền thanh toán",
            "Tổng tiền thanh toán",
            "Total payment",
            "Tổng thanh toán",
            "Cộng tiền thanh toán",
            "Số tiền thanh toán",
            "Grand total",
            "Tong cong tien thanh toan",
            "Tong tien thanh toan",
            "Tong thanh toan",
            "So tien thanh toan",
            "Grand total (Tổng cộng tiền thanh toán)",
        ]
        for label in labels:
            with self.subTest(label=label):
                self.assertEqual(parse_pdf_total(f"{label}: 1.234.567"), 1234567)
        self.assertEqual(parse_pdf_total("Tổng cộng tiền thanh toán | 1.234.567 VND"), 1234567)
        self.assertEqual(
            parse_pdf_total("Tổng cộng tiền thanh toán\n(Total payment):\n1.234.567,89 đ"),
            1234567.89,
        )
        with self.subTest(label="split label words across lines"):
            self.assertEqual(
                parse_pdf_total("Tổng cộng tiền\nthanh toán\n| 9.876.543 |"),
                9876543,
            )

    def test_total_fallback_near_amount_in_words_and_tax_authority_code(self) -> None:
        words_text = "\n".join(
            [
                "HÓA ĐƠN GIÁ TRỊ GIA TĂNG Ký hiệu: 1C26XYZ",
                "Số: 00012345",
                "Ngày 05 tháng 01 năm 2026",
                "Đơn vị bán hàng: CÔNG TY TNHH BÁN HÀNG MẪU",
                "Mã số thuế: 0312345678",
                "Cộng tiền hàng: 10.000.000",
                "Tiền thuế GTGT: 800.000",
                "Khoản phải trả: 10.800.000",
                "Số tiền viết bằng chữ: Mười triệu tám trăm nghìn đồng.",
            ]
        )
        self.assertEqual(parse_invoice_pdf_text(words_text).total_amount, 10800000)

        cqt_text = "\n".join(
            [
                "HÓA ĐƠN GIÁ TRỊ GIA TĂNG Ký hiệu: 1C26XYZ",
                "Số: 00012345",
                "Ngày 05 tháng 01 năm 2026",
                "Đơn vị bán hàng: CÔNG TY TNHH BÁN HÀNG MẪU",
                "Mã số thuế: 0312345678",
                "Cộng tiền hàng: 10.000.000",
                "Tiền thuế GTGT: 800.000",
                "Khoản phải trả: 10.800.000",
                "Ký ngày: 05-01-2026",
                "Mã CQT: 00FF31C52C431A4DD7987A72579921F0BE",
            ]
        )
        self.assertEqual(parse_invoice_pdf_text(cqt_text).total_amount, 10800000)

    def test_total_fallback_reconciles_subtotal_tax_and_discount(self) -> None:
        text = "\n".join(
            [
                "HÓA ĐƠN GIÁ TRỊ GIA TĂNG Ký hiệu: 1C26XYZ",
                "Số: 00012345",
                "Ngày 05 tháng 01 năm 2026",
                "Đơn vị bán hàng: CÔNG TY TNHH BÁN HÀNG MẪU",
                "Mã số thuế: 0312345678",
                "Cộng tiền hàng (Sub total): 10.000.000",
                "Chiết khấu (Discount): 500.000",
                "Thuế suất GTGT (VAT rate): 8% Tiền thuế GTGT (VAT amount): 760.000",
                "Hàng hóa linh tinh đủ dài để vượt ngưỡng văn bản tối thiểu của PDF.",
            ]
        )
        self.assertEqual(parse_invoice_pdf_text(text).total_amount, 10260000)

    def test_reconcile_acman_subtotal_vat_percent_without_total_label(self) -> None:
        text = "\n".join(
            [
                "HÓA ĐƠN GIÁ TRỊ GIA TĂNG Ký hiệu: 1C26XYZ",
                "Số hóa đơn: 00012345",
                "Ngày 05 tháng 01 năm 2026",
                "Đơn vị bán hàng: CÔNG TY TNHH BÁN HÀNG MẪU",
                "Mã số thuế: 0312345678",
                "Tổng cộng tiền hàng hóa, dịch vụ 190.416.600",
                "Tiền thuế GTGT 10% 19.041.660",
                "Số tiền viết bằng chữ: Hai trăm linh chín triệu bốn trăm năm mươi tám nghìn hai trăm sáu mươi đồng.",
            ]
        )
        self.assertEqual(parse_invoice_pdf_text(text).total_amount, 209458260)

    def test_total_split_bilingual_label_and_candidate_before_amount_in_words(self) -> None:
        self.assertEqual(
            parse_pdf_total("Tổng cộng tiền thanh toán (Total\n334.221.360\npayment):"),
            334221360,
        )
        text = "\n".join(
            [
                "Cộng tiền hàng: 10.000.000",
                "Tiền thuế GTGT: 800.000",
                "Khoản phải trả: 10.800.002",
                "Số tiền viết bằng chữ (Amount in words): Mười triệu tám trăm nghìn đồng.",
                "Hàng hóa linh tinh đủ dài để vượt ngưỡng văn bản tối thiểu của PDF.",
            ]
        )
        # Chênh 2 đồng so với Cộng tiền hàng + Thuế GTGT: chấp nhận sai số làm tròn.
        self.assertEqual(parse_pdf_total(text), 10800002)

    def test_filename_fallback_for_symbol_and_number_with_warning(self) -> None:
        pages = [
            (
                1,
                "\n".join(
                    [
                        "HÓA ĐƠN GIÁ TRỊ GIA TĂNG",
                        "Ngày lập 04-08-2026",
                        "Đơn vị bán hàng: CÔNG TY TNHH MẪU",
                        "Mã số thuế: 0106939537-001",
                        "Họ tên người mua hàng:",
                        "Tên đơn vị: CÔNG TY MUA HÀNG",
                        "Mã số thuế: 0800287552",
                        "Tổng tiền thanh toán: 296.799.660",
                        "Địa chỉ: Một địa chỉ đủ dài để vượt qua ngưỡng văn bản tối thiểu của PDF",
                    ]
                ),
            )
        ]
        result = parse_invoice_pdf_pages_with_info(
            pages, source="1. 1_001_C26THA_1572_8212.pdf"
        )
        invoice = result.invoice
        self.assertEqual(invoice.invoice_symbol, "C26THA")
        self.assertEqual(invoice.invoice_number, "1572")
        self.assertEqual(invoice.issued_date, "04/08/2026")
        self.assertEqual(invoice.total_amount, 296799660)
        self.assertEqual(len(result.warnings), 2)
        self.assertTrue(
            all(warning.startswith(FILENAME_FALLBACK_WARNING) for warning in result.warnings)
        )

        result_with_mst_after_symbol = parse_invoice_pdf_pages_with_info(
            pages, source="20. 1C26TAB_00003105_0800287552.pdf"
        )
        self.assertEqual(result_with_mst_after_symbol.invoice.invoice_symbol, "C26TAB")
        self.assertEqual(result_with_mst_after_symbol.invoice.invoice_number, "00003105")

        result_with_number_before_symbol = parse_invoice_pdf_pages_with_info(
            pages, source="2602_1C26TAB_0200566804.pdf"
        )
        self.assertEqual(result_with_number_before_symbol.invoice.invoice_symbol, "C26TAB")
        self.assertEqual(result_with_number_before_symbol.invoice.invoice_number, "2602")

    def test_missing_total_sets_bounded_diagnostic_text(self) -> None:
        pages = [
            (
                1,
                "\n".join(
                    [
                        "HÓA ĐƠN GIÁ TRỊ GIA TĂNG Ký hiệu: 1C26XYZ",
                        "Số: 00012345",
                        "Ngày 05 tháng 01 năm 2026",
                        "Đơn vị bán hàng: CÔNG TY TNHH MẪU",
                        "Mã số thuế: 0312345678",
                        "Hàng hóa linh tinh đủ dài để vượt ngưỡng văn bản tối thiểu của PDF.",
                    ]
                ),
            )
        ]
        with self.assertRaises(PdfParseError) as ctx:
            parse_invoice_pdf_pages_with_info(pages, source="missing_total.pdf")
        diagnostic = ctx.exception.diagnostic
        self.assertIsNotNone(diagnostic)
        assert diagnostic is not None
        self.assertLessEqual(len(diagnostic), 180)
        self.assertTrue("Nhãn đã thử" in diagnostic or "HÓA ĐƠN" in diagnostic)

    def test_amount_normalization_and_validation(self) -> None:
        self.assertEqual(parse_pdf_amount("760.000"), 760000)
        self.assertEqual(parse_pdf_amount("1.000.000"), 1000000)
        self.assertEqual(parse_pdf_amount("541 020 396 đ"), 541020396)
        self.assertEqual(parse_pdf_amount("1.234.567 VND"), 1234567)
        self.assertEqual(parse_pdf_amount("(1.234.567)"), -1234567)
        self.assertEqual(parse_pdf_total("Tổng tiền thanh toán: -1.234.567"), -1234567)
        with self.assertRaises(PdfParseError):
            parse_pdf_amount("0")
        with self.assertRaises(PdfParseError):
            parse_pdf_total("Tổng tiền thanh toán: 0")

    def test_no_total_after_all_pages_reports_detailed_reason(self) -> None:
        pages = [
            (1, self.HEADER + "\n1 Hàng hóa 10.000.000\nCộng tiền hàng: 10.000.000"),
            (2, self.HEADER + "\n2 Hàng hóa 2.000.000"),
            (3, self.HEADER + "\n3 Hàng hóa 3.000.000\nHàng hóa linh tinh đủ dài để qua ngưỡng văn bản tối thiểu."),
        ]
        with self.assertRaises(PdfParseError) as ctx:
            parse_invoice_pdf_pages_with_info(pages)
        message = str(ctx.exception)
        self.assertIn("3 trang", message)
        self.assertIn("Tổng cộng", message)
        self.assertIn("Số tiền viết bằng chữ", message)
        self.assertIn("Cộng tiền hàng", message)

        with self.assertRaises(PdfParseError) as ctx:
            parse_invoice_pdf_pages_with_info([])
        self.assertEqual(str(ctx.exception), SCANNED_PDF_MESSAGE)


if __name__ == "__main__":
    unittest.main()
