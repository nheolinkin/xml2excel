"""Kiểm thử logic đọc XML và chuẩn hóa từng trường."""

from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

from tests import SAMPLE_INVOICE_1, SAMPLE_INVOICE_2, make_invoice_xml
from xml2excel.xml_parser import (
    InvoiceParseError,
    NotInvoiceError,
    build_type_catalog,
    normalize_invoice_date,
    normalize_invoice_symbol,
    parse_invoice_xml,
    parse_total_amount,
    resolve_invoice_type,
)


class InvoiceSymbolTests(unittest.TestCase):
    """Cột D: bắt buộc bỏ 1 ký tự đầu bên trái khi khớp dạng 1C.../2C...."""

    def test_strips_first_character_from_combined_template_number(self) -> None:
        self.assertEqual(normalize_invoice_symbol("1", "C26TYY"), "C26TYY")
        self.assertEqual(normalize_invoice_symbol("2", "C26TYY"), "C26TYY")
        self.assertEqual(normalize_invoice_symbol("2", "C26THC"), "C26THC")

    def test_strips_first_character_when_khhdon_already_contains_template_number(self) -> None:
        self.assertEqual(normalize_invoice_symbol("1", "1C26TYY"), "C26TYY")
        self.assertEqual(normalize_invoice_symbol("", "1C26TYY"), "C26TYY")
        self.assertEqual(normalize_invoice_symbol(None, "2C26TYY"), "C26TYY")
        self.assertEqual(normalize_invoice_symbol("1", "1C26THC"), "C26THC")

    def test_does_not_strip_when_symbol_has_no_template_number(self) -> None:
        self.assertEqual(normalize_invoice_symbol("", "C26TYY"), "C26TYY")
        self.assertEqual(normalize_invoice_symbol(None, "C26TYY"), "C26TYY")
        self.assertEqual(normalize_invoice_symbol("  ", " C26TYY "), "C26TYY")

    def test_removes_only_one_leading_character(self) -> None:
        # "1C26TYY" -> bỏ '1' -> "C26TYY"; phần còn lại giữ nguyên, không cắt thêm.
        self.assertEqual(normalize_invoice_symbol("1", "C26TYY"), "C26TYY")
        self.assertEqual(normalize_invoice_symbol("", "1C26TYY"), "C26TYY")
        # Không ghép trùng mẫu số khi cả hai trường đều đã có.
        self.assertEqual(normalize_invoice_symbol("1", "1C26TYY"), "C26TYY")
        self.assertNotIn("1", normalize_invoice_symbol("1", "C26TYY"))
        # Ký tự đầu không phải chữ số -> không cắt.
        self.assertEqual(normalize_invoice_symbol("", "K26TYY"), "K26TYY")

    def test_empty_inputs(self) -> None:
        self.assertEqual(normalize_invoice_symbol("", ""), "")
        self.assertEqual(normalize_invoice_symbol(None, None), "")
        self.assertEqual(normalize_invoice_symbol("1", None), "1")


class InvoiceDateTests(unittest.TestCase):
    def test_iso_date_is_converted_to_dd_mm_yyyy(self) -> None:
        self.assertEqual(normalize_invoice_date("2026-12-09"), "09/12/2026")
        self.assertEqual(normalize_invoice_date("2026-01-02"), "02/01/2026")

    def test_iso_datetime_is_accepted(self) -> None:
        self.assertEqual(normalize_invoice_date("2026-12-09T15:48:07"), "09/12/2026")
        self.assertEqual(normalize_invoice_date("2026-12-09 15:48:07"), "09/12/2026")

    def test_other_common_formats(self) -> None:
        self.assertEqual(normalize_invoice_date("09/12/2026"), "09/12/2026")
        self.assertEqual(normalize_invoice_date("2026/12/09"), "09/12/2026")

    def test_invalid_dates_raise(self) -> None:
        for value in ("", None, "2026-13-40", "09-31-2026", "không rõ", "2026-02-30"):
            with self.subTest(value=value):
                with self.assertRaises(InvoiceParseError):
                    normalize_invoice_date(value)


class TotalAmountTests(unittest.TestCase):
    def test_standard_xml_decimal_strings(self) -> None:
        self.assertEqual(parse_total_amount("541020396.000000"), 541020396)
        self.assertIsInstance(parse_total_amount("541020396.000000"), int)
        self.assertEqual(parse_total_amount("595926122"), 595926122)
        self.assertEqual(parse_total_amount("0"), 0)
        self.assertEqual(parse_total_amount(" 541020396.000000 "), 541020396)

    def test_grouped_and_comma_formats(self) -> None:
        self.assertEqual(parse_total_amount("541.020.396"), 541020396)
        self.assertEqual(parse_total_amount("541.020.396,00"), 541020396)
        self.assertEqual(parse_total_amount("541,020,396.00"), 541020396)
        self.assertEqual(parse_total_amount("541,020,396"), 541020396)
        self.assertEqual(parse_total_amount("123,45"), 123.45)
        self.assertEqual(parse_total_amount("1.234,56"), 1234.56)
        self.assertEqual(parse_total_amount("1,234.56"), 1234.56)

    def test_non_integral_amount_is_float(self) -> None:
        value = parse_total_amount("541020396.75")
        self.assertIsInstance(value, float)
        self.assertAlmostEqual(value, 541020396.75)

    def test_invalid_or_missing_amounts_raise(self) -> None:
        for value in (None, "", "   ", "abc", "12,34,56", "541020396.00.00", "NaN", "Infinity"):
            with self.subTest(value=value):
                with self.assertRaises(InvoiceParseError):
                    parse_total_amount(value)


class InvoiceTypeTests(unittest.TestCase):
    def setUp(self) -> None:
        self.catalog = build_type_catalog(
            [
                ("01GTKT", "Hóa đơn GTGT"),
                ("02GTTT", "Hóa đơn bán hàng"),
                ("03XKNB", "PXK kiêm vận chuyển hàng hóa nội bộ"),
                ("04HGDL", "PXK gửi bán hàng đại lý"),
            ]
        )

    def test_maps_by_thdon(self) -> None:
        cases = {
            "Hóa đơn giá trị gia tăng": "01GTKT",
            "HÓA ĐƠN GIÁ TRỊ GIA TĂNG": "01GTKT",
            "Hóa đơn GTGT": "01GTKT",
            "Hóa đơn bán hàng": "02GTTT",
            "Phiếu xuất kho kiêm vận chuyển hàng hóa nội bộ": "03XKNB",
            "PXK kiêm vận chuyển hàng hóa nội bộ": "03XKNB",
            "Phiếu xuất kho gửi bán hàng đại lý": "04HGDL",
            "PXK gửi bán hàng đại lý": "04HGDL",
        }
        for th_don, expected in cases.items():
            with self.subTest(th_don=th_don):
                self.assertEqual(resolve_invoice_type(th_don, "1", self.catalog), expected)

    def test_falls_back_to_khmshdon_when_thdon_missing_or_unknown(self) -> None:
        self.assertEqual(resolve_invoice_type("", "1", self.catalog), "01GTKT")
        self.assertEqual(resolve_invoice_type(None, "2", self.catalog), "02GTTT")
        self.assertEqual(resolve_invoice_type("", "3", self.catalog), "03XKNB")
        self.assertEqual(resolve_invoice_type("Không xác định", "4", self.catalog), "04HGDL")

    def test_defaults_to_01gtkt(self) -> None:
        self.assertEqual(resolve_invoice_type("", "", self.catalog), "01GTKT")
        self.assertEqual(resolve_invoice_type("Loại lạ", None, self.catalog), "01GTKT")

    def test_uses_custom_catalog_loaded_from_sheet2(self) -> None:
        catalog = build_type_catalog([("05KHAC", "Hóa đơn khác"), ("01GTKT", "Hóa đơn GTGT")])
        self.assertEqual(resolve_invoice_type("Hóa đơn khác", "1", catalog), "05KHAC")
        self.assertEqual(resolve_invoice_type("Hóa đơn giá trị gia tăng", "1", catalog), "01GTKT")


class ParseInvoiceXmlTests(unittest.TestCase):
    def test_parses_real_sample_1(self) -> None:
        invoice = parse_invoice_xml(SAMPLE_INVOICE_1)
        self.assertEqual(invoice.issued_date, "09/12/2026")
        self.assertEqual(invoice.invoice_number, "00007194")
        self.assertEqual(invoice.invoice_symbol, "C26TYY")
        self.assertEqual(invoice.seller_tax_code, "0202244337")
        self.assertEqual(invoice.invoice_type, "01GTKT")
        self.assertEqual(invoice.seller_name, "CÔNG TY TNHH TM GIA BẢO CHÂU")
        self.assertEqual(invoice.total_amount, 541020396)
        self.assertEqual(invoice.source, SAMPLE_INVOICE_1)

    def test_parses_real_sample_2(self) -> None:
        invoice = parse_invoice_xml(SAMPLE_INVOICE_2)
        self.assertEqual(invoice.issued_date, "17/12/2026")
        self.assertEqual(invoice.invoice_number, "5806")
        self.assertEqual(invoice.invoice_symbol, "C26THC")
        self.assertEqual(invoice.seller_tax_code, "0100953567")
        self.assertEqual(invoice.invoice_type, "01GTKT")
        self.assertEqual(invoice.seller_name, "CÔNG TY CỔ PHẦN THƯƠNG MẠI HIỆP HƯƠNG")
        self.assertEqual(invoice.total_amount, 595926122)

    def test_preserves_leading_zeros_in_invoice_number_and_tax_code(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "invoice.xml"
            path.write_text(
                make_invoice_xml(sh_don="00007194", seller_tax="0202244337"), encoding="utf-8"
            )
            invoice = parse_invoice_xml(path)
        self.assertEqual(invoice.invoice_number, "00007194")
        self.assertEqual(invoice.seller_tax_code, "0202244337")
        self.assertIsInstance(invoice.invoice_number, str)
        self.assertIsInstance(invoice.seller_tax_code, str)

    def test_supports_default_namespace(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "namespaced.xml"
            path.write_text(
                make_invoice_xml(namespace="urn:example:invoice", sh_don="00000123"), encoding="utf-8"
            )
            invoice = parse_invoice_xml(path)
        self.assertEqual(invoice.invoice_number, "00000123")
        self.assertEqual(invoice.invoice_symbol, "C26TYY")
        self.assertEqual(invoice.issued_date, "09/12/2026")
        self.assertEqual(invoice.total_amount, 541020396)
        self.assertEqual(invoice.invoice_type, "01GTKT")

    def test_supports_prefixed_namespace(self) -> None:
        xml = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<h:HDon xmlns:h="urn:example:invoice">'
            "<h:DLHDon><h:TTChung>"
            "<h:THDon>Hóa đơn GTGT</h:THDon><h:KHMSHDon>1</h:KHMSHDon>"
            "<h:KHHDon>C26TYY</h:KHHDon><h:SHDon>00007194</h:SHDon><h:NLap>2026-12-09</h:NLap>"
            "</h:TTChung><h:NDHDon><h:NBan><h:Ten>CÔNG TY A</h:Ten><h:MST>0202244337</h:MST></h:NBan>"
            "<h:TToan><h:TgTTTBSo>541020396</h:TgTTTBSo></h:TToan>"
            "</h:NDHDon></h:DLHDon></h:HDon>"
        )
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "prefixed.xml"
            path.write_text(xml, encoding="utf-8")
            invoice = parse_invoice_xml(path)
        self.assertEqual(invoice.invoice_symbol, "C26TYY")
        self.assertEqual(invoice.seller_name, "CÔNG TY A")
        self.assertEqual(invoice.total_amount, 541020396)

    def test_symbol_written_directly_as_1c26tyy_in_khhdon(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "invoice.xml"
            path.write_text(make_invoice_xml(khmsh_don=None, khh_don="1C26TYY"), encoding="utf-8")
            invoice = parse_invoice_xml(path)
        self.assertEqual(invoice.invoice_symbol, "C26TYY")

    def test_passes_type_catalog_from_template(self) -> None:
        catalog = build_type_catalog([("02GTTT", "Hóa đơn bán hàng")])
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "invoice.xml"
            path.write_text(make_invoice_xml(th_don="Hóa đơn bán hàng"), encoding="utf-8")
            invoice = parse_invoice_xml(path, catalog)
        self.assertEqual(invoice.invoice_type, "02GTTT")

    def test_non_invoice_xml_raises_not_invoice_error(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            for name, content in {
                "other.xml": '<?xml version="1.0"?><root><item>hello</item></root>',
                "wrapper.xml": "<DSHDon><Khac>1</Khac></DSHDon>",
                "empty_hdon.xml": "<HDon><DLHDon><TTChung><SHDon>1</SHDon></TTChung></DLHDon></HDon>",
            }.items():
                with self.subTest(name=name):
                    path = Path(tmp) / name
                    path.write_text(content, encoding="utf-8")
                    with self.assertRaises(NotInvoiceError):
                        parse_invoice_xml(path)

    def test_malformed_xml_raises_parse_error(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "broken.xml"
            path.write_text("<HDon><DLHDon><TTChung>", encoding="utf-8")
            with self.assertRaises(InvoiceParseError) as ctx:
                parse_invoice_xml(path)
        self.assertIn("XML không hợp lệ", str(ctx.exception))

    def test_empty_file_raises_parse_error(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "empty.xml"
            path.write_bytes(b"")
            with self.assertRaises(InvoiceParseError):
                parse_invoice_xml(path)

    def test_doctype_or_entity_is_rejected(self) -> None:
        payload = (
            '<?xml version="1.0"?>'
            '<!DOCTYPE HDon [<!ENTITY xxe SYSTEM "file:///etc/passwd">]>'
            "<HDon><DLHDon><TTChung><SHDon>&xxe;</SHDon></TTChung></DLHDon></HDon>"
        )
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "xxe.xml"
            path.write_text(payload, encoding="utf-8")
            with self.assertRaises(InvoiceParseError) as ctx:
                parse_invoice_xml(path)
        self.assertIn("DTD/ENTITY", str(ctx.exception))

    def test_doctype_after_large_comment_is_still_rejected(self) -> None:
        padding = "<!--" + ("x" * 70_000) + "-->"
        payload = (
            '<?xml version="1.0"?>'
            + padding
            + '<!DOCTYPE HDon [<!ENTITY xxe SYSTEM "file:///etc/passwd">]>'
            + "<HDon><DLHDon><TTChung><SHDon>&xxe;</SHDon></TTChung></DLHDon></HDon>"
        )
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "late_xxe.xml"
            path.write_text(payload, encoding="utf-8")
            with self.assertRaises(InvoiceParseError) as ctx:
                parse_invoice_xml(path)
        self.assertIn("DTD/ENTITY", str(ctx.exception))

    def test_missing_required_fields_are_reported(self) -> None:
        cases = {
            "sh_don": {"sh_don": None},
            "n_lap": {"n_lap": None},
            "symbol": {"khmsh_don": None, "khh_don": None},
            "seller_tax": {"seller_tax": None},
            "seller_name": {"seller_name": None},
            "total": {"total": None},
        }
        descriptions = {
            "sh_don": "SHDon",
            "n_lap": "NLap",
            "symbol": "KHHDon",
            "seller_tax": "MST",
            "seller_name": "Ten",
            "total": "TgTTTBSo",
        }
        with tempfile.TemporaryDirectory() as tmp:
            for key, overrides in cases.items():
                with self.subTest(field=key):
                    path = Path(tmp) / f"missing_{key}.xml"
                    path.write_text(make_invoice_xml(**overrides), encoding="utf-8")
                    with self.assertRaises(InvoiceParseError) as ctx:
                        parse_invoice_xml(path)
                    self.assertIn(descriptions[key], str(ctx.exception))

    def test_invalid_amount_in_invoice_raises(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "bad_total.xml"
            path.write_text(make_invoice_xml(total="không phải số"), encoding="utf-8")
            with self.assertRaises(InvoiceParseError) as ctx:
                parse_invoice_xml(path)
        self.assertIn("TgTTTBSo", str(ctx.exception))

    def test_utf16_xml_is_supported(self) -> None:
        xml = make_invoice_xml(sh_don="00009999")
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "utf16.xml"
            path.write_bytes(xml.replace('encoding="UTF-8"', 'encoding="UTF-16"').encode("utf-16"))
            invoice = parse_invoice_xml(path)
        self.assertEqual(invoice.invoice_number, "00009999")


if __name__ == "__main__":
    unittest.main()
