"""Kiểm thử luồng trích xuất nhiều file, đặt tên kết quả, ghi đè và xử lý lỗi."""

from __future__ import annotations

import hashlib
import re
import shutil
import tempfile
import unittest
from dataclasses import replace
from datetime import datetime
from pathlib import Path
from unittest import mock

from openpyxl import load_workbook

from tests import (
    ROOT_TEMPLATE,
    SAMPLE_INVOICE_1,
    SAMPLE_INVOICE_2,
    SAMPLE_PDF_1,
    SAMPLE_PDF_2,
    SAMPLE_PDF_3PAGES,
    SAMPLE_SCANNED_PDF,
    TempWorkspaceMixin,
    make_invoice_xml,
)
from xml2excel.excel_writer import load_type_catalog
from xml2excel.pdf_parser import FILENAME_FALLBACK_WARNING, parse_invoice_pdf_with_info
from xml2excel.extractor import (
    ExtractionError,
    ExtractionRequest,
    auto_output_filename,
    normalize_output_filename,
    run_extraction,
    scan_input_files,
    scan_xml_files,
    unique_output_path,
)

FIXED_NOW = datetime(2026, 12, 21, 10, 20, 30)
AUTO_NAME_RE = re.compile(r"^HoaDon_GTGT_\d{8}_\d{6}(?:_\d+)?\.xlsx$")


def sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


class ScanXmlFilesTests(TempWorkspaceMixin, unittest.TestCase):
    def test_direct_scan_is_sorted_case_insensitive_and_ignores_nested_and_other_files(self) -> None:
        self.write_file("in/b.xml", "<x/>")
        self.write_file("in/A.XML", "<x/>")
        self.write_file("in/note.txt", "hello")
        self.write_file("in/sub/c.xml", "<x/>")
        self.write_file("in/sub/deeper/D.Xml", "<x/>")
        input_dir = self.tmp_path / "in"

        direct = scan_xml_files(input_dir, recursive=False)
        self.assertEqual([p.name for p in direct], ["A.XML", "b.xml"])

        recursive = scan_xml_files(input_dir, recursive=True)
        self.assertEqual(
            [p.relative_to(input_dir.resolve()).as_posix() for p in recursive],
            ["A.XML", "b.xml", "sub/c.xml", "sub/deeper/D.Xml"],
        )

    def test_scan_errors_for_missing_or_non_directory(self) -> None:
        with self.assertRaises(ExtractionError):
            scan_xml_files(self.tmp_path / "missing")
        file_path = self.write_file("not_a_dir.xml", "<x/>")
        with self.assertRaises(ExtractionError):
            scan_xml_files(file_path)

    def test_scan_input_files_finds_xml_and_pdf_case_insensitive(self) -> None:
        self.write_file("in/b.PDF", b"%PDF-1.4")
        self.write_file("in/A.xml", "<x/>")
        self.write_file("in/c.XmL", "<x/>")
        self.write_file("in/d.pdf", b"%PDF-1.4")
        self.write_file("in/note.txt", "hello")
        self.write_file("in/image.png", b"png")
        self.write_file("in/sub/nested.Pdf", b"%PDF-1.4")
        input_dir = self.tmp_path / "in"

        direct = scan_input_files(input_dir, recursive=False)
        self.assertEqual([p.name for p in direct], ["A.xml", "b.PDF", "c.XmL", "d.pdf"])

        recursive = scan_input_files(input_dir, recursive=True)
        self.assertEqual(
            [p.relative_to(input_dir.resolve()).as_posix() for p in recursive],
            ["A.xml", "b.PDF", "c.XmL", "d.pdf", "sub/nested.Pdf"],
        )


class OutputNamingTests(unittest.TestCase):
    def test_normalize_valid_names(self) -> None:
        self.assertEqual(normalize_output_filename("ketqua"), "ketqua.xlsx")
        self.assertEqual(normalize_output_filename("  BaoCao_2026  "), "BaoCao_2026.xlsx")
        self.assertEqual(normalize_output_filename("Báo cáo 2026.XLSX"), "Báo cáo 2026.xlsx")
        self.assertEqual(normalize_output_filename("a.b"), "a.b.xlsx")
        self.assertEqual(normalize_output_filename("01GTKT.xlsx"), "01GTKT.xlsx")

    def test_normalize_invalid_names(self) -> None:
        invalid = [
            "", "   ", ".", "..", "a/b.xlsx", "a\\b.xlsx", "a:b.xlsx", "a?b.xlsx",
            "a*b.xlsx", "a|b.xlsx", "a<b.xlsx", "a>b.xlsx", "abc.", "abc..xlsx",
            ".xlsx", "CON", "con.xlsx", "PRN.xlsx", "AUX.xlsx", "NUL.xlsx",
            "COM1.xlsx", "com9", "LPT1.xlsx", "LPT9.xlsx", "a\x00b.xlsx",
        ]
        for name in invalid:
            with self.subTest(name=name):
                with self.assertRaises(ExtractionError):
                    normalize_output_filename(name)

    def test_auto_filename_format_and_unique_suffix(self) -> None:
        self.assertEqual(auto_output_filename(FIXED_NOW), "HoaDon_GTGT_20261221_102030.xlsx")
        with tempfile.TemporaryDirectory() as tmp:
            directory = Path(tmp)
            first = unique_output_path(directory, FIXED_NOW)
            self.assertEqual(first.name, "HoaDon_GTGT_20261221_102030.xlsx")
            first.write_bytes(b"x")
            second = unique_output_path(directory, FIXED_NOW)
            self.assertEqual(second.name, "HoaDon_GTGT_20261221_102030_2.xlsx")
            second.write_bytes(b"x")
            third = unique_output_path(directory, FIXED_NOW)
            self.assertEqual(third.name, "HoaDon_GTGT_20261221_102030_3.xlsx")


class RunExtractionTests(TempWorkspaceMixin, unittest.TestCase):
    def _prepare_standard_input(self) -> Path:
        input_dir = self.tmp_path / "Input"
        input_dir.mkdir(parents=True, exist_ok=True)
        shutil.copyfile(SAMPLE_INVOICE_1, input_dir / "a_good_1.xml")
        shutil.copyfile(SAMPLE_INVOICE_2, input_dir / "b_good_2.xml")
        (input_dir / "c_broken.xml").write_text("<HDon><DLHDon><TTChung>", encoding="utf-8")
        (input_dir / "d_not_invoice.xml").write_text("<root><item>1</item></root>", encoding="utf-8")
        (input_dir / "e_missing_total.xml").write_text(make_invoice_xml(total=None), encoding="utf-8")
        (input_dir / "note.txt").write_text("không phải xml", encoding="utf-8")
        return input_dir

    def test_end_to_end_batch_skips_invalid_files_and_writes_valid_invoices(self) -> None:
        input_dir = self._prepare_standard_input()
        template = self.copy_template()
        output_dir = self.tmp_path / "Output"
        events: list[dict] = []

        result = run_extraction(
            ExtractionRequest(input_dir=input_dir, template_path=template, output_dir=output_dir),
            on_event=events.append,
            now=FIXED_NOW,
        )

        self.assertEqual(result.total_files, 5)
        self.assertEqual(result.parsed_files, 2)
        self.assertEqual(result.skipped_files, 1)
        self.assertEqual(result.error_files, 2)
        self.assertEqual(result.written, 2)
        self.assertEqual(result.start_row, 2)
        self.assertEqual(result.last_row, 3)
        self.assertEqual(result.existing_rows, 0)
        self.assertIsNotNone(result.output_path)
        assert result.output_path is not None
        self.assertEqual(result.output_path.name, "HoaDon_GTGT_20261221_102030.xlsx")
        self.assertEqual(result.output_path.parent, output_dir.resolve())
        self.assertTrue(result.output_path.is_file())

        outcomes = [(o.relative_path, o.status) for o in result.outcomes]
        self.assertEqual(
            outcomes,
            [
                ("a_good_1.xml", "ok"),
                ("b_good_2.xml", "ok"),
                ("c_broken.xml", "error"),
                ("d_not_invoice.xml", "skipped"),
                ("e_missing_total.xml", "error"),
            ],
        )

        error_messages = [e.message for e in result.messages if e.level == "error"]
        skip_messages = [e.message for e in result.messages if e.level == "skip"]
        self.assertTrue(any("c_broken.xml" in m and "XML không hợp lệ" in m for m in error_messages))
        self.assertTrue(any("e_missing_total.xml" in m and "TgTTTBSo" in m for m in error_messages))
        self.assertTrue(any("d_not_invoice.xml" in m and "không phải hóa đơn" in m for m in skip_messages))
        self.assertTrue(any("Hoàn tất" in e.message for e in result.messages))

        # Sự kiện tiến trình: bắt đầu từ 0 và kết thúc ở total.
        progress = [e for e in events if e.get("type") == "progress"]
        self.assertEqual(progress[0]["current"], 0)
        self.assertEqual(progress[-1]["current"], 5)
        self.assertEqual(progress[-1]["total"], 5)
        logs = [e for e in events if e.get("type") == "log"]
        self.assertGreaterEqual(len(logs), 10)

        wb = load_workbook(result.output_path)
        self.assertEqual(wb.sheetnames, ["Sheet1", "Sheet2"])
        ws = wb["Sheet1"]
        self.assertEqual([ws.cell(row=2, column=c).value for c in range(1, 9)], [
            1, "09/12/2026", "00007194", "C26TYY", "0202244337",
            "01GTKT", "CÔNG TY TNHH TM GIA BẢO CHÂU", 541020396,
        ])
        self.assertEqual([ws.cell(row=3, column=c).value for c in range(1, 9)], [
            2, "17/12/2026", "5806", "C26THC", "0100953567",
            "01GTKT", "CÔNG TY CỔ PHẦN THƯƠNG MẠI HIỆP HƯƠNG", 595926122,
        ])
        self.assertIsNone(ws["A4"].value)
        self.assertEqual(ws["H2"].number_format, "#,##0")
        self.assertEqual(ws["C2"].number_format, "@")
        wb.close()

    def test_stable_order_follows_sorted_file_names(self) -> None:
        input_dir = self.tmp_path / "Input"
        input_dir.mkdir()
        (input_dir / "b_second.xml").write_text(make_invoice_xml(sh_don="00000222"), encoding="utf-8")
        (input_dir / "a_first.xml").write_text(make_invoice_xml(sh_don="00000111"), encoding="utf-8")
        (input_dir / "c_third.xml").write_text(make_invoice_xml(sh_don="333"), encoding="utf-8")
        template = self.copy_template()
        output_dir = self.tmp_path / "Output"

        result = run_extraction(
            ExtractionRequest(input_dir=input_dir, template_path=template, output_dir=output_dir),
            now=FIXED_NOW,
        )
        assert result.output_path is not None
        wb = load_workbook(result.output_path)
        ws = wb["Sheet1"]
        self.assertEqual([ws.cell(row=r, column=3).value for r in (2, 3, 4)], ["00000111", "00000222", "333"])
        wb.close()

    def test_recursive_scan_is_optional(self) -> None:
        input_dir = self.tmp_path / "Input"
        (input_dir / "sub").mkdir(parents=True)
        (input_dir / "sub" / "nested.xml").write_text(make_invoice_xml(sh_don="00007777"), encoding="utf-8")
        template = self.copy_template()
        output_dir = self.tmp_path / "Output"

        shallow = run_extraction(
            ExtractionRequest(input_dir=input_dir, template_path=template, output_dir=output_dir, recursive=False),
            now=FIXED_NOW,
        )
        self.assertEqual(shallow.total_files, 0)
        self.assertIsNone(shallow.output_path)
        self.assertEqual(shallow.written, 0)
        self.assertFalse(output_dir.exists(), "Không có file XML thì không tạo thư mục/file kết quả")
        self.assertTrue(any(e.level == "warning" for e in shallow.messages))

        deep = run_extraction(
            ExtractionRequest(input_dir=input_dir, template_path=template, output_dir=output_dir, recursive=True),
            now=FIXED_NOW,
        )
        self.assertEqual(deep.total_files, 1)
        self.assertEqual(deep.written, 1)
        self.assertEqual(deep.outcomes[0].relative_path, "sub/nested.xml")
        assert deep.output_path is not None and deep.output_path.exists()
        wb = load_workbook(deep.output_path)
        self.assertEqual(wb["Sheet1"]["C2"].value, "00007777")
        wb.close()

    def test_no_valid_invoices_creates_no_output_file(self) -> None:
        input_dir = self.tmp_path / "Input"
        input_dir.mkdir()
        (input_dir / "bad.xml").write_text("<not-closed>", encoding="utf-8")
        (input_dir / "other.xml").write_text("<root/>", encoding="utf-8")
        template = self.copy_template()
        output_dir = self.tmp_path / "Output"

        result = run_extraction(
            ExtractionRequest(input_dir=input_dir, template_path=template, output_dir=output_dir),
            now=FIXED_NOW,
        )
        self.assertIsNone(result.output_path)
        self.assertEqual(result.written, 0)
        self.assertEqual(result.total_files, 2)
        self.assertEqual(result.error_files, 1)
        self.assertEqual(result.skipped_files, 1)
        self.assertEqual(result.start_row, None)
        self.assertFalse(output_dir.exists())
        self.assertTrue(any("Không có hóa đơn hợp lệ" in e.message for e in result.messages))

    def test_custom_output_name_is_normalized_and_respects_overwrite_flag(self) -> None:
        input_dir = self.tmp_path / "Input"
        input_dir.mkdir()
        shutil.copyfile(SAMPLE_INVOICE_1, input_dir / "invoice.xml")
        template = self.copy_template()
        output_dir = self.tmp_path / "Output"

        first = run_extraction(
            ExtractionRequest(
                input_dir=input_dir, template_path=template, output_dir=output_dir, output_name="ketqua"
            ),
            now=FIXED_NOW,
        )
        assert first.output_path is not None
        self.assertEqual(first.output_path.name, "ketqua.xlsx")
        self.assertTrue(first.output_path.is_file())
        first_hash = sha256(first.output_path)

        with self.assertRaises(ExtractionError) as ctx:
            run_extraction(
                ExtractionRequest(
                    input_dir=input_dir, template_path=template, output_dir=output_dir, output_name="ketqua.xlsx"
                ),
                now=FIXED_NOW,
            )
        self.assertIn("đã tồn tại", str(ctx.exception))
        self.assertEqual(sha256(first.output_path), first_hash)

        overwritten = run_extraction(
            ExtractionRequest(
                input_dir=input_dir, template_path=template, output_dir=output_dir,
                output_name="ketqua.xlsx", overwrite_existing=True,
            ),
            now=FIXED_NOW,
        )
        self.assertEqual(overwritten.written, 1)
        assert overwritten.output_path is not None
        self.assertEqual(overwritten.output_path, first.output_path)

    def test_invalid_custom_output_name_raises(self) -> None:
        input_dir = self.tmp_path / "Input"
        input_dir.mkdir()
        shutil.copyfile(SAMPLE_INVOICE_1, input_dir / "invoice.xml")
        template = self.copy_template()
        for bad_name in ("a/b.xlsx", "CON.xlsx", "   "):
            with self.subTest(name=bad_name):
                with self.assertRaises(ExtractionError):
                    run_extraction(
                        ExtractionRequest(
                            input_dir=input_dir, template_path=template,
                            output_dir=self.tmp_path / "Output", output_name=bad_name,
                        ),
                        now=FIXED_NOW,
                    )

    def test_auto_name_never_overwrites_when_timestamp_repeats(self) -> None:
        input_dir = self.tmp_path / "Input"
        input_dir.mkdir()
        shutil.copyfile(SAMPLE_INVOICE_1, input_dir / "invoice.xml")
        template = self.copy_template()
        output_dir = self.tmp_path / "Output"
        request = ExtractionRequest(input_dir=input_dir, template_path=template, output_dir=output_dir)

        first = run_extraction(request, now=FIXED_NOW)
        second = run_extraction(request, now=FIXED_NOW)
        third = run_extraction(request, now=FIXED_NOW)
        names = [r.output_path.name for r in (first, second, third) if r.output_path]
        self.assertEqual(
            names,
            [
                "HoaDon_GTGT_20261221_102030.xlsx",
                "HoaDon_GTGT_20261221_102030_2.xlsx",
                "HoaDon_GTGT_20261221_102030_3.xlsx",
            ],
        )
        for result in (first, second, third):
            assert result.output_path is not None
            wb = load_workbook(result.output_path)
            self.assertEqual(wb["Sheet1"]["A2"].value, 1, "Mỗi lần tự đặt tên là một bản sao mới từ template")
            wb.close()

    def test_overwrite_template_mode_appends_and_preserves_existing_data(self) -> None:
        input_dir = self.tmp_path / "Input"
        input_dir.mkdir()
        shutil.copyfile(SAMPLE_INVOICE_1, input_dir / "a.xml")
        shutil.copyfile(SAMPLE_INVOICE_2, input_dir / "b.xml")
        work_template = self.copy_template("work_template.xlsx")
        root_template_hash = sha256(ROOT_TEMPLATE)

        first = run_extraction(
            ExtractionRequest(
                input_dir=input_dir, template_path=work_template, overwrite_template=True
            ),
            now=FIXED_NOW,
        )
        assert first.output_path is not None
        self.assertEqual(first.output_path, work_template.resolve())
        self.assertEqual(first.written, 2)
        self.assertEqual(first.start_row, 2)
        self.assertEqual(first.existing_rows, 0)
        self.assertFalse((self.tmp_path / "Output").exists())

        second = run_extraction(
            ExtractionRequest(
                input_dir=input_dir, template_path=work_template, overwrite_template=True
            ),
            now=FIXED_NOW,
        )
        self.assertEqual(second.written, 2)
        self.assertEqual(second.existing_rows, 2)
        self.assertEqual(second.start_row, 4)
        self.assertEqual(second.last_row, 5)

        wb = load_workbook(work_template)
        ws = wb["Sheet1"]
        self.assertEqual([ws.cell(row=r, column=1).value for r in range(2, 6)], [1, 2, 3, 4])
        self.assertEqual(
            [ws.cell(row=r, column=3).value for r in range(2, 6)],
            ["00007194", "5806", "00007194", "5806"],
        )
        # Sheet2 vẫn giữ bảng tra cứu.
        self.assertEqual(wb["Sheet2"]["D2"].value, "01GTKT")
        self.assertEqual(wb["Sheet2"]["D5"].value, "04HGDL")
        wb.close()
        self.assertEqual(sha256(ROOT_TEMPLATE), root_template_hash)

    def test_paths_with_spaces_and_vietnamese_diacritics(self) -> None:
        input_dir = self.tmp_path / "Dữ liệu đầu vào" / "Hóa đơn tháng 12"
        input_dir.mkdir(parents=True)
        shutil.copyfile(SAMPLE_INVOICE_1, input_dir / "Hóa đơn số 1.xml")
        template_dir = self.tmp_path / "Mẫu Excel"
        template_dir.mkdir()
        template = self.copy_template("Biểu mẫu HĐGTGT.xlsx", target_dir=template_dir)
        output_dir = self.tmp_path / "Kết quả đầu ra"

        result = run_extraction(
            ExtractionRequest(input_dir=input_dir, template_path=template, output_dir=output_dir),
            now=FIXED_NOW,
        )
        self.assertEqual(result.written, 1)
        assert result.output_path is not None
        self.assertTrue(result.output_path.is_file())
        self.assertEqual(result.output_path.parent, output_dir.resolve())
        wb = load_workbook(result.output_path)
        self.assertEqual(wb["Sheet1"]["C2"].value, "00007194")
        wb.close()

    def test_fatal_errors_are_reported_as_extraction_error(self) -> None:
        template = self.copy_template()
        good_input = self.tmp_path / "Input"
        good_input.mkdir()

        with self.assertRaises(ExtractionError) as ctx:
            run_extraction(ExtractionRequest(input_dir=self.tmp_path / "missing", template_path=template))
        self.assertIn("Input", str(ctx.exception))

        with self.assertRaises(ExtractionError) as ctx:
            run_extraction(ExtractionRequest(input_dir=good_input, template_path=self.tmp_path / "missing.xlsx"))
        self.assertIn("mẫu", str(ctx.exception))

        corrupt = self.tmp_path / "corrupt.xlsx"
        corrupt.write_text("bad", encoding="utf-8")
        with self.assertRaises(ExtractionError):
            run_extraction(ExtractionRequest(input_dir=good_input, template_path=corrupt))

        output_file = self.write_file("Output/not_a_directory.txt", "x")
        with self.assertRaises(ExtractionError) as ctx:
            run_extraction(
                ExtractionRequest(
                    input_dir=good_input, template_path=template, output_dir=output_file
                )
            )
        self.assertIn("Output", str(ctx.exception))

    def test_callback_failure_does_not_stop_extraction(self) -> None:
        input_dir = self.tmp_path / "Input"
        input_dir.mkdir()
        shutil.copyfile(SAMPLE_INVOICE_1, input_dir / "invoice.xml")
        template = self.copy_template()
        output_dir = self.tmp_path / "Output"

        def broken_callback(_event: dict) -> None:
            raise RuntimeError("lỗi hiển thị log")

        result = run_extraction(
            ExtractionRequest(input_dir=input_dir, template_path=template, output_dir=output_dir),
            on_event=broken_callback,
            now=FIXED_NOW,
        )
        self.assertEqual(result.written, 1)
        assert result.output_path is not None
        self.assertTrue(result.output_path.is_file())

    def test_type_catalog_from_custom_template_is_used_during_extraction(self) -> None:
        template = self.copy_template()
        wb = load_workbook(template)
        ws2 = wb["Sheet2"]
        ws2["D6"] = "05KHAC"
        ws2["E6"] = "Hóa đơn khác"
        wb.save(template)
        wb.close()

        input_dir = self.tmp_path / "Input"
        input_dir.mkdir()
        (input_dir / "other_type.xml").write_text(make_invoice_xml(th_don="Hóa đơn khác"), encoding="utf-8")
        result = run_extraction(
            ExtractionRequest(input_dir=input_dir, template_path=template, output_dir=self.tmp_path / "Output"),
            now=FIXED_NOW,
        )
        assert result.output_path is not None
        wb = load_workbook(result.output_path)
        self.assertEqual(wb["Sheet1"]["F2"].value, "05KHAC")
        wb.close()

    def test_load_type_catalog_works_with_copy(self) -> None:
        template = self.copy_template()
        self.assertIsNotNone(load_type_catalog(template))


class MixedXmlPdfExtractionTests(TempWorkspaceMixin, unittest.TestCase):
    def _misa_xml(self, *, seller_name: str = "CÔNG TY TNHH TM GIA BẢO CHÂU (XML)") -> str:
        return make_invoice_xml(
            th_don="Hóa đơn giá trị gia tăng",
            khmsh_don="1",
            khh_don="C26TYY",
            sh_don="00007194",
            n_lap="2026-12-09",
            seller_name=seller_name,
            seller_tax="0202244337",
            total="541020396",
        )

    def _easyinvoice_xml(self) -> str:
        return make_invoice_xml(
            th_don="Hóa đơn giá trị gia tăng",
            khmsh_don="1",
            khh_don="C26THC",
            sh_don="5806",
            n_lap="2026-12-17",
            seller_name="CÔNG TY CỔ PHẦN THƯƠNG MẠI HIỆP HƯƠNG (XML)",
            seller_tax="0100953567",
            total="595926122",
        )

    def test_mixed_batch_with_unique_pdf_and_xml_writes_both(self) -> None:
        input_dir = self.tmp_path / "Input"
        input_dir.mkdir()
        shutil.copyfile(SAMPLE_PDF_1, input_dir / "a_pdf_only.pdf")
        (input_dir / "b_xml_only.xml").write_text(self._easyinvoice_xml(), encoding="utf-8")
        template = self.copy_template()
        output_dir = self.tmp_path / "Output"

        result = run_extraction(
            ExtractionRequest(input_dir=input_dir, template_path=template, output_dir=output_dir),
            now=FIXED_NOW,
        )
        self.assertEqual(result.total_files, 2)
        self.assertEqual(result.xml_files, 1)
        self.assertEqual(result.pdf_files, 1)
        self.assertEqual(result.xml_parsed_files, 1)
        self.assertEqual(result.pdf_parsed_files, 1)
        self.assertEqual(result.duplicate_files, 0)
        self.assertEqual(result.parsed_files, 2)
        self.assertEqual(result.error_files, 0)
        self.assertEqual(result.written, 2)
        self.assertEqual([(o.relative_path, o.status) for o in result.outcomes], [
            ("a_pdf_only.pdf", "ok"),
            ("b_xml_only.xml", "ok"),
        ])

        assert result.output_path is not None
        wb = load_workbook(result.output_path)
        ws = wb["Sheet1"]
        self.assertEqual([ws.cell(row=2, column=c).value for c in range(1, 9)], [
            1, "09/12/2026", "00007194", "C26TYY", "0202244337",
            "01GTKT", "CÔNG TY TNHH TM GIA BẢO CHÂU", 541020396,
        ])
        self.assertEqual([ws.cell(row=3, column=c).value for c in range(1, 9)], [
            2, "17/12/2026", "5806", "C26THC", "0100953567",
            "01GTKT", "CÔNG TY CỔ PHẦN THƯƠNG MẠI HIỆP HƯƠNG (XML)", 595926122,
        ])
        self.assertIsNone(ws["A4"].value)
        wb.close()

    def test_mixed_xml_pdf_duplicates_prefer_xml_and_skip_pdf(self) -> None:
        input_dir = self.tmp_path / "Input"
        input_dir.mkdir()
        # Cố tình đặt PDF trước XML theo thứ tự tên file để kiểm tra ưu tiên XML.
        shutil.copyfile(SAMPLE_PDF_1, input_dir / "a_misa.pdf")
        shutil.copyfile(SAMPLE_PDF_2, input_dir / "b_easy.pdf")
        (input_dir / "y_easy.xml").write_text(self._easyinvoice_xml(), encoding="utf-8")
        (input_dir / "z_misa.xml").write_text(self._misa_xml(), encoding="utf-8")
        template = self.copy_template()
        output_dir = self.tmp_path / "Output"

        result = run_extraction(
            ExtractionRequest(input_dir=input_dir, template_path=template, output_dir=output_dir),
            now=FIXED_NOW,
        )
        self.assertEqual(result.total_files, 4)
        self.assertEqual(result.xml_files, 2)
        self.assertEqual(result.pdf_files, 2)
        self.assertEqual(result.xml_parsed_files, 2)
        self.assertEqual(result.pdf_parsed_files, 0)
        self.assertEqual(result.duplicate_files, 2)
        self.assertEqual(result.parsed_files, 2)
        self.assertEqual(result.skipped_files, 0)
        self.assertEqual(result.error_files, 0)
        self.assertEqual(result.written, 2)
        self.assertEqual(
            [(o.relative_path, o.status) for o in result.outcomes],
            [
                ("a_misa.pdf", "duplicate"),
                ("b_easy.pdf", "duplicate"),
                ("y_easy.xml", "ok"),
                ("z_misa.xml", "ok"),
            ],
        )

        skip_messages = [e.message for e in result.messages if e.level == "skip"]
        self.assertTrue(any("a_misa.pdf" in m and "z_misa.xml" in m and "trùng" in m for m in skip_messages))
        self.assertTrue(any("b_easy.pdf" in m and "y_easy.xml" in m and "trùng" in m for m in skip_messages))
        success_messages = [e.message for e in result.messages if e.level == "success"]
        self.assertFalse(any("a_misa.pdf" in m for m in success_messages))
        self.assertTrue(any("z_misa.xml" in m and "[XML]" in m for m in success_messages))
        final_message = [e.message for e in result.messages if "Hoàn tất" in e.message][-1]
        self.assertIn("XML đạt 2/2", final_message)
        self.assertIn("PDF đạt 0/2", final_message)
        self.assertIn("bỏ qua trùng 2", final_message)
        self.assertIn("lỗi 0", final_message)

        assert result.output_path is not None
        wb = load_workbook(result.output_path)
        ws = wb["Sheet1"]
        # Hai dòng là bản XML (có hậu tố "(XML)"), không phải bản PDF.
        self.assertEqual([ws.cell(row=r, column=3).value for r in (2, 3)], ["5806", "00007194"])
        self.assertEqual(ws["G2"].value, "CÔNG TY CỔ PHẦN THƯƠNG MẠI HIỆP HƯƠNG (XML)")
        self.assertEqual(ws["G3"].value, "CÔNG TY TNHH TM GIA BẢO CHÂU (XML)")
        self.assertIsNone(ws["A4"].value)
        wb.close()

    def test_dedup_can_be_disabled_to_keep_xml_and_pdf(self) -> None:
        input_dir = self.tmp_path / "Input"
        input_dir.mkdir()
        (input_dir / "a_misa.xml").write_text(self._misa_xml(), encoding="utf-8")
        shutil.copyfile(SAMPLE_PDF_1, input_dir / "b_misa.pdf")
        template = self.copy_template()
        output_dir = self.tmp_path / "Output"

        result = run_extraction(
            ExtractionRequest(
                input_dir=input_dir, template_path=template, output_dir=output_dir, deduplicate=False
            ),
            now=FIXED_NOW,
        )
        self.assertEqual(result.xml_parsed_files, 1)
        self.assertEqual(result.pdf_parsed_files, 1)
        self.assertEqual(result.duplicate_files, 0)
        self.assertEqual(result.parsed_files, 2)
        self.assertEqual(result.written, 2)
        self.assertEqual([o.status for o in result.outcomes], ["ok", "ok"])

        assert result.output_path is not None
        wb = load_workbook(result.output_path)
        ws = wb["Sheet1"]
        self.assertEqual(ws["G2"].value, "CÔNG TY TNHH TM GIA BẢO CHÂU (XML)")
        self.assertEqual(ws["G3"].value, "CÔNG TY TNHH TM GIA BẢO CHÂU")
        self.assertEqual(ws["C2"].value, "00007194")
        self.assertEqual(ws["C3"].value, "00007194")
        wb.close()

    def test_pdf_only_batch_handles_valid_and_scanned_pdf_without_stopping(self) -> None:
        input_dir = self.tmp_path / "Input"
        input_dir.mkdir()
        shutil.copyfile(SAMPLE_PDF_1, input_dir / "a_good.pdf")
        shutil.copyfile(SAMPLE_SCANNED_PDF, input_dir / "b_scanned.pdf")
        (input_dir / "c_broken.pdf").write_bytes(b"%PDF-1.4\nbroken")
        template = self.copy_template()
        output_dir = self.tmp_path / "Output"

        result = run_extraction(
            ExtractionRequest(input_dir=input_dir, template_path=template, output_dir=output_dir),
            now=FIXED_NOW,
        )
        self.assertEqual(result.total_files, 3)
        self.assertEqual(result.xml_files, 0)
        self.assertEqual(result.pdf_files, 3)
        self.assertEqual(result.xml_parsed_files, 0)
        self.assertEqual(result.pdf_parsed_files, 1)
        self.assertEqual(result.duplicate_files, 0)
        self.assertEqual(result.error_files, 2)
        self.assertEqual(result.written, 1)
        self.assertEqual(
            [(o.relative_path, o.status) for o in result.outcomes],
            [("a_good.pdf", "ok"), ("b_scanned.pdf", "error"), ("c_broken.pdf", "error")],
        )
        error_messages = [e.message for e in result.messages if e.level == "error"]
        self.assertTrue(any(
            "b_scanned.pdf" in m
            and "File PDF dạng ảnh scan hoặc không có lớp văn bản, cần dùng XML hoặc OCR" in m
            for m in error_messages
        ))
        final_message = [e.message for e in result.messages if "Hoàn tất" in e.message][-1]
        self.assertIn("PDF đạt 1/3", final_message)
        self.assertIn("lỗi 2", final_message)

        assert result.output_path is not None
        wb = load_workbook(result.output_path)
        ws = wb["Sheet1"]
        self.assertEqual([ws.cell(row=2, column=c).value for c in range(1, 9)], [
            1, "09/12/2026", "00007194", "C26TYY", "0202244337",
            "01GTKT", "CÔNG TY TNHH TM GIA BẢO CHÂU", 541020396,
        ])
        self.assertIsNone(ws["A3"].value)
        wb.close()

    def test_three_page_pdf_logs_total_source_page_and_writes_row(self) -> None:
        input_dir = self.tmp_path / "Input"
        input_dir.mkdir()
        shutil.copyfile(SAMPLE_PDF_3PAGES, input_dir / "hoa_don_3_trang.pdf")
        template = self.copy_template()
        output_dir = self.tmp_path / "Output"

        result = run_extraction(
            ExtractionRequest(input_dir=input_dir, template_path=template, output_dir=output_dir),
            now=FIXED_NOW,
        )
        self.assertEqual(result.pdf_files, 1)
        self.assertEqual(result.pdf_parsed_files, 1)
        self.assertEqual(result.error_files, 0)
        self.assertEqual(result.written, 1)
        messages = [entry.message for entry in result.messages]
        self.assertIn("[PDF 3 trang] Lấy Tổng cộng tại trang 3", messages)
        success = [
            entry.message
            for entry in result.messages
            if entry.level == "success" and entry.message.startswith("Đã đọc")
        ]
        self.assertEqual(len(success), 1)
        self.assertIn("hoa_don_3_trang.pdf", success[0])
        self.assertIn("tổng 597.272.400", success[0])

        assert result.output_path is not None
        wb = load_workbook(result.output_path)
        ws = wb["Sheet1"]
        self.assertEqual([ws.cell(row=2, column=c).value for c in range(1, 9)], [
            1, "28/10/2026", "2602", "C26TAB", "0200566804",
            "01GTKT", "CÔNG TY TNHH AN BIÊN HẢI PHÒNG", 597272400,
        ])
        self.assertIsNone(ws["A3"].value)
        wb.close()

    def test_scanned_pdf_alone_creates_no_output(self) -> None:
        input_dir = self.tmp_path / "Input"
        input_dir.mkdir()
        shutil.copyfile(SAMPLE_SCANNED_PDF, input_dir / "scan.pdf")
        template = self.copy_template()
        output_dir = self.tmp_path / "Output"

        result = run_extraction(
            ExtractionRequest(input_dir=input_dir, template_path=template, output_dir=output_dir),
            now=FIXED_NOW,
        )
        self.assertIsNone(result.output_path)
        self.assertEqual(result.written, 0)
        self.assertEqual(result.error_files, 1)
        self.assertFalse(output_dir.exists())
        self.assertTrue(any(
            "File PDF dạng ảnh scan hoặc không có lớp văn bản, cần dùng XML hoặc OCR" in e.message
            for e in result.messages
        ))
        summary = [e.message for e in result.messages if e.message.startswith("Tổng kết:")]
        self.assertEqual(len(summary), 1)
        self.assertIn("XML đạt 0/0", summary[0])
        self.assertIn("PDF đạt 0/1", summary[0])
        self.assertIn("bỏ qua trùng 0", summary[0])
        self.assertIn("lỗi 1", summary[0])


    def test_failed_pdf_logs_short_diagnostic_summary_line(self) -> None:
        input_dir = self.tmp_path / "Input"
        input_dir.mkdir()
        shutil.copyfile(SAMPLE_SCANNED_PDF, input_dir / "scan.pdf")
        (input_dir / "broken.pdf").write_bytes(b"%PDF-1.4\nbroken")
        template = self.copy_template()
        output_dir = self.tmp_path / "Output"

        result = run_extraction(
            ExtractionRequest(input_dir=input_dir, template_path=template, output_dir=output_dir),
            now=FIXED_NOW,
        )
        self.assertEqual(result.error_files, 2)
        diagnostics = [
            entry.message for entry in result.messages
            if entry.message.startswith("[Chẩn đoán PDF]")
        ]
        self.assertEqual(len(diagnostics), 2)
        for message in diagnostics:
            self.assertLessEqual(len(message.removeprefix("[Chẩn đoán PDF] ")), 180)
        self.assertTrue(any("Chẩn đoán PDF" in m for m in diagnostics))
        error_messages = [entry.message for entry in result.messages if entry.level == "error"]
        self.assertTrue(any(
            "File PDF dạng ảnh scan hoặc không có lớp văn bản, cần dùng XML hoặc OCR" in m
            for m in error_messages
        ))

    def test_pdf_filename_fallback_warning_is_logged(self) -> None:
        input_dir = self.tmp_path / "Input"
        input_dir.mkdir()
        shutil.copyfile(SAMPLE_PDF_1, input_dir / "a_fallback.pdf")
        template = self.copy_template()
        output_dir = self.tmp_path / "Output"

        real_result = parse_invoice_pdf_with_info(SAMPLE_PDF_1)
        fake_result = replace(
            real_result,
            warnings=(f"{FILENAME_FALLBACK_WARNING} Ký hiệu lấy từ tên file: C26TYY",),
        )
        with mock.patch(
            "xml2excel.extractor.parse_invoice_pdf_with_info", return_value=fake_result
        ):
            result = run_extraction(
                ExtractionRequest(input_dir=input_dir, template_path=template, output_dir=output_dir),
                now=FIXED_NOW,
            )
        self.assertEqual(result.pdf_parsed_files, 1)
        self.assertEqual(result.error_files, 0)
        warnings = [
            entry.message for entry in result.messages if entry.level == "warning"
        ]
        self.assertTrue(any(
            FILENAME_FALLBACK_WARNING in message and "a_fallback.pdf" in message
            for message in warnings
        ))
        success = [
            entry.message for entry in result.messages
            if entry.level == "success" and entry.message.startswith("Đã đọc")
        ]
        self.assertEqual(len(success), 1)


if __name__ == "__main__":
    unittest.main()
