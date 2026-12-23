"""Kiểm thử ghi Excel: giữ mẫu, định dạng cột, nối dòng và không ghi đè dữ liệu cũ."""

from __future__ import annotations

import hashlib
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook

from tests import ROOT_TEMPLATE, TempWorkspaceMixin, make_invoice_xml
from xml2excel.excel_writer import (
    OutputWriteError,
    TemplateError,
    load_type_catalog,
    write_invoices,
)
from xml2excel.xml_parser import Invoice, resolve_invoice_type


def make_invoice(
    idx: int = 1,
    *,
    number: str = "00007194",
    symbol: str = "C26TYY",
    date: str = "09/12/2026",
    tax: str = "0202244337",
    inv_type: str = "01GTKT",
    seller: str = "CÔNG TY TNHH TM GIA BẢO CHÂU",
    total: int | float = 541020396,
) -> Invoice:
    return Invoice(
        source=Path(f"invoice_{idx}.xml"),
        issued_date=date,
        invoice_number=number,
        invoice_symbol=symbol,
        seller_tax_code=tax,
        invoice_type=inv_type,
        seller_name=seller,
        total_amount=total,
    )


def header_snapshot(workbook: Workbook) -> list[dict]:
    sheet = workbook["Sheet1"]
    snapshot = []
    for column in range(1, 9):
        cell = sheet.cell(row=1, column=column)
        snapshot.append(
            {
                "value": cell.value,
                "font": (cell.font.name, cell.font.size, cell.font.bold, cell.font.underline),
                "fill": (cell.fill.patternType, cell.fill.fgColor.rgb, cell.fill.bgColor.rgb),
                "border": (
                    cell.border.left.style,
                    cell.border.right.style,
                    cell.border.top.style,
                    cell.border.bottom.style,
                ),
                "alignment": (cell.alignment.horizontal, cell.alignment.vertical, bool(cell.alignment.wrap_text)),
                "number_format": cell.number_format,
            }
        )
    return snapshot


def sheet2_snapshot(workbook: Workbook) -> dict:
    sheet = workbook["Sheet2"]
    cells = {}
    for row in sheet.iter_rows(min_row=1, max_row=sheet.max_row, min_col=1, max_col=5):
        for cell in row:
            if cell.value is not None or cell.has_style:
                cells[cell.coordinate] = (
                    cell.value,
                    cell.number_format,
                    cell.font.name,
                    cell.font.bold,
                    (cell.border.left.style, cell.border.bottom.style),
                    cell.alignment.horizontal,
                )
    return {
        "cells": cells,
        "merged": sorted(str(rng) for rng in sheet.merged_cells.ranges),
        "max_row": sheet.max_row,
        "max_column": sheet.max_column,
    }


def sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


class ExcelWriterTests(TempWorkspaceMixin, unittest.TestCase):
    def test_writes_rows_starting_row_2_and_preserves_template(self) -> None:
        template = self.copy_template()
        original_wb = load_workbook(template)
        original_header = header_snapshot(original_wb)
        original_sheet2 = sheet2_snapshot(original_wb)
        original_wb.close()

        output = self.tmp_path / "result.xlsx"
        invoices = [
            make_invoice(1),
            make_invoice(
                2,
                number="5806",
                symbol="C26THC",
                date="17/12/2026",
                tax="0100953567",
                seller="CÔNG TY CỔ PHẦN THƯƠNG MẠI HIỆP HƯƠNG",
                total=595926122,
            ),
        ]
        summary = write_invoices(template, output, invoices)

        self.assertEqual(summary.rows_written, 2)
        self.assertEqual(summary.start_row, 2)
        self.assertEqual(summary.last_row, 3)
        self.assertEqual(summary.first_stt, 1)
        self.assertEqual(summary.existing_rows, 0)
        self.assertEqual(summary.output_path, output)
        self.assertTrue(output.is_file())

        wb = load_workbook(output)
        self.assertEqual(wb.sheetnames, ["Sheet1", "Sheet2"])
        self.assertEqual(header_snapshot(wb), original_header, "Header dòng 1 phải giữ nguyên định dạng")
        self.assertEqual(sheet2_snapshot(wb), original_sheet2, "Sheet2 phải giữ nguyên hoàn toàn")

        ws = wb["Sheet1"]
        expected_row_2 = [
            1, "09/12/2026", "00007194", "C26TYY", "0202244337",
            "01GTKT", "CÔNG TY TNHH TM GIA BẢO CHÂU", 541020396,
        ]
        expected_row_3 = [
            2, "17/12/2026", "5806", "C26THC", "0100953567",
            "01GTKT", "CÔNG TY CỔ PHẦN THƯƠNG MẠI HIỆP HƯƠNG", 595926122,
        ]
        self.assertEqual([ws.cell(row=2, column=c).value for c in range(1, 9)], expected_row_2)
        self.assertEqual([ws.cell(row=3, column=c).value for c in range(1, 9)], expected_row_3)

        # Định dạng cột
        self.assertEqual(ws["H2"].number_format, "#,##0")
        self.assertEqual(ws["H3"].number_format, "#,##0")
        for coordinate in ("B2", "C2", "D2", "E2", "F2", "C3", "D3", "E3"):
            self.assertEqual(ws[coordinate].number_format, "@", f"{coordinate} nên là định dạng văn bản")
        self.assertEqual(ws["C2"].data_type, "s")
        self.assertEqual(ws["D2"].data_type, "s")
        self.assertEqual(ws["A2"].data_type, "n")
        self.assertEqual(ws["H2"].data_type, "n")

        # Dòng dữ liệu mới có border/font rõ ràng; ô H20 trang trí sẵn của template không bị xóa.
        self.assertEqual(ws["A2"].border.left.style, "thin")
        self.assertEqual(ws["H2"].border.bottom.style, "thin")
        self.assertEqual(ws["G2"].font.name, "Calibri")
        self.assertEqual(ws["G2"].alignment.horizontal, "left")
        self.assertEqual(ws["A2"].alignment.horizontal, "center")
        self.assertEqual(ws["H2"].alignment.horizontal, "right")
        self.assertTrue(ws["H20"].has_style)
        wb.close()

    def test_leading_zero_invoice_number_is_kept_after_reload(self) -> None:
        template = self.copy_template()
        output = self.tmp_path / "leading_zero.xlsx"
        write_invoices(template, output, [make_invoice(number="00007194", tax="0202244337")])

        wb = load_workbook(output, data_only=True)
        ws = wb["Sheet1"]
        self.assertEqual(ws["C2"].value, "00007194")
        self.assertEqual(ws["E2"].value, "0202244337")
        self.assertEqual(ws["C2"].data_type, "s")
        self.assertEqual(len(ws["C2"].value), 8)
        wb.close()

    def test_appends_after_existing_rows_without_overwriting(self) -> None:
        template = self.copy_template()
        first_output = self.tmp_path / "first.xlsx"
        write_invoices(
            template,
            first_output,
            [
                make_invoice(1, number="00000001", symbol="C26AAA", date="01/12/2026", total=1000),
                make_invoice(2, number="00000002", symbol="C26BBB", date="02/12/2026", total=2000),
            ],
        )

        second_output = self.tmp_path / "second.xlsx"
        summary = write_invoices(
            first_output,
            second_output,
            [
                make_invoice(3, number="00000003", symbol="C26CCC", date="03/12/2026", total=3000),
                make_invoice(4, number="00000004", symbol="C26DDD", date="04/12/2026", total=4000),
            ],
        )
        self.assertEqual(summary.existing_rows, 2)
        self.assertEqual(summary.start_row, 4)
        self.assertEqual(summary.last_row, 5)
        self.assertEqual(summary.first_stt, 3)

        wb = load_workbook(second_output)
        ws = wb["Sheet1"]
        self.assertEqual([ws.cell(row=r, column=1).value for r in range(2, 6)], [1, 2, 3, 4])
        self.assertEqual([ws.cell(row=r, column=3).value for r in range(2, 6)], ["00000001", "00000002", "00000003", "00000004"])
        self.assertEqual([ws.cell(row=r, column=4).value for r in range(2, 6)], ["C26AAA", "C26BBB", "C26CCC", "C26DDD"])
        self.assertEqual([ws.cell(row=r, column=8).value for r in range(2, 6)], [1000, 2000, 3000, 4000])
        # Dòng mới kế thừa định dạng dòng cũ.
        self.assertEqual(ws["H4"].number_format, "#,##0")
        self.assertEqual(ws["C4"].number_format, "@")
        self.assertEqual(ws["A4"].border.left.style, "thin")
        wb.close()

    def test_fills_first_blank_rows_and_never_overwrites_gap_data(self) -> None:
        template = self.copy_template()
        wb = load_workbook(template)
        ws = wb["Sheet1"]
        old_row_2 = [1, "01/01/2026", "OLD00001", "C26OLD", "0100000001", "01GTKT", "CÔNG TY CŨ 1", 111]
        old_row_4 = [7, "02/01/2026", "OLD00002", "C26OLD", "0100000002", "02GTTT", "CÔNG TY CŨ 2", 222]
        for column, value in enumerate(old_row_2, start=1):
            ws.cell(row=2, column=column, value=value)
        for column, value in enumerate(old_row_4, start=1):
            ws.cell(row=4, column=column, value=value)
        wb.save(template)
        wb.close()

        output = self.tmp_path / "gap.xlsx"
        summary = write_invoices(
            template,
            output,
            [
                make_invoice(1, number="NEW00001", symbol="C26NEW", date="10/03/2026", total=333),
                make_invoice(2, number="NEW00002", symbol="C26NEW", date="11/03/2026", total=444),
            ],
        )
        self.assertEqual(summary.existing_rows, 2)
        self.assertEqual(summary.start_row, 3)
        self.assertEqual(summary.last_row, 5)
        self.assertEqual(summary.first_stt, 8)

        wb = load_workbook(output)
        ws = wb["Sheet1"]
        self.assertEqual([ws.cell(row=2, column=c).value for c in range(1, 9)], old_row_2)
        self.assertEqual([ws.cell(row=4, column=c).value for c in range(1, 9)], old_row_4)
        self.assertEqual(ws["A3"].value, 8)
        self.assertEqual(ws["C3"].value, "NEW00001")
        self.assertEqual(ws["F3"].value, "01GTKT")
        self.assertEqual(ws["H3"].value, 333)
        self.assertEqual(ws["A5"].value, 9)
        self.assertEqual(ws["C5"].value, "NEW00002")
        self.assertEqual(ws["H5"].value, 444)
        wb.close()

    def test_stt_continues_from_max_existing_value(self) -> None:
        template = self.copy_template()
        wb = load_workbook(template)
        ws = wb["Sheet1"]
        ws["A2"] = 5
        ws["C2"] = "00000005"
        ws["A3"] = "9"  # STT dạng chuỗi vẫn được nhận diện
        ws["C3"] = "00000009"
        wb.save(template)
        wb.close()

        output = self.tmp_path / "stt.xlsx"
        summary = write_invoices(template, output, [make_invoice(1, number="00000010")])
        self.assertEqual(summary.start_row, 4)
        self.assertEqual(summary.first_stt, 10)
        wb = load_workbook(output)
        self.assertEqual(wb["Sheet1"]["A4"].value, 10)
        wb.close()

    def test_float_total_is_written_as_number_with_thousands_format(self) -> None:
        template = self.copy_template()
        output = self.tmp_path / "float.xlsx"
        write_invoices(template, output, [make_invoice(total=1234567.5)])
        wb = load_workbook(output)
        self.assertEqual(wb["Sheet1"]["H2"].value, 1234567.5)
        self.assertEqual(wb["Sheet1"]["H2"].number_format, "#,##0")
        wb.close()

    def test_refuses_to_overwrite_existing_output_unless_allowed(self) -> None:
        template = self.copy_template()
        output = self.tmp_path / "existing.xlsx"
        write_invoices(template, output, [make_invoice(number="00000001")])
        before = sha256(output)

        with self.assertRaises(OutputWriteError):
            write_invoices(template, output, [make_invoice(number="00000002")])
        self.assertEqual(sha256(output), before)

        write_invoices(template, output, [make_invoice(number="00000002")], overwrite=True)
        wb = load_workbook(output)
        self.assertEqual(wb["Sheet1"]["C2"].value, "00000002")
        wb.close()

    def test_direct_overwrite_of_template_appends_and_keeps_lookup_sheet(self) -> None:
        template = self.copy_template("work_template.xlsx")
        root_before = sha256(ROOT_TEMPLATE)
        original_wb = load_workbook(template)
        original_sheet2 = sheet2_snapshot(original_wb)
        original_wb.close()

        first = write_invoices(template, template, [make_invoice(1, number="00000001")], overwrite=True)
        self.assertEqual(first.start_row, 2)
        second = write_invoices(template, template, [make_invoice(2, number="00000002")], overwrite=True)
        self.assertEqual(second.existing_rows, 1)
        self.assertEqual(second.start_row, 3)
        self.assertEqual(second.first_stt, 2)

        wb = load_workbook(template)
        ws = wb["Sheet1"]
        self.assertEqual([ws.cell(row=r, column=1).value for r in (2, 3)], [1, 2])
        self.assertEqual([ws.cell(row=r, column=3).value for r in (2, 3)], ["00000001", "00000002"])
        self.assertEqual(sheet2_snapshot(wb), original_sheet2)
        wb.close()
        self.assertEqual(sha256(ROOT_TEMPLATE), root_before, "Không được sửa template gốc của dự án")

    def test_template_missing_sheet1_raises_template_error(self) -> None:
        bad = self.tmp_path / "bad_template.xlsx"
        wb = Workbook()
        wb.active.title = "Other"
        wb.save(bad)
        with self.assertRaises(TemplateError) as ctx:
            write_invoices(bad, self.tmp_path / "out.xlsx", [make_invoice()])
        self.assertIn("Sheet1", str(ctx.exception))

    def test_corrupt_or_missing_template_raises_template_error(self) -> None:
        with self.assertRaises(TemplateError):
            write_invoices(self.tmp_path / "missing.xlsx", self.tmp_path / "out.xlsx", [make_invoice()])

        corrupt = self.tmp_path / "corrupt.xlsx"
        corrupt.write_text("not an xlsx file", encoding="utf-8")
        with self.assertRaises(TemplateError):
            write_invoices(corrupt, self.tmp_path / "out.xlsx", [make_invoice()])

    def test_empty_invoice_list_raises_value_error(self) -> None:
        template = self.copy_template()
        with self.assertRaises(ValueError):
            write_invoices(template, self.tmp_path / "out.xlsx", [])

    def test_load_type_catalog_from_sheet2(self) -> None:
        template = self.copy_template()
        catalog = load_type_catalog(template)
        self.assertEqual(resolve_invoice_type("Hóa đơn GTGT", "1", catalog), "01GTKT")
        self.assertEqual(resolve_invoice_type("Hóa đơn bán hàng", "2", catalog), "02GTTT")
        self.assertEqual(resolve_invoice_type("PXK kiêm vận chuyển hàng hóa nội bộ", "3", catalog), "03XKNB")
        self.assertEqual(resolve_invoice_type("PXK gửi bán hàng đại lý", "4", catalog), "04HGDL")

    def test_load_type_catalog_reads_custom_rows_from_sheet2(self) -> None:
        template = self.copy_template()
        wb = load_workbook(template)
        ws2 = wb["Sheet2"]
        ws2["D6"] = "05KHAC"
        ws2["E6"] = "Hóa đơn khác"
        wb.save(template)
        wb.close()

        catalog = load_type_catalog(template)
        self.assertEqual(resolve_invoice_type("Hóa đơn khác", "1", catalog), "05KHAC")

    def test_invalid_template_raises_in_load_type_catalog(self) -> None:
        with self.assertRaises(TemplateError):
            load_type_catalog(self.tmp_path / "missing.xlsx")


if __name__ == "__main__":
    unittest.main()
