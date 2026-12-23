"""Kiểm thử chế độ dòng lệnh và báo cáo JSON."""

from __future__ import annotations

import contextlib
import io
import json
import shutil
import unittest
from pathlib import Path

from tests import (
    SAMPLE_INVOICE_1,
    SAMPLE_INVOICE_2,
    SAMPLE_PDF_1,
    SAMPLE_PDF_2,
    SAMPLE_SCANNED_PDF,
    TempWorkspaceMixin,
)
from xml2excel.cli import main


class CliTests(TempWorkspaceMixin, unittest.TestCase):
    def _input_dir(self) -> Path:
        input_dir = self.tmp_path / "Input"
        input_dir.mkdir(exist_ok=True)
        shutil.copyfile(SAMPLE_INVOICE_1, input_dir / "a.xml")
        shutil.copyfile(SAMPLE_INVOICE_2, input_dir / "b.xml")
        return input_dir

    def _run(self, argv: list[str]) -> tuple[int, str]:
        stdout = io.StringIO()
        with contextlib.redirect_stdout(stdout):
            code = main(argv)
        return code, stdout.getvalue()

    def test_cli_success_writes_workbook_and_report(self) -> None:
        input_dir = self._input_dir()
        template = self.copy_template()
        output_dir = self.tmp_path / "Output"
        report_path = self.tmp_path / "reports" / "report.json"

        code, stdout = self._run(
            [
                "--input", str(input_dir),
                "--template", str(template),
                "--output-dir", str(output_dir),
                "--name", "ketqua_cli",
                "--report", str(report_path),
            ]
        )
        self.assertEqual(code, 0)
        self.assertIn("[OK]", stdout)
        self.assertIn("Đã ghi 2 hóa đơn", stdout)

        report = json.loads(report_path.read_text(encoding="utf-8"))
        self.assertTrue(report["ok"])
        self.assertEqual(report["written"], 2)
        self.assertEqual(report["parsed_files"], 2)
        self.assertEqual(report["xml_files"], 2)
        self.assertEqual(report["pdf_files"], 0)
        self.assertEqual(report["xml_parsed_files"], 2)
        self.assertEqual(report["pdf_parsed_files"], 0)
        self.assertEqual(report["duplicate_files"], 0)
        self.assertEqual(report["error_files"], 0)
        self.assertEqual(report["skipped_files"], 0)
        self.assertEqual(report["start_row"], 2)
        self.assertEqual(report["last_row"], 3)
        self.assertEqual(Path(report["output_path"]), output_dir.resolve() / "ketqua_cli.xlsx")
        self.assertTrue(Path(report["output_path"]).is_file())
        self.assertGreaterEqual(len(report["logs"]), 6)

    def test_cli_returns_1_when_no_valid_invoice(self) -> None:
        input_dir = self.tmp_path / "Input"
        input_dir.mkdir()
        (input_dir / "broken.xml").write_text("<HDon>", encoding="utf-8")
        template = self.copy_template()
        output_dir = self.tmp_path / "Output"
        report_path = self.tmp_path / "report.json"

        code, stdout = self._run(
            [
                "--input", str(input_dir), "--template", str(template),
                "--output-dir", str(output_dir), "--report", str(report_path),
            ]
        )
        self.assertEqual(code, 1)
        self.assertIn("LỖI", stdout)
        report = json.loads(report_path.read_text(encoding="utf-8"))
        self.assertFalse(report["ok"])
        self.assertIsNone(report["output_path"])
        self.assertEqual(report["error_files"], 1)
        self.assertEqual(report["written"], 0)
        self.assertFalse(output_dir.exists())

    def test_cli_fatal_error_returns_1_and_writes_report(self) -> None:
        template = self.copy_template()
        report_path = self.tmp_path / "fatal.json"
        code, _ = self._run(
            [
                "--input", str(self.tmp_path / "missing"),
                "--template", str(template),
                "--output-dir", str(self.tmp_path / "Output"),
                "--report", str(report_path),
            ]
        )
        self.assertEqual(code, 1)
        report = json.loads(report_path.read_text(encoding="utf-8"))
        self.assertFalse(report["ok"])
        self.assertIn("Input", report["error"])

    def test_cli_custom_name_requires_force_to_overwrite(self) -> None:
        input_dir = self._input_dir()
        template = self.copy_template()
        output_dir = self.tmp_path / "Output"
        base_args = [
            "--input", str(input_dir), "--template", str(template),
            "--output-dir", str(output_dir), "--name", "fixed.xlsx",
        ]
        self.assertEqual(self._run(base_args)[0], 0)

        report_path = self.tmp_path / "conflict.json"
        code, _ = self._run(base_args + ["--report", str(report_path)])
        self.assertEqual(code, 1)
        report = json.loads(report_path.read_text(encoding="utf-8"))
        self.assertIn("đã tồn tại", report["error"])

        self.assertEqual(self._run(base_args + ["--force"])[0], 0)

    def test_cli_overwrite_template_flag(self) -> None:
        input_dir = self._input_dir()
        template = self.copy_template("work_template.xlsx")
        report_path = self.tmp_path / "overwrite.json"
        code, _ = self._run(
            [
                "--input", str(input_dir), "--template", str(template),
                "--overwrite-template", "--report", str(report_path),
            ]
        )
        self.assertEqual(code, 0)
        report = json.loads(report_path.read_text(encoding="utf-8"))
        self.assertEqual(Path(report["output_path"]), template.resolve())
        self.assertEqual(report["written"], 2)


    def test_cli_mixed_xml_pdf_dedup_and_no_dedup_flag(self) -> None:
        input_dir = self.tmp_path / "Input"
        input_dir.mkdir()
        shutil.copyfile(SAMPLE_PDF_1, input_dir / "a_misa.pdf")
        shutil.copyfile(SAMPLE_PDF_2, input_dir / "b_easy.pdf")
        shutil.copyfile(SAMPLE_INVOICE_1, input_dir / "x_misa.xml")
        shutil.copyfile(SAMPLE_INVOICE_2, input_dir / "y_easy.xml")
        template = self.copy_template()
        output_dir = self.tmp_path / "Output"
        report_path = self.tmp_path / "mixed.json"

        code, stdout = self._run(
            [
                "--input", str(input_dir), "--template", str(template),
                "--output-dir", str(output_dir), "--name", "mixed_dedup",
                "--report", str(report_path),
            ]
        )
        self.assertEqual(code, 0)
        self.assertIn("[BỎ QUA]", stdout)
        self.assertIn("trùng", stdout)
        report = json.loads(report_path.read_text(encoding="utf-8"))
        self.assertTrue(report["ok"])
        self.assertEqual(report["total_files"], 4)
        self.assertEqual(report["xml_files"], 2)
        self.assertEqual(report["pdf_files"], 2)
        self.assertEqual(report["xml_parsed_files"], 2)
        self.assertEqual(report["pdf_parsed_files"], 0)
        self.assertEqual(report["duplicate_files"], 2)
        self.assertEqual(report["parsed_files"], 2)
        self.assertEqual(report["written"], 2)
        self.assertEqual(report["error_files"], 0)

        code, _stdout = self._run(
            [
                "--input", str(input_dir), "--template", str(template),
                "--output-dir", str(output_dir), "--name", "mixed_no_dedup",
                "--no-dedup", "--report", str(report_path),
            ]
        )
        self.assertEqual(code, 0)
        report = json.loads(report_path.read_text(encoding="utf-8"))
        self.assertEqual(report["written"], 4)
        self.assertEqual(report["xml_parsed_files"], 2)
        self.assertEqual(report["pdf_parsed_files"], 2)
        self.assertEqual(report["duplicate_files"], 0)

    def test_cli_scanned_pdf_only_returns_1_and_reports_error(self) -> None:
        input_dir = self.tmp_path / "Input"
        input_dir.mkdir()
        shutil.copyfile(SAMPLE_SCANNED_PDF, input_dir / "scan.pdf")
        template = self.copy_template()
        output_dir = self.tmp_path / "Output"
        report_path = self.tmp_path / "scan.json"

        code, stdout = self._run(
            [
                "--input", str(input_dir), "--template", str(template),
                "--output-dir", str(output_dir), "--report", str(report_path),
            ]
        )
        self.assertEqual(code, 1)
        self.assertIn("File PDF dạng ảnh scan hoặc không có lớp văn bản, cần dùng XML hoặc OCR", stdout)
        report = json.loads(report_path.read_text(encoding="utf-8"))
        self.assertFalse(report["ok"])
        self.assertIsNone(report["output_path"])
        self.assertEqual(report["pdf_files"], 1)
        self.assertEqual(report["pdf_parsed_files"], 0)
        self.assertEqual(report["error_files"], 1)
        self.assertEqual(report["written"], 0)
        self.assertFalse(output_dir.exists())


if __name__ == "__main__":
    unittest.main()
