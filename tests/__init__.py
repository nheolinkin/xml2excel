"""Bộ kiểm thử cho XML2Excel."""

from __future__ import annotations

import shutil
import sys
import tempfile
import unittest
from pathlib import Path
from xml.sax.saxutils import escape

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

FIXTURES_DIR = Path(__file__).resolve().parent / "fixtures"
ROOT_TEMPLATE = ROOT / "template.xlsx"
SAMPLE_INVOICE_1 = FIXTURES_DIR / "invoice_gtgt_1.xml"
SAMPLE_INVOICE_2 = FIXTURES_DIR / "invoice_gtgt_2.xml"
SAMPLE_PDF_1 = FIXTURES_DIR / "invoice_pdf_misa.pdf"
SAMPLE_PDF_2 = FIXTURES_DIR / "invoice_pdf_easyinvoice.pdf"
SAMPLE_PDF_3PAGES = FIXTURES_DIR / "invoice_pdf_3pages.pdf"
SAMPLE_SCANNED_PDF = FIXTURES_DIR / "scanned_image_only.pdf"
# Fixtures thực tế bổ sung cho v1.3 (ACMAN tách mẫu số/ký hiệu, VNPT chi nhánh/series,
# EasyInvoice số ít chữ số).
SAMPLE_PDF_ACMAN = FIXTURES_DIR / "invoice_pdf_acman_split.pdf"
SAMPLE_PDF_VNPT_BRANCH = FIXTURES_DIR / "invoice_pdf_vnpt_branch.pdf"
SAMPLE_PDF_VNPT_SERIES = FIXTURES_DIR / "invoice_pdf_vnpt_series.pdf"
SAMPLE_PDF_EASYINVOICE_TAP = FIXTURES_DIR / "invoice_pdf_easyinvoice_tap.pdf"
SAMPLE_PDF_EASYINVOICE_TYY = FIXTURES_DIR / "invoice_pdf_easyinvoice_tyy.pdf"


def _tag(name: str, value: object | None, indent: str = "") -> str:
    if value is None:
        return ""
    return f"{indent}<{name}>{escape(str(value))}</{name}>"


def make_invoice_xml(
    *,
    th_don: str | None = "Hóa đơn giá trị gia tăng",
    khmsh_don: str | None = "1",
    khh_don: str | None = "C26TYY",
    sh_don: str | None = "00007194",
    n_lap: str | None = "2026-12-09",
    seller_name: str | None = "CÔNG TY TNHH TM GIA BẢO CHÂU",
    seller_tax: str | None = "0202244337",
    total: str | None = "541020396.000000",
    namespace: str | None = None,
) -> str:
    """Tạo nội dung XML hóa đơn tối giản giống cấu trúc HĐĐT Việt Nam."""
    tt_chung = "".join(
        [
            _tag("PBan", "2.1.0"),
            _tag("THDon", th_don),
            _tag("KHMSHDon", khmsh_don),
            _tag("KHHDon", khh_don),
            _tag("SHDon", sh_don),
            _tag("NLap", n_lap),
        ]
    )
    n_ban = _tag("Ten", seller_name) + _tag("MST", seller_tax)
    t_toan = _tag("TgTCThue", "491836724") + _tag("TgTThue", "49183672") + _tag("TgTTTBSo", total)
    body = (
        "<HDon>"
        f"<DLHDon><TTChung>{tt_chung}</TTChung>"
        f"<NDHDon><NBan>{n_ban}</NBan><TToan>{t_toan}</TToan></NDHDon>"
        "</DLHDon></HDon>"
    )
    if namespace:
        body = body.replace("<HDon>", f'<HDon xmlns="{namespace}">', 1)
    return '<?xml version="1.0" encoding="UTF-8"?>' + body


class TempWorkspaceMixin:
    """Tạo thư mục tạm cho mỗi test và tự dọn dẹp."""

    def setUp(self) -> None:  # noqa: N802
        super().setUp()  # type: ignore[misc]
        self._tmp = tempfile.TemporaryDirectory(prefix="xml2excel_test_")
        self.tmp_path = Path(self._tmp.name)
        self.addCleanup(self._tmp.cleanup)  # type: ignore[attr-defined]

    def copy_template(self, name: str = "template.xlsx", target_dir: Path | None = None) -> Path:
        directory = target_dir or self.tmp_path
        directory.mkdir(parents=True, exist_ok=True)
        target = directory / name
        shutil.copyfile(ROOT_TEMPLATE, target)
        return target

    def write_file(self, relative_path: str, content: str | bytes) -> Path:
        path = self.tmp_path / relative_path
        path.parent.mkdir(parents=True, exist_ok=True)
        if isinstance(content, bytes):
            path.write_bytes(content)
        else:
            path.write_text(content, encoding="utf-8")
        return path


__all__ = [
    "FIXTURES_DIR",
    "ROOT",
    "ROOT_TEMPLATE",
    "SAMPLE_INVOICE_1",
    "SAMPLE_INVOICE_2",
    "SAMPLE_PDF_1",
    "SAMPLE_PDF_2",
    "SAMPLE_PDF_3PAGES",
    "SAMPLE_SCANNED_PDF",
    "SAMPLE_PDF_ACMAN",
    "SAMPLE_PDF_VNPT_BRANCH",
    "SAMPLE_PDF_VNPT_SERIES",
    "SAMPLE_PDF_EASYINVOICE_TAP",
    "SAMPLE_PDF_EASYINVOICE_TYY",
    "TempWorkspaceMixin",
    "make_invoice_xml",
    "unittest",
]
