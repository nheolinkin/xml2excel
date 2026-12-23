"""Điểm khởi chạy: mở GUI khi không có tham số, hoặc chạy chế độ dòng lệnh."""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from . import APP_NAME, __version__
from .extractor import (
    ExtractionError,
    ExtractionRequest,
    ExtractionResult,
    LogEntry,
    format_log_line,
    run_extraction,
)
from .paths import default_output_dir, default_template_path


def _safe_print(text: str) -> None:
    """In ra console nếu có (bản PyInstaller --windowed không có stdout)."""
    stream = sys.stdout
    if stream is None:
        return
    try:
        stream.write(text + "\n")
        stream.flush()
    except Exception:
        pass


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="XML2Excel",
        description=(
            "Trích xuất hóa đơn GTGT từ file XML/PDF vào bản sao template.xlsx. "
            "Chạy không kèm tham số để mở giao diện đồ họa."
        ),
    )
    parser.add_argument("--input", "-i", required=True, help="Thư mục chứa các file .xml và .pdf")
    parser.add_argument("--output-dir", "-o", default=None, help="Thư mục lưu file Excel kết quả (mặc định: Output cạnh ứng dụng)")
    parser.add_argument("--template", "-t", default=None, help="File Excel mẫu (mặc định: template.xlsx cạnh ứng dụng)")
    parser.add_argument("--name", "-n", default=None, help="Tên file kết quả (mặc định tự đặt HoaDon_GTGT_YYYYMMDD_HHMMSS.xlsx)")
    parser.add_argument("--recursive", "-r", action="store_true", help="Quét cả các thư mục con")
    parser.add_argument(
        "--no-dedup", "--keep-duplicates",
        dest="deduplicate", action="store_false", default=True,
        help="Không bỏ qua hóa đơn trùng giữa XML và PDF (mặc định: bỏ qua, ưu tiên giữ bản XML)",
    )
    parser.add_argument("--overwrite-template", action="store_true", help="Ghi đè trực tiếp vào file mẫu thay vì tạo file mới")
    parser.add_argument("--force", "-f", action="store_true", help="Cho phép ghi đè file kết quả đã tồn tại (khi dùng --name)")
    parser.add_argument("--report", default=None, help="Ghi báo cáo kết quả dạng JSON vào đường dẫn này")
    parser.add_argument("--version", action="version", version=f"{APP_NAME} {__version__}")
    return parser


def _serialize_result(result: ExtractionResult) -> dict:
    return {
        "ok": result.output_path is not None,
        "output_path": str(result.output_path) if result.output_path else None,
        "template_path": str(result.template_path),
        "total_files": result.total_files,
        "xml_files": result.xml_files,
        "pdf_files": result.pdf_files,
        "parsed_files": result.parsed_files,
        "xml_parsed_files": result.xml_parsed_files,
        "pdf_parsed_files": result.pdf_parsed_files,
        "duplicate_files": result.duplicate_files,
        "skipped_files": result.skipped_files,
        "error_files": result.error_files,
        "written": result.written,
        "start_row": result.start_row,
        "last_row": result.last_row,
        "existing_rows": result.existing_rows,
        "logs": [{"level": entry.level, "message": entry.message} for entry in result.messages],
    }


def _write_report(path_text: str, report: dict) -> None:
    try:
        path = Path(path_text).expanduser()
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    except OSError as exc:
        _safe_print(f"Không thể ghi báo cáo JSON '{path_text}': {exc}")


def launch_gui() -> int:
    try:
        from .gui import main as gui_main
    except Exception as exc:
        _safe_print(f"Không thể khởi động giao diện đồ họa: {exc}")
        return 1
    return gui_main()


def main(argv: list[str] | None = None) -> int:
    args_list = list(sys.argv[1:] if argv is None else argv)

    # Không có tham số -> mở giao diện. Có --gui -> cũng mở giao diện.
    if not args_list or "--gui" in args_list:
        return launch_gui()

    parser = build_parser()
    args = parser.parse_args(args_list)

    template_path = Path(args.template).expanduser() if args.template else default_template_path()
    output_dir: Path | None
    if args.overwrite_template:
        output_dir = None
    elif args.output_dir:
        output_dir = Path(args.output_dir).expanduser()
    else:
        output_dir = default_output_dir()

    request = ExtractionRequest(
        input_dir=Path(args.input).expanduser(),
        template_path=template_path,
        output_dir=output_dir,
        output_name=args.name,
        recursive=args.recursive,
        overwrite_template=args.overwrite_template,
        overwrite_existing=args.force,
        deduplicate=args.deduplicate,
    )

    log_records: list[dict] = []

    def on_event(event: dict) -> None:
        if event.get("type") == "log":
            entry_level = str(event.get("level", "info"))
            message = str(event.get("message", ""))
            log_records.append({"level": entry_level, "message": message})
            _safe_print(format_log_line(LogEntry(entry_level, message)))

    try:
        result = run_extraction(request, on_event=on_event)
    except ExtractionError as exc:
        message = str(exc)
        _safe_print(f"[LỖI] {message}")
        if args.report:
            _write_report(args.report, {"ok": False, "error": message, "logs": log_records})
        return 1
    except Exception as exc:  # pragma: no cover - lưới an toàn cho CLI
        message = f"Lỗi không mong đợi: {type(exc).__name__}: {exc}"
        _safe_print(f"[LỖI] {message}")
        if args.report:
            _write_report(args.report, {"ok": False, "error": message, "logs": log_records})
        return 1

    report = _serialize_result(result)
    if not log_records:
        report["logs"] = [{"level": e.level, "message": e.message} for e in result.messages]
    if args.report:
        _write_report(args.report, report)

    if result.output_path is None:
        return 1
    return 0


if __name__ == "__main__":  # pragma: no cover
    raise SystemExit(main())
