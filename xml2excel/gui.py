"""Giao diện đồ họa tkinter cho XML2Excel."""

from __future__ import annotations

import os
import queue
import re
import subprocess
import sys
import threading
from datetime import datetime
from pathlib import Path

import tkinter as tk
from tkinter import filedialog, font as tkfont, messagebox, ttk

from . import APP_NAME, __version__
from .extractor import (
    ExtractionError,
    ExtractionRequest,
    ExtractionResult,
    auto_output_filename,
    normalize_output_filename,
    run_extraction,
    unique_output_path,
)
from .paths import (
    default_input_dir,
    default_output_dir,
    default_template_path,
    get_app_dir,
    get_resource_path,
)

# Bảng màu giao diện
COLORS = {
    "bg": "#eef3f8",
    "card": "#ffffff",
    "border": "#d7e1ec",
    "text": "#172033",
    "muted": "#64748b",
    "primary": "#12467b",
    "primary_dark": "#0b335b",
    "primary_light": "#1d5b96",
    "accent": "#1a6fc4",
    "success": "#15803d",
    "warning": "#b45309",
    "error": "#b91c1c",
    "log_bg": "#0b1220",
    "log_text": "#cbd5e1",
    "disabled": "#8ea6bf",
    "footer_bg": "#e6ecf3",
}

LOG_COLORS = {
    "info": "#cbd5e1",
    "success": "#4ade80",
    "warning": "#fbbf24",
    "error": "#f87171",
    "skip": "#94a3b8",
    "session": "#60a5fa",
}

LOG_PREFIX = {
    "info": "···",
    "success": "OK ",
    "warning": "CẢNH BÁO",
    "error": "LỖI",
    "skip": "BỎ QUA",
}

COPYRIGHT_TEXT = "Copyright © 2026 Nguyen Trung Nhan"
CONTACT_EMAIL = "nhannt20@bidv.com.vn"

_AUTO_NAME_RE = re.compile(r"^HoaDon_GTGT_\d{8}_\d{6}(?:_\d+)?\.xlsx$", re.IGNORECASE)


def _enable_dpi_awareness() -> None:
    """Giúp chữ trên màn hình Windows độ phân giải cao (125%, 150%...) sắc nét."""
    if not sys.platform.startswith("win"):
        return
    try:
        import ctypes

        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(1)  # type: ignore[attr-defined]
        except Exception:
            ctypes.windll.user32.SetProcessDPIAware()  # type: ignore[attr-defined]
    except Exception:
        pass


def _open_in_file_manager(folder: Path) -> None:
    """Mở thư mục bằng trình quản lý file mặc định của hệ điều hành."""
    if sys.platform.startswith("win"):
        os.startfile(str(folder))  # type: ignore[attr-defined]
    elif sys.platform == "darwin":
        subprocess.Popen(["open", str(folder)])
    else:
        subprocess.Popen(["xdg-open", str(folder)])


class XML2ExcelApp:
    """Cửa sổ chính của ứng dụng."""

    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self._running = False
        self._queue: queue.Queue = queue.Queue()
        self._poll_after_id: str | None = None
        self._worker: threading.Thread | None = None

        self._setup_window()
        self._setup_fonts()
        self._setup_styles()
        self._create_variables()
        self._build_ui()
        self._bind_events()
        self._sync_controls()
        self._refresh_auto_preview()
        self._append_log("session", "Sẵn sàng. Chọn thư mục chứa file XML/PDF, kiểm tra file mẫu rồi nhấn “Bắt đầu trích xuất”.")

    # ------------------------------------------------------------------
    # Khởi tạo giao diện
    # ------------------------------------------------------------------

    def _setup_window(self) -> None:
        self.root.title(f"{APP_NAME} {__version__} — Trích xuất hóa đơn GTGT XML/PDF → Excel")
        self.root.configure(bg=COLORS["bg"])
        try:
            icon_path = get_resource_path("assets/app.ico")
            if icon_path.exists():
                self.root.iconbitmap(default=str(icon_path))
        except Exception:
            pass

        screen_w = self.root.winfo_screenwidth()
        screen_h = self.root.winfo_screenheight()
        try:
            scale = max(1.0, min(2.0, self.root.winfo_fpixels("1i") / 96.0))
        except Exception:
            scale = 1.0
        width = min(int(980 * scale), screen_w - 60)
        height = min(int(820 * scale), screen_h - 90)
        x = max(0, (screen_w - width) // 2)
        y = max(0, (screen_h - height) // 2 - 10)
        self.root.geometry(f"{width}x{height}+{x}+{y}")
        self.root.minsize(min(int(860 * scale), screen_w - 40), min(int(700 * scale), screen_h - 80))

    def _setup_fonts(self) -> None:
        try:
            available = set(tkfont.families(self.root))
        except Exception:
            available = set()
        family = "Segoe UI"
        if sys.platform.startswith("win") and "Segoe UI" in available:
            family = "Segoe UI"
        else:
            for candidate in ("Segoe UI", "Arial", "DejaVu Sans", "Liberation Sans", "TkDefaultFont"):
                if candidate in available or candidate == "TkDefaultFont":
                    family = candidate
                    break
        mono = "Consolas"
        if mono not in available:
            for candidate in ("Cascadia Mono", "DejaVu Sans Mono", "Liberation Mono", "Courier New"):
                if candidate in available:
                    mono = candidate
                    break
        self.font_family = family
        self.mono_family = mono

        for name in ("TkDefaultFont", "TkTextFont", "TkMenuFont", "TkHeadingFont"):
            try:
                tkfont.nametofont(name).configure(family=family, size=10)
            except Exception:
                pass

    def _setup_styles(self) -> None:
        style = ttk.Style(self.root)
        themes = style.theme_names()
        for theme in ("vista", "clam", "default"):
            if theme in themes:
                try:
                    style.theme_use(theme)
                except Exception:
                    continue
                break
        style.configure("Card.TCheckbutton", background=COLORS["card"], foreground=COLORS["text"], font=(self.font_family, 10))
        style.map(
            "Card.TCheckbutton",
            background=[("active", COLORS["card"])],
            foreground=[("disabled", COLORS["muted"])],
        )
        style.configure("Card.TEntry", fieldbackground="#ffffff")
        style.configure("App.Horizontal.TProgressbar", thickness=16)

    def _create_variables(self) -> None:
        app_dir = get_app_dir()
        input_default = default_input_dir()
        self.input_var = tk.StringVar(value=str(input_default) if input_default else "")
        self.template_var = tk.StringVar(value=str(default_template_path()))
        self.output_var = tk.StringVar(value=str(default_output_dir()))
        self.recursive_var = tk.BooleanVar(value=False)
        self.deduplicate_var = tk.BooleanVar(value=True)
        self.auto_var = tk.BooleanVar(value=True)
        self.overwrite_template_var = tk.BooleanVar(value=False)
        self.name_var = tk.StringVar(value=auto_output_filename())
        self.progress_text = tk.StringVar(value="0/0 file")
        self.status_var = tk.StringVar(value="Sẵn sàng.")
        self._app_dir = app_dir

    def _make_card(self, parent: tk.Misc, row: int, *, expand: bool = False) -> tk.Frame:
        card = tk.Frame(
            parent,
            bg=COLORS["card"],
            highlightbackground=COLORS["border"],
            highlightcolor=COLORS["border"],
            highlightthickness=1,
        )
        parent.grid_rowconfigure(row, weight=1 if expand else 0)
        card.grid(row=row, column=0, sticky="nsew" if expand else "ew", pady=(0, 10))
        return card

    def _section_title(self, parent: tk.Misc, text: str) -> tk.Frame:
        bar = tk.Frame(parent, bg=COLORS["card"])
        accent = tk.Frame(bar, bg=COLORS["accent"], width=4, height=18)
        accent.pack(side="left", padx=(0, 8))
        accent.pack_propagate(False)
        tk.Label(
            bar, text=text, bg=COLORS["card"], fg=COLORS["primary"],
            font=(self.font_family, 10, "bold"), anchor="w",
        ).pack(side="left")
        return bar

    def _field_label(self, parent: tk.Misc, text: str) -> tk.Label:
        return tk.Label(
            parent, text=text, bg=COLORS["card"], fg=COLORS["text"],
            font=(self.font_family, 10), anchor="w",
        )

    def _build_ui(self) -> None:
        self._build_header()
        self._build_footer()

        main = tk.Frame(self.root, bg=COLORS["bg"])
        main.pack(fill="both", expand=True, padx=18, pady=(12, 8))
        main.grid_columnconfigure(0, weight=1)

        self._build_source_card(main, row=0)
        self._build_output_card(main, row=1)
        self._build_action_card(main, row=2)
        self._build_log_card(main, row=3)

    def _build_footer(self) -> None:
        footer = tk.Frame(self.root, bg=COLORS["footer_bg"])
        footer.pack(side="bottom", fill="x")

        tk.Frame(footer, bg=COLORS["border"], height=1).pack(fill="x")

        body = tk.Frame(footer, bg=COLORS["footer_bg"])
        body.pack(fill="x", padx=18, pady=(2, 3))
        body.grid_columnconfigure(0, weight=1)
        body.grid_columnconfigure(1, weight=0)

        tk.Label(
            body, text=COPYRIGHT_TEXT, bg=COLORS["footer_bg"], fg=COLORS["muted"],
            font=(self.font_family, 9), anchor="w",
        ).grid(row=0, column=0, sticky="w")

        self.email_label = tk.Label(
            body, text=f"Email: {CONTACT_EMAIL}", bg=COLORS["footer_bg"], fg=COLORS["muted"],
            font=(self.font_family, 9), anchor="e", cursor="hand2",
        )
        self.email_label.grid(row=0, column=1, sticky="e", padx=(16, 0))
        self.email_label.bind("<Button-1>", self._copy_email)
        self.email_label.bind("<Enter>", lambda _event: self.email_label.configure(fg=COLORS["primary"]))
        self.email_label.bind("<Leave>", lambda _event: self.email_label.configure(fg=COLORS["muted"]))

    def _copy_email(self, _event: tk.Event | None = None) -> None:
        try:
            self.root.clipboard_clear()
            self.root.clipboard_append(CONTACT_EMAIL)
        except tk.TclError:
            return
        self._append_log("session", f"Đã sao chép email vào bộ nhớ tạm: {CONTACT_EMAIL}")
        if not self._running:
            self._set_status(f"Đã sao chép email: {CONTACT_EMAIL}", "info")

    def _build_header(self) -> None:
        header = tk.Frame(self.root, bg=COLORS["primary"])
        header.pack(fill="x")
        inner = tk.Frame(header, bg=COLORS["primary"])
        inner.pack(fill="x", padx=22, pady=14)

        left = tk.Frame(inner, bg=COLORS["primary"])
        left.pack(side="left", fill="x", expand=True)
        tk.Label(
            left, text="XML / PDF  →  Excel Hóa đơn GTGT", bg=COLORS["primary"], fg="#ffffff",
            font=(self.font_family, 18, "bold"), anchor="w",
        ).pack(anchor="w")
        tk.Label(
            left,
            text="Trích xuất hóa đơn điện tử từ file XML và PDF vào biểu mẫu Excel",
            bg=COLORS["primary"], fg="#c9dcf2", font=(self.font_family, 10), anchor="w",
        ).pack(anchor="w", pady=(2, 0))

        badge = tk.Label(
            inner, text=f"{APP_NAME} • v{__version__}", bg=COLORS["primary_light"],
            fg="#ffffff", font=(self.font_family, 9, "bold"), padx=12, pady=6,
        )
        badge.pack(side="right", anchor="center")

    def _build_source_card(self, parent: tk.Misc, row: int) -> None:
        card = self._make_card(parent, row)
        body = tk.Frame(card, bg=COLORS["card"])
        body.pack(fill="x", padx=16, pady=(11, 12))
        body.grid_columnconfigure(1, weight=1)

        self._section_title(body, "1   NGUỒN DỮ LIỆU XML / PDF").grid(
            row=0, column=0, columnspan=4, sticky="w", pady=(0, 8)
        )

        self._field_label(body, "Thư mục Input:").grid(row=1, column=0, sticky="w", padx=(0, 10))
        self.input_entry = ttk.Entry(
            body, textvariable=self.input_var, font=(self.font_family, 10), style="Card.TEntry"
        )
        self.input_entry.grid(row=1, column=1, sticky="ew", ipady=3)
        self.input_btn = ttk.Button(
            body, text="Chọn thư mục...", command=self._browse_input, width=17, takefocus=False
        )
        self.input_btn.grid(row=1, column=2, sticky="ew", padx=(8, 0))
        self.recursive_chk = ttk.Checkbutton(
            body, text="Quét cả thư mục con", variable=self.recursive_var,
            style="Card.TCheckbutton", takefocus=False,
        )
        self.recursive_chk.grid(row=1, column=3, sticky="w", padx=(12, 0))
        self.dedup_chk = ttk.Checkbutton(
            body,
            text="Bỏ qua hóa đơn trùng giữa XML và PDF (ưu tiên giữ bản XML)",
            variable=self.deduplicate_var,
            style="Card.TCheckbutton", takefocus=False,
        )
        self.dedup_chk.grid(row=2, column=0, columnspan=4, sticky="w", pady=(7, 0))

    def _build_output_card(self, parent: tk.Misc, row: int) -> None:
        card = self._make_card(parent, row)
        body = tk.Frame(card, bg=COLORS["card"])
        body.pack(fill="x", padx=16, pady=(11, 12))
        body.grid_columnconfigure(1, weight=1)

        self._section_title(body, "2   MẪU EXCEL & NƠI LƯU KẾT QUẢ").grid(
            row=0, column=0, columnspan=4, sticky="w", pady=(0, 8)
        )

        # Dòng 1: file mẫu
        self._field_label(body, "File Excel mẫu:").grid(row=1, column=0, sticky="w", padx=(0, 10), pady=4)
        self.template_entry = ttk.Entry(
            body, textvariable=self.template_var, font=(self.font_family, 10), style="Card.TEntry"
        )
        self.template_entry.grid(row=1, column=1, sticky="ew", ipady=3, pady=4)
        self.template_btn = ttk.Button(
            body, text="Chọn file...", command=self._browse_template, width=17, takefocus=False
        )
        self.template_btn.grid(row=1, column=2, sticky="ew", padx=(8, 0), pady=4)
        self.template_default_btn = ttk.Button(
            body, text="Dùng mặc định", command=self._use_default_template, width=17, takefocus=False
        )
        self.template_default_btn.grid(row=1, column=3, sticky="ew", padx=(8, 0), pady=4)

        # Dòng 2: thư mục output
        self._field_label(body, "Thư mục Output:").grid(row=2, column=0, sticky="w", padx=(0, 10), pady=4)
        self.output_entry = ttk.Entry(
            body, textvariable=self.output_var, font=(self.font_family, 10), style="Card.TEntry"
        )
        self.output_entry.grid(row=2, column=1, sticky="ew", ipady=3, pady=4)
        self.output_btn = ttk.Button(
            body, text="Chọn thư mục...", command=self._browse_output, width=17, takefocus=False
        )
        self.output_btn.grid(row=2, column=2, sticky="ew", padx=(8, 0), pady=4)
        self.open_output_btn = ttk.Button(
            body, text="Mở thư mục Output", command=self._open_output_folder, width=17, takefocus=False
        )
        self.open_output_btn.grid(row=2, column=3, sticky="ew", padx=(8, 0), pady=4)

        # Dòng 3: tùy chọn
        options = tk.Frame(body, bg=COLORS["card"])
        options.grid(row=3, column=1, columnspan=3, sticky="w", pady=(4, 2))
        self.auto_chk = ttk.Checkbutton(
            options, text="Tự đặt tên file theo thời gian", variable=self.auto_var,
            command=self._on_auto_toggle, style="Card.TCheckbutton", takefocus=False,
        )
        self.auto_chk.pack(side="left")
        self.overwrite_template_chk = ttk.Checkbutton(
            options, text="Ghi đè trực tiếp vào file mẫu (không tạo file mới)",
            variable=self.overwrite_template_var, command=self._on_overwrite_template_toggle,
            style="Card.TCheckbutton", takefocus=False,
        )
        self.overwrite_template_chk.pack(side="left", padx=(26, 0))

        # Dòng 4: tên file kết quả
        self._field_label(body, "Tên file kết quả:").grid(row=4, column=0, sticky="w", padx=(0, 10), pady=(3, 0))
        self.name_entry = ttk.Entry(body, textvariable=self.name_var, font=(self.font_family, 10), style="Card.TEntry")
        self.name_entry.grid(row=4, column=1, sticky="ew", ipady=3, pady=(3, 0))
        self.name_hint = tk.Label(
            body, text="Tự thêm .xlsx nếu thiếu  •  Mặc định: HoaDon_GTGT_YYYYMMDD_HHMMSS.xlsx",
            bg=COLORS["card"], fg=COLORS["muted"], font=(self.font_family, 9), anchor="w",
        )
        self.name_hint.grid(row=4, column=2, columnspan=2, sticky="w", padx=(8, 0), pady=(3, 0))

    def _build_action_card(self, parent: tk.Misc, row: int) -> None:
        card = self._make_card(parent, row)
        body = tk.Frame(card, bg=COLORS["card"])
        body.pack(fill="x", padx=16, pady=12)
        body.grid_columnconfigure(1, weight=1)

        self.start_btn = tk.Button(
            body,
            text="▶   Bắt đầu trích xuất",
            command=self._start_extraction,
            bg=COLORS["primary"],
            fg="#ffffff",
            activebackground=COLORS["primary_dark"],
            activeforeground="#ffffff",
            disabledforeground="#e4edf8",
            relief="flat",
            bd=0,
            highlightthickness=0,
            padx=22,
            pady=10,
            font=(self.font_family, 11, "bold"),
            cursor="hand2",
            takefocus=True,
        )
        self.start_btn.grid(row=0, column=0, sticky="w")

        self.progress_bar = ttk.Progressbar(
            body, mode="determinate", maximum=100, value=0,
            style="App.Horizontal.TProgressbar",
        )
        self.progress_bar.grid(row=0, column=1, sticky="ew", padx=(16, 12))
        tk.Label(
            body, textvariable=self.progress_text, bg=COLORS["card"], fg=COLORS["muted"],
            font=(self.font_family, 9), width=11, anchor="e",
        ).grid(row=0, column=2, sticky="e")

        self.status_label = tk.Label(
            body, textvariable=self.status_var, bg=COLORS["card"], fg=COLORS["muted"],
            font=(self.font_family, 10), anchor="w", justify="left", wraplength=860,
        )
        self.status_label.grid(row=1, column=0, columnspan=3, sticky="ew", pady=(9, 0))
        body.bind("<Configure>", self._on_action_card_resize)

    def _build_log_card(self, parent: tk.Misc, row: int) -> None:
        card = self._make_card(parent, row, expand=True)
        body = tk.Frame(card, bg=COLORS["card"])
        body.pack(fill="both", expand=True, padx=16, pady=(11, 12))

        top = tk.Frame(body, bg=COLORS["card"])
        top.pack(fill="x", pady=(0, 7))
        self._section_title(top, "3   NHẬT KÝ XỬ LÝ").pack(side="left")
        self.clear_log_btn = ttk.Button(
            top, text="Xóa nhật ký", command=self._clear_log, width=13, takefocus=False
        )
        self.clear_log_btn.pack(side="right")

        log_border = tk.Frame(body, bg="#1e293b", highlightbackground="#1e293b", highlightthickness=1)
        log_border.pack(fill="both", expand=True)
        log_border.grid_rowconfigure(0, weight=1)
        log_border.grid_columnconfigure(0, weight=1)

        self.log_text = tk.Text(
            log_border,
            height=9,
            bg=COLORS["log_bg"],
            fg=COLORS["log_text"],
            insertbackground="#ffffff",
            selectbackground="#1e40af",
            relief="flat",
            bd=0,
            highlightthickness=0,
            wrap="word",
            font=(self.mono_family, 9),
            padx=10,
            pady=8,
            spacing1=1,
            spacing3=2,
            state="disabled",
        )
        self.log_text.grid(row=0, column=0, sticky="nsew")
        self.log_scroll = ttk.Scrollbar(log_border, orient="vertical", command=self.log_text.yview)
        self.log_scroll.grid(row=0, column=1, sticky="ns")
        self.log_text.configure(yscrollcommand=self.log_scroll.set)
        for tag, color in LOG_COLORS.items():
            self.log_text.tag_configure(tag, foreground=color)
        self.log_text.tag_configure("session", foreground=LOG_COLORS["session"], font=(self.mono_family, 9, "bold"))

    # ------------------------------------------------------------------
    # Sự kiện & trạng thái điều khiển
    # ------------------------------------------------------------------

    def _bind_events(self) -> None:
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)
        self.root.bind("<Control-Return>", lambda _event: self._start_extraction())
        self.root.bind("<F5>", lambda _event: self._start_extraction())
        self.output_entry.bind("<FocusOut>", lambda _event: self._refresh_auto_preview())
        self.start_btn.bind("<Return>", lambda _event: self._start_extraction())

    def _on_action_card_resize(self, event: tk.Event) -> None:
        try:
            self.status_label.configure(wraplength=max(300, event.width - 8))
        except Exception:
            pass

    def _on_auto_toggle(self) -> None:
        if self.auto_var.get():
            self._refresh_auto_preview()
        elif _AUTO_NAME_RE.match(self.name_var.get().strip()):
            self.name_var.set("HoaDon_GTGT.xlsx")
        self._sync_controls()
        if not self.auto_var.get() and not self.overwrite_template_var.get():
            self.root.after_idle(self._focus_name_entry)

    def _focus_name_entry(self) -> None:
        try:
            self.name_entry.focus_set()
            self.name_entry.selection_range(0, tk.END)
            self.name_entry.icursor(tk.END)
        except Exception:
            pass

    def _on_overwrite_template_toggle(self) -> None:
        if self.overwrite_template_var.get():
            self._append_log(
                "session",
                "Đã bật “Ghi đè trực tiếp vào file mẫu”: kết quả sẽ được ghi vào chính file mẫu, "
                "không tạo file mới trong thư mục Output.",
            )
        else:
            self._append_log("session", "Đã tắt “Ghi đè trực tiếp vào file mẫu”: kết quả sẽ được lưu thành file mới.")
            self._refresh_auto_preview()
        self._sync_controls()

    def _refresh_auto_preview(self) -> None:
        if not self.auto_var.get() or self.overwrite_template_var.get():
            return
        try:
            out_text = self.output_var.get().strip()
            if out_text:
                preview = unique_output_path(Path(out_text).expanduser()).name
            else:
                preview = auto_output_filename()
            self.name_var.set(preview)
        except Exception:
            try:
                self.name_var.set(auto_output_filename())
            except Exception:
                pass

    def _sync_controls(self) -> None:
        idle = not self._running
        overwrite_tpl = self.overwrite_template_var.get()
        auto = self.auto_var.get()

        def set_state(widget: ttk.Widget, enabled: bool) -> None:
            try:
                widget.state(["!disabled"] if enabled else ["disabled"])
            except Exception:
                pass

        # Các điều khiển luôn bị khóa khi đang chạy.
        for widget in (
            self.input_entry, self.input_btn, self.recursive_chk, self.dedup_chk,
            self.template_entry, self.template_btn, self.template_default_btn,
            self.overwrite_template_chk, self.clear_log_btn,
        ):
            set_state(widget, idle)

        # Thư mục Output & tùy chọn tự đặt tên không áp dụng khi ghi đè file mẫu.
        output_enabled = idle and not overwrite_tpl
        set_state(self.output_entry, output_enabled)
        set_state(self.output_btn, output_enabled)
        set_state(self.auto_chk, output_enabled)
        set_state(self.name_entry, output_enabled and not auto)

        try:
            self.open_output_btn.state(["!disabled"])
        except Exception:
            pass

        if idle:
            self.start_btn.config(state=tk.NORMAL, bg=COLORS["primary"], cursor="hand2")
        else:
            self.start_btn.config(state=tk.DISABLED, bg=COLORS["disabled"], cursor="arrow")

    def _set_status(self, text: str, kind: str = "info") -> None:
        color = {
            "info": COLORS["muted"],
            "busy": COLORS["primary"],
            "success": COLORS["success"],
            "warning": COLORS["warning"],
            "error": COLORS["error"],
        }.get(kind, COLORS["text"])
        self.status_var.set(text)
        try:
            self.status_label.configure(fg=color)
        except Exception:
            pass

    # ------------------------------------------------------------------
    # Nhật ký
    # ------------------------------------------------------------------

    def _append_log(self, tag: str, text: str) -> None:
        try:
            self.log_text.configure(state="normal")
            if self.log_text.index("end-1c") != "1.0":
                self.log_text.insert("end", "\n")
            self.log_text.insert("end", text, tag)
            self.log_text.see("end")
            self.log_text.configure(state="disabled")
        except Exception:
            pass

    def _append_engine_log(self, level: str, message: str) -> None:
        tag = level if level in LOG_COLORS else "info"
        prefix = LOG_PREFIX.get(level, "···")
        stamp = datetime.now().strftime("%H:%M:%S")
        self._append_log(tag, f"[{stamp}] [{prefix}] {message}")

    def _append_session(self, text: str) -> None:
        self._append_log("session", f"──── {text} ────")

    def _clear_log(self) -> None:
        if self._running:
            return
        try:
            self.log_text.configure(state="normal")
            self.log_text.delete("1.0", "end")
            self.log_text.configure(state="disabled")
        except Exception:
            pass
        self._append_log("session", "Đã xóa nhật ký. Sẵn sàng cho phiên trích xuất mới.")

    # ------------------------------------------------------------------
    # Chọn đường dẫn
    # ------------------------------------------------------------------

    def _initial_dir_for(self, text_value: str, fallback: Path | None = None) -> str:
        text_value = text_value.strip()
        if text_value:
            candidate = Path(text_value).expanduser()
            if candidate.is_dir():
                return str(candidate)
            if candidate.parent.is_dir():
                return str(candidate.parent)
        if fallback is not None and fallback.is_dir():
            return str(fallback)
        return str(self._app_dir)

    def _browse_input(self) -> None:
        initial = self.input_var.get().strip()
        initial_dir = initial if initial and Path(initial).expanduser().is_dir() else str(self._app_dir)
        selected = filedialog.askdirectory(title="Chọn thư mục chứa file XML / PDF", initialdir=initial_dir, mustexist=True)
        if selected:
            self.input_var.set(str(Path(selected)))

    def _browse_template(self) -> None:
        initial_dir = self._initial_dir_for(self.template_var.get())
        selected = filedialog.askopenfilename(
            title="Chọn file Excel mẫu",
            initialdir=initial_dir,
            filetypes=[("Excel Workbook", "*.xlsx"), ("Tất cả các file", "*.*")],
        )
        if selected:
            self.template_var.set(str(Path(selected)))

    def _use_default_template(self) -> None:
        path = default_template_path()
        self.template_var.set(str(path))
        if not path.is_file():
            messagebox.showwarning(
                "Không tìm thấy template.xlsx",
                f"Không tìm thấy file mẫu mặc định:\n{path}\n\n"
                "Hãy đặt template.xlsx cạnh file XML2Excel.exe hoặc chọn file mẫu khác.",
                parent=self.root,
            )

    def _browse_output(self) -> None:
        initial_dir = self._initial_dir_for(self.output_var.get(), fallback=self._app_dir)
        selected = filedialog.askdirectory(title="Chọn thư mục lưu kết quả", initialdir=initial_dir, mustexist=False)
        if selected:
            self.output_var.set(str(Path(selected)))
            self._refresh_auto_preview()

    def _effective_output_dir(self) -> Path | None:
        if self.overwrite_template_var.get():
            template_text = self.template_var.get().strip()
            if not template_text:
                return None
            return Path(template_text).expanduser().parent
        output_text = self.output_var.get().strip()
        if not output_text:
            return None
        return Path(output_text).expanduser()

    def _open_output_folder(self) -> None:
        folder = self._effective_output_dir()
        if folder is None:
            messagebox.showwarning(
                "Chưa có thư mục Output",
                "Vui lòng chọn thư mục Output (hoặc file mẫu) trước khi mở.",
                parent=self.root,
            )
            return
        if not folder.exists():
            try:
                folder.mkdir(parents=True, exist_ok=True)
            except OSError as exc:
                messagebox.showerror(
                    "Không thể tạo thư mục Output",
                    f"Không thể tạo thư mục:\n{folder}\n\n{exc}",
                    parent=self.root,
                )
                return
        if not folder.is_dir():
            messagebox.showerror(
                "Đường dẫn không hợp lệ",
                f"Đường dẫn sau không phải là thư mục:\n{folder}",
                parent=self.root,
            )
            return
        try:
            _open_in_file_manager(folder)
        except Exception as exc:
            messagebox.showerror(
                "Không thể mở thư mục",
                f"Không thể mở thư mục:\n{folder}\n\n{exc}",
                parent=self.root,
            )

    # ------------------------------------------------------------------
    # Bắt đầu / theo dõi tiến trình
    # ------------------------------------------------------------------

    def _start_extraction(self) -> None:
        if self._running:
            return

        input_text = self.input_var.get().strip()
        template_text = self.template_var.get().strip()
        if not input_text:
            messagebox.showwarning("Thiếu thư mục Input", "Vui lòng chọn thư mục chứa các file XML/PDF.", parent=self.root)
            self.input_entry.focus_set()
            return
        input_dir = Path(input_text).expanduser()
        if not input_dir.exists() or not input_dir.is_dir():
            messagebox.showerror(
                "Thư mục Input không hợp lệ",
                f"Không tìm thấy thư mục Input:\n{input_dir}\n\nVui lòng chọn lại.",
                parent=self.root,
            )
            return

        if not template_text:
            messagebox.showwarning("Thiếu file mẫu", "Vui lòng chọn file Excel mẫu (template.xlsx).", parent=self.root)
            self.template_entry.focus_set()
            return
        template_path = Path(template_text).expanduser()
        if not template_path.exists() or not template_path.is_file():
            messagebox.showerror(
                "File mẫu không hợp lệ",
                f"Không tìm thấy file Excel mẫu:\n{template_path}\n\nVui lòng chọn lại.",
                parent=self.root,
            )
            return

        overwrite_tpl = self.overwrite_template_var.get()
        auto = self.auto_var.get()
        output_dir: Path | None = None
        output_name: str | None = None
        overwrite_existing = False

        if overwrite_tpl:
            confirmed = messagebox.askyesno(
                "Xác nhận ghi đè file mẫu",
                "Ứng dụng sẽ ghi trực tiếp vào file mẫu:\n"
                f"{template_path}\n\n"
                "Dữ liệu cũ trong Sheet1 (nếu có) được giữ nguyên và ghi tiếp vào dòng trống. "
                "File mẫu sẽ bị thay đổi và không có file kết quả mới được tạo.\n\nTiếp tục?",
                parent=self.root,
            )
            if not confirmed:
                return
        else:
            output_text = self.output_var.get().strip()
            if not output_text:
                messagebox.showwarning(
                    "Thiếu thư mục Output", "Vui lòng chọn thư mục lưu file Excel kết quả.", parent=self.root
                )
                self.output_entry.focus_set()
                return
            output_dir = Path(output_text).expanduser()
            if output_dir.exists() and not output_dir.is_dir():
                messagebox.showerror(
                    "Thư mục Output không hợp lệ",
                    f"Đường dẫn Output đang là một file, không phải thư mục:\n{output_dir}",
                    parent=self.root,
                )
                return
            if not auto:
                try:
                    output_name = normalize_output_filename(self.name_var.get())
                except ExtractionError as exc:
                    messagebox.showerror("Tên file kết quả không hợp lệ", str(exc), parent=self.root)
                    self._focus_name_entry()
                    return
                self.name_var.set(output_name)
                candidate = output_dir / output_name
                if candidate.exists() and candidate.is_file():
                    if not messagebox.askyesno(
                        "Ghi đè file kết quả?",
                        f"File kết quả sau đã tồn tại:\n{candidate}\n\nBạn có muốn ghi đè không?",
                        parent=self.root,
                    ):
                        return
                    overwrite_existing = True

        request = ExtractionRequest(
            input_dir=input_dir,
            template_path=template_path,
            output_dir=output_dir,
            output_name=output_name,
            recursive=self.recursive_var.get(),
            overwrite_template=overwrite_tpl,
            overwrite_existing=overwrite_existing,
            deduplicate=self.deduplicate_var.get(),
        )

        self._running = True
        self._queue = queue.Queue()
        self.progress_bar.config(maximum=100, value=0)
        self.progress_text.set("0/0 file")
        self._set_status("Đang chuẩn bị trích xuất...", "busy")
        self._sync_controls()

        now_text = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
        detail = "ghi đè file mẫu" if overwrite_tpl else ("tự đặt tên" if auto else f"tên file: {output_name}")
        dedup_detail = "bỏ qua trùng: bật" if self.deduplicate_var.get() else "bỏ qua trùng: tắt"
        self._append_session(f"Bắt đầu trích xuất lúc {now_text} ({detail}; {dedup_detail})")

        self._worker = threading.Thread(target=self._worker_main, args=(request,), daemon=True)
        self._worker.start()
        self._poll_after_id = self.root.after(60, self._poll_queue)

    def _worker_main(self, request: ExtractionRequest) -> None:
        try:
            result = run_extraction(request, on_event=self._queue.put)
        except ExtractionError as exc:
            self._queue.put({"type": "fatal", "message": str(exc)})
        except Exception as exc:  # phòng trường hợp lỗi ngoài dự kiến
            self._queue.put({"type": "fatal", "message": f"Lỗi không mong đợi: {type(exc).__name__}: {exc}"})
        else:
            self._queue.put({"type": "done", "result": result})

    def _poll_queue(self) -> None:
        self._poll_after_id = None
        try:
            while True:
                event = self._queue.get_nowait()
                self._handle_event(event)
                if not self._running:
                    return
        except queue.Empty:
            pass
        except Exception as exc:
            self._handle_event({"type": "fatal", "message": f"Lỗi hiển thị kết quả: {exc}"})
            return
        if self._running:
            self._poll_after_id = self.root.after(60, self._poll_queue)

    def _handle_event(self, event: dict) -> None:
        event_type = event.get("type")
        if event_type == "log":
            self._append_engine_log(str(event.get("level", "info")), str(event.get("message", "")))
        elif event_type == "progress":
            total = max(1, int(event.get("total", 0) or 0))
            current = int(event.get("current", 0) or 0)
            index = int(event.get("index", current) or current)
            self.progress_bar.config(maximum=total, value=current)
            self.progress_text.set(f"{current}/{total} file")
            if 0 < index <= total:
                self._set_status(f"Đang xử lý file {index}/{total}...", "busy")
        elif event_type == "done":
            self._finish_with_result(event["result"])
        elif event_type == "fatal":
            self._finish_with_fatal(str(event.get("message", "Lỗi không xác định")))

    def _end_run(self) -> None:
        self._running = False
        if self._poll_after_id is not None:
            try:
                self.root.after_cancel(self._poll_after_id)
            except Exception:
                pass
            self._poll_after_id = None
        self._sync_controls()
        self._refresh_auto_preview()

    def _finish_with_result(self, result: ExtractionResult) -> None:
        self._end_run()

        if result.output_path is None:
            self.progress_bar.config(value=0)
            self._set_status("Không có hóa đơn hợp lệ để ghi. Chưa tạo file kết quả.", "warning")
            if result.total_files == 0:
                text = (
                    "Không tìm thấy file .xml hoặc .pdf nào trong thư mục Input"
                    + (" (đã quét cả thư mục con)." if self.recursive_var.get() else ".")
                    + "\n\nHãy kiểm tra lại thư mục Input hoặc bật tùy chọn quét thư mục con."
                )
            else:
                text = (
                    f"Đã kiểm tra {result.total_files} file nhưng không có hóa đơn hợp lệ nào để ghi.\n\n"
                    f"XML đọc được: {result.xml_parsed_files}/{result.xml_files}\n"
                    f"PDF đọc được: {result.pdf_parsed_files}/{result.pdf_files}\n"
                    f"Bỏ qua do trùng: {result.duplicate_files} file\n"
                    f"Bỏ qua không phải hóa đơn: {result.skipped_files} file\n"
                    f"Lỗi: {result.error_files} file\n\n"
                    "Xem chi tiết trong khung Nhật ký xử lý."
                )
            messagebox.showwarning("Không có dữ liệu để ghi", text, parent=self.root)
            return

        self.progress_bar.config(maximum=max(1, result.total_files), value=max(1, result.total_files))
        self.progress_text.set(f"{result.total_files}/{result.total_files} file")

        issue_count = result.skipped_files + result.error_files
        status = (
            f"Hoàn tất: đã ghi {result.written} hóa đơn vào “{result.output_path.name}”"
            f" (XML: {result.xml_parsed_files}, PDF: {result.pdf_parsed_files},"
            f" bỏ qua trùng: {result.duplicate_files}, bỏ qua khác: {result.skipped_files},"
            f" lỗi: {result.error_files})."
        )
        self._set_status(status, "success" if issue_count == 0 else "warning")

        lines = [
            f"Đã ghi {result.written} hóa đơn vào file:",
            str(result.output_path),
            "",
            f"XML đọc được: {result.xml_parsed_files}/{result.xml_files}",
            f"PDF đọc được: {result.pdf_parsed_files}/{result.pdf_files}",
            f"Bỏ qua do trùng: {result.duplicate_files} file",
            f"File hợp lệ: {result.parsed_files}/{result.total_files}",
        ]
        if result.existing_rows:
            lines.append(f"Giữ nguyên {result.existing_rows} dòng dữ liệu cũ trong Sheet1")
        if issue_count:
            lines.append(
                f"Bỏ qua không phải hóa đơn: {result.skipped_files} file  •  "
                f"Lỗi: {result.error_files} file (xem Nhật ký xử lý)"
            )
        lines.extend(["", "Nhấn “Mở thư mục Output” để xem file kết quả."])
        message = "\n".join(lines)
        if issue_count:
            messagebox.showwarning("Hoàn tất (có file bị bỏ qua hoặc lỗi)", message, parent=self.root)
        else:
            messagebox.showinfo("Hoàn tất", message, parent=self.root)

    def _finish_with_fatal(self, message: str) -> None:
        self._append_engine_log("error", message)
        self._end_run()
        self._set_status(f"Lỗi: {message}", "error")
        messagebox.showerror("Không thể hoàn tất", message, parent=self.root)

    def _on_close(self) -> None:
        if self._running:
            if not messagebox.askyesno(
                "Đang trích xuất",
                "Ứng dụng đang xử lý dữ liệu. Nếu thoát bây giờ, phiên trích xuất hiện tại có thể không hoàn tất.\n\n"
                "Bạn vẫn muốn thoát?",
                parent=self.root,
            ):
                return
            if self._poll_after_id is not None:
                try:
                    self.root.after_cancel(self._poll_after_id)
                except Exception:
                    pass
        self.root.destroy()


def main() -> int:
    """Khởi chạy giao diện; trả về mã thoát tiến trình."""
    _enable_dpi_awareness()
    try:
        root = tk.Tk()
    except tk.TclError as exc:
        # Trường hợp không có màn hình (khi chạy thử trong môi trường không giao diện).
        try:
            sys.stderr.write(f"Không thể khởi tạo giao diện: {exc}\n")
        except Exception:
            pass
        return 1
    app = XML2ExcelApp(root)
    root.after(150, app.start_btn.focus_set)
    root.mainloop()
    return 0
