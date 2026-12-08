#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Golden Logistics Tools – Excel & PDF Print V4.2
- Giao diện tối giản hiện đại theo triết lý taste-skill (Light theme, tone-stepped cards, High-DPI).
- Hỗ trợ In 2 mặt (Duplex), Số bản (Copies), Từ khóa trang (all/odd/even), Hướng giấy, Co vừa ngang Excel.
- Xuất PDF trực tiếp (ExportAsFixedFormat) & Gộp 1 PDF tổng, chọn từng file, xem trước, tái sử dụng COM.
"""

from contextlib import nullcontext
import csv
import ctypes
import json
import os
import queue
import sys
import threading
import time
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from app_actions import (
    apply_file_filter,
    apply_selected_preset,
    apply_state,
    clear_folders,
    collect_state,
    delete_preset,
    deselect_all_files,
    get_selected_files,
    on_preset_select,
    open_output_folder,
    open_selected_file_location,
    preview_selected_file,
    refresh_preset_list,
    save_preset,
    save_preset_dialog,
    select_all_files,
    toggle_file_check,
)
from app_utils import (
    EXCEL_EXTS,
    PDF_EXTS,
    WORD_EXTS,
    gather_files,
    parse_date,
    parse_pagespec,
    resolve_pagespec,
)
from print_handlers import (
    OfficeSession,
    PrinterConfigGuard,
    check_printer_duplex,
    cleanup_temp_files,
    excel_export_all_sheets_pages,
    excel_export_first_sheet,
    excel_print_all_sheets_ranges,
    excel_print_first_sheet_ranges,
    merge_collected_pdfs,
    normalize_nup,
    pdf_export,
    pdf_print_ranges,
    word_export_pdf,
    word_print_ranges,
)
from ui_builder import (
    build_header,
    build_settings_panel,
    build_source_panel,
    build_status_strip,
)
from ui_effects import set_button_state, update_pill

APP_TITLE = "Excel & PDF Print V4.2 - Golden Logistics"
CONFIG_FILE = "config.json"
README_FILE = "README_HDSD.txt"
LOGO_PATH_CANDIDATES = [
    "Logo moi 2- size bé.png",
    "Logo moi 1.png",
    "Logo cty.png",
    "logo.png",
    "logo_cty.png",
]
ICON_PATH_CANDIDATES = ["app_icon_v41_modern.ico", "app_icon_v41.ico"]

UI_COLORS = {
    "bg": "#F1F5F9",
    "surface": "#FFFFFF",
    "panel": "#FFFFFF",
    "surface_alt": "#F8FAFC",
    "surface_hover": "#EFF6FF",
    "ink": "#0F172A",
    "text": "#0F172A",
    "ink_secondary": "#334155",
    "muted": "#64748B",
    "hairline": "#E2E8F0",
    "border": "#E2E8F0",
    "accent": "#2563EB",
    "primary": "#2563EB",
    "accent_hover": "#1D4ED8",
    "primary_dark": "#1D4ED8",
    "accent_pressed": "#1E40AF",
    "accent_soft": "#DBEAFE",
    "accent_ink": "#FFFFFF",
    "success": "#16A34A",
    "success_soft": "#DCFCE7",
    "warning": "#D97706",
    "warning_soft": "#FEF3C7",
    "danger": "#DC2626",
    "danger_soft": "#FEE2E2",
}

DUPLEX_OPTIONS = [
    ("1 mặt", "simplex"),
    ("2 mặt — Lật như sách (cạnh dài)", "long"),
    ("2 mặt — Lật lên như lịch (cạnh ngắn)", "short"),
]
DUPLEX_LABEL_TO_VAL = dict(DUPLEX_OPTIONS)
DUPLEX_VAL_TO_LABEL = {v: k for k, v in DUPLEX_OPTIONS}

ORIENT_OPTIONS = [
    ("Theo file gốc", "auto"),
    ("Dọc (Portrait)", "portrait"),
    ("Ngang (Landscape)", "landscape"),
]
ORIENT_LABEL_TO_VAL = dict(ORIENT_OPTIONS)
ORIENT_VAL_TO_LABEL = {v: k for k, v in ORIENT_OPTIONS}


def enable_dpi_awareness():
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


def ensure_readme_exists():
    if os.path.exists(README_FILE):
        return
    content = """\ufeff
==============================
HƯỚNG DẪN SỬ DỤNG
Phiên bản: V4.2
Designer: Hoc HK
==============================
• Chọn trang: hỗ trợ số trang (1,3,5-7) hoặc từ khóa all (tất cả), odd (trang lẻ), even (trang chẵn).
• In 2 mặt: tự kiểm tra máy in hỗ trợ Duplex (lật cạnh dài / cạnh ngắn) và tự khôi phục sau khi in.
• Scope "Tất cả sheet": áp dụng đúng chuỗi trang bạn nhập trên từng sheet Excel.
"""
    with open(README_FILE, "w", encoding="utf-8-sig") as f:
        f.write(content.strip() + "\n")


def load_config():
    try:
        with open(CONFIG_FILE, "r", encoding="utf-8-sig") as f:
            return json.load(f)
    except Exception:
        return {}


def save_config(cfg):
    try:
        with open(CONFIG_FILE, "w", encoding="utf-8-sig") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def try_imports():
    ok = True
    err = ""
    try:
        import pythoncom  # noqa: F401
        import pywintypes  # noqa: F401
        import win32api  # noqa: F401
        import win32com.client  # noqa: F401
        import win32con  # noqa: F401
        import win32event  # noqa: F401
        import win32print  # noqa: F401
        from pypdf import PdfReader, PdfWriter  # noqa: F401
    except Exception as exc:
        ok = False
        err = str(exc)
    return ok, err


def get_printers():
    import win32print

    flags = win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS
    names = []
    try:
        for p in win32print.EnumPrinters(flags):
            name = p[2] if isinstance(p, (list, tuple)) and len(p) > 2 else None
            if name and name not in names:
                names.append(name)
    except Exception:
        pass
    try:
        default = win32print.GetDefaultPrinter()
    except Exception:
        default = names[0] if names else ""
    return names, default


class App(tk.Tk):
    open_output_folder = open_output_folder
    apply_file_filter = apply_file_filter
    toggle_file_check = toggle_file_check
    select_all_files = select_all_files
    deselect_all_files = deselect_all_files
    get_selected_files = get_selected_files
    preview_selected_file = preview_selected_file
    open_selected_file_location = open_selected_file_location
    refresh_preset_list = refresh_preset_list
    on_preset_select = on_preset_select
    collect_state = collect_state
    apply_state = apply_state
    save_preset = save_preset
    save_preset_dialog = save_preset_dialog
    delete_preset = delete_preset
    apply_selected_preset = apply_selected_preset
    clear_folders = clear_folders

    def __init__(self):
        enable_dpi_awareness()
        super().__init__()
        self._ui_alive = True
        self.title(APP_TITLE)

        screen_w = self.winfo_screenwidth()
        screen_h = self.winfo_screenheight()
        init_w = min(1180, max(1000, screen_w - 80))
        init_h = min(780, max(660, screen_h - 80))
        self.geometry(f"{init_w}x{init_h}")
        self.minsize(1000, 660)

        cfg = load_config()
        self.folders = list(cfg.get("folders", []))
        self.extra_files = list(cfg.get("extra_files", []))
        self.unchecked_files = set()
        self.temp_print_files = []

        self.recursive = tk.BooleanVar(value=cfg.get("recursive", True))
        self.pattern = tk.StringVar(value=cfg.get("pattern", "*"))
        self.date_from = tk.StringVar(value=cfg.get("date_from", ""))
        self.date_to = tk.StringVar(value=cfg.get("date_to", ""))

        self.use_excel = tk.BooleanVar(value=cfg.get("use_excel", True))
        self.use_word = tk.BooleanVar(value=cfg.get("use_word", False))
        self.use_pdf = tk.BooleanVar(value=cfg.get("use_pdf", False))

        self.page_spec = tk.StringVar(value=cfg.get("page_spec", "1"))
        self.mode_pdf_export = tk.BooleanVar(value=bool(cfg.get("mode_pdf_export", False)))

        pdf_mode_val = cfg.get("pdf_export_mode")
        if pdf_mode_val not in ("split", "merge_per_file", "merge_all"):
            pdf_mode_val = "merge_per_file" if cfg.get("pdf_merge", True) else "split"
        self.pdf_export_mode = tk.StringVar(value=pdf_mode_val)
        self.pdf_merge = tk.BooleanVar(value=(pdf_mode_val != "split"))
        self.use_direct_pdf = tk.BooleanVar(value=bool(cfg.get("use_direct_pdf", True)))

        self.sheet_scope = tk.StringVar(value=cfg.get("sheet_scope", "first"))
        self.paper_size = tk.StringVar(value=cfg.get("paper_size", "A4"))
        self.pages_per_sheet = tk.IntVar(value=normalize_nup(cfg.get("pages_per_sheet", 1)))
        self.fit_to_width = tk.BooleanVar(value=bool(cfg.get("fit_to_width", False)))
        self.out_dir = tk.StringVar(value=cfg.get("out_dir", ""))

        self.duplex_labels = [x[0] for x in DUPLEX_OPTIONS]
        self.duplex_mode = tk.StringVar(value=cfg.get("duplex_mode", "simplex"))
        self.duplex_label_var = tk.StringVar()

        self.orientation_labels = [x[0] for x in ORIENT_OPTIONS]
        self.orientation = tk.StringVar(value=cfg.get("orientation", "auto"))
        self.orientation_label_var = tk.StringVar()

        try:
            init_copies = max(1, min(99, int(cfg.get("copies", 1))))
        except Exception:
            init_copies = 1
        self.copies = tk.IntVar(value=init_copies)

        try:
            init_delay = max(0.0, min(10.0, float(cfg.get("print_delay", 0.0))))
        except Exception:
            init_delay = 0.0
        self.print_delay = tk.DoubleVar(value=init_delay)

        self._sync_combobox_labels()

        self.enable_logging = tk.BooleanVar(value=cfg.get("enable_logging", True))
        self.log_dir = tk.StringVar(value=cfg.get("log_dir", ""))
        self.search_var = tk.StringVar(value=cfg.get("search_term", ""))
        self.sort_options = ["Tên A→Z", "Tên Z→A", "Ngày sửa mới→cũ", "Ngày sửa cũ→mới"]
        self.sort_var = tk.StringVar(value=cfg.get("sort_mode", self.sort_options[0]))
        self.presets = dict(cfg.get("presets", {}))
        self.preset_name = tk.StringVar(value="")
        self.preset_input = tk.StringVar(value="")

        self.printers, self.default_printer = get_printers()
        sel = cfg.get("selected_printer") or (
            self.default_printer if self.default_printer in self.printers else (self.printers[0] if self.printers else "")
        )
        self.selected_printer = tk.StringVar(value=sel)
        self.printer_supports_duplex = None
        self._duplex_req_id = 0
        self._scan_after_id = None
        self._ui_queue = queue.Queue()
        self._queue_after_id = None

        self.is_running = False
        self.pause_flag = threading.Event()
        self.cancel_flag = threading.Event()
        self.total_files = 0
        self.done_files = 0
        self.current_files = []
        self.filtered_files = []
        self.failed_files = []
        self.last_run_files = []

        self.setup_styles()
        self.build_ui()
        self._drain_ui_queue()
        self.refresh_preset_list()
        self.bind_updates()
        self.scan_files()
        self.check_selected_printer_duplex()
        self.protocol("WM_DELETE_WINDOW", self.on_close)
        ensure_readme_exists()

    def _sync_combobox_labels(self):
        d_val = self.duplex_mode.get()
        if d_val not in DUPLEX_VAL_TO_LABEL:
            d_val = "simplex"
            self.duplex_mode.set(d_val)
        self.duplex_label_var.set(DUPLEX_VAL_TO_LABEL[d_val])

        o_val = self.orientation.get()
        if o_val not in ORIENT_VAL_TO_LABEL:
            o_val = "auto"
            self.orientation.set(o_val)
        self.orientation_label_var.set(ORIENT_VAL_TO_LABEL[o_val])

    def _on_duplex_combo_change(self, _event=None):
        val = DUPLEX_LABEL_TO_VAL.get(self.duplex_label_var.get(), "simplex")
        self.duplex_mode.set(val)
        self.update_summary()

    def _on_orientation_combo_change(self, _event=None):
        val = ORIENT_LABEL_TO_VAL.get(self.orientation_label_var.get(), "auto")
        self.orientation.set(val)
        self.update_summary()

    def _ui_call(self, fn, *args, **kwargs):
        if not getattr(self, "_ui_alive", False):
            return
        if threading.current_thread() is threading.main_thread():
            fn(*args, **kwargs)
        else:
            self._ui_queue.put((fn, args, kwargs))

    def _drain_ui_queue(self):
        if not getattr(self, "_ui_alive", False):
            return
        while True:
            try:
                fn, args, kwargs = self._ui_queue.get_nowait()
            except queue.Empty:
                break
            try:
                fn(*args, **kwargs)
            except Exception:
                pass
        if getattr(self, "_ui_alive", False):
            try:
                self._queue_after_id = self.after(30, self._drain_ui_queue)
            except Exception:
                self._queue_after_id = None

    def resource_path(self, relative_path):
        try:
            base_path = sys._MEIPASS
        except Exception:
            base_path = os.path.abspath(".")
        return os.path.join(base_path, relative_path)

    def setup_styles(self):
        self.colors = UI_COLORS
        c = self.colors
        self.font_title = ("Segoe UI", 14, "bold")
        self.font_subtitle = ("Segoe UI", 9)
        self.font_section = ("Segoe UI", 10, "bold")
        self.font_body = ("Segoe UI", 9)
        self.option_add("*Font", "{Segoe UI} 9")
        self.configure(bg=c["bg"])
        self.set_window_icon()

        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except Exception:
            pass

        style.configure(
            "Modern.TCombobox",
            fieldbackground=c["surface_alt"],
            background=c["surface"],
            foreground=c["ink"],
            bordercolor=c["hairline"],
            lightcolor=c["hairline"],
            darkcolor=c["hairline"],
            arrowcolor=c["ink_secondary"],
            padding=(6, 4),
        )
        style.map(
            "Modern.TCombobox",
            fieldbackground=[("readonly", c["surface_alt"]), ("disabled", c["bg"])],
            foreground=[("disabled", c["muted"])],
        )
        style.configure(
            "TSpinbox",
            fieldbackground=c["surface_alt"],
            background=c["surface"],
            foreground=c["ink"],
            bordercolor=c["hairline"],
            lightcolor=c["hairline"],
            darkcolor=c["hairline"],
            padding=(4, 3),
        )
        style.configure(
            "Modern.Treeview",
            background=c["surface"],
            fieldbackground=c["surface"],
            foreground=c["ink"],
            borderwidth=0,
            rowheight=26,
            font=("Segoe UI", 9),
        )
        style.map(
            "Modern.Treeview",
            background=[("selected", c["accent_soft"])],
            foreground=[("selected", c["ink"])],
        )
        style.configure(
            "Modern.Treeview.Heading",
            background=c["surface_alt"],
            foreground=c["ink_secondary"],
            font=("Segoe UI", 9, "bold"),
            relief="flat",
            borderwidth=0,
            padding=(6, 5),
        )
        style.map(
            "Modern.Treeview.Heading",
            background=[("active", c["hairline"])],
        )
        style.configure(
            "Modern.Horizontal.TProgressbar",
            troughcolor=c["hairline"],
            background=c["accent"],
            borderwidth=0,
            lightcolor=c["accent"],
            darkcolor=c["accent"],
            thickness=8,
        )
        style.configure(
            "Vertical.TScrollbar",
            background=c["hairline"],
            troughcolor=c["surface_alt"],
            bordercolor=c["surface_alt"],
            arrowcolor=c["muted"],
            relief="flat",
        )

    def _load_logo(self):
        self.logo_img = None
        logo_path = None
        for cand in LOGO_PATH_CANDIDATES:
            p = self.resource_path(cand)
            if os.path.exists(p):
                logo_path = p
                break
        if not logo_path:
            for cand in LOGO_PATH_CANDIDATES:
                p = os.path.join(os.getcwd(), cand)
                if os.path.exists(p):
                    logo_path = p
                    break
        if logo_path:
            try:
                orig = tk.PhotoImage(file=logo_path)
                h = orig.height()
                factor = max(1, h // 42)
                self.logo_img = orig.subsample(factor, factor)
            except Exception:
                self.logo_img = None

    def build_ui(self):
        self._load_logo()
        build_header(self, self)
        build_status_strip(self, self)

        paned = tk.PanedWindow(
            self,
            orient="horizontal",
            sashrelief="flat",
            sashwidth=8,
            bg=self.colors["bg"],
            bd=0,
        )
        paned.pack(fill="both", expand=True, padx=14, pady=(0, 12))

        frame_left = tk.Frame(paned, bg=self.colors["bg"])
        paned.add(frame_left, width=520, minsize=400)
        build_source_panel(self, frame_left)

        frame_right = tk.Frame(paned, bg=self.colors["bg"])
        paned.add(frame_right, minsize=460)
        build_settings_panel(self, frame_right)

    def bind_updates(self):
        for v in (
            self.page_spec,
            self.mode_pdf_export,
            self.pdf_export_mode,
            self.selected_printer,
            self.paper_size,
            self.pages_per_sheet,
            self.duplex_mode,
            self.orientation,
            self.copies,
            self.out_dir,
            self.search_var,
            self.sort_var,
        ):
            v.trace_add("write", lambda *_: self.update_summary())

        if hasattr(self, "entry_pages"):
            self.entry_pages.bind("<KeyRelease>", lambda _e: self.update_summary())
        if hasattr(self, "cmb"):
            self.cmb.bind("<<ComboboxSelected>>", self._on_printer_selected)
        if hasattr(self, "duplex_combo"):
            self.duplex_combo.bind("<<ComboboxSelected>>", self._on_duplex_combo_change)
        if hasattr(self, "orientation_combo"):
            self.orientation_combo.bind("<<ComboboxSelected>>", self._on_orientation_combo_change)
        if hasattr(self, "search_entry"):
            self.search_entry.bind("<KeyRelease>", lambda _e: self.apply_file_filter())
        if hasattr(self, "sort_combo"):
            self.sort_combo.bind("<<ComboboxSelected>>", lambda _e: self.apply_file_filter())
        if hasattr(self, "preset_combo"):
            self.preset_combo.bind("<<ComboboxSelected>>", lambda _e: self.on_preset_select())
        if hasattr(self, "file_tree"):
            self.file_tree.bind("<Button-1>", self._on_tree_click)
            self.file_tree.bind("<space>", self._on_tree_space)
            self.file_tree.bind("<Double-1>", self._on_tree_double_click)
            self.file_tree.bind("<Return>", lambda _e: self.preview_selected_file())
            self.file_tree.bind("<Button-3>", self._on_tree_right_click)

    def _on_printer_selected(self, _event=None):
        self.update_summary()
        self.check_selected_printer_duplex()

    def _on_tree_click(self, event):
        region = self.file_tree.identify_region(event.x, event.y)
        col = self.file_tree.identify_column(event.x)
        if region in ("cell", "tree") and col == "#1":
            iid = self.file_tree.identify_row(event.y)
            if iid:
                path = getattr(self, "_tree_item_to_path", {}).get(iid)
                self.toggle_file_check(path)
                return "break"

    def _on_tree_space(self, _event=None):
        sel = self.file_tree.selection()
        if not sel:
            focus_id = self.file_tree.focus()
            if focus_id:
                sel = (focus_id,)
        for iid in sel:
            path = getattr(self, "_tree_item_to_path", {}).get(iid)
            self.toggle_file_check(path)
        return "break"

    def _on_tree_double_click(self, event):
        if self.file_tree.identify_column(event.x) == "#1":
            return
        self.preview_selected_file()

    def _on_tree_right_click(self, event):
        iid = self.file_tree.identify_row(event.y)
        if iid:
            if iid not in self.file_tree.selection():
                self.file_tree.selection_set(iid)
            self.file_tree.focus(iid)
        if hasattr(self, "file_context_menu"):
            try:
                self.file_context_menu.tk_popup(event.x_root, event.y_root)
            finally:
                self.file_context_menu.grab_release()

    def set_window_icon(self):
        for cand in ICON_PATH_CANDIDATES:
            p = self.resource_path(cand)
            if os.path.exists(p):
                try:
                    self.iconbitmap(p)
                    return
                except Exception:
                    pass
        for cand in ICON_PATH_CANDIDATES:
            p = os.path.join(os.getcwd(), cand)
            if os.path.exists(p):
                try:
                    self.iconbitmap(p)
                    return
                except Exception:
                    pass

    def update_summary(self):
        total = len(self.current_files)
        selected = len(self.get_selected_files())
        is_pdf = bool(self.mode_pdf_export.get())
        pages = self.page_spec.get().strip() or "1"
        nup = normalize_nup(self.pages_per_sheet.get())
        nup_part = f" · {nup} trang/mặt" if nup > 1 else ""

        if hasattr(self, "nup_hint_label"):
            if nup == 1:
                self.nup_hint_label.config(text="1 trang / mặt (mặc định)", fg=self.colors["muted"])
            elif not is_pdf and self.duplex_mode.get() != "simplex" and self.printer_supports_duplex is not False:
                self.nup_hint_label.config(
                    text=f"Ghép {nup} trang/mặt → {nup * 2} trang/tờ (2 mặt)",
                    fg=self.colors["accent"],
                )
            else:
                self.nup_hint_label.config(
                    text=f"Ghép {nup} trang lên 1 mặt giấy",
                    fg=self.colors["accent"],
                )

        if is_pdf:
            mode_map = {"split": "Tách trang", "merge_per_file": "Gộp từng file", "merge_all": "Gộp 1 PDF tổng"}
            sub = mode_map.get(self.pdf_export_mode.get(), "Gộp")
            target = self.out_dir.get().strip() or "Chưa chọn thư mục"
            text = (
                f"Đã chọn {selected}/{total} file  •  Xuất PDF ({sub}{nup_part})  •  "
                f"Giấy {self.paper_size.get()}  •  Trang: {pages}  •  Đích: {target}"
            )
        else:
            printer = self.selected_printer.get().strip() or "Chưa chọn máy in"
            duplex_txt = DUPLEX_VAL_TO_LABEL.get(self.duplex_mode.get(), "1 mặt")
            try:
                copies_val = max(1, int(self.copies.get()))
            except Exception:
                copies_val = 1
            text = (
                f"Đã chọn {selected}/{total} file  •  In ({duplex_txt}{nup_part}, {copies_val} bản)  •  "
                f"Giấy {self.paper_size.get()}  •  Trang: {pages}  •  Máy in: {printer}"
            )

        if hasattr(self, "summary_var"):
            self.summary_var.set(text)

    def toggle_logging_fields(self):
        enabled = bool(self.enable_logging.get())
        state = "normal" if enabled else "disabled"
        log_entry = getattr(self, "log_entry", None)
        if log_entry is not None:
            try:
                log_entry.config(state=state)
            except Exception:
                pass
        for attr in ("btn_log_browse", "btn_log_open"):
            w = getattr(self, attr, None)
            if w is not None:
                set_button_state(w, enabled)

    def toggle_pdf_dir(self):
        pdf_mode = bool(self.mode_pdf_export.get())
        if hasattr(self, "print_target_frame") and hasattr(self, "pdf_target_frame"):
            if pdf_mode:
                self.print_target_frame.pack_forget()
                self.pdf_target_frame.pack(fill="x")
            else:
                self.pdf_target_frame.pack_forget()
                self.print_target_frame.pack(fill="x")

        if hasattr(self, "start_btn") and not self.is_running:
            self.start_btn.config(text="Bắt đầu xuất PDF" if pdf_mode else "Bắt đầu in")

        if hasattr(self, "duplex_combo"):
            if pdf_mode or self.printer_supports_duplex is False:
                self.duplex_combo.config(state="disabled")
            else:
                self.duplex_combo.config(state="readonly")

        for attr in ("copies_spin", "delay_spin"):
            w = getattr(self, attr, None)
            if w is not None:
                try:
                    w.config(state=("disabled" if pdf_mode else "normal"))
                except Exception:
                    pass

        self.update_summary()

    def check_selected_printer_duplex(self):
        printer = self.selected_printer.get().strip()
        self._duplex_req_id += 1
        req_id = self._duplex_req_id

        if not hasattr(self, "duplex_badge"):
            return
        if not printer:
            self.printer_supports_duplex = None
            update_pill(self.duplex_badge, "Chưa chọn máy in", self.colors, tone="neutral")
            return

        update_pill(self.duplex_badge, "Đang kiểm tra in 2 mặt...", self.colors, tone="neutral")

        def probe():
            cap = check_printer_duplex(printer)
            self._ui_call(self._apply_duplex_probe, req_id, cap)

        threading.Thread(target=probe, daemon=True).start()

    def _apply_duplex_probe(self, req_id, cap):
        if req_id != self._duplex_req_id or not hasattr(self, "duplex_badge"):
            return
        self.printer_supports_duplex = cap
        if cap is True:
            update_pill(self.duplex_badge, "Hỗ trợ in 2 mặt", self.colors, tone="success")
        elif cap is False:
            update_pill(self.duplex_badge, "Chỉ hỗ trợ 1 mặt", self.colors, tone="warning")
        else:
            update_pill(self.duplex_badge, "Không rõ hỗ trợ 2 mặt", self.colors, tone="neutral")

        if hasattr(self, "duplex_combo"):
            if self.mode_pdf_export.get() or cap is False:
                self.duplex_combo.config(state="disabled")
            else:
                self.duplex_combo.config(state="readonly")

    def open_log_folder(self):
        d = self.log_dir.get().strip() or os.getcwd()
        if os.path.isdir(d):
            os.startfile(d)
        else:
            messagebox.showinfo("Thông tin", "Thư mục log chưa tồn tại hoặc chưa được tạo.")

    def pick_out_dir(self):
        p = filedialog.askdirectory(title="Chọn thư mục lưu PDF")
        if p:
            self.out_dir.set(p)

    def pick_log_dir(self):
        p = filedialog.askdirectory(title="Chọn thư mục log CSV")
        if p:
            self.log_dir.set(p)

    def refresh_source_listbox(self):
        if not hasattr(self, "listbox"):
            return
        self.listbox.delete(0, "end")
        for p in self.folders:
            self.listbox.insert("end", p)
        for p in self.extra_files:
            self.listbox.insert("end", f"[File] {p}")

    def add_folder(self):
        p = filedialog.askdirectory(title="Chọn thư mục chứa file")
        if p:
            p = os.path.normpath(p)
            if p not in self.folders:
                self.folders.append(p)
                self.refresh_source_listbox()
                self.scan_files()

    def add_files(self):
        paths = filedialog.askopenfilenames(
            title="Chọn thêm file lẻ",
            filetypes=[
                ("Tài liệu hỗ trợ", "*.xlsx *.xls *.xlsm *.doc *.docx *.pdf"),
                ("Excel", "*.xlsx *.xls *.xlsm"),
                ("Word", "*.doc *.docx"),
                ("PDF", "*.pdf"),
                ("Tất cả file", "*.*"),
            ],
        )
        added = False
        for p in paths:
            if not p:
                continue
            norm = os.path.normpath(p)
            if norm not in self.extra_files:
                self.extra_files.append(norm)
                added = True
            ext = os.path.splitext(norm)[1].lower()
            if ext in EXCEL_EXTS:
                self.use_excel.set(True)
            elif ext in WORD_EXTS:
                self.use_word.set(True)
            elif ext in PDF_EXTS:
                self.use_pdf.set(True)
        if added:
            self.refresh_source_listbox()
            self.scan_files()

    def _schedule_scan(self, delay_ms=250):
        if getattr(self, "_scan_after_id", None):
            try:
                self.after_cancel(self._scan_after_id)
            except Exception:
                pass
            self._scan_after_id = None
        if getattr(self, "_ui_alive", False):
            self._scan_after_id = self.after(delay_ms, self._run_scheduled_scan)

    def _run_scheduled_scan(self):
        self._scan_after_id = None
        if getattr(self, "_ui_alive", False):
            self.scan_files()

    def remove_selected(self):
        sel = list(self.listbox.curselection())
        sel.reverse()
        for i in sel:
            entry = self.listbox.get(i)
            if entry.startswith("[File] "):
                fpath = entry[len("[File] "):]
                if fpath in self.extra_files:
                    self.extra_files.remove(fpath)
            elif entry in self.folders:
                self.folders.remove(entry)
        self.refresh_source_listbox()
        self.scan_files()

    def refresh_printers(self):
        self.printers, self.default_printer = get_printers()
        self.cmb["values"] = self.printers
        cur = self.selected_printer.get()
        if cur not in self.printers:
            self.selected_printer.set(
                self.default_printer
                if self.default_printer in self.printers
                else (self.printers[0] if self.printers else "")
            )
        self.log("Đã làm mới danh sách máy in.")
        self.update_summary()
        self.check_selected_printer_duplex()

    def scan_files(self):
        dfrom = parse_date(self.date_from.get())
        dto = parse_date(self.date_to.get())
        files = gather_files(
            self.folders,
            self.recursive.get(),
            self.pattern.get(),
            self.use_excel.get(),
            self.use_word.get(),
            self.use_pdf.get(),
            dfrom,
            dto,
            extra_files=self.extra_files,
        )
        self.current_files = files
        current_set = set(files)
        self.unchecked_files = {p for p in self.unchecked_files if p in current_set}
        self.apply_file_filter()
        return self.filtered_files

    def _append_log(self, line, msg):
        if not hasattr(self, "txt"):
            return
        self.txt.insert("end", line)
        if "[ERR]" in msg or "Lỗi" in msg:
            self.txt.tag_add("err", "end-2l", "end-1l")
        elif "[WARN]" in msg or "Cảnh báo" in msg:
            self.txt.tag_add("warn", "end-2l", "end-1l")
        elif "[OK]" in msg:
            self.txt.tag_add("ok", "end-2l", "end-1l")
        else:
            self.txt.tag_add("info", "end-2l", "end-1l")
        self.txt.see("end")

    def log(self, msg):
        line = f"{time.strftime('%Y-%m-%d %H:%M:%S')}  {msg}\n"
        self._ui_call(self._append_log, line, msg)

    def _apply_progress_ui(self):
        if not hasattr(self, "progress"):
            return
        if self.total_files <= 0:
            self.progress["value"] = 0
            self.progress_label.config(text="0% (0/0)")
            return
        v = int(self.done_files * 100 / self.total_files)
        self.progress["maximum"] = 100
        self.progress["value"] = v
        self.progress_label.config(text=f"{v}% ({self.done_files}/{self.total_files})")

    def update_progress(self):
        self._ui_call(self._apply_progress_ui)

    def set_current_file(self, text):
        self._ui_call(
            lambda: hasattr(self, "current_file_label") and self.current_file_label.config(text=text)
        )

    def toggle_pause(self):
        if not self.is_running:
            return
        if not self.pause_flag.is_set():
            self.pause_flag.set()
            self.pause_btn.config(text="Tiếp tục")
            self.log("[WARN] Đã tạm dừng.")
        else:
            self.pause_flag.clear()
            self.pause_btn.config(text="Tạm dừng")
            self.log("[OK] Tiếp tục.")

    def cancel(self):
        if not self.is_running:
            return
        self.cancel_flag.set()
        self.log("[WARN] Đang hủy...")

    def start(self, files_override=None, from_retry=False):
        if self.is_running:
            return
        ok, err = try_imports()
        if not ok:
            messagebox.showerror("Thiếu phụ thuộc", "Hãy cài: pip install pywin32 pypdf\n\n" + err)
            return
        if not from_retry and not self.folders and not self.extra_files:
            messagebox.showwarning("Thiếu nguồn dữ liệu", "Hãy thêm ít nhất một thư mục hoặc file.")
            return

        dfrom = parse_date(self.date_from.get())
        dto = parse_date(self.date_to.get())
        if self.date_from.get().strip() and not dfrom:
            messagebox.showwarning("Ngày không hợp lệ", "Ngày 'từ' phải là YYYY-MM-DD")
            return
        if self.date_to.get().strip() and not dto:
            messagebox.showwarning("Ngày không hợp lệ", "Ngày 'đến' phải là YYYY-MM-DD")
            return

        try:
            copies_val = max(1, min(99, int(self.copies.get())))
        except Exception:
            messagebox.showwarning("Số bản không hợp lệ", "Số bản in phải từ 1 đến 99.")
            return
        try:
            delay_val = max(0.0, min(10.0, float(self.print_delay.get())))
        except Exception:
            messagebox.showwarning("Độ trễ không hợp lệ", "Độ trễ phải từ 0 đến 10 giây.")
            return

        if files_override is not None:
            files = list(files_override)
        else:
            if not self.filtered_files and (self.folders or self.extra_files):
                self.scan_files()
            files = self.get_selected_files()

        if not files:
            messagebox.showinfo(
                "Không có file",
                "Không có file nào được tích chọn hoặc phù hợp bộ lọc hiện tại.",
            )
            return

        mode_pdf = bool(self.mode_pdf_export.get())
        out_dir = self.out_dir.get().strip()
        if mode_pdf and not out_dir:
            messagebox.showwarning("Thiếu thư mục PDF", "Hãy chọn thư mục để lưu PDF.")
            return

        target_paper = self.paper_size.get()
        if not mode_pdf and target_paper == "A5":
            if not messagebox.askyesno(
                "Xác nhận in A5",
                "Bạn đang chọn khổ giấy A5.\nMáy in sẽ được thiết lập tạm thời sang A5.\nBạn có chắc chắn không?",
            ):
                return

        effective_duplex = self.duplex_mode.get()
        if not mode_pdf and effective_duplex != "simplex" and self.printer_supports_duplex is False:
            self.log("[WARN] Máy in không hỗ trợ in 2 mặt — tự động chuyển về 1 mặt.")
            effective_duplex = "simplex"

        page_spec = self.page_spec.get().strip() or "1"
        pages, ranges = parse_pagespec(page_spec)
        nup_val = normalize_nup(self.pages_per_sheet.get())
        pdf_export_mode = self.pdf_export_mode.get()
        merge = pdf_export_mode != "split"
        use_direct_pdf = bool(self.use_direct_pdf.get())
        scope = self.sheet_scope.get()
        orientation = self.orientation.get()
        fit_to_width = bool(self.fit_to_width.get())
        printer = self.selected_printer.get().strip() or None
        enable_log = bool(self.enable_logging.get())

        log_dir = self.log_dir.get().strip() or os.getcwd()
        os.makedirs(log_dir, exist_ok=True)
        ok_csv = os.path.join(log_dir, "printed_ok.csv")
        err_csv = os.path.join(log_dir, "errors.csv")
        if enable_log:
            if not os.path.exists(ok_csv):
                with open(ok_csv, "w", newline="", encoding="utf-8-sig") as f:
                    csv.writer(f).writerow(["time", "file", "type", "pagespec", "mode", "message"])
            if not os.path.exists(err_csv):
                with open(err_csv, "w", newline="", encoding="utf-8-sig") as f:
                    csv.writer(f).writerow(["time", "file", "type", "pagespec", "mode", "error"])

        def log_ok(path, typ, msg):
            if enable_log:
                with open(ok_csv, "a", newline="", encoding="utf-8-sig") as f:
                    csv.writer(f).writerow(
                        [time.strftime("%Y-%m-%d %H:%M:%S"), path, typ, page_spec, "export" if mode_pdf else "print", msg]
                    )

        def log_err(path, typ, errm):
            if enable_log:
                with open(err_csv, "a", newline="", encoding="utf-8-sig") as f:
                    csv.writer(f).writerow(
                        [time.strftime("%Y-%m-%d %H:%M:%S"), path, typ, page_spec, "export" if mode_pdf else "print", errm]
                    )

        self.failed_files = []
        self.last_run_files = list(files)
        self.total_files = len(files)
        self.done_files = 0
        self.update_progress()
        self.is_running = True
        self.pause_flag.clear()
        self.cancel_flag.clear()
        set_button_state(self.start_btn, False)
        set_button_state(self.pause_btn, True)
        self.pause_btn.config(text="Tạm dừng")
        set_button_state(self.cancel_btn, True)
        set_button_state(self.retry_btn, False)

        nup_log = f", {nup_val} trang/mặt" if nup_val > 1 else ""
        self.log(
            f"[OK] Bắt đầu {self.total_files} file | Trang: {page_spec}{nup_log} | Giấy: {target_paper} ({orientation}) | "
            + (
                f"Xuất PDF ({pdf_export_mode}, {'trực tiếp' if use_direct_pdf else 'máy in PDF'})"
                if mode_pdf
                else f"In ({effective_duplex}, {copies_val} bản, trễ {delay_val}s)"
            )
        )

        def worker():
            merged_collector = [] if (mode_pdf and pdf_export_mode == "merge_all") else None
            printer_guard = (
                nullcontext()
                if mode_pdf
                else PrinterConfigGuard(
                    printer,
                    paper_size=target_paper,
                    duplex_mode=effective_duplex,
                    orientation=orientation,
                    log=self.log,
                )
            )
            try:
                with printer_guard, OfficeSession() as session:
                    for idx, path in enumerate(files):
                        while self.pause_flag.is_set():
                            time.sleep(0.15)
                            if self.cancel_flag.is_set():
                                break
                        if self.cancel_flag.is_set():
                            break

                        self.set_current_file(f"Đang xử lý ({idx + 1}/{len(files)}): {os.path.basename(path)}")
                        ext = os.path.splitext(path)[1].lower()
                        typ = "excel" if ext in EXCEL_EXTS else ("word" if ext in WORD_EXTS else "pdf")
                        ok2 = False
                        try:
                            if typ == "excel":
                                excel_app = session.get_excel(
                                    printer=printer,
                                    log=self.log,
                                    strict_printer=(mode_pdf and not use_direct_pdf),
                                )
                                if not mode_pdf:
                                    if scope == "first":
                                        ok2 = excel_print_first_sheet_ranges(
                                            path,
                                            ranges,
                                            printer,
                                            self.log,
                                            page_spec=page_spec,
                                            copies=copies_val,
                                            paper_size=target_paper,
                                            orientation=orientation,
                                            fit_to_width=fit_to_width,
                                            pages_per_sheet=nup_val,
                                            temp_registry=self.temp_print_files,
                                            excel_app=excel_app,
                                        )
                                    else:
                                        ok2 = excel_print_all_sheets_ranges(
                                            path,
                                            ranges,
                                            printer,
                                            self.log,
                                            page_spec=page_spec,
                                            copies=copies_val,
                                            paper_size=target_paper,
                                            orientation=orientation,
                                            fit_to_width=fit_to_width,
                                            pages_per_sheet=nup_val,
                                            temp_registry=self.temp_print_files,
                                            excel_app=excel_app,
                                        )
                                else:
                                    os.makedirs(out_dir, exist_ok=True)
                                    if scope == "first":
                                        ok2 = excel_export_first_sheet(
                                            path,
                                            pages,
                                            ranges,
                                            printer,
                                            out_dir,
                                            merge,
                                            self.log,
                                            page_spec=page_spec,
                                            paper_size=target_paper,
                                            orientation=orientation,
                                            fit_to_width=fit_to_width,
                                            pages_per_sheet=nup_val,
                                            use_direct_pdf=use_direct_pdf,
                                            pdf_export_mode=pdf_export_mode,
                                            collector=merged_collector,
                                            excel_app=excel_app,
                                        )
                                    else:
                                        ok2 = excel_export_all_sheets_pages(
                                            path,
                                            pages,
                                            ranges,
                                            printer,
                                            out_dir,
                                            merge,
                                            self.log,
                                            page_spec=page_spec,
                                            paper_size=target_paper,
                                            orientation=orientation,
                                            fit_to_width=fit_to_width,
                                            pages_per_sheet=nup_val,
                                            use_direct_pdf=use_direct_pdf,
                                            pdf_export_mode=pdf_export_mode,
                                            collector=merged_collector,
                                            excel_app=excel_app,
                                        )
                            elif typ == "word":
                                word_app = session.get_word(
                                    printer=printer,
                                    log=self.log,
                                    strict_printer=(mode_pdf and not use_direct_pdf),
                                )
                                if not mode_pdf:
                                    ok2 = word_print_ranges(
                                        path,
                                        ranges,
                                        printer,
                                        self.log,
                                        page_spec=page_spec,
                                        copies=copies_val,
                                        paper_size=target_paper,
                                        orientation=orientation,
                                        pages_per_sheet=nup_val,
                                        temp_registry=self.temp_print_files,
                                        word_app=word_app,
                                    )
                                else:
                                    ok2 = word_export_pdf(
                                        path,
                                        pages,
                                        ranges,
                                        printer,
                                        out_dir,
                                        merge,
                                        self.log,
                                        page_spec=page_spec,
                                        paper_size=target_paper,
                                        orientation=orientation,
                                        pages_per_sheet=nup_val,
                                        use_direct_pdf=use_direct_pdf,
                                        pdf_export_mode=pdf_export_mode,
                                        collector=merged_collector,
                                        word_app=word_app,
                                    )
                            else:
                                if not mode_pdf:
                                    ok2 = pdf_print_ranges(
                                        path,
                                        ranges,
                                        printer,
                                        self.log,
                                        page_spec=page_spec,
                                        copies=copies_val,
                                        paper_size=target_paper,
                                        orientation=orientation,
                                        pages_per_sheet=nup_val,
                                        temp_registry=self.temp_print_files,
                                    )
                                else:
                                    ok2 = pdf_export(
                                        path,
                                        pages,
                                        ranges,
                                        out_dir,
                                        merge,
                                        self.log,
                                        page_spec=page_spec,
                                        paper_size=target_paper,
                                        orientation=orientation,
                                        pages_per_sheet=nup_val,
                                        pdf_export_mode=pdf_export_mode,
                                        collector=merged_collector,
                                    )
                        except Exception as exc:
                            ok2 = False
                            self.log(f"[ERR] Lỗi: {path} - {exc}")
                            if typ == "excel":
                                session.reset_excel()
                            elif typ == "word":
                                session.reset_word()

                        if ok2:
                            log_ok(path, typ, "ok")
                        else:
                            log_err(path, typ, "failed")
                            self.failed_files.append(path)

                        self.done_files += 1
                        self.update_progress()

                        if not mode_pdf and delay_val > 0 and idx + 1 < len(files) and not self.cancel_flag.is_set():
                            slept = 0.0
                            while slept < delay_val and not self.cancel_flag.is_set():
                                step = min(0.1, delay_val - slept)
                                time.sleep(step)
                                slept += step

                    if merged_collector:
                        if not self.cancel_flag.is_set():
                            self.set_current_file("Đang gộp thành 1 file PDF tổng...")
                            merge_collected_pdfs(
                                merged_collector,
                                out_dir,
                                self.log,
                                pages_per_sheet=nup_val,
                                paper_size=target_paper,
                                orientation=orientation,
                            )
                        else:
                            cleanup_temp_files(merged_collector)
            finally:
                cancelled = self.cancel_flag.is_set()
                self.log("[WARN] Đã hủy theo yêu cầu." if cancelled else "[OK] Hoàn tất.")

                def finish_ui():
                    self.is_running = False
                    self.pause_flag.clear()
                    self.cancel_flag.clear()
                    set_button_state(self.retry_btn, bool(self.failed_files))
                    set_button_state(self.start_btn, True)
                    self.start_btn.config(
                        text="Bắt đầu xuất PDF" if self.mode_pdf_export.get() else "Bắt đầu in"
                    )
                    set_button_state(self.pause_btn, False)
                    self.pause_btn.config(text="Tạm dừng")
                    set_button_state(self.cancel_btn, False)
                    if hasattr(self, "current_file_label"):
                        self.current_file_label.config(text="Đã hủy" if cancelled else "Hoàn tất")

                self._ui_call(finish_ui)

        threading.Thread(target=worker, daemon=True).start()

    def retry_failed(self):
        if self.is_running:
            return
        if not self.failed_files:
            messagebox.showinfo("Không có lỗi", "Không có file lỗi để chạy lại.")
            return
        files = list(self.failed_files)
        self.failed_files = []
        self.start(files_override=files, from_retry=True)

    def check_pages(self):
        files = self.get_selected_files() or list(self.filtered_files) or self.scan_files()
        if not files:
            messagebox.showinfo("Không có file", "Không có file để kiểm tra.")
            return
        try:
            from pypdf import PdfReader
        except Exception:
            messagebox.showerror("Thiếu phụ thuộc", "Hãy cài: pip install pypdf")
            return

        spec = self.page_spec.get().strip() or "1"
        pdf_checked = 0
        missing = []
        skipped = {"excel": 0, "word": 0}

        for path in files:
            ext = os.path.splitext(path)[1].lower()
            if ext in PDF_EXTS:
                try:
                    reader = PdfReader(path)
                    total = len(reader.pages)
                    pages, _, mode = resolve_pagespec(spec, total)
                    if mode == "even" and not pages:
                        missing.append((path, total, ["Không có trang chẵn"]))
                    elif mode == "explicit":
                        invalid = [p for p in (pages or []) if p < 1 or p > total]
                        if invalid:
                            missing.append((path, total, invalid))
                    elif total < 1:
                        missing.append((path, 0, ["File rỗng (0 trang)"]))
                    pdf_checked += 1
                except Exception as exc:
                    missing.append((path, 0, [f"Lỗi đọc: {exc}"]))
            elif ext in EXCEL_EXTS:
                skipped["excel"] += 1
            elif ext in WORD_EXTS:
                skipped["word"] += 1

        for path, total, invalid in missing:
            self.log(f"[WARN] PDF kiểm tra trang: {path} (tổng {total}) -> {invalid}")

        summary = (
            f"Đã kiểm tra {pdf_checked} file PDF (theo '{spec}').\n"
            f"File cảnh báo/thiếu trang: {len(missing)}.\n"
            f"Word/Excel: kiểm tra tự động khi chạy (Word: {skipped['word']}, Excel: {skipped['excel']})."
        )
        messagebox.showinfo("Kết quả kiểm tra", summary)

    def on_close(self):
        self._ui_alive = False
        for after_attr in ("_scan_after_id", "_queue_after_id"):
            aid = getattr(self, after_attr, None)
            if aid:
                try:
                    self.after_cancel(aid)
                except Exception:
                    pass
                setattr(self, after_attr, None)
        cfg = self.collect_state()
        cfg["presets"] = self.presets
        save_config(cfg)
        cleanup_temp_files(self.temp_print_files)
        self.destroy()


def _run_self_test(report_path=None):
    import tempfile
    import traceback

    try:
        ok, err = try_imports()
        if not ok:
            raise RuntimeError(f"try_imports failed: {err}")
        from pypdf import PdfReader, PdfWriter

        with tempfile.TemporaryDirectory() as tmp:
            src_pdf = os.path.join(tmp, "check.pdf")
            out_dir = os.path.join(tmp, "out")
            w = PdfWriter()
            for _ in range(4):
                w.add_blank_page(width=200, height=300)
            with open(src_pdf, "wb") as f:
                w.write(f)
            if not pdf_export(
                src_pdf,
                [1],
                [(1, 1)],
                out_dir,
                True,
                lambda _m: None,
                page_spec="all",
                pages_per_sheet=2,
            ):
                raise RuntimeError("pdf_export N-up self-test failed")
            if len(PdfReader(os.path.join(out_dir, "check_pages.pdf")).pages) != 2:
                raise RuntimeError("pdf_export N-up output page count mismatch")

        app = App()
        app.update_idletasks()
        app._ui_alive = False
        app.destroy()

        if report_path:
            with open(report_path, "w", encoding="utf-8") as f:
                f.write("SELF_TEST_PASS\n")
        return 0
    except Exception:
        tb = traceback.format_exc()
        if report_path:
            with open(report_path, "w", encoding="utf-8") as f:
                f.write(f"SELF_TEST_FAIL\n{tb}")
        return 1


if __name__ == "__main__":
    if "--self-test" in sys.argv:
        idx = sys.argv.index("--self-test")
        out_report = sys.argv[idx + 1] if idx + 1 < len(sys.argv) else None
        sys.exit(_run_self_test(out_report))
    ensure_readme_exists()
    app = App()
    app.mainloop()
