import tkinter as tk
from tkinter import ttk

from ui_effects import (
    SegmentedControl,
    apply_button_effects,
    apply_focus_ring,
    bind_tooltip,
    create_card,
    create_pill,
)


def _make_btn(parent, text, command, colors, style="secondary", tooltip=None, **pack_or_cfg):
    cfg = {
        "text": text,
        "command": command,
        "font": pack_or_cfg.pop("font", ("Segoe UI", 9, "bold" if style == "primary" else "normal")),
        "padx": pack_or_cfg.pop("padx", 10),
        "pady": pack_or_cfg.pop("pady", 4),
    }
    cfg.update(pack_or_cfg)
    btn = tk.Button(parent, **cfg)
    apply_button_effects(btn, colors, style=style)
    if tooltip:
        bind_tooltip(btn, tooltip, colors)
    return btn


def _flat_entry(parent, textvariable, colors, width=16):
    entry = tk.Entry(
        parent,
        textvariable=textvariable,
        width=width,
        bg=colors["surface_alt"],
        fg=colors["ink"],
        insertbackground=colors["ink"],
        relief="flat",
        bd=4,
        highlightthickness=1,
        highlightbackground=colors["hairline"],
    )
    apply_focus_ring(entry, colors, base=1, focus=2, base_color=colors["hairline"])
    return entry


def _flat_check(parent, text, variable, colors, command=None):
    return tk.Checkbutton(
        parent,
        text=text,
        variable=variable,
        command=command,
        bg=colors["surface"],
        fg=colors["ink_secondary"],
        activebackground=colors["surface"],
        activeforeground=colors["ink"],
        selectcolor=colors["surface"],
        cursor="hand2",
        bd=0,
        highlightthickness=0,
    )


def build_header(app, parent):
    surface = app.colors["surface"]
    bar = tk.Frame(parent, bg=surface, padx=16, pady=10)
    bar.pack(fill="x")

    left = tk.Frame(bar, bg=surface)
    left.pack(side="left", fill="x", expand=True)

    if getattr(app, "logo_img", None) is not None:
        tk.Label(left, image=app.logo_img, bg=surface).pack(side="left", padx=(0, 10))

    title_col = tk.Frame(left, bg=surface)
    title_col.pack(side="left")

    title_row = tk.Frame(title_col, bg=surface)
    title_row.pack(anchor="w")
    tk.Label(
        title_row,
        text="Excel & PDF Print",
        font=("Segoe UI", 14, "bold"),
        bg=surface,
        fg=app.colors["ink"],
    ).pack(side="left")
    pill = create_pill(title_row, "V4.2", app.colors, tone="accent")
    pill.pack(side="left", padx=(8, 0))

    tk.Label(
        title_col,
        text="Golden Logistics • In hàng loạt & Xuất PDF tối ưu hiệu năng",
        font=("Segoe UI", 9),
        bg=surface,
        fg=app.colors["muted"],
    ).pack(anchor="w")

    right = tk.Frame(bar, bg=surface)
    right.pack(side="right")

    tk.Label(
        right,
        text="Cấu hình:",
        font=("Segoe UI", 9),
        bg=surface,
        fg=app.colors["muted"],
    ).pack(side="left", padx=(0, 6))

    app.preset_combo = ttk.Combobox(
        right,
        values=[],
        textvariable=app.preset_name,
        width=18,
        state="readonly",
        style="Modern.TCombobox",
    )
    app.preset_combo.pack(side="left")
    bind_tooltip(app.preset_combo, "Chọn bộ cấu hình nhanh đã lưu.", app.colors)

    app.btn_apply_preset = _make_btn(
        right,
        "Áp dụng",
        app.apply_selected_preset,
        app.colors,
        style="secondary",
        tooltip="Áp dụng bộ cấu hình đang chọn.",
        padx=8,
        pady=3,
    )
    app.btn_apply_preset.pack(side="left", padx=(6, 0))

    app.btn_save_preset = _make_btn(
        right,
        "Lưu",
        getattr(app, "save_preset_dialog", app.save_preset),
        app.colors,
        style="primary",
        tooltip="Lưu thiết lập hiện tại thành bộ cấu hình mới hoặc cập nhật.",
        padx=9,
        pady=3,
    )
    app.btn_save_preset.pack(side="left", padx=(4, 0))

    app.btn_delete_preset = _make_btn(
        right,
        "Xóa",
        app.delete_preset,
        app.colors,
        style="danger_ghost",
        tooltip="Xóa bộ cấu hình đang chọn.",
        padx=8,
        pady=3,
    )
    app.btn_delete_preset.pack(side="left", padx=(4, 10))

    tk.Label(
        right,
        text="Hoc HK",
        font=("Segoe UI", 8, "bold"),
        bg=surface,
        fg=app.colors["muted"],
    ).pack(side="left")

    tk.Frame(parent, height=1, bg=app.colors["hairline"]).pack(fill="x")


def build_status_strip(app, parent):
    strip = tk.Frame(parent, bg=app.colors["bg"], padx=16, pady=6)
    strip.pack(fill="x")

    app.summary_var = tk.StringVar()
    tk.Label(
        strip,
        textvariable=app.summary_var,
        bg=app.colors["bg"],
        fg=app.colors["ink_secondary"],
        font=("Segoe UI", 9),
    ).pack(side="left")

    tk.Label(
        strip,
        text="Nhấp đúp: xem trước • Space: tích chọn/bỏ chọn",
        bg=app.colors["bg"],
        fg=app.colors["muted"],
        font=("Segoe UI", 8),
    ).pack(side="right")


def build_source_panel(app, parent):
    c = app.colors

    # Card 1: Source & Filter
    card1, body1 = create_card(parent, c, title="1. Nguồn dữ liệu & Bộ lọc", expand=False)
    _flat_check(card1.header_right, "Thư mục con", app.recursive, c, command=app.scan_files).pack(side="left", padx=(0, 8))
    btn_scan = _make_btn(
        card1.header_right,
        "Quét lại",
        app.scan_files,
        c,
        style="secondary",
        tooltip="Quét lại file theo thư mục và bộ lọc.",
        padx=9,
        pady=2,
    )
    btn_scan.pack(side="left")

    btn_row = tk.Frame(body1, bg=c["surface"])
    btn_row.pack(fill="x", pady=(0, 6))
    _make_btn(
        btn_row,
        "+ Thư mục",
        app.add_folder,
        c,
        style="primary",
        tooltip="Thêm thư mục chứa tài liệu cần in/xuất.",
        padx=10,
        pady=3,
    ).pack(side="left")
    if hasattr(app, "add_files"):
        _make_btn(
            btn_row,
            "+ File lẻ",
            app.add_files,
            c,
            style="secondary",
            tooltip="Thêm từng file lẻ ngoài thư mục.",
            padx=9,
            pady=3,
        ).pack(side="left", padx=(6, 0))
    _make_btn(
        btn_row,
        "Xóa chọn",
        app.remove_selected,
        c,
        style="ghost",
        tooltip="Xóa các mục đang chọn khỏi danh sách nguồn.",
        padx=8,
        pady=3,
    ).pack(side="left", padx=(6, 0))
    _make_btn(
        btn_row,
        "Xóa hết",
        app.clear_folders,
        c,
        style="danger_ghost",
        tooltip="Xóa toàn bộ thư mục và file lẻ nguồn.",
        padx=8,
        pady=3,
    ).pack(side="right")

    box = tk.Frame(body1, bg=c["surface"])
    box.pack(fill="x")
    app.listbox = tk.Listbox(
        box,
        selectmode="extended",
        height=3,
        bg=c["surface_alt"],
        fg=c["ink"],
        selectbackground=c["accent"],
        selectforeground="white",
        relief="flat",
        bd=2,
        highlightthickness=1,
        highlightbackground=c["hairline"],
    )
    app.listbox.pack(side="left", fill="both", expand=True)
    apply_focus_ring(app.listbox, c, base=1, focus=2, base_color=c["hairline"])
    sb = ttk.Scrollbar(box, orient="vertical", command=app.listbox.yview)
    sb.pack(side="left", fill="y")
    app.listbox.config(yscrollcommand=sb.set)
    if hasattr(app, "refresh_source_listbox"):
        app.refresh_source_listbox()
    else:
        for p in app.folders:
            app.listbox.insert("end", p)

    filter_grid = tk.Frame(body1, bg=c["surface"])
    filter_grid.pack(fill="x", pady=(8, 0))
    filter_grid.columnconfigure(1, weight=1)

    row0 = tk.Frame(filter_grid, bg=c["surface"])
    row0.grid(row=0, column=0, columnspan=2, sticky="ew")
    tk.Label(row0, text="Loại:", bg=c["surface"], fg=c["muted"], font=("Segoe UI", 9)).pack(side="left")
    _flat_check(row0, "Excel", app.use_excel, c, command=app.scan_files).pack(side="left", padx=(4, 2))
    _flat_check(row0, "Word", app.use_word, c, command=app.scan_files).pack(side="left", padx=2)
    _flat_check(row0, "PDF", app.use_pdf, c, command=app.scan_files).pack(side="left", padx=(2, 10))
    tk.Label(row0, text="Tên:", bg=c["surface"], fg=c["muted"], font=("Segoe UI", 9)).pack(side="left")
    pattern_entry = _flat_entry(row0, app.pattern, c, width=14)
    pattern_entry.pack(side="left", fill="x", expand=True, padx=(4, 0))
    pattern_entry.bind("<Return>", lambda _e: app.scan_files())
    if hasattr(app, "_schedule_scan"):
        pattern_entry.bind("<KeyRelease>", lambda _e: app._schedule_scan())
    bind_tooltip(
        pattern_entry,
        "Nhập từ khóa tên file (vd: Tokhai) hoặc nhiều từ khóa ngăn cách bằng ; (hỗ trợ * và ?).",
        c,
    )

    row1 = tk.Frame(filter_grid, bg=c["surface"])
    row1.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(6, 0))
    tk.Label(row1, text="Ngày sửa:", bg=c["surface"], fg=c["muted"], font=("Segoe UI", 9)).pack(side="left")
    date_from_entry = _flat_entry(row1, app.date_from, c, width=11)
    date_from_entry.pack(side="left", padx=(6, 0))
    date_from_entry.bind("<Return>", lambda _e: app.scan_files())
    if hasattr(app, "_schedule_scan"):
        date_from_entry.bind("<KeyRelease>", lambda _e: app._schedule_scan())
    bind_tooltip(date_from_entry, "Từ ngày (YYYY-MM-DD)", c)
    tk.Label(row1, text="→", bg=c["surface"], fg=c["muted"]).pack(side="left", padx=5)
    date_to_entry = _flat_entry(row1, app.date_to, c, width=11)
    date_to_entry.pack(side="left")
    date_to_entry.bind("<Return>", lambda _e: app.scan_files())
    if hasattr(app, "_schedule_scan"):
        date_to_entry.bind("<KeyRelease>", lambda _e: app._schedule_scan())
    bind_tooltip(date_to_entry, "Đến ngày (YYYY-MM-DD)", c)
    tk.Label(row1, text="(YYYY-MM-DD)", bg=c["surface"], fg=c["muted"], font=("Segoe UI", 8)).pack(side="left", padx=(6, 0))

    # Card 2: File list Treeview
    card2, body2 = create_card(parent, c, title="2. Danh sách file xử lý", expand=True, pady=(0, 0))
    app.lbl_count = create_pill(card2.header_right, "0 / 0 file", c, tone="accent")
    app.lbl_count.pack(side="right")

    tool_row = tk.Frame(body2, bg=c["surface"])
    tool_row.pack(fill="x", pady=(0, 6))
    if hasattr(app, "select_all_files"):
        _make_btn(tool_row, "Chọn hết", app.select_all_files, c, style="ghost", padx=7, pady=2).pack(side="left")
        _make_btn(tool_row, "Bỏ chọn", app.deselect_all_files, c, style="ghost", padx=7, pady=2).pack(side="left", padx=(4, 0))
    if hasattr(app, "preview_selected_file"):
        _make_btn(
            tool_row,
            "Xem trước",
            app.preview_selected_file,
            c,
            style="secondary",
            tooltip="Mở file đang chọn để xem nhanh (Double-click).",
            padx=8,
            pady=2,
        ).pack(side="left", padx=(4, 0))

    sort_box = tk.Frame(tool_row, bg=c["surface"])
    sort_box.pack(side="right")
    tk.Label(sort_box, text="Tìm:", bg=c["surface"], fg=c["muted"], font=("Segoe UI", 9)).pack(side="left")
    app.search_entry = _flat_entry(sort_box, app.search_var, c, width=11)
    app.search_entry.pack(side="left", padx=(4, 6))
    app.sort_combo = ttk.Combobox(
        sort_box,
        values=app.sort_options,
        textvariable=app.sort_var,
        width=14,
        state="readonly",
        style="Modern.TCombobox",
    )
    app.sort_combo.pack(side="left")

    tree_box = tk.Frame(body2, bg=c["surface"], highlightthickness=1, highlightbackground=c["hairline"])
    tree_box.pack(fill="both", expand=True)

    app.file_tree = ttk.Treeview(
        tree_box,
        columns=("check", "name", "type", "mtime"),
        show="headings",
        selectmode="extended",
        style="Modern.Treeview",
    )
    app.file_tree.heading("check", text="✓")
    app.file_tree.heading("name", text="Tên file")
    app.file_tree.heading("type", text="Loại")
    app.file_tree.heading("mtime", text="Cập nhật")

    app.file_tree.column("check", width=36, minwidth=34, stretch=False, anchor="center")
    app.file_tree.column("name", width=180, minwidth=110, stretch=True, anchor="w")
    app.file_tree.column("type", width=56, minwidth=48, stretch=False, anchor="center")
    app.file_tree.column("mtime", width=116, minwidth=102, stretch=False, anchor="e")

    app.file_tree.pack(side="left", fill="both", expand=True)
    sb2 = ttk.Scrollbar(tree_box, orient="vertical", command=app.file_tree.yview)
    sb2.pack(side="left", fill="y")
    app.file_tree.configure(yscrollcommand=sb2.set)

    app.file_context_menu = tk.Menu(app.file_tree, tearoff=0, bg=c["surface"], fg=c["ink"])
    if hasattr(app, "preview_selected_file"):
        app.file_context_menu.add_command(label="Xem trước file", command=app.preview_selected_file)
    if hasattr(app, "open_selected_file_location"):
        app.file_context_menu.add_command(label="Mở thư mục chứa file", command=app.open_selected_file_location)
    if hasattr(app, "select_all_files"):
        app.file_context_menu.add_separator()
        app.file_context_menu.add_command(label="Chọn tất cả", command=app.select_all_files)
        app.file_context_menu.add_command(label="Bỏ chọn tất cả", command=app.deselect_all_files)


def build_settings_panel(app, parent):
    c = app.colors

    # Card 3: Output & Print Settings
    card3, body3 = create_card(parent, c, title="3. Đầu ra & Thiết lập", expand=False)

    mode_row = tk.Frame(body3, bg=c["surface"])
    mode_row.pack(fill="x")
    app.mode_segmented = SegmentedControl(
        mode_row,
        app.mode_pdf_export,
        [("In ra máy in", False), ("Xuất ra PDF", True)],
        c,
        command=app.toggle_pdf_dir,
        padx=12,
        pady=4,
    )
    app.mode_segmented.pack(side="left")

    app.target_holder = tk.Frame(body3, bg=c["surface"])
    app.target_holder.pack(fill="x", pady=(10, 0))

    # Print mode target frame
    app.print_target_frame = tk.Frame(app.target_holder, bg=c["surface"])
    pr0 = tk.Frame(app.print_target_frame, bg=c["surface"])
    pr0.pack(fill="x")
    tk.Label(pr0, text="Máy in", width=9, anchor="w", bg=c["surface"], fg=c["ink_secondary"]).pack(side="left")
    app.cmb = ttk.Combobox(
        pr0,
        values=app.printers,
        textvariable=app.selected_printer,
        width=28,
        state="readonly",
        style="Modern.TCombobox",
    )
    app.cmb.pack(side="left", fill="x", expand=True, padx=(4, 6))
    app.btn_refresh = _make_btn(
        pr0,
        "Làm mới",
        app.refresh_printers,
        c,
        style="secondary",
        tooltip="Cập nhật lại danh sách máy in hệ thống.",
        padx=9,
        pady=3,
    )
    app.btn_refresh.pack(side="left")

    pr1 = tk.Frame(app.print_target_frame, bg=c["surface"])
    pr1.pack(fill="x", pady=(5, 0))
    tk.Label(pr1, text="", width=9, bg=c["surface"]).pack(side="left")
    app.duplex_badge = create_pill(pr1, "Đang kiểm tra in 2 mặt...", c, tone="neutral")
    app.duplex_badge.pack(side="left", padx=(4, 0))

    # PDF Export target frame
    app.pdf_target_frame = tk.Frame(app.target_holder, bg=c["surface"])
    pd0 = tk.Frame(app.pdf_target_frame, bg=c["surface"])
    pd0.pack(fill="x")
    tk.Label(pd0, text="Thư mục", width=9, anchor="w", bg=c["surface"], fg=c["ink_secondary"]).pack(side="left")
    app.entry_out = _flat_entry(pd0, app.out_dir, c, width=24)
    app.entry_out.pack(side="left", fill="x", expand=True, padx=(4, 6))
    app.btn_browse = _make_btn(
        pd0,
        "Chọn...",
        app.pick_out_dir,
        c,
        style="secondary",
        tooltip="Chọn thư mục lưu file PDF xuất ra.",
        padx=8,
        pady=3,
    )
    app.btn_browse.pack(side="left")
    app.btn_open_output = _make_btn(
        pd0,
        "Mở",
        app.open_output_folder,
        c,
        style="ghost",
        tooltip="Mở thư mục PDF đã chọn.",
        padx=8,
        pady=3,
    )
    app.btn_open_output.pack(side="left", padx=(4, 0))

    pd1 = tk.Frame(app.pdf_target_frame, bg=c["surface"])
    pd1.pack(fill="x", pady=(6, 0))
    tk.Label(pd1, text="Đóng gói", width=9, anchor="w", bg=c["surface"], fg=c["ink_secondary"]).pack(side="left")
    app.pdf_mode_segmented = SegmentedControl(
        pd1,
        app.pdf_export_mode,
        [("Tách trang", "split"), ("Gộp từng file", "merge_per_file"), ("Gộp 1 PDF tổng", "merge_all")],
        c,
        command=app.update_summary,
        padx=8,
        pady=3,
    )
    app.pdf_mode_segmented.pack(side="left", padx=(4, 0))

    pd2 = tk.Frame(app.pdf_target_frame, bg=c["surface"])
    pd2.pack(fill="x", pady=(4, 0))
    tk.Label(pd2, text="", width=9, bg=c["surface"]).pack(side="left")
    chk_direct = _flat_check(pd2, "Xuất trực tiếp (ExportAsFixedFormat - nhanh, không cần máy in ảo PDF)", app.use_direct_pdf, c)
    chk_direct.pack(side="left", padx=(2, 0))

    tk.Frame(body3, height=1, bg=c["hairline"]).pack(fill="x", pady=9)

    grid = tk.Frame(body3, bg=c["surface"])
    grid.pack(fill="x")
    grid.columnconfigure(1, weight=1)

    # Row 0: Pages
    tk.Label(grid, text="Trang in", width=9, anchor="w", bg=c["surface"], fg=c["ink_secondary"]).grid(
        row=0, column=0, sticky="w"
    )
    page_row = tk.Frame(grid, bg=c["surface"])
    page_row.grid(row=0, column=1, sticky="ew", padx=(4, 0))
    app.entry_pages = _flat_entry(page_row, app.page_spec, c, width=16)
    app.entry_pages.pack(side="left")
    bind_tooltip(app.entry_pages, "Nhập số trang (1,3-5) hoặc từ khóa: all (tất cả), odd (lẻ), even (chẵn).", c)
    tk.Label(
        page_row,
        text="vd: all, odd, even, 1,3-5",
        bg=c["surface"],
        fg=c["muted"],
        font=("Segoe UI", 8),
    ).pack(side="left", padx=(8, 0))
    app.check_btn = _make_btn(
        page_row,
        "Kiểm tra",
        app.check_pages,
        c,
        style="secondary",
        tooltip="Kiểm tra số trang hợp lệ của các file PDF đã chọn.",
        padx=8,
        pady=2,
    )
    app.check_btn.pack(side="right")

    # Row 1: Paper & Orientation
    tk.Label(grid, text="Khổ giấy", width=9, anchor="w", bg=c["surface"], fg=c["ink_secondary"]).grid(
        row=1, column=0, sticky="w", pady=(7, 0)
    )
    paper_row = tk.Frame(grid, bg=c["surface"])
    paper_row.grid(row=1, column=1, sticky="ew", padx=(4, 0), pady=(7, 0))
    app.paper_segmented = SegmentedControl(
        paper_row,
        app.paper_size,
        [("A4", "A4"), ("A5", "A5")],
        c,
        command=app.update_summary,
        padx=10,
        pady=2,
    )
    app.paper_segmented.pack(side="left")
    tk.Label(paper_row, text="Hướng:", bg=c["surface"], fg=c["muted"], font=("Segoe UI", 9)).pack(
        side="left", padx=(14, 6)
    )
    app.orientation_combo = ttk.Combobox(
        paper_row,
        values=app.orientation_labels,
        textvariable=app.orientation_label_var,
        width=18,
        state="readonly",
        style="Modern.TCombobox",
    )
    app.orientation_combo.pack(side="left", fill="x", expand=True)

    # Row 2: Pages per sheet (N-up)
    tk.Label(grid, text="Trang/mặt", width=9, anchor="w", bg=c["surface"], fg=c["ink_secondary"]).grid(
        row=2, column=0, sticky="w", pady=(6, 0)
    )
    nup_row = tk.Frame(grid, bg=c["surface"])
    nup_row.grid(row=2, column=1, sticky="ew", padx=(4, 0), pady=(6, 0))
    app.nup_segmented = SegmentedControl(
        nup_row,
        app.pages_per_sheet,
        [("1", 1), ("2", 2), ("4", 4), ("6", 6), ("9", 9)],
        c,
        command=app.update_summary,
        padx=9,
        pady=2,
    )
    app.nup_segmented.pack(side="left")
    bind_tooltip(
        app.nup_segmented,
        "Số trang tài liệu ghép trên 1 mặt giấy (1, 2, 4, 6, 9 trang/mặt). Dùng kết hợp được với In 2 mặt.",
        c,
    )
    app.nup_hint_label = tk.Label(
        nup_row,
        text="1 trang / mặt (mặc định)",
        bg=c["surface"],
        fg=c["muted"],
        font=("Segoe UI", 8),
    )
    app.nup_hint_label.pack(side="left", padx=(10, 0))

    # Row 3: Duplex & Copies & Delay
    tk.Label(grid, text="In 2 mặt", width=9, anchor="w", bg=c["surface"], fg=c["ink_secondary"]).grid(
        row=3, column=0, sticky="w", pady=(6, 0)
    )
    duplex_row = tk.Frame(grid, bg=c["surface"])
    duplex_row.grid(row=3, column=1, sticky="ew", padx=(4, 0), pady=(6, 0))
    app.duplex_combo = ttk.Combobox(
        duplex_row,
        values=app.duplex_labels,
        textvariable=app.duplex_label_var,
        width=28,
        state="readonly",
        style="Modern.TCombobox",
    )
    app.duplex_combo.pack(side="left", fill="x", expand=True)
    bind_tooltip(
        app.duplex_combo,
        "• 1 mặt: in bình thường trên 1 mặt giấy.\n"
        "• Lật như sách (cạnh dài): lật trang sang ngang như quyển sách/vở (phổ biến nhất).\n"
        "• Lật lên như lịch (cạnh ngắn): lật trang từ dưới lên trên như lịch treo tường/sổ gáy trên.",
        c,
    )
    tk.Label(duplex_row, text="Số bản:", bg=c["surface"], fg=c["muted"], font=("Segoe UI", 9)).pack(
        side="left", padx=(10, 4)
    )
    app.copies_spin = ttk.Spinbox(duplex_row, from_=1, to=99, textvariable=app.copies, width=4)
    app.copies_spin.pack(side="left")
    tk.Label(duplex_row, text="Trễ (s):", bg=c["surface"], fg=c["muted"], font=("Segoe UI", 9)).pack(
        side="left", padx=(10, 4)
    )
    app.delay_spin = ttk.Spinbox(duplex_row, from_=0.0, to=10.0, increment=0.5, textvariable=app.print_delay, width=4)
    app.delay_spin.pack(side="left")
    bind_tooltip(app.delay_spin, "Độ trễ giữa mỗi file khi in qua mạng để tránh đảo thứ tự trang.", c)

    # Row 4: Excel Scope & Fit to width
    tk.Label(grid, text="Excel", width=9, anchor="w", bg=c["surface"], fg=c["ink_secondary"]).grid(
        row=4, column=0, sticky="w", pady=(6, 0)
    )
    excel_row = tk.Frame(grid, bg=c["surface"])
    excel_row.grid(row=4, column=1, sticky="ew", padx=(4, 0), pady=(6, 0))
    app.sheet_segmented = SegmentedControl(
        excel_row,
        app.sheet_scope,
        [("Sheet đầu", "first"), ("Tất cả sheet", "all")],
        c,
        padx=9,
        pady=2,
    )
    app.sheet_segmented.pack(side="left")
    chk_fit = _flat_check(excel_row, "Co vừa 1 trang ngang", app.fit_to_width, c)
    chk_fit.pack(side="left", padx=(10, 0))
    bind_tooltip(chk_fit, "Tự thu gọn các cột Excel vừa 1 trang ngang (tránh rớt cột sang trang sau).", c)

    # Card 4: Execute & Progress
    card4, body4 = create_card(parent, c, title="4. Thực thi & Tiến trình", expand=False)
    app.start_btn = _make_btn(
        body4,
        "Bắt đầu in",
        app.start,
        c,
        style="primary",
        tooltip="Bắt đầu thực hiện cho các file đã tích chọn.",
        font=("Segoe UI", 10, "bold"),
        pady=6,
    )
    app.start_btn.pack(fill="x")

    ctrl_row = tk.Frame(body4, bg=c["surface"])
    ctrl_row.pack(fill="x", pady=(6, 0))
    app.pause_btn = _make_btn(
        ctrl_row, "Tạm dừng", app.toggle_pause, c, style="secondary", state="disabled", pady=3
    )
    app.pause_btn.pack(side="left", expand=True, fill="x", padx=(0, 6))
    app.cancel_btn = _make_btn(
        ctrl_row, "Hủy", app.cancel, c, style="danger", state="disabled", pady=3
    )
    app.cancel_btn.pack(side="left", expand=True, fill="x", padx=(0, 6))
    app.retry_btn = _make_btn(
        ctrl_row, "Chạy lại lỗi", app.retry_failed, c, style="secondary", state="disabled", pady=3
    )
    app.retry_btn.pack(side="left", expand=True, fill="x")

    prog_meta = tk.Frame(body4, bg=c["surface"])
    prog_meta.pack(fill="x", pady=(8, 3))
    app.progress_label = tk.Label(
        prog_meta, text="0% (0/0)", bg=c["surface"], fg=c["ink"], font=("Segoe UI", 9, "bold")
    )
    app.progress_label.pack(side="left")
    app.current_file_label = tk.Label(
        prog_meta, text="Sẵn sàng", bg=c["surface"], fg=c["muted"], font=("Segoe UI", 8)
    )
    app.current_file_label.pack(side="right")

    app.progress = ttk.Progressbar(
        body4, orient="horizontal", mode="determinate", style="Modern.Horizontal.TProgressbar"
    )
    app.progress.pack(fill="x")

    # Card 5: Log
    card5, body5 = create_card(parent, c, title="5. Nhật ký hoạt động", expand=True, pady=(0, 0))
    _flat_check(card5.header_right, "Ghi CSV", app.enable_logging, c, command=app.toggle_logging_fields).pack(
        side="left", padx=(0, 6)
    )
    app.btn_log_browse = _make_btn(
        card5.header_right,
        "Thư mục...",
        app.pick_log_dir,
        c,
        style="ghost",
        tooltip="Chọn thư mục lưu file log CSV.",
        padx=7,
        pady=2,
    )
    app.btn_log_browse.pack(side="left")
    app.btn_log_open = _make_btn(
        card5.header_right,
        "Mở log",
        app.open_log_folder,
        c,
        style="ghost",
        tooltip="Mở thư mục chứa file log CSV.",
        padx=7,
        pady=2,
    )
    app.btn_log_open.pack(side="left", padx=(4, 0))
    _make_btn(
        card5.header_right,
        "Xóa",
        lambda: app.txt.delete("1.0", "end"),
        c,
        style="ghost",
        tooltip="Xóa nội dung nhật ký hiển thị trên màn hình.",
        padx=7,
        pady=2,
    ).pack(side="left", padx=(4, 0))

    log_box = tk.Frame(body5, bg=c["surface_alt"], highlightthickness=1, highlightbackground=c["hairline"])
    log_box.pack(fill="both", expand=True)
    app.txt = tk.Text(
        log_box,
        width=40,
        height=5,
        bg=c["surface_alt"],
        fg=c["ink"],
        font=("Consolas", 9),
        relief="flat",
        bd=6,
        wrap="word",
    )
    app.txt.pack(side="left", fill="both", expand=True)
    sb_log = ttk.Scrollbar(log_box, orient="vertical", command=app.txt.yview)
    sb_log.pack(side="left", fill="y")
    app.txt.configure(yscrollcommand=sb_log.set)

    app.txt.tag_config("err", foreground=c["danger"])
    app.txt.tag_config("warn", foreground=c["warning"])
    app.txt.tag_config("ok", foreground=c["success"])
    app.txt.tag_config("info", foreground=c["accent"])

    app.toggle_pdf_dir()
    app.toggle_logging_fields()
