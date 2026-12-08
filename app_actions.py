from collections import Counter
import os
import subprocess
from tkinter import messagebox, simpledialog

from app_utils import format_mtime, get_file_type_label


def open_output_folder(self):
    if not self.mode_pdf_export.get():
        messagebox.showinfo("Thông tin", "Chức năng này chỉ dùng khi xuất PDF.")
        return
    out_dir = self.out_dir.get().strip()
    if not out_dir:
        messagebox.showinfo("Thông tin", "Chưa chọn thư mục PDF.")
        return
    if os.path.isdir(out_dir):
        os.startfile(out_dir)
    else:
        messagebox.showinfo("Thông tin", "Thư mục PDF chưa tồn tại.")


def _update_count_badge(self, files):
    if not hasattr(self, "lbl_count"):
        return
    if hasattr(self, "file_tree"):
        unchecked = getattr(self, "unchecked_files", set())
        selected = sum(1 for f in files if f not in unchecked)
        self.lbl_count.config(text=f"Chọn {selected} / {len(files)} file")
    else:
        self.lbl_count.config(text=f"Tìm thấy: {len(files)} file")


def apply_file_filter(self):
    files = list(self.current_files)
    term = self.search_var.get().strip().lower()
    if term:
        files = [f for f in files if term in os.path.basename(f).lower() or term in f.lower()]
    mode = self.sort_var.get()
    if mode == "Tên A→Z":
        files.sort(key=lambda p: os.path.basename(p).lower())
    elif mode == "Tên Z→A":
        files.sort(key=lambda p: os.path.basename(p).lower(), reverse=True)
    elif mode == "Ngày sửa mới→cũ":
        files.sort(key=lambda p: os.path.getmtime(p) if os.path.exists(p) else 0, reverse=True)
    elif mode == "Ngày sửa cũ→mới":
        files.sort(key=lambda p: os.path.getmtime(p) if os.path.exists(p) else 0)
    self.filtered_files = files

    if hasattr(self, "file_listbox"):
        self.file_listbox.delete(0, "end")
        for f in files:
            self.file_listbox.insert("end", f)

    if hasattr(self, "file_tree"):
        self.file_tree.delete(*self.file_tree.get_children())
        self._tree_item_to_path = {}
        self._path_to_tree_item = {}
        unchecked = getattr(self, "unchecked_files", set())
        dup_counts = Counter(os.path.basename(f).lower() for f in files)
        for f in files:
            base = os.path.basename(f)
            if dup_counts[base.lower()] > 1:
                parent_name = os.path.basename(os.path.dirname(f))
                display = f"{base}  ({parent_name})" if parent_name else base
            else:
                display = base
            mark = "☑" if f not in unchecked else "☐"
            iid = self.file_tree.insert(
                "",
                "end",
                values=(mark, display, get_file_type_label(f), format_mtime(f)),
            )
            self._tree_item_to_path[iid] = f
            self._path_to_tree_item[f] = iid

    _update_count_badge(self, files)
    self.update_summary()


def toggle_file_check(self, path):
    if not path:
        return
    if not hasattr(self, "unchecked_files"):
        self.unchecked_files = set()
    if path in self.unchecked_files:
        self.unchecked_files.remove(path)
        checked = True
    else:
        self.unchecked_files.add(path)
        checked = False

    if hasattr(self, "file_tree") and hasattr(self, "_path_to_tree_item"):
        iid = self._path_to_tree_item.get(path)
        if iid:
            vals = list(self.file_tree.item(iid, "values"))
            if vals:
                vals[0] = "☑" if checked else "☐"
                self.file_tree.item(iid, values=vals)

    _update_count_badge(self, getattr(self, "filtered_files", []))
    self.update_summary()


def select_all_files(self):
    if not hasattr(self, "unchecked_files"):
        self.unchecked_files = set()
    files = getattr(self, "filtered_files", [])
    for f in files:
        self.unchecked_files.discard(f)
    if hasattr(self, "file_tree") and hasattr(self, "_tree_item_to_path"):
        for iid in self.file_tree.get_children():
            vals = list(self.file_tree.item(iid, "values"))
            if vals:
                vals[0] = "☑"
                self.file_tree.item(iid, values=vals)
    _update_count_badge(self, files)
    self.update_summary()


def deselect_all_files(self):
    if not hasattr(self, "unchecked_files"):
        self.unchecked_files = set()
    files = getattr(self, "filtered_files", [])
    for f in files:
        self.unchecked_files.add(f)
    if hasattr(self, "file_tree") and hasattr(self, "_tree_item_to_path"):
        for iid in self.file_tree.get_children():
            vals = list(self.file_tree.item(iid, "values"))
            if vals:
                vals[0] = "☐"
                self.file_tree.item(iid, values=vals)
    _update_count_badge(self, files)
    self.update_summary()


def get_selected_files(self):
    unchecked = getattr(self, "unchecked_files", set())
    return [f for f in getattr(self, "filtered_files", []) if f not in unchecked]


def _get_focused_tree_path(self):
    if hasattr(self, "file_tree"):
        sel = self.file_tree.selection()
        if not sel:
            focus_id = self.file_tree.focus()
            if focus_id:
                sel = (focus_id,)
        if sel:
            return getattr(self, "_tree_item_to_path", {}).get(sel[0])
    if hasattr(self, "file_listbox"):
        sel = self.file_listbox.curselection()
        if sel:
            return self.file_listbox.get(sel[0])
    return None


def preview_selected_file(self):
    path = _get_focused_tree_path(self)
    if not path:
        messagebox.showinfo("Xem trước", "Hãy chọn một file trong danh sách.")
        return
    if not os.path.exists(path):
        messagebox.showwarning("Không tìm thấy", f"File không còn tồn tại:\n{path}")
        return
    try:
        os.startfile(path)
    except Exception as exc:
        messagebox.showerror("Lỗi mở file", f"Không thể mở file:\n{exc}")


def open_selected_file_location(self):
    path = _get_focused_tree_path(self)
    if not path:
        messagebox.showinfo("Thông tin", "Hãy chọn một file trong danh sách.")
        return
    norm = os.path.normpath(path)
    if os.path.exists(norm):
        subprocess.Popen(["explorer", "/select,", norm])
    elif os.path.isdir(os.path.dirname(norm)):
        os.startfile(os.path.dirname(norm))


def refresh_preset_list(self):
    if hasattr(self, "preset_combo"):
        names = sorted(self.presets.keys())
        self.preset_combo["values"] = names


def on_preset_select(self):
    name = self.preset_name.get().strip()
    if name and name in self.presets:
        self.preset_input.set(name)


def collect_state(self):
    pdf_export_mode = (
        self.pdf_export_mode.get()
        if hasattr(self, "pdf_export_mode")
        else ("merge_per_file" if self.pdf_merge.get() else "split")
    )
    try:
        copies = max(1, int(self.copies.get())) if hasattr(self, "copies") else 1
    except Exception:
        copies = 1
    try:
        delay = max(0.0, float(self.print_delay.get())) if hasattr(self, "print_delay") else 0.0
    except Exception:
        delay = 0.0
    try:
        nup = int(self.pages_per_sheet.get()) if hasattr(self, "pages_per_sheet") else 1
        if nup not in (1, 2, 4, 6, 9):
            nup = 1
    except Exception:
        nup = 1

    return {
        "folders": list(self.folders),
        "extra_files": list(getattr(self, "extra_files", [])),
        "recursive": self.recursive.get(),
        "pattern": self.pattern.get(),
        "date_from": self.date_from.get(),
        "date_to": self.date_to.get(),
        "use_excel": self.use_excel.get(),
        "use_word": self.use_word.get(),
        "use_pdf": self.use_pdf.get(),
        "page_spec": self.page_spec.get(),
        "mode_pdf_export": self.mode_pdf_export.get(),
        "pdf_merge": pdf_export_mode != "split",
        "pdf_export_mode": pdf_export_mode,
        "use_direct_pdf": bool(self.use_direct_pdf.get()) if hasattr(self, "use_direct_pdf") else True,
        "sheet_scope": self.sheet_scope.get(),
        "paper_size": self.paper_size.get(),
        "pages_per_sheet": nup,
        "orientation": self.orientation.get() if hasattr(self, "orientation") else "auto",
        "duplex_mode": self.duplex_mode.get() if hasattr(self, "duplex_mode") else "simplex",
        "copies": copies,
        "print_delay": delay,
        "fit_to_width": bool(self.fit_to_width.get()) if hasattr(self, "fit_to_width") else False,
        "out_dir": self.out_dir.get(),
        "enable_logging": self.enable_logging.get(),
        "log_dir": self.log_dir.get(),
        "selected_printer": self.selected_printer.get(),
        "search_term": self.search_var.get(),
        "sort_mode": self.sort_var.get(),
    }


def apply_state(self, state):
    self.folders = list(state.get("folders", []))
    if hasattr(self, "extra_files"):
        self.extra_files = list(state.get("extra_files", []))
    self.recursive.set(state.get("recursive", True))
    self.pattern.set(state.get("pattern", "*"))
    self.date_from.set(state.get("date_from", ""))
    self.date_to.set(state.get("date_to", ""))
    self.use_excel.set(state.get("use_excel", True))
    self.use_word.set(state.get("use_word", False))
    self.use_pdf.set(state.get("use_pdf", False))
    self.page_spec.set(state.get("page_spec", "1"))
    self.mode_pdf_export.set(state.get("mode_pdf_export", False))

    pdf_mode_val = state.get("pdf_export_mode")
    if not pdf_mode_val:
        pdf_mode_val = "merge_per_file" if state.get("pdf_merge", True) else "split"
    if hasattr(self, "pdf_merge"):
        self.pdf_merge.set(pdf_mode_val != "split")
    if hasattr(self, "pdf_export_mode"):
        self.pdf_export_mode.set(pdf_mode_val)
    if hasattr(self, "use_direct_pdf"):
        self.use_direct_pdf.set(state.get("use_direct_pdf", True))

    self.sheet_scope.set(state.get("sheet_scope", "first"))
    self.paper_size.set(state.get("paper_size", "A4"))
    if hasattr(self, "pages_per_sheet"):
        nup_val = state.get("pages_per_sheet", 1)
        self.pages_per_sheet.set(nup_val if nup_val in (1, 2, 4, 6, 9) else 1)
    if hasattr(self, "orientation"):
        self.orientation.set(state.get("orientation", "auto"))
    if hasattr(self, "duplex_mode"):
        self.duplex_mode.set(state.get("duplex_mode", "simplex"))
    if hasattr(self, "copies"):
        self.copies.set(state.get("copies", 1))
    if hasattr(self, "print_delay"):
        self.print_delay.set(state.get("print_delay", 0.0))
    if hasattr(self, "fit_to_width"):
        self.fit_to_width.set(state.get("fit_to_width", False))
    if hasattr(self, "_sync_combobox_labels"):
        self._sync_combobox_labels()

    self.out_dir.set(state.get("out_dir", ""))
    self.enable_logging.set(state.get("enable_logging", True))
    self.log_dir.set(state.get("log_dir", ""))
    self.selected_printer.set(state.get("selected_printer", self.selected_printer.get()))
    self.search_var.set(state.get("search_term", ""))
    self.sort_var.set(state.get("sort_mode", self.sort_options[0]))

    if hasattr(self, "refresh_source_listbox"):
        self.refresh_source_listbox()
    elif hasattr(self, "listbox"):
        self.listbox.delete(0, "end")
        for p in self.folders:
            self.listbox.insert("end", p)
    self.scan_files()
    self.toggle_pdf_dir()
    self.toggle_logging_fields()
    if hasattr(self, "check_selected_printer_duplex"):
        self.check_selected_printer_duplex()


def save_preset(self):
    name = self.preset_input.get().strip()
    if not name:
        messagebox.showinfo("Thiếu tên", "Hãy nhập tên bộ cấu hình.")
        return
    if name in self.presets:
        if not messagebox.askyesno("Xác nhận", f"Đã tồn tại '{name}'. Bạn muốn cập nhật?"):
            return
    self.presets[name] = self.collect_state()
    self.preset_name.set(name)
    self.refresh_preset_list()
    self.log(f"[OK] Đã lưu cấu hình: {name}")


def save_preset_dialog(self):
    initial = self.preset_name.get().strip() or self.preset_input.get().strip()
    name = simpledialog.askstring(
        "Lưu bộ cấu hình",
        "Nhập tên bộ cấu hình nhanh:",
        initialvalue=initial,
        parent=self,
    )
    if name is None:
        return
    name = name.strip()
    if not name:
        messagebox.showinfo("Thiếu tên", "Hãy nhập tên bộ cấu hình.")
        return
    self.preset_input.set(name)
    self.save_preset()


def delete_preset(self):
    name = self.preset_name.get().strip() or self.preset_input.get().strip()
    if not name:
        messagebox.showinfo("Thiếu tên", "Chọn cấu hình để xóa.")
        return
    if name not in self.presets:
        messagebox.showinfo("Không tồn tại", "Không tìm thấy cấu hình.")
        return
    if not messagebox.askyesno("Xác nhận", f"Xóa cấu hình '{name}'?"):
        return
    self.presets.pop(name, None)
    self.preset_name.set("")
    self.preset_input.set("")
    self.refresh_preset_list()
    self.log(f"[OK] Đã xóa cấu hình: {name}")


def apply_selected_preset(self):
    name = self.preset_name.get().strip()
    if not name or name not in self.presets:
        messagebox.showinfo("Thiếu cấu hình", "Hãy chọn một bộ cấu hình.")
        return
    self.apply_state(self.presets[name])
    self.log(f"[OK] Đã áp dụng cấu hình: {name}")


def clear_folders(self):
    has_extra = bool(getattr(self, "extra_files", []))
    if not self.folders and not has_extra:
        messagebox.showinfo("Thông tin", "Danh sách nguồn đang trống.")
        return
    if not messagebox.askyesno("Xác nhận", "Bạn muốn xóa tất cả thư mục và file nguồn?"):
        return
    self.folders = []
    if hasattr(self, "extra_files"):
        self.extra_files = []
    if hasattr(self, "unchecked_files"):
        self.unchecked_files.clear()
    if hasattr(self, "listbox"):
        self.listbox.delete(0, "end")
    self.scan_files()
    if hasattr(self, "log"):
        self.log("[OK] Đã xóa tất cả nguồn dữ liệu.")
