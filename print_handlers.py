import datetime as dt
import os
import tempfile
import time

from app_utils import make_pdf_name, resolve_pagespec

PAPER_SIZES = {"A4": 9, "A5": 11}
PAPER_POINTS = {
    "A4": (595.28, 841.89),
    "A5": (419.53, 595.28),
}
VALID_NUP = (1, 2, 4, 6, 9)
DUPLEX_MODES = {"simplex": 1, "long": 2, "short": 3}
ORIENTATION_MODES = {"auto": None, "portrait": 1, "landscape": 2}


def normalize_nup(value):
    try:
        n = int(value or 1)
    except Exception:
        return 1
    return n if n in VALID_NUP else 1


def lookup_printer_port(printer_name):
    """Look up Windows spooler port (e.g. 'Ne06:') for Excel ActivePrinter from HKCU Devices."""
    if not printer_name:
        return None
    try:
        import winreg

        with winreg.OpenKey(
            winreg.HKEY_CURRENT_USER,
            r"Software\Microsoft\Windows NT\CurrentVersion\Devices",
        ) as key:
            raw = None
            try:
                raw, _ = winreg.QueryValueEx(key, printer_name)
            except OSError:
                target = printer_name.lower()
                idx = 0
                while True:
                    try:
                        k_name, k_val, _ = winreg.EnumValue(key, idx)
                        if k_name.lower() == target:
                            raw = k_val
                            break
                        idx += 1
                    except OSError:
                        break
            if raw and "," in str(raw):
                port = str(raw).split(",", 1)[1].strip()
                if port:
                    return port
    except Exception:
        pass
    return None


def resolve_excel_printer_candidates(printer_name):
    """Build candidate ActivePrinter strings for English and Vietnamese Microsoft Excel."""
    if not printer_name:
        return []
    candidates = []
    port = lookup_printer_port(printer_name)
    if port:
        candidates.append(f"{printer_name} on {port}")
        candidates.append(f"{printer_name} trên {port}")
    candidates.append(printer_name)
    return candidates


def _set_office_printer(app_obj, printer, app_label="Excel", log=None, strict=False, warned_set=None):
    if not printer or app_obj is None:
        return True
    try:
        cur = str(getattr(app_obj, "ActivePrinter", "") or "")
        low_cur = cur.lower()
        low_prn = printer.lower()
        if low_cur == low_prn or low_cur.startswith(low_prn + " "):
            return True
    except Exception:
        pass

    candidates = (
        resolve_excel_printer_candidates(printer) if app_label == "Excel" else [printer] + resolve_excel_printer_candidates(printer)
    )
    last_exc = None
    seen = set()
    for cand in candidates:
        if cand in seen:
            continue
        seen.add(cand)
        try:
            app_obj.ActivePrinter = cand
            return True
        except Exception as exc:
            last_exc = exc

    if strict:
        raise RuntimeError(f"Không thể chọn máy in '{printer}': {last_exc}") from last_exc
    warn_key = (app_label, printer.lower())
    if log and (warned_set is None or warn_key not in warned_set):
        if warned_set is not None:
            warned_set.add(warn_key)
        log(f"[WARN] {app_label} dùng máy in mặc định hệ thống (không gán trực tiếp được '{printer}').")
    return False


def check_printer_duplex(printer_name):
    """Return True if printer supports hardware duplex, False if not, None if unknown."""
    if not printer_name:
        return None
    h_printer = None
    try:
        import win32con
        import win32print

        h_printer = win32print.OpenPrinter(printer_name)
        info = win32print.GetPrinter(h_printer, 2)
        port = info.get("pPortName", "")
        cap = win32print.DeviceCapabilities(printer_name, port, win32con.DC_DUPLEX)
        return bool(cap == 1)
    except Exception:
        return None
    finally:
        if h_printer:
            try:
                import win32print

                win32print.ClosePrinter(h_printer)
            except Exception:
                pass


class PrinterConfigGuard:
    """Temporarily set default printer and apply paper size, duplex, and orientation, restoring on exit."""

    def __init__(self, printer, paper_size="A4", duplex_mode="simplex", orientation="auto", log=None):
        self.printer = printer
        self.paper_size = paper_size
        self.duplex_mode = duplex_mode
        self.orientation = orientation
        self.log = log
        self._h_printer = None
        self._has_admin = False
        self._applied_level = None
        self._restore = {}
        self._orig_fields = None
        self._default_before = None

    def _emit(self, msg):
        if self.log:
            self.log(msg)

    def __enter__(self):
        if not self.printer:
            return self
        try:
            import win32print

            try:
                cur_def = win32print.GetDefaultPrinter()
                if cur_def and cur_def != self.printer:
                    win32print.SetDefaultPrinter(self.printer)
                    self._default_before = cur_def
            except Exception:
                self._default_before = None
        except Exception:
            pass

        try:
            import win32con
            import win32print

            printer_all_access = 0xF000C
            try:
                self._h_printer = win32print.OpenPrinter(self.printer, {"DesiredAccess": printer_all_access})
                self._has_admin = True
            except Exception:
                self._h_printer = win32print.OpenPrinter(self.printer)
                self._has_admin = False

            info = win32print.GetPrinter(self._h_printer, 2)
            dm = info.get("pDevMode")
            if not self._has_admin:
                try:
                    info9 = win32print.GetPrinter(self._h_printer, 9)
                    if info9 and info9.get("pDevMode") is not None:
                        dm = info9["pDevMode"]
                except Exception:
                    pass

            if dm is None:
                return self

            self._orig_fields = dm.Fields
            changes = []

            req_paper = PAPER_SIZES.get(self.paper_size, 9)
            if dm.PaperSize != req_paper:
                self._restore["PaperSize"] = dm.PaperSize
                changes.append(f"khổ {self.paper_size}")
                dm.PaperSize = req_paper
                dm.Fields |= win32con.DM_PAPERSIZE

            req_duplex = DUPLEX_MODES.get(self.duplex_mode, 1)
            can_duplex = True
            if self.duplex_mode != "simplex":
                try:
                    cap = win32print.DeviceCapabilities(self.printer, info.get("pPortName", ""), win32con.DC_DUPLEX)
                    if cap == 0:
                        can_duplex = False
                        self._emit(f"[WARN] Máy in '{self.printer}' không hỗ trợ in 2 mặt; giữ chế độ 1 mặt.")
                except Exception:
                    pass
            if can_duplex and dm.Duplex != req_duplex:
                self._restore["Duplex"] = dm.Duplex
                changes.append(f"in {self.duplex_mode}")
                dm.Duplex = req_duplex
                dm.Fields |= win32con.DM_DUPLEX

            req_orient = ORIENTATION_MODES.get(self.orientation)
            if req_orient is not None and dm.Orientation != req_orient:
                self._restore["Orientation"] = dm.Orientation
                changes.append(f"hướng {self.orientation}")
                dm.Orientation = req_orient
                dm.Fields |= win32con.DM_ORIENTATION

            if self._restore:
                self._emit(f"[WARN] Thiết lập máy in ({', '.join(changes)})...")
                applied = False
                if self._has_admin:
                    try:
                        info["pDevMode"] = dm
                        win32print.SetPrinter(self._h_printer, 2, info, 0)
                        self._applied_level = 2
                        applied = True
                    except Exception:
                        applied = False
                if not applied:
                    win32print.SetPrinter(self._h_printer, 9, {"pDevMode": dm}, 0)
                    self._applied_level = 9
        except Exception as exc:
            self._restore.clear()
            self._applied_level = None
            self._emit(f"[WARN] Không thể đổi thiết lập máy in: {exc}")
        return self

    def __exit__(self, _exc_type, _exc, _tb):
        if self._h_printer:
            try:
                import win32print

                if self._restore and self._applied_level in (2, 9):
                    info = win32print.GetPrinter(self._h_printer, 2)
                    dm = info.get("pDevMode")
                    if self._applied_level == 9:
                        try:
                            info9 = win32print.GetPrinter(self._h_printer, 9)
                            if info9 and info9.get("pDevMode") is not None:
                                dm = info9["pDevMode"]
                        except Exception:
                            pass
                    if dm is not None:
                        for attr, val in self._restore.items():
                            setattr(dm, attr, val)
                        if self._orig_fields is not None:
                            dm.Fields = self._orig_fields
                        if self._applied_level == 2:
                            info["pDevMode"] = dm
                            win32print.SetPrinter(self._h_printer, 2, info, 0)
                        else:
                            win32print.SetPrinter(self._h_printer, 9, {"pDevMode": dm}, 0)
                        self._emit("[WARN] Đã khôi phục cấu hình máy in ban đầu.")
            except Exception as exc:
                self._emit(f"[WARN] Lỗi khôi phục máy in: {exc}")
            finally:
                try:
                    import win32print

                    win32print.ClosePrinter(self._h_printer)
                except Exception:
                    pass
                self._h_printer = None

        if self._default_before:
            try:
                import win32print

                win32print.SetDefaultPrinter(self._default_before)
            except Exception:
                pass
            self._default_before = None


class OfficeSession:
    """Initialize COM once per worker thread and reuse Excel/Word instances across a batch."""

    def __init__(self):
        self._excel = None
        self._word = None
        self._com_initialized = False
        self._warned_printers = set()

    def __enter__(self):
        try:
            import pythoncom

            pythoncom.CoInitialize()
            self._com_initialized = True
        except Exception:
            self._com_initialized = False
        return self

    def _create_app(self, prog_id):
        import win32com.client

        try:
            return win32com.client.DispatchEx(prog_id)
        except Exception:
            return win32com.client.Dispatch(prog_id)

    def get_excel(self, printer=None, log=None, strict_printer=False):
        if self._excel is not None:
            try:
                _ = self._excel.Version
            except Exception:
                self._excel = None
        if self._excel is None:
            excel = self._create_app("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False
            self._excel = excel
        if printer:
            _set_office_printer(
                self._excel,
                printer,
                app_label="Excel",
                log=log,
                strict=strict_printer,
                warned_set=self._warned_printers,
            )
        return self._excel

    def get_word(self, printer=None, log=None, strict_printer=False):
        if self._word is not None:
            try:
                _ = self._word.Version
            except Exception:
                self._word = None
        if self._word is None:
            word = self._create_app("Word.Application")
            word.Visible = False
            self._word = word
        if printer:
            _set_office_printer(
                self._word,
                printer,
                app_label="Word",
                log=log,
                strict=strict_printer,
                warned_set=self._warned_printers,
            )
        return self._word

    def reset_excel(self):
        if self._excel is not None:
            try:
                self._excel.Quit()
            except Exception:
                pass
            self._excel = None

    def reset_word(self):
        if self._word is not None:
            try:
                self._word.Quit()
            except Exception:
                pass
            self._word = None

    def __exit__(self, _exc_type, _exc, _tb):
        self.reset_excel()
        self.reset_word()
        if self._com_initialized:
            try:
                import pythoncom

                pythoncom.CoUninitialize()
            except Exception:
                pass
            self._com_initialized = False


def _make_temp_pdf_path():
    fd, path = tempfile.mkstemp(suffix=".pdf")
    os.close(fd)
    return os.path.abspath(path)


def cleanup_temp_files(paths):
    """Best-effort deletion for temporary files."""
    for p in list(paths or []):
        try:
            if p and os.path.exists(p):
                os.remove(p)
        except Exception:
            pass


def _resolve_export_mode(merge, pdf_export_mode):
    if pdf_export_mode in ("split", "merge_per_file", "merge_all"):
        return pdf_export_mode
    return "merge_per_file" if merge else "split"


def _get_first_visible_sheet(wb):
    """Return the first visible worksheet (Visible == -1), skipping hidden/veryHidden tabs."""
    count = wb.Sheets.Count
    for i in range(1, count + 1):
        ws = wb.Sheets(i)
        if getattr(ws, "Visible", -1) == -1:
            return ws
    return wb.Sheets(1) if count >= 1 else None


def _apply_excel_pagesetup(ws, paper_size="A4", orientation="auto", fit_to_width=False):
    try:
        ps = ws.PageSetup
    except Exception:
        return
    try:
        ps.PaperSize = PAPER_SIZES.get(paper_size, 9)
    except Exception:
        pass
    if orientation == "portrait":
        try:
            ps.Orientation = 1
        except Exception:
            pass
    elif orientation == "landscape":
        try:
            ps.Orientation = 2
        except Exception:
            pass
    if fit_to_width:
        try:
            ps.Zoom = False
            ps.FitToPagesWide = 1
            ps.FitToPagesTall = False
        except Exception:
            pass


def _apply_word_pagesetup(doc, orientation="auto"):
    if orientation not in ("portrait", "landscape"):
        return
    try:
        doc.PageSetup.Orientation = 0 if orientation == "portrait" else 1
    except Exception:
        pass


def _count_excel_sheet_pages(ws):
    try:
        cnt = int(ws.PageSetup.Pages.Count)
        if cnt > 0:
            return cnt
    except Exception:
        pass
    from pypdf import PdfReader

    tmp = _make_temp_pdf_path()
    try:
        ws.ExportAsFixedFormat(0, tmp)
        return len(PdfReader(tmp).pages)
    finally:
        cleanup_temp_files([tmp])


def _resolve_sheet_ranges(ws, ranges, page_spec):
    if page_spec is None:
        return "explicit", ranges
    _, resolved_ranges, mode = resolve_pagespec(page_spec, None)
    if mode == "explicit":
        return "explicit", resolved_ranges
    if mode == "all":
        return "all", None
    total = _count_excel_sheet_pages(ws)
    _, resolved_ranges, _ = resolve_pagespec(page_spec, total)
    return mode, resolved_ranges or []


def _print_excel_worksheet(ws, ranges, page_spec, copies):
    mode, resolved_ranges = _resolve_sheet_ranges(ws, ranges, page_spec)
    copies = max(1, int(copies or 1))
    try:
        if mode == "all":
            ws.PrintOut(Copies=copies, Collate=True)
            return True
        if not resolved_ranges:
            return False
        for a, b in resolved_ranges:
            ws.PrintOut(From=a, To=b, Copies=copies, Collate=True)
        return True
    except Exception:
        try:
            if int(ws.PageSetup.Pages.Count) == 0:
                return False
        except Exception:
            pass
        raise


def _write_writer_to_temp(writer):
    path = _make_temp_pdf_path()
    with open(path, "wb") as f:
        writer.write(f)
    return path


def impose_nup_pages(pages_list, pages_per_sheet=1, paper_size="A4", orientation="auto"):
    """Arrange source PDF PageObjects onto N-up sheets (1, 2, 4, 6, or 9 pages per side)."""
    from pypdf import PageObject, PdfWriter, Transformation

    n = normalize_nup(pages_per_sheet)
    out_writer = PdfWriter()
    if not pages_list:
        return out_writer
    if n == 1:
        for p in pages_list:
            out_writer.add_page(p)
        return out_writer

    stage = PdfWriter()
    norm_pages = []
    for p in pages_list:
        np = stage.add_page(p)
        if getattr(np, "rotation", 0):
            try:
                np.transfer_rotation_to_content()
            except Exception:
                pass
        norm_pages.append(np)

    first_w = float(norm_pages[0].mediabox.width)
    first_h = float(norm_pages[0].mediabox.height)
    src_is_landscape = first_w > first_h

    pw, ph = PAPER_POINTS.get(paper_size, PAPER_POINTS["A4"])
    if orientation == "landscape":
        sheet_landscape = True
    elif orientation == "portrait":
        sheet_landscape = False
    else:
        if n in (2, 6):
            sheet_landscape = not src_is_landscape
        else:
            sheet_landscape = src_is_landscape

    sheet_w, sheet_h = (ph, pw) if sheet_landscape else (pw, ph)
    if n == 2:
        cols, rows = (2, 1) if sheet_landscape else (1, 2)
    elif n == 4:
        cols, rows = (2, 2)
    elif n == 6:
        cols, rows = (3, 2) if sheet_landscape else (2, 3)
    else:
        cols, rows = (3, 3)

    margin = 12.0
    gap = 8.0
    cell_w = (sheet_w - 2.0 * margin - (cols - 1) * gap) / cols
    cell_h = (sheet_h - 2.0 * margin - (rows - 1) * gap) / rows

    for start in range(0, len(norm_pages), n):
        chunk = norm_pages[start : start + n]
        sheet = PageObject.create_blank_page(width=sheet_w, height=sheet_h)
        for idx, pg in enumerate(chunk):
            r = idx // cols
            c = idx % cols
            src_left = float(pg.mediabox.left)
            src_bottom = float(pg.mediabox.bottom)
            src_w = float(pg.mediabox.width)
            src_h = float(pg.mediabox.height)
            if src_w <= 0 or src_h <= 0:
                continue
            scale = min(cell_w / src_w, cell_h / src_h)
            cell_x = margin + c * (cell_w + gap)
            cell_y = margin + (rows - 1 - r) * (cell_h + gap)
            dx = cell_x + (cell_w - src_w * scale) / 2.0 - src_left * scale
            dy = cell_y + (cell_h - src_h * scale) / 2.0 - src_bottom * scale
            transform = Transformation().scale(scale, scale).translate(dx, dy)
            sheet.merge_transformed_page(pg, transform)
        out_writer.add_page(sheet)

    return out_writer


def _print_pdf_file_via_shell(target_path, printer, copies, log):
    import win32api
    import win32print

    copies = max(1, int(copies or 1))
    default_before = None
    if printer:
        try:
            cur_def = win32print.GetDefaultPrinter()
            if cur_def != printer:
                win32print.SetDefaultPrinter(printer)
                default_before = cur_def
        except Exception as exc:
            log(f"[WARN] không đặt được máy in mặc định '{printer}': {exc}")
    try:
        abs_target = os.path.abspath(target_path)
        for idx in range(copies):
            win32api.ShellExecute(0, "print", abs_target, None, ".", 0)
            if idx + 1 < copies:
                time.sleep(0.35)
    finally:
        if default_before:
            try:
                win32print.SetDefaultPrinter(default_before)
            except Exception:
                pass


def _collect_valid_pages(reader, page_spec, fallback_pages, path, log):
    total = len(reader.pages)
    if page_spec is not None:
        pages, _, mode = resolve_pagespec(page_spec, total)
    else:
        pages = list(fallback_pages or [1])
        mode = "explicit"

    valid = []
    ok = True
    for p in pages or []:
        if p < 1 or p > total:
            ok = False
            log(f"[WARN] PDF {path}: trang {p} vượt {total}")
            continue
        valid.append(p)
    if not valid and mode in ("odd", "even"):
        log(f"[WARN] {path}: không có trang {mode} phù hợp (tổng {total} trang).")
    return valid, ok


def _extract_pdf_to_outputs(
    src_pdf,
    orig_path,
    pages,
    page_spec,
    out_dir,
    export_mode,
    collector,
    log,
    sheet_tag=None,
    merged_suffix="pages",
    pages_per_sheet=1,
    paper_size="A4",
    orientation="auto",
):
    from pypdf import PdfReader, PdfWriter

    reader = PdfReader(src_pdf)
    valid, ok = _collect_valid_pages(reader, page_spec, pages, orig_path, log)
    if not valid:
        return ok, 0

    nup = normalize_nup(pages_per_sheet)
    selected_objs = [reader.pages[p - 1] for p in valid]

    if export_mode == "merge_all":
        if collector is None:
            raise ValueError("collector is required when export_mode is merge_all")
        raw_writer = PdfWriter()
        for pg in selected_objs:
            raw_writer.add_page(pg)
        collector.append(_write_writer_to_temp(raw_writer))
        return ok, len(valid)

    if export_mode == "split":
        if nup == 1:
            for p in valid:
                w = PdfWriter()
                w.add_page(reader.pages[p - 1])
                suffix = f"{sheet_tag}_p{p}" if sheet_tag else f"p{p}"
                outp = make_pdf_name(out_dir, orig_path, suffix)
                with open(outp, "wb") as f:
                    w.write(f)
            return ok, len(valid)

        nup_writer = impose_nup_pages(selected_objs, nup, paper_size=paper_size, orientation=orientation)
        for idx, sheet_pg in enumerate(nup_writer.pages, start=1):
            w = PdfWriter()
            w.add_page(sheet_pg)
            suffix = f"{sheet_tag}_p{idx}" if sheet_tag else f"p{idx}"
            outp = make_pdf_name(out_dir, orig_path, suffix)
            with open(outp, "wb") as f:
                w.write(f)
        return ok, len(nup_writer.pages)

    writer = impose_nup_pages(selected_objs, nup, paper_size=paper_size, orientation=orientation)
    final = make_pdf_name(out_dir, orig_path, merged_suffix)
    with open(final, "wb") as f:
        writer.write(f)
    return ok, len(writer.pages)


def merge_collected_pdfs(temp_pdfs, out_dir, log, *, pages_per_sheet=1, paper_size="A4", orientation="auto"):
    """Merge batch-collected PDFs into one output file (with optional N-up) and clean temporary pieces."""
    if not temp_pdfs:
        return None
    from pypdf import PdfReader

    os.makedirs(out_dir, exist_ok=True)
    nup = normalize_nup(pages_per_sheet)
    try:
        all_pages = []
        readers = []
        for t in temp_pdfs:
            reader = PdfReader(t)
            readers.append(reader)
            all_pages.extend(reader.pages)
        writer = impose_nup_pages(all_pages, nup, paper_size=paper_size, orientation=orientation)
        stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
        final = os.path.join(out_dir, f"GoldenLogistics_Merged_{stamp}.pdf")
        with open(final, "wb") as f:
            writer.write(f)
        nup_note = f" ({nup} trang/mặt)" if nup > 1 else ""
        log(f"[OK] Đã gộp {len(writer.pages)} mặt PDF{nup_note} từ {len(temp_pdfs)} file vào: {final}")
        return final
    except Exception as exc:
        log(f"[ERR] Lỗi gộp PDF tổng: {exc}")
        return None
    finally:
        cleanup_temp_files(temp_pdfs)


# ---------- Excel handlers ----------


def excel_print_first_sheet_ranges(
    path,
    ranges,
    printer,
    log,
    *,
    page_spec=None,
    copies=1,
    paper_size="A4",
    orientation="auto",
    fit_to_width=False,
    pages_per_sheet=1,
    temp_registry=None,
    excel_app=None,
):
    import win32com.client

    ok = True
    own_excel = excel_app is None
    excel = excel_app
    wb = None
    nup = normalize_nup(pages_per_sheet)
    temps = []
    try:
        if own_excel:
            excel = win32com.client.Dispatch("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False
            if printer:
                _set_office_printer(excel, printer, app_label="Excel", log=log)
        wb = excel.Workbooks.Open(os.path.abspath(path), ReadOnly=True)
        ws = _get_first_visible_sheet(wb)
        if ws is None:
            log(f"[WARN] Excel không có sheet hiển thị: {path}")
            return False

        if nup > 1:
            from pypdf import PdfReader

            _apply_excel_pagesetup(ws, paper_size="A4", orientation="auto", fit_to_width=fit_to_width)
            raw_pdf = _make_temp_pdf_path()
            temps.append(raw_pdf)
            ws.ExportAsFixedFormat(0, raw_pdf)
            wb.Close(SaveChanges=False)
            wb = None
            reader = PdfReader(raw_pdf)
            fallback_pages = [p for a, b in (ranges or [(1, 1)]) for p in range(a, b + 1)]
            valid, ok = _collect_valid_pages(reader, page_spec, fallback_pages, path, log)
            if not valid:
                return ok
            nup_writer = impose_nup_pages(
                [reader.pages[p - 1] for p in valid],
                nup,
                paper_size=paper_size,
                orientation=orientation,
            )
            nup_pdf = _write_writer_to_temp(nup_writer)
            if temp_registry is not None:
                temp_registry.append(nup_pdf)
            _print_pdf_file_via_shell(nup_pdf, printer, copies, log)
            log(f"[OK] Excel in ({ws.Name}, {nup} trang/mặt, {copies} bản): {path}")
        else:
            _apply_excel_pagesetup(
            ws,
            paper_size=("A4" if nup > 1 else paper_size),
            orientation=("auto" if nup > 1 else orientation),
            fit_to_width=fit_to_width,
        )
            printed = _print_excel_worksheet(ws, ranges, page_spec, copies)
            if printed:
                spec_info = page_spec or ranges
                log(f"[OK] Excel in ({ws.Name}, {copies} bản): {path} {spec_info}")
            else:
                log(f"[WARN] Excel bỏ qua (sheet trống hoặc không có trang phù hợp): {path}")
    except Exception as exc:
        ok = False
        log(f"[ERR] Excel lỗi: {path} - {exc}")
    finally:
        cleanup_temp_files(temps)
        if wb is not None:
            try:
                wb.Close(SaveChanges=False)
            except Exception:
                pass
        if own_excel and excel is not None:
            try:
                excel.Quit()
            except Exception:
                pass
    return ok


def excel_print_all_sheets_ranges(
    path,
    ranges,
    printer,
    log,
    *,
    page_spec=None,
    copies=1,
    paper_size="A4",
    orientation="auto",
    fit_to_width=False,
    pages_per_sheet=1,
    temp_registry=None,
    excel_app=None,
):
    import win32com.client

    ok = True
    own_excel = excel_app is None
    excel = excel_app
    wb = None
    nup = normalize_nup(pages_per_sheet)
    temps = []
    try:
        if own_excel:
            excel = win32com.client.Dispatch("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False
            if printer:
                _set_office_printer(excel, printer, app_label="Excel", log=log)
        wb = excel.Workbooks.Open(os.path.abspath(path), ReadOnly=True)
        count = wb.Sheets.Count

        if nup > 1:
            from pypdf import PdfReader

            collected_pages = []
            readers = []
            fallback_pages = [p for a, b in (ranges or [(1, 1)]) for p in range(a, b + 1)]
            for i in range(1, count + 1):
                ws = wb.Sheets(i)
                if getattr(ws, "Visible", -1) != -1:
                    continue
                _apply_excel_pagesetup(ws, paper_size="A4", orientation="auto", fit_to_width=fit_to_width)
                raw_pdf = _make_temp_pdf_path()
                temps.append(raw_pdf)
                try:
                    ws.ExportAsFixedFormat(0, raw_pdf)
                except Exception:
                    continue
                reader = PdfReader(raw_pdf)
                readers.append(reader)
                valid, sheet_ok = _collect_valid_pages(reader, page_spec, fallback_pages, f"{path} [{ws.Name}]", log)
                if not sheet_ok:
                    ok = False
                for p in valid:
                    collected_pages.append(reader.pages[p - 1])
            wb.Close(SaveChanges=False)
            wb = None
            if collected_pages:
                nup_writer = impose_nup_pages(
                    collected_pages,
                    nup,
                    paper_size=paper_size,
                    orientation=orientation,
                )
                nup_pdf = _write_writer_to_temp(nup_writer)
                if temp_registry is not None:
                    temp_registry.append(nup_pdf)
                _print_pdf_file_via_shell(nup_pdf, printer, copies, log)
                log(f"[OK] Excel in (ALL sheets, {nup} trang/mặt, {copies} bản): {path}")
            else:
                log(f"[WARN] Excel không có trang hợp lệ để in: {path}")
        else:
            printed_sheets = 0
            for i in range(1, count + 1):
                ws = wb.Sheets(i)
                if getattr(ws, "Visible", -1) != -1:
                    continue
                _apply_excel_pagesetup(
            ws,
            paper_size=("A4" if nup > 1 else paper_size),
            orientation=("auto" if nup > 1 else orientation),
            fit_to_width=fit_to_width,
        )
                if _print_excel_worksheet(ws, ranges, page_spec, copies):
                    printed_sheets += 1
            spec_info = page_spec or ranges
            log(f"[OK] Excel in (ALL sheets: {printed_sheets}/{count}, {copies} bản, {spec_info}): {path}")
    except Exception as exc:
        ok = False
        log(f"[ERR] Excel lỗi: {path} - {exc}")
    finally:
        cleanup_temp_files(temps)
        if wb is not None:
            try:
                wb.Close(SaveChanges=False)
            except Exception:
                pass
        if own_excel and excel is not None:
            try:
                excel.Quit()
            except Exception:
                pass
    return ok


def excel_export_first_sheet(
    path,
    pages,
    ranges,
    printer,
    out_dir,
    merge,
    log,
    *,
    page_spec=None,
    paper_size="A4",
    orientation="auto",
    fit_to_width=False,
    pages_per_sheet=1,
    use_direct_pdf=True,
    pdf_export_mode=None,
    collector=None,
    excel_app=None,
):
    import win32com.client
    from pypdf import PdfReader, PdfWriter

    export_mode = _resolve_export_mode(merge, pdf_export_mode)
    nup = normalize_nup(pages_per_sheet)
    ok = True
    own_excel = excel_app is None
    excel = excel_app
    wb = None
    temps = []
    try:
        if own_excel:
            excel = win32com.client.Dispatch("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False
            if not use_direct_pdf and printer:
                if not _set_office_printer(excel, printer, app_label="Excel", log=log, strict=True):
                    return False
        os.makedirs(out_dir, exist_ok=True)
        wb = excel.Workbooks.Open(os.path.abspath(path), ReadOnly=True)
        ws = _get_first_visible_sheet(wb)
        if ws is None:
            log(f"[WARN] Excel không có sheet hiển thị: {path}")
            return False
        _apply_excel_pagesetup(
            ws,
            paper_size=("A4" if nup > 1 else paper_size),
            orientation=("auto" if nup > 1 else orientation),
            fit_to_width=fit_to_width,
        )

        if use_direct_pdf:
            raw_pdf = _make_temp_pdf_path()
            temps.append(raw_pdf)
            ws.ExportAsFixedFormat(0, raw_pdf)
            wb.Close(SaveChanges=False)
            wb = None
            ok, extracted = _extract_pdf_to_outputs(
                raw_pdf,
                path,
                pages,
                page_spec,
                out_dir,
                export_mode,
                collector,
                log,
                merged_suffix="pages",
                pages_per_sheet=nup,
                paper_size=paper_size,
                orientation=orientation,
            )
            if ok and extracted > 0:
                log(f"[OK] Excel xuất PDF trực tiếp ({ws.Name}, {export_mode}): {path}")
        else:
            use_pages, _ = _resolve_sheet_pages_for_print_to_file(ws, pages, page_spec)
            raw_pages_writer = PdfWriter()
            for p in use_pages:
                tmp = os.path.abspath(make_pdf_name(out_dir, path, f"p{p}_tmp"))
                temps.append(tmp)
                ws.PrintOut(From=p, To=p, PrintToFile=True, PrToFileName=tmp)
                r = PdfReader(tmp)
                for pg in r.pages:
                    raw_pages_writer.add_page(pg)
            wb.Close(SaveChanges=False)
            wb = None

            if export_mode == "merge_all" and collector is not None:
                if len(raw_pages_writer.pages) > 0:
                    collector.append(_write_writer_to_temp(raw_pages_writer))
            elif export_mode == "split":
                out_w = impose_nup_pages(list(raw_pages_writer.pages), nup, paper_size=paper_size, orientation=orientation)
                for idx, spg in enumerate(out_w.pages, start=1):
                    sw = PdfWriter()
                    sw.add_page(spg)
                    p_num = use_pages[idx - 1] if (nup == 1 and idx - 1 < len(use_pages)) else idx
                    with open(make_pdf_name(out_dir, path, f"p{p_num}"), "wb") as f:
                        sw.write(f)
            else:
                out_w = impose_nup_pages(list(raw_pages_writer.pages), nup, paper_size=paper_size, orientation=orientation)
                if len(out_w.pages) > 0:
                    with open(make_pdf_name(out_dir, path, "pages"), "wb") as f:
                        out_w.write(f)
            log(f"[OK] Excel xuất PDF ({export_mode}): {path}")
    except Exception as exc:
        ok = False
        log(f"[ERR] Excel xuất PDF lỗi: {path} - {exc}")
    finally:
        cleanup_temp_files(temps)
        if wb is not None:
            try:
                wb.Close(SaveChanges=False)
            except Exception:
                pass
        if own_excel and excel is not None:
            try:
                excel.Quit()
            except Exception:
                pass
    return ok


def _resolve_sheet_pages_for_print_to_file(ws, pages, page_spec):
    if page_spec is None:
        return list(pages or [1]), "explicit"
    resolved, _, mode = resolve_pagespec(page_spec, None)
    if mode == "explicit":
        return resolved, mode
    total = _count_excel_sheet_pages(ws)
    resolved, _, mode = resolve_pagespec(page_spec, total)
    return resolved or [], mode


def excel_export_all_sheets_pages(
    path,
    pages,
    ranges,
    printer,
    out_dir,
    merge,
    log,
    *,
    page_spec=None,
    paper_size="A4",
    orientation="auto",
    fit_to_width=False,
    pages_per_sheet=1,
    use_direct_pdf=True,
    pdf_export_mode=None,
    collector=None,
    excel_app=None,
):
    import win32com.client
    from pypdf import PdfReader, PdfWriter

    export_mode = _resolve_export_mode(merge, pdf_export_mode)
    nup = normalize_nup(pages_per_sheet)
    ok = True
    own_excel = excel_app is None
    excel = excel_app
    wb = None
    temps = []
    try:
        if own_excel:
            excel = win32com.client.Dispatch("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False
            if not use_direct_pdf and printer:
                if not _set_office_printer(excel, printer, app_label="Excel", log=log, strict=True):
                    return False
        os.makedirs(out_dir, exist_ok=True)
        wb = excel.Workbooks.Open(os.path.abspath(path), ReadOnly=True)
        count = wb.Sheets.Count

        if use_direct_pdf:
            collected_objs = []
            readers = []
            total_extracted = 0
            for i in range(1, count + 1):
                ws = wb.Sheets(i)
                if getattr(ws, "Visible", -1) != -1:
                    continue
                _apply_excel_pagesetup(
            ws,
            paper_size=("A4" if nup > 1 else paper_size),
            orientation=("auto" if nup > 1 else orientation),
            fit_to_width=fit_to_width,
        )
                safe = "".join(ch for ch in ws.Name if ch not in '\\/:*?"<>|') or f"S{i}"
                raw_sheet_pdf = _make_temp_pdf_path()
                temps.append(raw_sheet_pdf)
                try:
                    ws.ExportAsFixedFormat(0, raw_sheet_pdf)
                except Exception as exc:
                    log(f"[WARN] Bỏ qua sheet '{ws.Name}' ({exc})")
                    continue
                reader = PdfReader(raw_sheet_pdf)
                readers.append(reader)
                valid, sheet_ok = _collect_valid_pages(reader, page_spec, pages, f"{path} [{ws.Name}]", log)
                if not sheet_ok:
                    ok = False
                total_extracted += len(valid)
                if export_mode == "split":
                    sheet_objs = [reader.pages[p - 1] for p in valid]
                    if nup == 1:
                        for p in valid:
                            sw = PdfWriter()
                            sw.add_page(reader.pages[p - 1])
                            with open(make_pdf_name(out_dir, path, f"{safe}_p{p}"), "wb") as f:
                                sw.write(f)
                    else:
                        nup_w = impose_nup_pages(sheet_objs, nup, paper_size=paper_size, orientation=orientation)
                        for idx, spg in enumerate(nup_w.pages, start=1):
                            sw = PdfWriter()
                            sw.add_page(spg)
                            with open(make_pdf_name(out_dir, path, f"{safe}_p{idx}"), "wb") as f:
                                sw.write(f)
                else:
                    for p in valid:
                        collected_objs.append(reader.pages[p - 1])
            wb.Close(SaveChanges=False)
            wb = None
            if export_mode in ("merge_per_file", "merge_all") and collected_objs:
                if export_mode == "merge_all" and collector is not None:
                    raw_w = PdfWriter()
                    for pg in collected_objs:
                        raw_w.add_page(pg)
                    collector.append(_write_writer_to_temp(raw_w))
                else:
                    final_w = impose_nup_pages(collected_objs, nup, paper_size=paper_size, orientation=orientation)
                    final = make_pdf_name(out_dir, path, "allsheets_pages")
                    with open(final, "wb") as f:
                        final_w.write(f)
            if ok and total_extracted > 0:
                log(f"[OK] Excel xuất PDF trực tiếp (ALL sheets, {export_mode}): {path}")
            elif not ok:
                log(f"[WARN] Excel xuất PDF có trang vượt giới hạn (ALL sheets, {export_mode}): {path}")
        else:
            raw_writer = PdfWriter() if export_mode in ("merge_per_file", "merge_all") else None
            for i in range(1, count + 1):
                ws = wb.Sheets(i)
                if getattr(ws, "Visible", -1) != -1:
                    continue
                _apply_excel_pagesetup(
            ws,
            paper_size=("A4" if nup > 1 else paper_size),
            orientation=("auto" if nup > 1 else orientation),
            fit_to_width=fit_to_width,
        )
                safe = "".join(ch for ch in ws.Name if ch not in '\\/:*?"<>|') or f"S{i}"
                use_pages, _ = _resolve_sheet_pages_for_print_to_file(ws, pages, page_spec)
                if export_mode == "split" and nup == 1:
                    for p in use_pages:
                        outp = os.path.abspath(make_pdf_name(out_dir, path, f"{safe}_p{p}"))
                        ws.PrintOut(From=p, To=p, PrintToFile=True, PrToFileName=outp)
                else:
                    sheet_w = PdfWriter()
                    for p in use_pages:
                        tmp = os.path.abspath(make_pdf_name(out_dir, path, f"{safe}_p{p}_tmp"))
                        temps.append(tmp)
                        ws.PrintOut(From=p, To=p, PrintToFile=True, PrToFileName=tmp)
                        r = PdfReader(tmp)
                        for pg in r.pages:
                            if export_mode == "split":
                                sheet_w.add_page(pg)
                            else:
                                raw_writer.add_page(pg)
                    if export_mode == "split":
                        nup_w = impose_nup_pages(list(sheet_w.pages), nup, paper_size=paper_size, orientation=orientation)
                        for idx, spg in enumerate(nup_w.pages, start=1):
                            sw = PdfWriter()
                            sw.add_page(spg)
                            with open(make_pdf_name(out_dir, path, f"{safe}_p{idx}"), "wb") as f:
                                sw.write(f)
            wb.Close(SaveChanges=False)
            wb = None
            if raw_writer is not None and len(raw_writer.pages) > 0:
                if export_mode == "merge_all" and collector is not None:
                    collector.append(_write_writer_to_temp(raw_writer))
                else:
                    final_w = impose_nup_pages(list(raw_writer.pages), nup, paper_size=paper_size, orientation=orientation)
                    final = make_pdf_name(out_dir, path, "allsheets_pages")
                    with open(final, "wb") as f:
                        final_w.write(f)
            log(f"[OK] Excel xuất PDF (ALL sheets, {export_mode}): {path}")
    except Exception as exc:
        ok = False
        log(f"[ERR] Excel xuất PDF lỗi: {path} - {exc}")
    finally:
        cleanup_temp_files(temps)
        if wb is not None:
            try:
                wb.Close(SaveChanges=False)
            except Exception:
                pass
        if own_excel and excel is not None:
            try:
                excel.Quit()
            except Exception:
                pass
    return ok


# ---------- Word / PDF handlers ----------


def word_print_ranges(
    path,
    ranges,
    printer,
    log,
    *,
    page_spec=None,
    copies=1,
    paper_size="A4",
    orientation="auto",
    pages_per_sheet=1,
    temp_registry=None,
    word_app=None,
):
    import win32com.client

    wd_print_all = 0
    wd_print_from_to = 4
    wd_statistic_pages = 2
    wd_export_pdf = 17
    own_word = word_app is None
    word = word_app
    doc = None
    ok = True
    copies = max(1, int(copies or 1))
    nup = normalize_nup(pages_per_sheet)
    temps = []
    try:
        if own_word:
            word = win32com.client.Dispatch("Word.Application")
            word.Visible = False
            if printer:
                _set_office_printer(word, printer, app_label="Word", log=log)
        doc = word.Documents.Open(os.path.abspath(path), ReadOnly=True)

        if nup > 1:
            from pypdf import PdfReader

            raw_pdf = _make_temp_pdf_path()
            temps.append(raw_pdf)
            doc.ExportAsFixedFormat(OutputFileName=raw_pdf, ExportFormat=wd_export_pdf)
            doc.Close(SaveChanges=False)
            doc = None
            reader = PdfReader(raw_pdf)
            fallback_pages = [p for a, b in (ranges or [(1, 1)]) for p in range(a, b + 1)]
            valid, ok = _collect_valid_pages(reader, page_spec, fallback_pages, path, log)
            if not valid:
                return ok
            nup_writer = impose_nup_pages(
                [reader.pages[p - 1] for p in valid],
                nup,
                paper_size=paper_size,
                orientation=orientation,
            )
            nup_pdf = _write_writer_to_temp(nup_writer)
            if temp_registry is not None:
                temp_registry.append(nup_pdf)
            _print_pdf_file_via_shell(nup_pdf, printer, copies, log)
            log(f"[OK] Word in ({nup} trang/mặt, {copies} bản): {path}")
            return ok

        if nup == 1:
            _apply_word_pagesetup(doc, orientation=orientation)

        if page_spec is not None:
            _, resolved_ranges, mode = resolve_pagespec(page_spec, None)
            if mode == "all":
                doc.PrintOut(Range=wd_print_all, Copies=copies, Collate=True)
                log(f"[OK] Word in (all, {copies} bản): {path}")
                return True
            if mode in ("odd", "even"):
                total_pages = int(doc.ComputeStatistics(wd_statistic_pages))
                _, resolved_ranges, _ = resolve_pagespec(page_spec, total_pages)
            use_ranges = resolved_ranges or []
        else:
            use_ranges = ranges

        if not use_ranges:
            log(f"[WARN] Word bỏ qua (không có trang phù hợp): {path}")
            return True

        for a, b in use_ranges:
            doc.PrintOut(Range=wd_print_from_to, From=str(a), To=str(b), Copies=copies, Collate=True)
        log(f"[OK] Word in ({copies} bản): {path} {use_ranges}")
    except Exception as exc:
        ok = False
        log(f"[ERR] Word lỗi: {path} - {exc}")
    finally:
        cleanup_temp_files(temps)
        if doc is not None:
            try:
                doc.Close(SaveChanges=False)
            except Exception:
                pass
        if own_word and word is not None:
            try:
                word.Quit()
            except Exception:
                pass
    return ok


def word_export_pdf(
    path,
    pages,
    ranges,
    printer,
    out_dir,
    merge,
    log,
    *,
    page_spec=None,
    paper_size="A4",
    orientation="auto",
    pages_per_sheet=1,
    use_direct_pdf=True,
    pdf_export_mode=None,
    collector=None,
    word_app=None,
):
    import win32com.client
    from pypdf import PdfReader, PdfWriter

    wd_print_from_to = 4
    wd_statistic_pages = 2
    wd_export_pdf = 17
    export_mode = _resolve_export_mode(merge, pdf_export_mode)
    nup = normalize_nup(pages_per_sheet)
    own_word = word_app is None
    word = word_app
    doc = None
    ok = True
    temps = []
    try:
        if own_word:
            word = win32com.client.Dispatch("Word.Application")
            word.Visible = False
            if not use_direct_pdf and printer:
                if not _set_office_printer(word, printer, app_label="Word", log=log, strict=True):
                    return False
        os.makedirs(out_dir, exist_ok=True)
        doc = word.Documents.Open(os.path.abspath(path), ReadOnly=True)
        if nup == 1:
            _apply_word_pagesetup(doc, orientation=orientation)

        if use_direct_pdf:
            raw_pdf = _make_temp_pdf_path()
            temps.append(raw_pdf)
            doc.ExportAsFixedFormat(OutputFileName=raw_pdf, ExportFormat=wd_export_pdf)
            doc.Close(SaveChanges=False)
            doc = None
            ok, extracted = _extract_pdf_to_outputs(
                raw_pdf,
                path,
                pages,
                page_spec,
                out_dir,
                export_mode,
                collector,
                log,
                merged_suffix="pages",
                pages_per_sheet=nup,
                paper_size=paper_size,
                orientation=orientation,
            )
            if ok and extracted > 0:
                log(f"[OK] Word xuất PDF trực tiếp ({export_mode}): {path}")
        else:
            if page_spec is not None:
                total_pages = int(doc.ComputeStatistics(wd_statistic_pages))
                use_pages, _, _ = resolve_pagespec(page_spec, total_pages)
                use_pages = use_pages or []
            else:
                use_pages = list(pages or [1])

            raw_w = PdfWriter()
            for p in use_pages:
                tmp = os.path.abspath(make_pdf_name(out_dir, path, f"p{p}_tmp"))
                temps.append(tmp)
                doc.PrintOut(Range=wd_print_from_to, From=str(p), To=str(p), PrintToFile=True, OutputFileName=tmp)
                r = PdfReader(tmp)
                for pg in r.pages:
                    raw_w.add_page(pg)
            doc.Close(SaveChanges=False)
            doc = None

            if export_mode == "merge_all" and collector is not None:
                if len(raw_w.pages) > 0:
                    collector.append(_write_writer_to_temp(raw_w))
            elif export_mode == "split":
                out_w = impose_nup_pages(list(raw_w.pages), nup, paper_size=paper_size, orientation=orientation)
                for idx, spg in enumerate(out_w.pages, start=1):
                    sw = PdfWriter()
                    sw.add_page(spg)
                    p_num = use_pages[idx - 1] if (nup == 1 and idx - 1 < len(use_pages)) else idx
                    with open(make_pdf_name(out_dir, path, f"p{p_num}"), "wb") as f:
                        sw.write(f)
            else:
                out_w = impose_nup_pages(list(raw_w.pages), nup, paper_size=paper_size, orientation=orientation)
                if len(out_w.pages) > 0:
                    with open(make_pdf_name(out_dir, path, "pages"), "wb") as f:
                        out_w.write(f)
            log(f"[OK] Word xuất PDF ({export_mode}): {path}")
    except Exception as exc:
        ok = False
        log(f"[ERR] Word xuất PDF lỗi: {path} - {exc}")
    finally:
        cleanup_temp_files(temps)
        if doc is not None:
            try:
                doc.Close(SaveChanges=False)
            except Exception:
                pass
        if own_word and word is not None:
            try:
                word.Quit()
            except Exception:
                pass
    return ok


def pdf_print_ranges(
    path,
    ranges,
    printer,
    log,
    *,
    page_spec=None,
    copies=1,
    paper_size="A4",
    orientation="auto",
    pages_per_sheet=1,
    temp_registry=None,
):
    try:
        from pypdf import PdfReader
    except Exception:
        log("[ERR] Thiếu pypdf: pip install pypdf")
        return False

    ok = True
    copies = max(1, int(copies or 1))
    nup = normalize_nup(pages_per_sheet)
    try:
        reader = PdfReader(path)
        total = len(reader.pages)
        target_path = None
        if page_spec is not None:
            pages, _, mode = resolve_pagespec(page_spec, total)
        else:
            pages = []
            for a, b in ranges:
                if a < 1 or b > total:
                    log(f"[WARN] PDF {path}: range {(a, b)} vượt {total}")
                    ok = False
                    continue
                pages.extend(range(a, b + 1))
            mode = "explicit"

        if nup == 1 and mode == "all" and total > 0:
            target_path = path
        else:
            valid = []
            for p in pages or []:
                if p < 1 or p > total:
                    ok = False
                    log(f"[WARN] PDF {path}: trang {p} vượt {total}")
                    continue
                valid.append(p)
            if not valid:
                if mode in ("odd", "even"):
                    log(f"[WARN] {path}: không có trang {mode} phù hợp (tổng {total} trang).")
                    return True
                return False
            writer = impose_nup_pages(
                [reader.pages[p - 1] for p in valid],
                nup,
                paper_size=paper_size,
                orientation=orientation,
            )
            target_path = _write_writer_to_temp(writer)
            if temp_registry is not None:
                temp_registry.append(target_path)

        _print_pdf_file_via_shell(target_path, printer, copies, log)
        nup_note = f", {nup} trang/mặt" if nup > 1 else ""
        log(f"[OK] PDF in ({copies} bản{nup_note}): {path} ({page_spec or ranges})")
    except Exception as exc:
        ok = False
        log(f"[ERR] PDF lỗi: {path} - {exc}")
    return ok


def pdf_export(
    path,
    pages,
    ranges,
    out_dir,
    merge,
    log,
    *,
    page_spec=None,
    paper_size="A4",
    orientation="auto",
    pages_per_sheet=1,
    pdf_export_mode=None,
    collector=None,
):
    export_mode = _resolve_export_mode(merge, pdf_export_mode)
    ok = True
    try:
        os.makedirs(out_dir, exist_ok=True)
        ok, extracted = _extract_pdf_to_outputs(
            path,
            path,
            pages,
            page_spec,
            out_dir,
            export_mode,
            collector,
            log,
            merged_suffix="pages",
            pages_per_sheet=pages_per_sheet,
            paper_size=paper_size,
            orientation=orientation,
        )
        if ok and extracted > 0:
            nup = normalize_nup(pages_per_sheet)
            nup_note = f", {nup} trang/mặt" if nup > 1 else ""
            log(f"[OK] PDF trích ({export_mode}{nup_note}): {path}")
    except Exception as exc:
        ok = False
        log(f"[ERR] PDF xuất lỗi: {path} - {exc}")
    return ok
