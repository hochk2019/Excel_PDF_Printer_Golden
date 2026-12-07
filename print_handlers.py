import datetime as dt
import os
import tempfile
import time

from app_utils import make_pdf_name, resolve_pagespec

PAPER_SIZES = {"A4": 9, "A5": 11}
DUPLEX_MODES = {"simplex": 1, "long": 2, "short": 3}
ORIENTATION_MODES = {"auto": None, "portrait": 1, "landscape": 2}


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
    """Temporarily apply printer paper size, duplex, and orientation, restoring originals on exit."""

    def __init__(self, printer, paper_size="A4", duplex_mode="simplex", orientation="auto", log=None):
        self.printer = printer
        self.paper_size = paper_size
        self.duplex_mode = duplex_mode
        self.orientation = orientation
        self.log = log
        self._h_printer = None
        self._restore = {}
        self._orig_fields = None

    def _emit(self, msg):
        if self.log:
            self.log(msg)

    def __enter__(self):
        if not self.printer:
            return self
        try:
            import win32con
            import win32print

            printer_all_access = 0xF000C
            self._h_printer = win32print.OpenPrinter(self.printer, {"DesiredAccess": printer_all_access})
            info = win32print.GetPrinter(self._h_printer, 2)
            dm = info.get("pDevMode")
            if dm is None:
                self._emit("[WARN] Không đọc được DevMode của máy in.")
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
                win32print.SetPrinter(self._h_printer, 2, info, 0)
        except Exception as exc:
            self._restore.clear()
            self._emit(f"[WARN] Không thể đổi thiết lập máy in: {exc}")
        return self

    def __exit__(self, _exc_type, _exc, _tb):
        if self._h_printer:
            try:
                import win32print

                if self._restore:
                    info = win32print.GetPrinter(self._h_printer, 2)
                    dm = info.get("pDevMode")
                    if dm is not None:
                        for attr, val in self._restore.items():
                            setattr(dm, attr, val)
                        if self._orig_fields is not None:
                            dm.Fields = self._orig_fields
                        win32print.SetPrinter(self._h_printer, 2, info, 0)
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


class OfficeSession:
    """Initialize COM once per worker thread and reuse Excel/Word instances across a batch."""

    def __init__(self):
        self._excel = None
        self._word = None
        self._com_initialized = False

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
            try:
                if self._excel.ActivePrinter != printer:
                    self._excel.ActivePrinter = printer
            except Exception as exc:
                if strict_printer:
                    raise RuntimeError(f"Không thể chọn máy in '{printer}': {exc}") from exc
                if log:
                    log(f"[WARN] Excel không đặt được máy in '{printer}': {exc}")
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
            try:
                if self._word.ActivePrinter != printer:
                    self._word.ActivePrinter = printer
            except Exception as exc:
                if strict_printer:
                    raise RuntimeError(f"Không thể chọn máy in '{printer}': {exc}") from exc
                if log:
                    log(f"[WARN] Word không đặt được máy in '{printer}': {exc}")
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
    pages, resolved_ranges, mode = resolve_pagespec(page_spec, None)
    if mode == "explicit":
        return "explicit", resolved_ranges
    if mode == "all":
        return "all", None
    total = _count_excel_sheet_pages(ws)
    pages, resolved_ranges, _ = resolve_pagespec(page_spec, total)
    return mode, resolved_ranges or []


def _print_excel_worksheet(ws, ranges, page_spec, copies):
    mode, resolved_ranges = _resolve_sheet_ranges(ws, ranges, page_spec)
    copies = max(1, int(copies or 1))
    if mode == "all":
        ws.PrintOut(Copies=copies, Collate=True)
        return True
    if not resolved_ranges:
        return False
    for a, b in resolved_ranges:
        ws.PrintOut(From=a, To=b, Copies=copies, Collate=True)
    return True


def _write_writer_to_temp(writer):
    with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as tmp:
        writer.write(tmp)
        return tmp.name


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


def _extract_pdf_to_outputs(src_pdf, orig_path, pages, page_spec, out_dir, export_mode, collector, log, sheet_tag=None, merged_suffix="pages"):
    from pypdf import PdfReader, PdfWriter

    reader = PdfReader(src_pdf)
    valid, ok = _collect_valid_pages(reader, page_spec, pages, orig_path, log)
    if not valid:
        return ok, 0

    if export_mode == "split":
        for p in valid:
            w = PdfWriter()
            w.add_page(reader.pages[p - 1])
            suffix = f"{sheet_tag}_p{p}" if sheet_tag else f"p{p}"
            outp = make_pdf_name(out_dir, orig_path, suffix)
            with open(outp, "wb") as f:
                w.write(f)
        return ok, len(valid)

    writer = PdfWriter()
    for p in valid:
        writer.add_page(reader.pages[p - 1])

    if export_mode == "merge_all":
        if collector is None:
            raise ValueError("collector is required when export_mode is merge_all")
        collector.append(_write_writer_to_temp(writer))
        return ok, len(valid)

    final = make_pdf_name(out_dir, orig_path, merged_suffix)
    with open(final, "wb") as f:
        writer.write(f)
    return ok, len(valid)


def merge_collected_pdfs(temp_pdfs, out_dir, log):
    """Merge batch-collected PDFs into one output file and clean temporary pieces."""
    if not temp_pdfs:
        return None
    from pypdf import PdfReader, PdfWriter

    os.makedirs(out_dir, exist_ok=True)
    writer = PdfWriter()
    try:
        for t in temp_pdfs:
            reader = PdfReader(t)
            for page in reader.pages:
                writer.add_page(page)
        stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
        final = os.path.join(out_dir, f"GoldenLogistics_Merged_{stamp}.pdf")
        with open(final, "wb") as f:
            writer.write(f)
        log(f"[OK] Đã gộp {len(writer.pages)} trang từ {len(temp_pdfs)} phần vào: {final}")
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
    excel_app=None,
):
    import win32com.client

    ok = True
    own_excel = excel_app is None
    excel = excel_app
    wb = None
    try:
        if own_excel:
            excel = win32com.client.Dispatch("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False
        if printer:
            try:
                if excel.ActivePrinter != printer:
                    excel.ActivePrinter = printer
            except Exception as exc:
                log(f"[WARN] Excel không đặt được máy in '{printer}': {exc}")
        wb = excel.Workbooks.Open(os.path.abspath(path), ReadOnly=True)
        ws = wb.Sheets(1)
        _apply_excel_pagesetup(ws, paper_size=paper_size, orientation=orientation, fit_to_width=fit_to_width)
        printed = _print_excel_worksheet(ws, ranges, page_spec, copies)
        if printed:
            spec_info = page_spec or ranges
            log(f"[OK] Excel in (sheet 1, {copies} bản): {path} {spec_info}")
        else:
            log(f"[WARN] Excel bỏ qua (không có trang phù hợp): {path}")
    except Exception as exc:
        ok = False
        log(f"[ERR] Excel lỗi: {path} - {exc}")
    finally:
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
    excel_app=None,
):
    import win32com.client

    ok = True
    own_excel = excel_app is None
    excel = excel_app
    wb = None
    try:
        if own_excel:
            excel = win32com.client.Dispatch("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False
        if printer:
            try:
                if excel.ActivePrinter != printer:
                    excel.ActivePrinter = printer
            except Exception as exc:
                log(f"[WARN] Excel không đặt được máy in '{printer}': {exc}")
        wb = excel.Workbooks.Open(os.path.abspath(path), ReadOnly=True)
        count = wb.Sheets.Count
        printed_sheets = 0
        for i in range(1, count + 1):
            ws = wb.Sheets(i)
            if getattr(ws, "Visible", -1) != -1:
                continue
            _apply_excel_pagesetup(ws, paper_size=paper_size, orientation=orientation, fit_to_width=fit_to_width)
            if _print_excel_worksheet(ws, ranges, page_spec, copies):
                printed_sheets += 1
        spec_info = page_spec or ranges
        log(f"[OK] Excel in (ALL sheets: {printed_sheets}/{count}, {copies} bản, {spec_info}): {path}")
    except Exception as exc:
        ok = False
        log(f"[ERR] Excel lỗi: {path} - {exc}")
    finally:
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
    use_direct_pdf=True,
    pdf_export_mode=None,
    collector=None,
    excel_app=None,
):
    import win32com.client
    from pypdf import PdfReader, PdfWriter

    export_mode = _resolve_export_mode(merge, pdf_export_mode)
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
            try:
                if excel.ActivePrinter != printer:
                    excel.ActivePrinter = printer
            except Exception as exc:
                log(f"[ERR] không thể chọn máy in PDF '{printer}': {exc}")
                return False
        os.makedirs(out_dir, exist_ok=True)
        wb = excel.Workbooks.Open(os.path.abspath(path), ReadOnly=True)
        ws = wb.Sheets(1)
        _apply_excel_pagesetup(ws, paper_size=paper_size, orientation=orientation, fit_to_width=fit_to_width)

        if use_direct_pdf:
            raw_pdf = _make_temp_pdf_path()
            temps.append(raw_pdf)
            ws.ExportAsFixedFormat(0, raw_pdf)
            wb.Close(SaveChanges=False)
            wb = None
            ok, extracted = _extract_pdf_to_outputs(
                raw_pdf, path, pages, page_spec, out_dir, export_mode, collector, log, merged_suffix="pages"
            )
            if ok and extracted > 0:
                log(f"[OK] Excel xuất PDF trực tiếp (sheet 1, {export_mode}): {path}")
        else:
            use_pages, _ = _resolve_sheet_pages_for_print_to_file(ws, pages, page_spec)
            if export_mode in ("merge_per_file", "merge_all"):
                writer = PdfWriter()
                for p in use_pages:
                    tmp = os.path.abspath(make_pdf_name(out_dir, path, f"p{p}_tmp"))
                    temps.append(tmp)
                    ws.PrintOut(From=p, To=p, PrintToFile=True, PrToFileName=tmp)
                    r = PdfReader(tmp)
                    for pg in r.pages:
                        writer.add_page(pg)
                wb.Close(SaveChanges=False)
                wb = None
                if export_mode == "merge_all" and collector is not None:
                    if len(writer.pages) > 0:
                        collector.append(_write_writer_to_temp(writer))
                else:
                    final = make_pdf_name(out_dir, path, "pages")
                    with open(final, "wb") as f:
                        writer.write(f)
                log(f"[OK] Excel xuất PDF (sheet1, {export_mode}): {path}")
            else:
                for p in use_pages:
                    outp = os.path.abspath(make_pdf_name(out_dir, path, f"p{p}"))
                    ws.PrintOut(From=p, To=p, PrintToFile=True, PrToFileName=outp)
                wb.Close(SaveChanges=False)
                wb = None
                log(f"[OK] Excel xuất PDF (sheet1, tách): {path}")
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
    use_direct_pdf=True,
    pdf_export_mode=None,
    collector=None,
    excel_app=None,
):
    import win32com.client
    from pypdf import PdfReader, PdfWriter

    export_mode = _resolve_export_mode(merge, pdf_export_mode)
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
            try:
                if excel.ActivePrinter != printer:
                    excel.ActivePrinter = printer
            except Exception as exc:
                log(f"[ERR] không thể chọn máy in PDF '{printer}': {exc}")
                return False
        os.makedirs(out_dir, exist_ok=True)
        wb = excel.Workbooks.Open(os.path.abspath(path), ReadOnly=True)
        count = wb.Sheets.Count

        if use_direct_pdf:
            writer = PdfWriter() if export_mode in ("merge_per_file", "merge_all") else None
            total_extracted = 0
            for i in range(1, count + 1):
                ws = wb.Sheets(i)
                if getattr(ws, "Visible", -1) != -1:
                    continue
                _apply_excel_pagesetup(ws, paper_size=paper_size, orientation=orientation, fit_to_width=fit_to_width)
                safe = "".join(ch for ch in ws.Name if ch not in '\\/:*?"<>|') or f"S{i}"
                raw_sheet_pdf = _make_temp_pdf_path()
                temps.append(raw_sheet_pdf)
                try:
                    ws.ExportAsFixedFormat(0, raw_sheet_pdf)
                except Exception as exc:
                    log(f"[WARN] Bỏ qua sheet '{ws.Name}' ({exc})")
                    continue
                reader = PdfReader(raw_sheet_pdf)
                valid, sheet_ok = _collect_valid_pages(reader, page_spec, pages, f"{path} [{ws.Name}]", log)
                if not sheet_ok:
                    ok = False
                total_extracted += len(valid)
                if export_mode == "split":
                    for p in valid:
                        sw = PdfWriter()
                        sw.add_page(reader.pages[p - 1])
                        outp = make_pdf_name(out_dir, path, f"{safe}_p{p}")
                        with open(outp, "wb") as f:
                            sw.write(f)
                else:
                    for p in valid:
                        writer.add_page(reader.pages[p - 1])
            wb.Close(SaveChanges=False)
            wb = None
            if writer is not None and len(writer.pages) > 0:
                if export_mode == "merge_all" and collector is not None:
                    collector.append(_write_writer_to_temp(writer))
                else:
                    final = make_pdf_name(out_dir, path, "allsheets_pages")
                    with open(final, "wb") as f:
                        writer.write(f)
            if ok and total_extracted > 0:
                log(f"[OK] Excel xuất PDF trực tiếp (ALL sheets, {export_mode}): {path}")
            elif not ok:
                log(f"[WARN] Excel xuất PDF có trang vượt giới hạn (ALL sheets, {export_mode}): {path}")
        else:
            writer = PdfWriter() if export_mode in ("merge_per_file", "merge_all") else None
            for i in range(1, count + 1):
                ws = wb.Sheets(i)
                if getattr(ws, "Visible", -1) != -1:
                    continue
                _apply_excel_pagesetup(ws, paper_size=paper_size, orientation=orientation, fit_to_width=fit_to_width)
                safe = "".join(ch for ch in ws.Name if ch not in '\\/:*?"<>|') or f"S{i}"
                use_pages, _ = _resolve_sheet_pages_for_print_to_file(ws, pages, page_spec)
                if export_mode == "split":
                    for p in use_pages:
                        outp = os.path.abspath(make_pdf_name(out_dir, path, f"{safe}_p{p}"))
                        ws.PrintOut(From=p, To=p, PrintToFile=True, PrToFileName=outp)
                else:
                    for p in use_pages:
                        tmp = os.path.abspath(make_pdf_name(out_dir, path, f"{safe}_p{p}_tmp"))
                        temps.append(tmp)
                        ws.PrintOut(From=p, To=p, PrintToFile=True, PrToFileName=tmp)
                        r = PdfReader(tmp)
                        for pg in r.pages:
                            writer.add_page(pg)
            wb.Close(SaveChanges=False)
            wb = None
            if writer is not None and len(writer.pages) > 0:
                if export_mode == "merge_all" and collector is not None:
                    collector.append(_write_writer_to_temp(writer))
                else:
                    final = make_pdf_name(out_dir, path, "allsheets_pages")
                    with open(final, "wb") as f:
                        writer.write(f)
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
    orientation="auto",
    word_app=None,
):
    import win32com.client

    wd_print_all = 0
    wd_print_from_to = 4
    wd_statistic_pages = 2
    own_word = word_app is None
    word = word_app
    doc = None
    ok = True
    copies = max(1, int(copies or 1))
    try:
        if own_word:
            word = win32com.client.Dispatch("Word.Application")
            word.Visible = False
        if printer:
            try:
                if word.ActivePrinter != printer:
                    word.ActivePrinter = printer
            except Exception as exc:
                log(f"[WARN] Word không đặt được máy in '{printer}': {exc}")
        doc = word.Documents.Open(os.path.abspath(path), ReadOnly=True)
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
    orientation="auto",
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
            try:
                if word.ActivePrinter != printer:
                    word.ActivePrinter = printer
            except Exception as exc:
                log(f"[ERR] không thể chọn máy in PDF '{printer}': {exc}")
                return False
        os.makedirs(out_dir, exist_ok=True)
        doc = word.Documents.Open(os.path.abspath(path), ReadOnly=True)
        _apply_word_pagesetup(doc, orientation=orientation)

        if use_direct_pdf:
            raw_pdf = _make_temp_pdf_path()
            temps.append(raw_pdf)
            doc.ExportAsFixedFormat(OutputFileName=raw_pdf, ExportFormat=wd_export_pdf)
            doc.Close(SaveChanges=False)
            doc = None
            ok, extracted = _extract_pdf_to_outputs(
                raw_pdf, path, pages, page_spec, out_dir, export_mode, collector, log, merged_suffix="pages"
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

            if export_mode in ("merge_per_file", "merge_all"):
                writer = PdfWriter()
                for p in use_pages:
                    tmp = os.path.abspath(make_pdf_name(out_dir, path, f"p{p}_tmp"))
                    temps.append(tmp)
                    doc.PrintOut(Range=wd_print_from_to, From=str(p), To=str(p), PrintToFile=True, OutputFileName=tmp)
                    r = PdfReader(tmp)
                    for pg in r.pages:
                        writer.add_page(pg)
                doc.Close(SaveChanges=False)
                doc = None
                if len(writer.pages) > 0:
                    if export_mode == "merge_all" and collector is not None:
                        collector.append(_write_writer_to_temp(writer))
                    else:
                        final = make_pdf_name(out_dir, path, "pages")
                        with open(final, "wb") as f:
                            writer.write(f)
                log(f"[OK] Word xuất PDF ({export_mode}): {path}")
            else:
                for p in use_pages:
                    outp = os.path.abspath(make_pdf_name(out_dir, path, f"p{p}"))
                    doc.PrintOut(Range=wd_print_from_to, From=str(p), To=str(p), PrintToFile=True, OutputFileName=outp)
                doc.Close(SaveChanges=False)
                doc = None
                log(f"[OK] Word xuất PDF (tách): {path}")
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
    temp_registry=None,
):
    try:
        from pypdf import PdfReader, PdfWriter
    except Exception:
        log("[ERR] Thiếu pypdf: pip install pypdf")
        return False
    import win32api
    import win32print

    ok = True
    copies = max(1, int(copies or 1))
    default_before = None
    if printer:
        try:
            default_before = win32print.GetDefaultPrinter()
            if default_before != printer:
                win32print.SetDefaultPrinter(printer)
        except Exception as exc:
            log(f"[WARN] không đặt được máy in mặc định '{printer}': {exc}")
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

        if mode == "all" and total > 0:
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
            writer = PdfWriter()
            for p in valid:
                writer.add_page(reader.pages[p - 1])
            target_path = _write_writer_to_temp(writer)
            if temp_registry is not None:
                temp_registry.append(target_path)

        for idx in range(copies):
            win32api.ShellExecute(0, "print", os.path.abspath(target_path), None, ".", 0)
            if idx + 1 < copies:
                time.sleep(0.35)
        log(f"[OK] PDF in ({copies} bản): {path} ({page_spec or ranges})")
    except Exception as exc:
        ok = False
        log(f"[ERR] PDF lỗi: {path} - {exc}")
    finally:
        if default_before and printer and default_before != printer:
            try:
                win32print.SetDefaultPrinter(default_before)
            except Exception:
                pass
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
    pdf_export_mode=None,
    collector=None,
):
    export_mode = _resolve_export_mode(merge, pdf_export_mode)
    ok = True
    try:
        os.makedirs(out_dir, exist_ok=True)
        ok, extracted = _extract_pdf_to_outputs(
            path, path, pages, page_spec, out_dir, export_mode, collector, log, merged_suffix="pages"
        )
        if ok and extracted > 0:
            log(f"[OK] PDF trích ({export_mode}): {path}")
    except Exception as exc:
        ok = False
        log(f"[ERR] PDF xuất lỗi: {path} - {exc}")
    return ok
