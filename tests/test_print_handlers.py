import os
import tempfile
import unittest
from types import SimpleNamespace
from unittest.mock import MagicMock, patch

from pypdf import PageObject, PdfReader, PdfWriter

import print_handlers as ph


def _make_blank_pdf(path, num_pages, width=595, height=842):
    writer = PdfWriter()
    for _ in range(num_pages):
        writer.add_blank_page(width=width, height=height)
    with open(path, "wb") as f:
        writer.write(f)


class _SheetsCollection:
    def __init__(self, sheets):
        self._sheets = list(sheets)
        self.Count = len(self._sheets)

    def __call__(self, idx):
        return self._sheets[idx - 1]


def _make_mock_excel_sheet(name="Sheet1", visible=-1, page_count=4):
    ws = MagicMock()
    ws.Name = name
    ws.Visible = visible
    ws.PageSetup = SimpleNamespace(
        PaperSize=9,
        Orientation=1,
        Zoom=100,
        FitToPagesWide=False,
        FitToPagesTall=False,
        Pages=SimpleNamespace(Count=page_count),
    )

    def fake_export(export_type, filename):
        _ = export_type
        _make_blank_pdf(filename, page_count)

    ws.ExportAsFixedFormat.side_effect = fake_export
    return ws


class TestPrintHandlers(unittest.TestCase):
    def test_handlers_available(self):
        names = [
            "excel_print_first_sheet_ranges",
            "excel_print_all_sheets_ranges",
            "excel_export_first_sheet",
            "excel_export_all_sheets_pages",
            "word_print_ranges",
            "word_export_pdf",
            "pdf_print_ranges",
            "pdf_export",
            "check_printer_duplex",
            "PrinterConfigGuard",
            "OfficeSession",
            "merge_collected_pdfs",
            "impose_nup_pages",
        ]
        for name in names:
            self.assertTrue(hasattr(ph, name), name)

    def test_check_printer_duplex(self):
        with patch("win32print.OpenPrinter", return_value=123), \
             patch("win32print.GetPrinter", return_value={"pPortName": "USB001"}), \
             patch("win32print.DeviceCapabilities", return_value=1), \
             patch("win32print.ClosePrinter") as mock_close:
            self.assertIs(ph.check_printer_duplex("PrinterX"), True)
            mock_close.assert_called_once_with(123)

        with patch("win32print.OpenPrinter", return_value=123), \
             patch("win32print.GetPrinter", return_value={"pPortName": "USB001"}), \
             patch("win32print.DeviceCapabilities", return_value=0), \
             patch("win32print.ClosePrinter"):
            self.assertIs(ph.check_printer_duplex("PrinterX"), False)

        with patch("win32print.OpenPrinter", side_effect=RuntimeError("offline")):
            self.assertIsNone(ph.check_printer_duplex("PrinterX"))

    def test_printer_config_guard_sets_and_restores(self):
        devmode = SimpleNamespace(PaperSize=9, Duplex=1, Orientation=1, Fields=0)
        pinfo = {"pPortName": "USB001", "pDevMode": devmode}

        with patch("win32print.GetDefaultPrinter", return_value="OldDef"), \
             patch("win32print.SetDefaultPrinter") as mock_set_def, \
             patch("win32print.OpenPrinter", return_value=999), \
             patch("win32print.GetPrinter", return_value=pinfo), \
             patch("win32print.DeviceCapabilities", return_value=1), \
             patch("win32print.SetPrinter") as mock_set, \
             patch("win32print.ClosePrinter") as mock_close:
            logs = []
            with ph.PrinterConfigGuard("Canon", paper_size="A5", duplex_mode="long", orientation="landscape", log=logs.append):
                self.assertEqual(devmode.PaperSize, 11)
                self.assertEqual(devmode.Duplex, 2)
                self.assertEqual(devmode.Orientation, 2)

            self.assertEqual(devmode.PaperSize, 9)
            self.assertEqual(devmode.Duplex, 1)
            self.assertEqual(devmode.Orientation, 1)
            self.assertEqual(mock_set.call_count, 2)
            mock_close.assert_called_once_with(999)
            mock_set_def.assert_any_call("Canon")
            mock_set_def.assert_any_call("OldDef")

    def test_printer_config_guard_network_non_admin_and_level9_fallback(self):
        devmode = SimpleNamespace(PaperSize=9, Duplex=1, Orientation=1, Fields=0)

        def fake_open(name, defaults=None):
            if defaults and defaults.get("DesiredAccess") == 0xF000C:
                raise PermissionError(5, "OpenPrinter", "Access is denied.")
            return 777

        def fake_get(handle, level):
            _ = handle
            if level == 9:
                return {"pDevMode": None}
            return {"pPortName": "USB002", "pDevMode": devmode}

        # Case A: A4 + simplex already matches -> zero SetPrinter calls and zero warnings!
        logs_a = []
        with patch("win32print.GetDefaultPrinter", return_value=r"\\May001\Canon LBP2900"), \
             patch("win32print.OpenPrinter", side_effect=fake_open), \
             patch("win32print.GetPrinter", side_effect=fake_get), \
             patch("win32print.SetPrinter") as mock_set_a, \
             patch("win32print.ClosePrinter") as mock_close_a:
            with ph.PrinterConfigGuard(r"\\May001\Canon LBP2900", paper_size="A4", duplex_mode="simplex", log=logs_a.append):
                pass
            mock_set_a.assert_not_called()
            self.assertEqual(logs_a, [])
            mock_close_a.assert_called_once_with(777)

        # Case B: Duplex change on network printer -> falls back to level 9 per-user SetPrinter and restores!
        logs_b = []
        with patch("win32print.GetDefaultPrinter", return_value=r"\\MRTUAN\Canon LBP3300"), \
             patch("win32print.OpenPrinter", side_effect=fake_open), \
             patch("win32print.GetPrinter", side_effect=fake_get), \
             patch("win32print.DeviceCapabilities", return_value=1), \
             patch("win32print.SetPrinter") as mock_set_b, \
             patch("win32print.ClosePrinter"):
            with ph.PrinterConfigGuard(r"\\MRTUAN\Canon LBP3300", paper_size="A4", duplex_mode="long", log=logs_b.append):
                self.assertEqual(devmode.Duplex, 2)
            self.assertEqual(devmode.Duplex, 1)
            self.assertEqual(mock_set_b.call_count, 2)
            self.assertEqual(mock_set_b.call_args_list[0].args[1], 9)

    def test_excel_printer_port_suffix_resolution(self):
        class StrictExcelMock:
            def __init__(self):
                self._ap = "Microsoft Print to PDF on Ne01:"
                self.Version = "16.0"

            @property
            def ActivePrinter(self):
                return self._ap

            @ActivePrinter.setter
            def ActivePrinter(self, val):
                if val != r"\\May001\Canon LBP2900 on Ne06:":
                    raise RuntimeError("Unable to set the ActivePrinter property")
                self._ap = val

        excel_obj = StrictExcelMock()
        logs = []
        with patch.object(ph, "lookup_printer_port", return_value="Ne06:"):
            ok = ph._set_office_printer(excel_obj, r"\\May001\Canon LBP2900", app_label="Excel", log=logs.append)
        self.assertTrue(ok)
        self.assertEqual(excel_obj.ActivePrinter, r"\\May001\Canon LBP2900 on Ne06:")
        self.assertEqual(logs, [])

    def test_excel_skips_very_hidden_first_sheet(self):
        logs = []
        ws_very_hidden = _make_mock_excel_sheet("000000", visible=2, page_count=0)
        ws_very_hidden.PrintOut.side_effect = RuntimeError("PrintOut method of Worksheet class failed")
        ws_invoice = _make_mock_excel_sheet("COMMERCIAL INVOICE", visible=-1, page_count=2)

        wb = MagicMock()
        wb.Sheets = _SheetsCollection([ws_very_hidden, ws_invoice])
        excel = MagicMock()
        excel.ActivePrinter = r"\\May001\Canon LBP2900 on Ne06:"
        excel.Workbooks.Open.return_value = wb

        ok = ph.excel_print_first_sheet_ranges(
            r"D:\Docs\JYE-VN-YJ-07122026.xlsx",
            [(1, 1)],
            r"\\May001\Canon LBP2900",
            logs.append,
            page_spec="1",
            excel_app=excel,
        )
        self.assertTrue(ok)
        ws_very_hidden.PrintOut.assert_not_called()
        ws_invoice.PrintOut.assert_called_once_with(From=1, To=1, Copies=1, Collate=True)

    def test_impose_nup_pages_and_duplex_combination(self):
        src_pages = [PageObject.create_blank_page(width=595, height=842) for _ in range(8)]
        src_pages[1].rotate(90)

        # 2-up on 8 portrait pages -> 4 landscape A4 faces
        w2 = ph.impose_nup_pages(src_pages, pages_per_sheet=2, paper_size="A4", orientation="auto")
        self.assertEqual(len(w2.pages), 4)
        self.assertGreater(float(w2.pages[0].mediabox.width), float(w2.pages[0].mediabox.height))

        # 4-up on 8 portrait pages -> 2 portrait A4 faces
        w4 = ph.impose_nup_pages(src_pages, pages_per_sheet=4, paper_size="A4", orientation="auto")
        self.assertEqual(len(w4.pages), 2)
        self.assertLess(float(w4.pages[0].mediabox.width), float(w4.pages[0].mediabox.height))

        # 6-up on 8 pages -> 2 faces; 9-up on 10 pages -> 2 faces
        self.assertEqual(len(ph.impose_nup_pages(src_pages, pages_per_sheet=6).pages), 2)
        ten_pages = src_pages + [PageObject.create_blank_page(width=595, height=842) for _ in range(2)]
        self.assertEqual(len(ph.impose_nup_pages(ten_pages, pages_per_sheet=9).pages), 2)

        # Combined N-up (2 pages/side) + Duplex ("long") print job on 8-page PDF -> 4-face temp PDF sent to duplex printer
        devmode = SimpleNamespace(PaperSize=9, Duplex=1, Orientation=1, Fields=0)
        pinfo = {"pPortName": "USB001", "pDevMode": devmode}
        with tempfile.TemporaryDirectory() as tmp:
            pdf8 = os.path.join(tmp, "8pages.pdf")
            _make_blank_pdf(pdf8, 8)
            temp_reg = []
            logs = []
            with patch("win32print.GetDefaultPrinter", return_value="LBP3300"), \
                 patch("win32print.OpenPrinter", return_value=111), \
                 patch("win32print.GetPrinter", return_value=pinfo), \
                 patch("win32print.DeviceCapabilities", return_value=1), \
                 patch("win32print.SetPrinter"), \
                 patch("win32print.ClosePrinter"), \
                 patch("win32api.ShellExecute") as mock_shell:
                with ph.PrinterConfigGuard("LBP3300", paper_size="A4", duplex_mode="long", log=logs.append):
                    self.assertEqual(devmode.Duplex, 2)
                    ok = ph.pdf_print_ranges(
                        pdf8,
                        [(1, 8)],
                        "LBP3300",
                        logs.append,
                        page_spec="all",
                        copies=1,
                        pages_per_sheet=2,
                        temp_registry=temp_reg,
                    )
                    self.assertTrue(ok)
                self.assertEqual(devmode.Duplex, 1)
                self.assertEqual(len(temp_reg), 1)
                # 8 pages at 2/side = 4 faces -> on duplex printer prints on 2 physical sheets!
                self.assertEqual(len(PdfReader(temp_reg[0]).pages), 4)
                mock_shell.assert_called_once()
            ph.cleanup_temp_files(temp_reg)

    def test_excel_print_handlers_mocked_com(self):
        logs = []
        ws1 = _make_mock_excel_sheet("S1", visible=-1, page_count=4)
        ws_hidden = _make_mock_excel_sheet("Hidden", visible=0, page_count=2)
        ws2 = _make_mock_excel_sheet("S2", visible=-1, page_count=3)

        wb = MagicMock()
        wb.Sheets = _SheetsCollection([ws1, ws_hidden, ws2])

        excel = MagicMock()
        excel.ActivePrinter = "Canon"
        excel.Workbooks.Open.return_value = wb

        mixed_path = "C:/folder/sub/report.xlsx"
        ok1 = ph.excel_print_first_sheet_ranges(
            mixed_path,
            [(1, 1)],
            "Canon",
            logs.append,
            page_spec="odd",
            copies=2,
            paper_size="A5",
            orientation="landscape",
            fit_to_width=True,
            excel_app=excel,
        )
        self.assertTrue(ok1)
        excel.Workbooks.Open.assert_called_with(os.path.abspath(mixed_path), ReadOnly=True)
        wb.Close.assert_called_with(SaveChanges=False)
        excel.Quit.assert_not_called()
        self.assertEqual(ws1.PageSetup.PaperSize, 11)
        self.assertEqual(ws1.PageSetup.Orientation, 2)
        self.assertFalse(ws1.PageSetup.Zoom)
        self.assertEqual(ws1.PageSetup.FitToPagesWide, 1)
        ws1.PrintOut.assert_any_call(From=1, To=1, Copies=2, Collate=True)
        ws1.PrintOut.assert_any_call(From=3, To=3, Copies=2, Collate=True)

        # Excel N-up print (pages_per_sheet=2 on 4-page sheet -> 2-page temp PDF via ShellExecute)
        temp_reg = []
        with patch("win32print.GetDefaultPrinter", return_value="Canon"), \
             patch("win32api.ShellExecute") as mock_shell:
            ok_nup = ph.excel_print_first_sheet_ranges(
                mixed_path,
                [(1, 1)],
                "Canon",
                logs.append,
                page_spec="all",
                pages_per_sheet=2,
                temp_registry=temp_reg,
                excel_app=excel,
            )
            self.assertTrue(ok_nup)
            self.assertEqual(len(temp_reg), 1)
            self.assertEqual(len(PdfReader(temp_reg[0]).pages), 2)
            mock_shell.assert_called_once()
        ph.cleanup_temp_files(temp_reg)

        ws1.PrintOut.reset_mock()
        ws2.PrintOut.reset_mock()
        ws_hidden.PrintOut.reset_mock()
        ok2 = ph.excel_print_all_sheets_ranges(
            mixed_path,
            [(1, 1)],
            "Canon",
            logs.append,
            page_spec="all",
            copies=3,
            paper_size="A4",
            orientation="portrait",
            excel_app=excel,
        )
        self.assertTrue(ok2)
        ws1.PrintOut.assert_called_once_with(Copies=3, Collate=True)
        ws2.PrintOut.assert_called_once_with(Copies=3, Collate=True)
        ws_hidden.PrintOut.assert_not_called()

    def test_excel_direct_pdf_export_mocked_com(self):
        logs = []
        with tempfile.TemporaryDirectory() as tmp:
            out_dir = os.path.join(tmp, "out")
            in_path = os.path.join(tmp, "PhieuKho.xlsx")
            ws1 = _make_mock_excel_sheet("TongHop", visible=-1, page_count=4)
            ws_hidden = _make_mock_excel_sheet("An", visible=2, page_count=2)
            ws2 = _make_mock_excel_sheet("ChiTiet", visible=-1, page_count=3)

            wb = MagicMock()
            wb.Sheets = _SheetsCollection([ws1, ws_hidden, ws2])

            excel = MagicMock()
            excel.Workbooks.Open.return_value = wb

            self.assertTrue(
                ph.excel_export_first_sheet(
                    in_path,
                    [1],
                    [(1, 1)],
                    None,
                    out_dir,
                    False,
                    logs.append,
                    page_spec="even",
                    use_direct_pdf=True,
                    pdf_export_mode="split",
                    excel_app=excel,
                )
            )
            self.assertTrue(os.path.exists(os.path.join(out_dir, "PhieuKho_p2.pdf")))
            self.assertTrue(os.path.exists(os.path.join(out_dir, "PhieuKho_p4.pdf")))

            # All sheets merge_per_file with pages_per_sheet=2 (7 raw pages -> 4 N-up sheets)
            self.assertTrue(
                ph.excel_export_all_sheets_pages(
                    in_path,
                    [1],
                    [(1, 1)],
                    None,
                    out_dir,
                    True,
                    logs.append,
                    page_spec="all",
                    pages_per_sheet=2,
                    use_direct_pdf=True,
                    pdf_export_mode="merge_per_file",
                    excel_app=excel,
                )
            )
            merged_all_sheets = os.path.join(out_dir, "PhieuKho_allsheets_pages.pdf")
            self.assertTrue(os.path.exists(merged_all_sheets))
            self.assertEqual(len(PdfReader(merged_all_sheets).pages), 4)

    def test_word_handlers_mocked_com(self):
        logs = []
        with tempfile.TemporaryDirectory() as tmp:
            out_dir = os.path.join(tmp, "out")
            doc_path = os.path.join(tmp, "HopDong.docx")

            doc = MagicMock()
            doc.PageSetup = SimpleNamespace(Orientation=0)
            doc.ComputeStatistics.return_value = 5

            def fake_word_export(OutputFileName, ExportFormat):
                _ = ExportFormat
                _make_blank_pdf(OutputFileName, 5)

            doc.ExportAsFixedFormat.side_effect = fake_word_export
            word = MagicMock()
            word.ActivePrinter = "Canon"
            word.Documents.Open.return_value = doc

            self.assertTrue(
                ph.word_print_ranges(
                    doc_path,
                    [(1, 1)],
                    "Canon",
                    logs.append,
                    page_spec="even",
                    copies=2,
                    orientation="landscape",
                    word_app=word,
                )
            )
            word.Documents.Open.assert_called_with(os.path.abspath(doc_path), ReadOnly=True)
            self.assertEqual(doc.PageSetup.Orientation, 1)
            doc.PrintOut.assert_any_call(Range=4, From="2", To="2", Copies=2, Collate=True)
            doc.PrintOut.assert_any_call(Range=4, From="4", To="4", Copies=2, Collate=True)
            doc.Close.assert_called_with(SaveChanges=False)
            word.Quit.assert_not_called()

            self.assertTrue(
                ph.word_export_pdf(
                    doc_path,
                    [1],
                    [(1, 1)],
                    None,
                    out_dir,
                    True,
                    logs.append,
                    page_spec="all",
                    pages_per_sheet=2,
                    use_direct_pdf=True,
                    pdf_export_mode="merge_per_file",
                    word_app=word,
                )
            )
            word_pdf = os.path.join(out_dir, "HopDong_pages.pdf")
            self.assertTrue(os.path.exists(word_pdf))
            self.assertEqual(len(PdfReader(word_pdf).pages), 3)

    def test_pdf_print_ranges_mocked_shell_and_printers(self):
        logs = []
        with tempfile.TemporaryDirectory() as tmp:
            pdf_path = os.path.join(tmp, "sample.pdf")
            _make_blank_pdf(pdf_path, 4)
            temp_registry = []

            with patch("win32print.GetDefaultPrinter", return_value="DefaultPrn"), \
                 patch("win32print.SetDefaultPrinter") as mock_set_def, \
                 patch("win32api.ShellExecute") as mock_shell, \
                 patch("time.sleep"):
                self.assertTrue(
                    ph.pdf_print_ranges(
                        pdf_path,
                        [(1, 1)],
                        "Canon",
                        logs.append,
                        page_spec="all",
                        copies=2,
                        temp_registry=temp_registry,
                    )
                )
                self.assertEqual(mock_shell.call_count, 2)
                mock_shell.assert_called_with(0, "print", os.path.abspath(pdf_path), None, ".", 0)
                mock_set_def.assert_any_call("Canon")
                mock_set_def.assert_any_call("DefaultPrn")

                mock_shell.reset_mock()
                self.assertTrue(
                    ph.pdf_print_ranges(
                        pdf_path,
                        [(1, 1)],
                        "Canon",
                        logs.append,
                        page_spec="odd",
                        copies=1,
                        temp_registry=temp_registry,
                    )
                )
                self.assertEqual(len(temp_registry), 1)
                self.assertEqual(len(PdfReader(temp_registry[0]).pages), 2)
                ph.cleanup_temp_files(temp_registry)

    def test_pdf_export_keywords_and_merge_all(self):
        logs = []
        with tempfile.TemporaryDirectory() as tmp:
            pdf1 = os.path.join(tmp, "doc1.pdf")
            pdf2 = os.path.join(tmp, "doc2.pdf")
            pdf_one = os.path.join(tmp, "onepage.pdf")
            out_dir = os.path.join(tmp, "out")
            _make_blank_pdf(pdf1, 4)
            _make_blank_pdf(pdf2, 3)
            _make_blank_pdf(pdf_one, 1)

            self.assertTrue(
                ph.pdf_export(pdf1, [1], [(1, 1)], out_dir, True, logs.append, page_spec="odd", pdf_export_mode="merge_per_file")
            )
            odd_out = os.path.join(out_dir, "doc1_pages.pdf")
            self.assertTrue(os.path.exists(odd_out))
            self.assertEqual(len(PdfReader(odd_out).pages), 2)

            one_logs = []
            self.assertTrue(
                ph.pdf_export(pdf_one, [1], [(1, 1)], out_dir, True, one_logs.append, page_spec="even", pdf_export_mode="merge_per_file")
            )
            self.assertTrue(any("[WARN]" in m for m in one_logs))
            self.assertFalse(any("[OK]" in m for m in one_logs))

            collector = []
            self.assertTrue(
                ph.pdf_export(pdf1, [1], [(1, 1)], out_dir, True, logs.append, page_spec="all", pdf_export_mode="merge_all", collector=collector)
            )
            self.assertTrue(
                ph.pdf_export(pdf2, [1], [(1, 1)], out_dir, True, logs.append, page_spec="even", pdf_export_mode="merge_all", collector=collector)
            )
            self.assertEqual(len(collector), 2)
            merged_path = ph.merge_collected_pdfs(collector, out_dir, logs.append, pages_per_sheet=2)
            self.assertIsNotNone(merged_path)
            self.assertTrue(os.path.exists(merged_path))
            # 5 raw pages (4 + 1) at 2 pages/sheet = 3 N-up pages
            self.assertEqual(len(PdfReader(merged_path).pages), 3)
            for temp_p in collector:
                self.assertFalse(os.path.exists(temp_p))


if __name__ == "__main__":
    unittest.main()
