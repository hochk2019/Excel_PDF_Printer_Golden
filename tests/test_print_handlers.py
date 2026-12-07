import os
import tempfile
import unittest
from types import SimpleNamespace
from unittest.mock import MagicMock, patch

from pypdf import PdfReader, PdfWriter

import print_handlers as ph


def _make_blank_pdf(path, num_pages):
    writer = PdfWriter()
    for _ in range(num_pages):
        writer.add_blank_page(width=200, height=200)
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
        self_check = (export_type, filename)
        _ = self_check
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

        with patch("win32print.OpenPrinter", return_value=999), \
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
        # First sheet with odd pages, copies=2, A5, landscape, fit_to_width=True, reused excel_app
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

        # All sheets with page_spec="all", skips hidden sheet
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

            # 1) First sheet split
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

            # 2) All sheets merge_per_file (skips hidden sheet; 4 + 3 pages -> all -> 7 pages)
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
                    use_direct_pdf=True,
                    pdf_export_mode="merge_per_file",
                    excel_app=excel,
                )
            )
            merged_all_sheets = os.path.join(out_dir, "PhieuKho_allsheets_pages.pdf")
            self.assertTrue(os.path.exists(merged_all_sheets))
            self.assertEqual(len(PdfReader(merged_all_sheets).pages), 7)

            # 3) merge_all collector
            collector = []
            self.assertTrue(
                ph.excel_export_first_sheet(
                    in_path,
                    [1],
                    [(1, 1)],
                    None,
                    out_dir,
                    True,
                    logs.append,
                    page_spec="1,3",
                    use_direct_pdf=True,
                    pdf_export_mode="merge_all",
                    collector=collector,
                    excel_app=excel,
                )
            )
            self.assertEqual(len(collector), 1)
            self.assertEqual(len(PdfReader(collector[0]).pages), 2)
            ph.cleanup_temp_files(collector)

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
                    page_spec="odd",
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
                # 1) "all" prints original file directly, 2 copies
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

                # 2) "odd" creates one 2-page temp PDF tracked in temp_registry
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

            # odd pages of doc1 -> pages 1, 3 (2 pages)
            self.assertTrue(
                ph.pdf_export(pdf1, [1], [(1, 1)], out_dir, True, logs.append, page_spec="odd", pdf_export_mode="merge_per_file")
            )
            odd_out = os.path.join(out_dir, "doc1_pages.pdf")
            self.assertTrue(os.path.exists(odd_out))
            self.assertEqual(len(PdfReader(odd_out).pages), 2)

            # even pages on a 1-page PDF logs warning and NOT false [OK]
            one_logs = []
            self.assertTrue(
                ph.pdf_export(pdf_one, [1], [(1, 1)], out_dir, True, one_logs.append, page_spec="even", pdf_export_mode="merge_per_file")
            )
            self.assertTrue(any("[WARN]" in m for m in one_logs))
            self.assertFalse(any("[OK]" in m for m in one_logs))

            # all pages across both docs merged into 1 batch PDF
            collector = []
            self.assertTrue(
                ph.pdf_export(pdf1, [1], [(1, 1)], out_dir, True, logs.append, page_spec="all", pdf_export_mode="merge_all", collector=collector)
            )
            self.assertTrue(
                ph.pdf_export(pdf2, [1], [(1, 1)], out_dir, True, logs.append, page_spec="even", pdf_export_mode="merge_all", collector=collector)
            )
            self.assertEqual(len(collector), 2)
            merged_path = ph.merge_collected_pdfs(collector, out_dir, logs.append)
            self.assertIsNotNone(merged_path)
            self.assertTrue(os.path.exists(merged_path))
            self.assertEqual(len(PdfReader(merged_path).pages), 5)
            for temp_p in collector:
                self.assertFalse(os.path.exists(temp_p))


if __name__ == "__main__":
    unittest.main()
