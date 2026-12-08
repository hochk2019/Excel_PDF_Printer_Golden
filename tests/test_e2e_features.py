import csv
import os
import tempfile
import time
import unittest
from unittest.mock import patch

from pypdf import PdfReader, PdfWriter

import print_excel_first_page_pro4_fix as app_mod


def _make_pdf(path, pages):
    w = PdfWriter()
    for _ in range(pages):
        w.add_blank_page(width=200, height=200)
    with open(path, "wb") as f:
        w.write(f)


class TestE2EFeatures(unittest.TestCase):
    def _pump_until_done(self, app, timeout_sec=10.0):
        deadline = time.time() + timeout_sec
        while app.is_running and time.time() < deadline:
            app.update()
            time.sleep(0.02)
        app.update()
        self.assertFalse(app.is_running, "Worker thread did not finish before timeout")

    def test_full_app_workflow_filtering_ui_and_pdf_batch(self):
        with tempfile.TemporaryDirectory() as tmp:
            src_dir = os.path.join(tmp, "source")
            sub_dir = os.path.join(src_dir, "sub")
            extra_dir = os.path.join(tmp, "extra")
            out_dir = os.path.join(tmp, "out_pdf")
            log_dir = os.path.join(tmp, "logs")
            os.makedirs(sub_dir, exist_ok=True)
            os.makedirs(extra_dir, exist_ok=True)

            tokhai_pdf = os.path.join(src_dir, "Tokhai_HQ_01.pdf")
            baocao_pdf = os.path.join(sub_dir, "Baocao_T12.pdf")
            extra_xlsx = os.path.join(extra_dir, "Tokhai_Phieu.xlsx")
            extra_pdf = os.path.join(extra_dir, "HoaDon_Le.pdf")

            _make_pdf(tokhai_pdf, 4)
            _make_pdf(baocao_pdf, 3)
            _make_pdf(extra_pdf, 2)
            with open(extra_xlsx, "w", encoding="utf-8") as f:
                f.write("dummy")

            # Set distinct mtimes for sorting & date-filter tests
            t_old = time.time() - 5 * 86400
            t_new = time.time()
            os.utime(tokhai_pdf, (t_old, t_old))
            os.utime(baocao_pdf, (t_new, t_new))

            cfg_path = os.path.join(tmp, "config.json")
            readme_path = os.path.join(tmp, "README_HDSD.txt")

            with patch.object(app_mod, "CONFIG_FILE", cfg_path), \
                 patch.object(app_mod, "README_FILE", readme_path), \
                 patch.object(app_mod, "get_printers", return_value=(["Canon LBP2900", "Microsoft Print to PDF"], "Canon LBP2900")), \
                 patch.object(app_mod, "check_printer_duplex", return_value=True):
                app = app_mod.App()
                try:
                    app.update()

                    # 1. Verify initial disabled button styling (no bright red disabled Cancel button)
                    self.assertEqual(str(app.cancel_btn.cget("state")), "disabled")
                    self.assertEqual(app.cancel_btn.cget("bg"), "#F1F5F9")
                    self.assertEqual(app.pause_btn.cget("bg"), "#F1F5F9")
                    self.assertEqual(app.retry_btn.cget("bg"), "#F1F5F9")

                    # 2. Verify everyday Vietnamese duplex labels map cleanly
                    self.assertIn("2 mặt — Lật như sách (cạnh dài)", app.duplex_labels)
                    self.assertIn("2 mặt — Lật lên như lịch (cạnh ngắn)", app.duplex_labels)
                    app.duplex_label_var.set("2 mặt — Lật như sách (cạnh dài)")
                    app._on_duplex_combo_change()
                    self.assertEqual(app.duplex_mode.get(), "long")
                    app.pages_per_sheet.set(2)
                    app.printer_supports_duplex = True
                    app.update_summary()
                    self.assertIn("4 trang/tờ (2 mặt)", app.nup_hint_label.cget("text"))
                    app.pages_per_sheet.set(1)
                    app.duplex_label_var.set("2 mặt — Lật lên như lịch (cạnh ngắn)")
                    app._on_duplex_combo_change()
                    self.assertEqual(app.duplex_mode.get(), "short")

                    # 3. Verify folder + file lẻ adding (and auto-enabling unchecked file type!)
                    app.use_excel.set(True)
                    app.use_word.set(False)
                    app.use_pdf.set(False)
                    app.folders = [src_dir]
                    app.extra_files = [extra_xlsx]

                    # Simulate adding extra_pdf via filedialog in add_files()
                    with patch("print_excel_first_page_pro4_fix.filedialog.askopenfilenames", return_value=[extra_pdf]):
                        app.add_files()
                    self.assertTrue(app.use_pdf.get())
                    self.assertEqual(len(app.current_files), 4)

                    # 4. Name filter bug check: plain substring "Tokhai" must match both Tokhai_HQ_01.pdf & Tokhai_Phieu.xlsx
                    app.pattern.set("Tokhai")
                    app.scan_files()
                    self.assertEqual(
                        sorted(os.path.basename(p) for p in app.filtered_files),
                        ["Tokhai_HQ_01.pdf", "Tokhai_Phieu.xlsx"],
                    )

                    # Semicolon multi-keyword check
                    app.pattern.set("tokhai;baocao")
                    app.scan_files()
                    self.assertEqual(
                        sorted(os.path.basename(p) for p in app.filtered_files),
                        ["Baocao_T12.pdf", "Tokhai_HQ_01.pdf", "Tokhai_Phieu.xlsx"],
                    )

                    # Wildcard + quick search + sorting check (restrict to PDFs for real PDF batch run)
                    app.use_excel.set(False)
                    app.pattern.set("*")
                    app.scan_files()
                    self.assertEqual(len(app.filtered_files), 3)

                    app.sort_var.set("Tên Z→A")
                    app.apply_file_filter()
                    self.assertEqual(os.path.basename(app.filtered_files[0]), "Tokhai_HQ_01.pdf")

                    app.sort_var.set("Ngày sửa mới→cũ")
                    app.apply_file_filter()
                    self.assertEqual(os.path.basename(app.filtered_files[0]), "Baocao_T12.pdf")

                    # 5. Quick search & checkbox toggling
                    app.search_var.set("Baocao")
                    app.apply_file_filter()
                    self.assertEqual([os.path.basename(p) for p in app.filtered_files], ["Baocao_T12.pdf"])
                    app.search_var.set("")
                    app.apply_file_filter()

                    app.toggle_file_check(extra_pdf)
                    self.assertEqual(len(app.get_selected_files()), 2)
                    app.deselect_all_files()
                    self.assertEqual(app.get_selected_files(), [])
                    app.select_all_files()
                    self.assertEqual(len(app.get_selected_files()), 3)

                    # 6. Presets save & apply
                    app.preset_input.set("Preset Test")
                    with patch("app_actions.messagebox.showinfo"):
                        app.save_preset()
                    self.assertIn("Preset Test", app.presets)
                    app.duplex_mode.set("simplex")
                    app.preset_name.set("Preset Test")
                    app.apply_selected_preset()
                    self.assertEqual(app.duplex_mode.get(), "short")

                    # 7. Real PDF Export batch via App.start():
                    #    tokhai_pdf (4p) + baocao_pdf (3p) + extra_pdf (2p)
                    app.mode_pdf_export.set(True)
                    app.toggle_pdf_dir()
                    app.out_dir.set(out_dir)
                    app.log_dir.set(log_dir)
                    app.enable_logging.set(True)

                    # Test "odd" + "merge_per_file"
                    app.page_spec.set("odd")
                    app.pdf_export_mode.set("merge_per_file")
                    app.start()
                    self._pump_until_done(app)

                    self.assertEqual(len(PdfReader(os.path.join(out_dir, "Tokhai_HQ_01_pages.pdf")).pages), 2)
                    self.assertEqual(len(PdfReader(os.path.join(out_dir, "Baocao_T12_pages.pdf")).pages), 2)
                    self.assertEqual(len(PdfReader(os.path.join(out_dir, "HoaDon_Le_pages.pdf")).pages), 1)

                    # Verify buttons returned to clean state after run
                    self.assertEqual(str(app.start_btn.cget("state")), "normal")
                    self.assertEqual(str(app.cancel_btn.cget("state")), "disabled")
                    self.assertEqual(app.cancel_btn.cget("bg"), "#F1F5F9")

                    # Test "all" + "merge_all" + 2 pages/sheet across 3 PDFs (4 + 3 + 2 = 9 raw pages -> 5 N-up pages)
                    app.page_spec.set("all")
                    app.pages_per_sheet.set(2)
                    app.pdf_export_mode.set("merge_all")
                    app.start()
                    self._pump_until_done(app)

                    merged_files = [
                        os.path.join(out_dir, fn)
                        for fn in os.listdir(out_dir)
                        if fn.startswith("GoldenLogistics_Merged_") and fn.endswith(".pdf")
                    ]
                    self.assertEqual(len(merged_files), 1)
                    self.assertEqual(len(PdfReader(merged_files[0]).pages), 5)
                    app.pages_per_sheet.set(1)

                    # Test "split" on single selected file extra_pdf (2 pages -> _p1.pdf and _p2.pdf)
                    app.deselect_all_files()
                    app.toggle_file_check(extra_pdf)
                    app.page_spec.set("all")
                    app.pdf_export_mode.set("split")
                    app.start()
                    self._pump_until_done(app)
                    self.assertTrue(os.path.exists(os.path.join(out_dir, "HoaDon_Le_p1.pdf")))
                    self.assertTrue(os.path.exists(os.path.join(out_dir, "HoaDon_Le_p2.pdf")))

                    # Verify CSV log written
                    ok_csv = os.path.join(log_dir, "printed_ok.csv")
                    self.assertTrue(os.path.exists(ok_csv))
                    with open(ok_csv, "r", encoding="utf-8-sig") as f:
                        rows = list(csv.reader(f))
                    self.assertEqual(len(rows), 8)  # header + 3 + 3 + 1 runs

                    # 8. Clean close persists config without crashing
                    app.on_close()
                    self.assertTrue(os.path.exists(cfg_path))
                finally:
                    if getattr(app, "_ui_alive", False):
                        try:
                            app.destroy()
                        except Exception:
                            pass


if __name__ == "__main__":
    unittest.main()
