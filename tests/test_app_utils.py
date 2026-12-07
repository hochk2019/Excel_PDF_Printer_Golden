import os
import tempfile
import unittest
import datetime as dt

from app_utils import (
    format_mtime,
    gather_files,
    get_file_type_label,
    make_pdf_name,
    matches_pattern,
    pages_to_ranges,
    parse_date,
    parse_pagespec,
    resolve_pagespec,
)


class TestAppUtils(unittest.TestCase):
    def test_parse_pagespec_ranges(self):
        pages, ranges = parse_pagespec("1,3,5-7")
        self.assertEqual(pages, [1, 3, 5, 6, 7])
        self.assertEqual(ranges, [(1, 1), (3, 3), (5, 7)])

    def test_parse_pagespec_default(self):
        pages, ranges = parse_pagespec("")
        self.assertEqual(pages, [1])
        self.assertEqual(ranges, [(1, 1)])

    def test_pages_to_ranges(self):
        self.assertEqual(pages_to_ranges([5, 1, 2, 3, 7, 7]), [(1, 3), (5, 5), (7, 7)])
        self.assertEqual(pages_to_ranges([]), [])

    def test_resolve_pagespec_keywords(self):
        self.assertEqual(resolve_pagespec("all", None), (None, None, "all"))
        self.assertEqual(resolve_pagespec("all", 4), ([1, 2, 3, 4], [(1, 4)], "all"))
        self.assertEqual(resolve_pagespec("odd", 5), ([1, 3, 5], [(1, 1), (3, 3), (5, 5)], "odd"))
        self.assertEqual(resolve_pagespec("even", 5), ([2, 4], [(2, 2), (4, 4)], "even"))
        self.assertEqual(resolve_pagespec("even", 1), ([], [], "even"))
        self.assertEqual(resolve_pagespec("2,4-5", 10), ([2, 4, 5], [(2, 2), (4, 5)], "explicit"))
        self.assertEqual(resolve_pagespec("abc", 10), ([1], [(1, 1)], "explicit"))

    def test_parse_date(self):
        self.assertEqual(parse_date("2026-02-10"), dt.date(2026, 2, 10))
        self.assertIsNone(parse_date("2026/02/10"))
        self.assertIsNone(parse_date(""))

    def test_gather_files_filters(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = tmp
            sub = os.path.join(tmp, "sub")
            os.makedirs(sub, exist_ok=True)
            paths = [
                os.path.join(root, "a.xlsx"),
                os.path.join(root, "b.docx"),
                os.path.join(root, "c.pdf"),
                os.path.join(root, "ignore.txt"),
                os.path.join(root, "~$temp.xlsx"),
                os.path.join(sub, "d.xlsm"),
            ]
            for p in paths:
                with open(p, "w", encoding="utf-8") as f:
                    f.write("x")

            files = gather_files(
                [root],
                recursive=True,
                patterns="*",
                use_excel=True,
                use_word=False,
                use_pdf=False,
                dfrom=None,
                dto=None,
            )
            self.assertIn(os.path.join(root, "a.xlsx"), files)
            self.assertIn(os.path.join(sub, "d.xlsm"), files)
            self.assertNotIn(os.path.join(root, "b.docx"), files)
            self.assertNotIn(os.path.join(root, "c.pdf"), files)
            self.assertNotIn(os.path.join(root, "~$temp.xlsx"), files)

            extra_other = os.path.join(tmp, "extra.xlsx")
            with open(extra_other, "w", encoding="utf-8") as f:
                f.write("x")
            files_with_extra = gather_files(
                [root],
                recursive=True,
                patterns="*",
                use_excel=True,
                use_word=False,
                use_pdf=False,
                dfrom=None,
                dto=None,
                extra_files=[os.path.join(root, "a.xlsx"), extra_other],
            )
            self.assertEqual(len([p for p in files_with_extra if os.path.basename(p) == "a.xlsx"]), 1)
            self.assertIn(extra_other, files_with_extra)

    def test_matches_pattern_and_gather_substrings(self):
        self.assertTrue(matches_pattern("Tokhai_01.xlsx", "Tokhai"))
        self.assertTrue(matches_pattern("07_TOKHAI_HQ.xls", "tokhai"))
        self.assertTrue(matches_pattern("HoaDon_123.pdf", "tokhai;hoadon"))
        self.assertTrue(matches_pattern("phieu_xuat_kho.xlsx", "*phieu*.xlsx"))
        self.assertTrue(matches_pattern("doc_A.pdf", "doc_?.pdf"))
        self.assertTrue(matches_pattern("anything.pdf", ""))
        self.assertTrue(matches_pattern("anything.pdf", "   "))
        self.assertFalse(matches_pattern("baocao.xlsx", "Tokhai"))
        self.assertFalse(matches_pattern("doc_AB.pdf", "doc_?.pdf"))

        with tempfile.TemporaryDirectory() as tmp:
            for fname in ("Tokhai_01.xlsx", "07_TOKHAI.xls", "Baocao_T12.xlsx", "HoaDon_02.xlsx"):
                with open(os.path.join(tmp, fname), "w", encoding="utf-8") as f:
                    f.write("x")

            tokhai_only = gather_files([tmp], True, "Tokhai", True, False, False, None, None)
            self.assertEqual(
                sorted(os.path.basename(p) for p in tokhai_only),
                ["07_TOKHAI.xls", "Tokhai_01.xlsx"],
            )

            multi = gather_files([tmp], True, "tokhai ; hoadon", True, False, False, None, None)
            self.assertEqual(
                sorted(os.path.basename(p) for p in multi),
                ["07_TOKHAI.xls", "HoaDon_02.xlsx", "Tokhai_01.xlsx"],
            )

    def test_file_type_and_mtime(self):
        self.assertEqual(get_file_type_label("a.xlsx"), "Excel")
        self.assertEqual(get_file_type_label("b.DOCX"), "Word")
        self.assertEqual(get_file_type_label("c.pdf"), "PDF")
        self.assertEqual(format_mtime("nonexistent_file_xyz.pdf"), "")

    def test_make_pdf_name(self):
        out = make_pdf_name("C:/out", "C:/in/fi:le?.xlsx", "pages")
        self.assertTrue(out.endswith("file_pages.pdf"))


if __name__ == "__main__":
    unittest.main()
