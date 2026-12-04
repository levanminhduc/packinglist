import sys
import unittest
from pathlib import Path
from types import SimpleNamespace

sys.path.insert(0, str(Path(__file__).parent.parent))

from backend import pdf_style_check
from backend.errors import RpcError
from backend.excel_session import ExcelSession
from tests.test_excel_session import (
    FakeComManager,
    FakeFieldManager,
    RecordingDisplayManager,
    temp_dialog_config,
)

PDF_OK = "D:/pdf/ok.pdf"
PDF_BAD = "D:/pdf/bad.pdf"
PDF_BROKEN = "D:/pdf/broken.pdf"


def parsed(style_code):
    return SimpleNamespace(
        raw_po="PO 1", po_number="1", color_code="BLACK",
        size_quantities={"038": 5}, total_quantity=5, source_file="x.pdf",
        ordertotal_from_pdf=5, quantity_mismatch=False, style_code=style_code,
    )


class TablePdfParser:

    def __init__(self, table):
        self.table = table
        self.calls = []

    def parse(self, path):
        self.calls.append(path)
        outcome = self.table[path]
        if isinstance(outcome, Exception):
            raise outcome
        return outcome


class TestFileStyleCode(unittest.TestCase):

    def test_plain_name(self):
        self.assertEqual(pdf_style_check.file_style_code("D:/x/4230.xlsx"), "4230")

    def test_copy_suffix_is_ignored(self):
        self.assertEqual(pdf_style_check.file_style_code("D:/x/6012 (1).xlsx"), "6012")

    def test_name_without_digits_gives_empty(self):
        self.assertEqual(pdf_style_check.file_style_code("D:/x/packing.xlsx"), "")

    def test_first_digit_run_wins(self):
        self.assertEqual(pdf_style_check.file_style_code("D:/x/PL 6225 v2.xlsx"), "6225")

    def test_empty_path_gives_empty(self):
        self.assertEqual(pdf_style_check.file_style_code(""), "")


class TestIsStyleMismatch(unittest.TestCase):

    def test_differs_only_when_both_known_and_different(self):
        self.assertTrue(pdf_style_check.is_style_mismatch("4230", "6225"))
        self.assertFalse(pdf_style_check.is_style_mismatch("4230", "4230"))
        self.assertFalse(pdf_style_check.is_style_mismatch("", "6225"))
        self.assertFalse(pdf_style_check.is_style_mismatch("4230", ""))
        self.assertFalse(pdf_style_check.is_style_mismatch("", ""))


class TestBuildMessage(unittest.TestCase):

    def test_names_both_files_and_both_codes(self):
        message = pdf_style_check.build_style_mismatch_message(
            "po.pdf", "4230", "6225.xlsx", "6225"
        )

        for part in ("po.pdf", "4230", "6225.xlsx", "6225"):
            self.assertIn(part, message)


class TestOpenWorkbookPath(unittest.TestCase):

    def test_empty_when_the_session_has_no_manager(self):
        self.assertEqual(pdf_style_check.open_workbook_path(SimpleNamespace(_manager=None)), "")

    def test_empty_when_the_workbook_is_closed(self):
        manager = SimpleNamespace(workbook=None, current_file="D:/x/6225.xlsx")

        self.assertEqual(
            pdf_style_check.open_workbook_path(SimpleNamespace(_manager=manager)), ""
        )


class BatchCheckCase(unittest.TestCase):

    def make_session(self, table, open_path="D:/du_lieu/6225.xlsx"):
        self.manager = FakeComManager()
        self.display = RecordingDisplayManager(written=3)
        self.po = FakeFieldManager()
        self.color = FakeFieldManager()
        self.parser = TablePdfParser(table)
        self.session = ExcelSession(
            dialog_config=temp_dialog_config(),
            manager_factory=lambda config: self.manager,
            display_manager_factory=lambda config: self.display,
            po_manager_factory=lambda config: self.po,
            color_manager_factory=lambda config: self.color,
            pdf_parser=self.parser,
        )
        if open_path:
            self.session.open_file({"path": open_path})
        return self.session


class TestOpenWorkbookPathOnARealSession(BatchCheckCase):

    def test_returns_the_open_file_path(self):
        session = self.make_session({})

        self.assertTrue(pdf_style_check.open_workbook_path(session).endswith("6225.xlsx"))

    def test_empty_before_any_file_is_opened(self):
        session = self.make_session({}, open_path=None)

        self.assertEqual(pdf_style_check.open_workbook_path(session), "")


class TestCheckBatch(BatchCheckCase):

    def setUp(self):
        self.table = {
            PDF_OK: parsed("6225"),
            PDF_BAD: parsed("4230"),
            PDF_BROKEN: RuntimeError("Không đọc được file PDF"),
        }
        self.make_session(self.table)

    def test_lists_the_mismatched_pdf_and_counts_the_matching_one(self):
        result = self.session.check_batch({"paths": [PDF_OK, PDF_BAD, PDF_BROKEN]})

        self.assertEqual(result["workbook_style"], "6225")
        self.assertEqual(result["mismatched"], [{"file_name": "bad.pdf", "style_code": "4230"}])
        self.assertEqual(result["matched_count"], 1)

    def test_message_names_the_open_file_and_the_mismatched_pdf(self):
        result = self.session.check_batch({"paths": [PDF_OK, PDF_BAD, PDF_BROKEN]})

        for part in ("bad.pdf", "4230", "6225"):
            self.assertIn(part, result["message"])
        self.assertNotIn("ok.pdf", result["message"])

    def test_mismatched_keeps_the_input_order(self):
        self.table["D:/pdf/other.pdf"] = parsed("1111")

        result = self.session.check_batch({"paths": ["D:/pdf/other.pdf", PDF_BAD]})

        self.assertEqual(
            [item["file_name"] for item in result["mismatched"]], ["other.pdf", "bad.pdf"]
        )

    def test_a_broken_pdf_neither_fails_the_command_nor_counts(self):
        result = self.session.check_batch({"paths": [PDF_BROKEN]})

        self.assertEqual(result["mismatched"], [])
        self.assertEqual(result["matched_count"], 0)

    def test_nothing_mismatched_gives_an_empty_list(self):
        result = self.session.check_batch({"paths": [PDF_OK]})

        self.assertEqual(result["mismatched"], [])
        self.assertEqual(result["matched_count"], 1)

    def test_it_writes_nothing_to_excel(self):
        self.session.check_batch({"paths": [PDF_OK, PDF_BAD, PDF_BROKEN]})

        self.assertEqual(self.display.calls, [])
        self.assertIsNone(self.po.written)
        self.assertIsNone(self.color.written)

    def test_it_reads_every_pdf_once(self):
        self.session.check_batch({"paths": [PDF_OK, PDF_BAD, PDF_BROKEN]})

        self.assertEqual(self.parser.calls, [PDF_OK, PDF_BAD, PDF_BROKEN])

    def test_refuses_without_an_open_workbook(self):
        self.make_session(self.table, open_path=None)

        with self.assertRaises(RpcError) as caught:
            self.session.check_batch({"paths": [PDF_OK]})

        self.assertEqual(caught.exception.code, "NO_WORKBOOK")

    def test_refuses_an_empty_path_list(self):
        with self.assertRaises(RpcError) as caught:
            self.session.check_batch({"paths": []})

        self.assertEqual(caught.exception.code, "COMMAND_FAILED")


if __name__ == "__main__":
    unittest.main()
