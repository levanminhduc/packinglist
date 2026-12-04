import sys
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace

sys.path.insert(0, str(Path(__file__).parent.parent))

from backend.box_service import EXPORT_STEPS
from backend.errors import RpcError
from backend.excel_session import ExcelSession
from backend.pdf_service import IMPORT_STEPS
from excel_automation.config.dialog_config_manager import DialogConfigManager
from tests.test_excel_session import (
    DeadWorkbook,
    FakeComManager,
    FakeDuplicateDetector,
    FakeExportManager,
    FakeFieldManager,
    FakeQuantitySheet,
    RecordingDisplayManager,
)

EXCEL_PATH = "D:/du_lieu/6012.xlsx"
PDF_A = "D:/pdf/a.pdf"
PDF_B = "D:/pdf/b.pdf"
PDF_C = "D:/pdf/c.pdf"
BOX_FORMULA = "=SUM(G19:G59)/20"


def pdf_data(po="0009013568", po_number="9013568", sizes=None, **overrides):
    sizes = {"038": 45, "040": 35} if sizes is None else sizes
    values = dict(
        raw_po=po,
        po_number=po_number,
        color_code="BLACK",
        size_quantities=dict(sizes),
        total_quantity=sum(sizes.values()),
        source_file="x.pdf",
        ordertotal_from_pdf=sum(sizes.values()),
        quantity_mismatch=False,
        style_code="6012",
    )
    values.update(overrides)
    return SimpleNamespace(**values)


class PerPathParser:

    def __init__(self, table, events):
        self.table = table
        self.events = events

    def parse(self, path):
        self.events.append(("parse", path))
        outcome = self.table[path]
        if isinstance(outcome, Exception):
            raise outcome
        return outcome


class BatchManager(FakeComManager):

    def __init__(self, events, sheets=None, config=None):
        super().__init__(config)
        self.events = events
        self.sheet_names = list(sheets or ["GOC"])

    def _sheet(self, name):
        sheet = FakeQuantitySheet({("f", 18, 7): BOX_FORMULA})
        sheet.Name = name
        return sheet

    def open_excel_file(self, file_path):
        super().open_excel_file(file_path)
        self.current_sheet = self.sheet_names[0]
        self.worksheet = self._sheet(self.current_sheet)

    def switch_sheet(self, sheet_name):
        if sheet_name not in self.sheet_names:
            raise RuntimeError(f"Không tìm thấy sheet {sheet_name}")
        self.current_sheet = sheet_name
        self.worksheet = self._sheet(sheet_name)

    def copy_sheet(self, sheet_name=None):
        source = sheet_name or self.current_sheet
        self.events.append(("copy", source))
        taken = {name.lower() for name in self.sheet_names}
        number = 2
        while f"{source} ({number})".lower() in taken:
            number += 1
        new_name = f"{source} ({number})"
        self.sheet_names.append(new_name)
        self.current_sheet = new_name
        self.worksheet = self._sheet(new_name)
        return new_name

    def rename_sheet(self, old_name, new_name):
        self.events.append(("rename", old_name, new_name))
        super().rename_sheet(old_name, new_name)
        if self.worksheet is not None and self.worksheet.Name == old_name:
            self.worksheet.Name = new_name

    def clear_quantity_columns(self, start_row=None, end_row=None, start_col=None, end_col=None):
        self.events.append(("clear", self.current_sheet))
        return super().clear_quantity_columns(start_row, end_row, start_col, end_col)


class RecordingFields(FakeFieldManager):

    def __init__(self, kind, events):
        super().__init__()
        self.kind = kind
        self.events = events

    def update_po_bulk(self, worksheet, value, column="A"):
        self.events.append((self.kind, worksheet.Name, value))
        return 1

    update_color_code_bulk = update_po_bulk


class FlakyDisplay(RecordingDisplayManager):

    def __init__(self):
        super().__init__(written=3)
        self.fail_next = False

    def _maybe_fail(self):
        if self.fail_next:
            self.fail_next = False
            raise OSError("Excel bận")

    def write_allocated_quantities_to_excel(self, excel_app, worksheet, result, sizes, column):
        self._maybe_fail()
        return super().write_allocated_quantities_to_excel(
            excel_app, worksheet, result, sizes, column
        )

    def write_quantities_to_excel(self, excel_app, worksheet, sizes, quantities,
                                  column, column_map=None):
        self._maybe_fail()
        return super().write_quantities_to_excel(
            excel_app, worksheet, sizes, quantities, column, column_map
        )


class BatchExportManager(FakeExportManager):

    def __init__(self, events):
        super().__init__()
        self.events = events
        self.export_index = -1
        self.fail_index = None
        self.fail_step = None
        self.validation = (True, 12, [])
        self.first_validation = None
        self.after_validate = None

    def _maybe_fail(self, step):
        if self.export_index == self.fail_index and step == self.fail_step:
            raise RuntimeError(f"Excel gãy ở bước {step}")

    def step_read_box_ranges(self, worksheet, selected_sizes):
        self.export_index += 1
        self.events.append(("export", worksheet.Name, list(selected_sizes)))
        return super().step_read_box_ranges(worksheet, selected_sizes)

    def validate_box_numbers(self, sheet):
        if self.after_validate is not None:
            self.after_validate(self.export_index)
        if self.export_index == 0 and self.first_validation is not None:
            return self.first_validation
        return self.validation


class NoDuplicates(FakeDuplicateDetector):

    def __init__(self, com_manager):
        super().__init__(com_manager)
        self.duplicates = {}


class BatchCase(unittest.TestCase):

    def setUp(self):
        self._temp = TemporaryDirectory()
        self.config_file = Path(self._temp.name) / "dialog_config.json"
        self.dialog_config = DialogConfigManager(config_file=str(self.config_file))
        self.events = []
        self.table = {}
        self.display = FlakyDisplay()
        self.export = BatchExportManager(self.events)
        self.detector_factory = NoDuplicates
        self.session = None

    def tearDown(self):
        self._temp.cleanup()

    def start(self, sheets=None):
        self.manager = BatchManager(self.events, sheets)
        self.session = ExcelSession(
            manager_factory=lambda config: self.manager,
            detector_factory=lambda manager: self.detector_factory(manager),
            display_manager_factory=lambda config: self.display,
            po_manager_factory=lambda config: RecordingFields("po", self.events),
            color_manager_factory=lambda config: RecordingFields("color", self.events),
            export_manager_factory=lambda config: self.export,
            pdf_parser=PerPathParser(self.table, self.events),
            dialog_config=self.dialog_config,
        )
        self.session.open_file({"path": EXCEL_PATH})
        self.events.clear()
        return self.session

    def run_batch(self, paths, source="GOC", progress=None, style_mismatch=None):
        params = {"paths": list(paths), "source_sheet": source}
        if style_mismatch is not None:
            params["style_mismatch"] = style_mismatch
        return self.session.import_batch(params, progress=progress)

    def kinds(self, kind):
        return [event for event in self.events if event[0] == kind]

    def index_of(self, event):
        return self.events.index(event)


class TestTheWholeBatchRuns(BatchCase):

    def setUp(self):
        super().setUp()
        self.table[PDF_A] = pdf_data()
        self.table[PDF_B] = pdf_data(po="0009013570", po_number="9013570")
        self.start()

    def test_every_pdf_becomes_an_ok_item_with_its_sheets(self):
        result = self.run_batch([PDF_A, PDF_B])

        first, second = result["items"]
        self.assertEqual((first["file_name"], first["status"]), ("a.pdf", "ok"))
        self.assertEqual((second["file_name"], second["status"]), ("b.pdf", "ok"))
        self.assertEqual(first["po_number"], "9013568")
        self.assertEqual(first["sheet_name"], "9013568")
        self.assertEqual(second["sheet_name"], "9013570")
        self.assertEqual(first["box_sheet_name"], "Box List 1")
        self.assertEqual(second["box_sheet_name"], "Box List 2")
        self.assertEqual(first["warnings"], [])

    def test_counts_and_summary_fields_are_reported(self):
        result = self.run_batch([PDF_A, PDF_B])

        self.assertEqual(result["done_count"], 2)
        self.assertEqual(result["failed_count"], 0)
        self.assertIsInstance(result["status"], str)
        self.assertTrue(result["status"])
        self.assertIsInstance(result["message"], str)
        self.assertTrue(result["message"])

    def test_the_result_names_the_last_packing_list_and_the_new_sheet_list(self):
        result = self.run_batch([PDF_A, PDF_B])

        self.assertEqual(result["current_sheet"], "9013570")
        self.assertEqual(result["sheet_names"], self.manager.sheet_names)
        self.assertIn("9013568", result["sheet_names"])
        self.assertIn("9013570", result["sheet_names"])

    def test_each_pdf_is_parsed_copied_renamed_cleaned_written_and_exported_in_order(self):
        self.run_batch([PDF_A, PDF_B])

        for pdf_path, sheet in ((PDF_A, "9013568"), (PDF_B, "9013570")):
            parsed = self.index_of(("parse", pdf_path))
            copied = next(
                index for index, event in enumerate(self.events)
                if event[0] == "copy" and index > parsed
            )
            rename = next(e for e in self.events if e[0] == "rename" and e[2] == sheet)
            steps = [
                parsed,
                copied,
                self.index_of(rename),
                self.index_of(("clear", sheet)),
                self.index_of(("po", sheet, sheet)),
                self.index_of(("color", sheet, "BLACK")),
                self.index_of(("export", sheet, ["038", "040"])),
            ]
            self.assertEqual(steps, sorted(steps), f"sai thứ tự ở {pdf_path}")
            self.assertEqual(len(set(steps)), len(steps))

    def test_the_second_pdf_is_handled_only_after_the_first_is_exported(self):
        self.run_batch([PDF_A, PDF_B])

        self.assertLess(
            self.index_of(("export", "9013568", ["038", "040"])),
            self.index_of(("parse", PDF_B)),
        )

    def test_every_copy_starts_from_the_source_sheet(self):
        self.run_batch([PDF_A, PDF_B])

        self.assertEqual(self.kinds("copy"), [("copy", "GOC"), ("copy", "GOC")])

    def test_the_source_sheet_is_never_written(self):
        self.run_batch([PDF_A, PDF_B])

        for event in self.events:
            if event[0] in ("po", "color", "clear", "export"):
                self.assertNotEqual(event[1], "GOC", f"đã ghi vào sheet nguồn: {event}")
            if event[0] == "rename":
                self.assertNotEqual(event[1], "GOC")

    def test_the_source_is_remembered_for_the_file(self):
        self.run_batch([PDF_A, PDF_B])

        self.assertEqual(self.dialog_config.get_copy_source_sheet(EXCEL_PATH), "GOC")

    def test_the_batch_leaves_the_workbook_drawing_again(self):
        self.run_batch([PDF_A, PDF_B])

        self.assertTrue(self.manager.excel_app.ScreenUpdating)


class TestBatchProgress(BatchCase):

    def setUp(self):
        super().setUp()
        self.table[PDF_A] = pdf_data()
        self.table[PDF_B] = pdf_data(po="0009013570", po_number="9013570")
        self.start()

    def test_step_is_the_pdf_position_and_total_is_the_pdf_count(self):
        seen = []

        self.run_batch(
            [PDF_A, PDF_B],
            progress=lambda step, total, label: seen.append((step, total, label)),
        )

        self.assertTrue(seen)
        self.assertEqual({total for _, total, _ in seen}, {2})
        self.assertEqual({step for step, _, _ in seen}, {0, 1})
        self.assertEqual(seen[0][0], 0)

    def test_step_never_goes_down(self):
        seen = []

        self.run_batch(
            [PDF_A, PDF_B],
            progress=lambda step, total, label: seen.append(step),
        )

        self.assertEqual(seen, sorted(seen))

    def test_every_report_carries_the_name_of_the_running_stage(self):
        seen = []

        self.run_batch(
            [PDF_A, PDF_B],
            progress=lambda step, total, label: seen.append((step, label)),
        )

        for _, label in seen:
            self.assertIsInstance(label, str)
            self.assertTrue(label.strip())
        labels = {label for _, label in seen}
        self.assertIn(IMPORT_STEPS[7], labels)
        self.assertIn(EXPORT_STEPS[2], labels)

    def test_each_pdf_reports_at_least_once(self):
        seen = []

        self.run_batch(
            [PDF_A, PDF_B],
            progress=lambda step, total, label: seen.append(step),
        )

        self.assertGreaterEqual(seen.count(0), 1)
        self.assertGreaterEqual(seen.count(1), 1)

    def test_runs_without_a_progress_callback(self):
        result = self.run_batch([PDF_A, PDF_B], progress=None)

        self.assertEqual(result["done_count"], 2)


class TestPdfFailsBeforeTheSheetIsMade(BatchCase):

    def setUp(self):
        super().setUp()
        self.table[PDF_A] = pdf_data()
        self.table[PDF_C] = pdf_data(po="0009013570", po_number="9013570")

    def run_with_bad_second(self, bad):
        self.table[PDF_B] = bad
        self.start()
        return self.run_batch([PDF_A, PDF_B, PDF_C])

    def assert_second_was_skipped_cleanly(self, result):
        first, second, third = result["items"]
        self.assertEqual(first["status"], "ok")
        self.assertEqual(second["status"], "failed")
        self.assertEqual(third["status"], "ok")
        self.assertEqual(third["sheet_name"], "9013570")
        self.assertIsNone(second.get("sheet_name"))
        self.assertTrue(second["failed_step"])
        self.assertTrue(second["error"])
        self.assertEqual(len(self.kinds("copy")), 2)
        self.assertEqual(self.manager.sheet_names.count("GOC"), 1)
        self.assertEqual(len(self.manager.sheet_names), 3)
        self.assertEqual((result["done_count"], result["failed_count"]), (2, 1))
        self.assertIn("b.pdf", result["message"])
        self.assertIn(second["failed_step"], result["message"])
        self.assertIn(second["error"], result["message"])

    def test_an_unreadable_pdf_is_skipped_and_the_rest_still_run(self):
        result = self.run_with_bad_second(RuntimeError("Không đọc được file PDF"))

        self.assert_second_was_skipped_cleanly(result)
        self.assertEqual(result["items"][1]["failed_step"], IMPORT_STEPS[0])

    def test_a_pdf_without_sizes_is_skipped_and_the_rest_still_run(self):
        result = self.run_with_bad_second(pdf_data(sizes={}))

        self.assert_second_was_skipped_cleanly(result)

    def test_a_pdf_without_a_po_number_is_skipped_and_the_rest_still_run(self):
        result = self.run_with_bad_second(pdf_data(po="", po_number=""))

        self.assert_second_was_skipped_cleanly(result)

    def test_the_error_is_a_vietnamese_sentence(self):
        result = self.run_with_bad_second(pdf_data(sizes={}))

        error = result["items"][1]["error"]
        self.assertTrue(
            any(ord(char) > 127 for char in error) or " " in error,
            "câu lỗi phải là tiếng Việt",
        )


class TestPdfFailsAfterTheSheetIsMade(BatchCase):

    def setUp(self):
        super().setUp()
        self.table[PDF_A] = pdf_data()
        self.table[PDF_B] = pdf_data(po="0009013570", po_number="9013570")
        self.start()

    def test_a_failed_write_keeps_the_sheet_and_the_batch_goes_on(self):
        self.display.fail_next = True

        result = self.run_batch([PDF_A, PDF_B])

        first, second = result["items"]
        self.assertEqual(first["status"], "failed")
        self.assertEqual(first["sheet_name"], "9013568")
        self.assertEqual(first["failed_step"], IMPORT_STEPS[7])
        self.assertTrue(first["error"])
        self.assertIn("9013568", self.manager.sheet_names)
        self.assertEqual(second["status"], "ok")
        self.assertEqual(second["sheet_name"], "9013570")
        self.assertEqual((result["done_count"], result["failed_count"]), (1, 1))

    def test_the_next_pdf_is_copied_again_from_the_source_sheet(self):
        self.display.fail_next = True

        self.run_batch([PDF_A, PDF_B])

        self.assertEqual(self.kinds("copy"), [("copy", "GOC"), ("copy", "GOC")])

    def test_a_pdf_whose_write_failed_is_not_exported(self):
        self.display.fail_next = True

        self.run_batch([PDF_A, PDF_B])

        self.assertEqual(self.kinds("export"), [("export", "9013570", ["038", "040"])])

    def test_a_failed_box_export_keeps_the_packing_list_and_says_only_the_boxes_are_missing(self):
        self.export.fail_index = 0
        self.export.fail_step = 2

        result = self.run_batch([PDF_A, PDF_B])

        first, second = result["items"]
        self.assertEqual(first["status"], "failed")
        self.assertEqual(first["sheet_name"], "9013568")
        self.assertEqual(first["failed_step"], EXPORT_STEPS[2])
        self.assertTrue(first["error"])
        self.assertIn("danh sách thùng", result["message"])
        self.assertIn("9013568", result["message"])
        self.assertIn("9013568", self.manager.sheet_names)
        self.assertEqual(second["status"], "ok")
        self.assertEqual((result["done_count"], result["failed_count"]), (1, 1))

    def test_the_sheet_after_a_failure_is_the_last_packing_list_made(self):
        self.display.fail_next = True

        result = self.run_batch([PDF_A, PDF_B])

        self.assertEqual(result["current_sheet"], "9013570")

    def test_the_source_is_remembered_even_when_the_only_sheet_failed_midway(self):
        self.display.fail_next = True

        self.run_batch([PDF_A])

        self.assertEqual(self.dialog_config.get_copy_source_sheet(EXCEL_PATH), "GOC")


class TestWarningsDoNotStopTheBatch(BatchCase):

    def setUp(self):
        super().setUp()
        self.table[PDF_B] = pdf_data(po="0009013570", po_number="9013570")

    def assert_warned_but_counted(self, result):
        first, second = result["items"]
        self.assertEqual(first["status"], "warning")
        self.assertTrue(first["warnings"])
        self.assertTrue(all(isinstance(text, str) and text for text in first["warnings"]))
        self.assertEqual(first["sheet_name"], "9013568")
        self.assertEqual(second["status"], "ok")
        self.assertEqual((result["done_count"], result["failed_count"]), (2, 0))

    def test_an_order_total_that_disagrees_with_the_sizes(self):
        self.table[PDF_A] = pdf_data(ordertotal_from_pdf=999, quantity_mismatch=True)
        self.start()

        self.assert_warned_but_counted(self.run_batch([PDF_A, PDF_B]))

    def test_a_pdf_with_no_order_total(self):
        self.table[PDF_A] = pdf_data(ordertotal_from_pdf=None)
        self.start()

        self.assert_warned_but_counted(self.run_batch([PDF_A, PDF_B]))

    def test_missing_boxes_in_the_export(self):
        self.table[PDF_A] = pdf_data()
        self.start()
        self.export.first_validation = (False, 12, [3, 4])

        self.assert_warned_but_counted(self.run_batch([PDF_A, PDF_B]))

    def test_no_box_numbers_at_all_is_not_a_warning(self):
        self.table[PDF_A] = pdf_data()
        self.start()
        self.export.validation = (False, 0, [])

        result = self.run_batch([PDF_A, PDF_B])

        self.assertEqual([item["status"] for item in result["items"]], ["ok", "ok"])

    def test_a_sheet_without_a_total_quantity_column(self):
        self.table[PDF_A] = pdf_data()
        self.table[PDF_B] = pdf_data(po="0009013570", po_number="9013570")
        self.start()
        self.manager.total_qty_column = None

        result = self.run_batch([PDF_A, PDF_B])

        for item in result["items"]:
            self.assertEqual(item["status"], "warning")
            self.assertTrue(item["warnings"])
        self.assertEqual((result["done_count"], result["failed_count"]), (2, 0))


class TestUniqueSheetName(unittest.TestCase):

    def unique_sheet_name(self, base, existing):
        from backend.pdf_batch_service import unique_sheet_name
        return unique_sheet_name(base, existing)

    def test_a_free_name_is_kept(self):
        self.assertEqual(self.unique_sheet_name("9013568", ["GOC"]), "9013568")

    def test_a_taken_name_gets_two(self):
        self.assertEqual(self.unique_sheet_name("9013568", ["GOC", "9013568"]), "9013568 (2)")

    def test_a_taken_two_gets_three(self):
        self.assertEqual(
            self.unique_sheet_name("9013568", ["9013568", "9013568 (2)"]), "9013568 (3)"
        )

    def test_the_comparison_ignores_case(self):
        self.assertEqual(self.unique_sheet_name("abc", ["ABC"]), "abc (2)")
        self.assertEqual(self.unique_sheet_name("ABC", ["abc", "ABC (2)"]), "ABC (3)")

    def test_no_existing_sheets(self):
        self.assertEqual(self.unique_sheet_name("9013568", []), "9013568")


class TestSheetNameClash(BatchCase):

    def test_an_existing_sheet_with_the_po_name_pushes_the_new_one_to_two(self):
        self.table[PDF_A] = pdf_data()
        self.start(sheets=["GOC", "9013568"])

        result = self.run_batch([PDF_A])

        item = result["items"][0]
        self.assertEqual(item["sheet_name"], "9013568 (2)")
        self.assertTrue(any("9013568 (2)" in text for text in item["warnings"]))
        self.assertEqual(item["status"], "warning")
        self.assertEqual(result["current_sheet"], "9013568 (2)")
        self.assertIn("9013568", self.manager.sheet_names)

    def test_the_clash_ignores_case(self):
        self.table[PDF_A] = pdf_data(po="AB123", po_number="AB123")
        self.start(sheets=["GOC", "ab123"])

        result = self.run_batch([PDF_A])

        self.assertEqual(result["items"][0]["sheet_name"], "AB123 (2)")

    def test_two_pdfs_of_the_same_po_in_one_batch_get_two_and_nothing_else(self):
        self.table[PDF_A] = pdf_data()
        self.table[PDF_B] = pdf_data()
        self.start()

        result = self.run_batch([PDF_A, PDF_B])

        first, second = result["items"]
        self.assertEqual(first["sheet_name"], "9013568")
        self.assertEqual(second["sheet_name"], "9013568 (2)")
        self.assertEqual(first["warnings"], [])
        self.assertTrue(any("9013568 (2)" in text for text in second["warnings"]))
        self.assertEqual(result["done_count"], 2)
        self.assertEqual(result["failed_count"], 0)


class TestWholeBatchRefused(BatchCase):

    def setUp(self):
        super().setUp()
        self.table[PDF_A] = pdf_data()
        self.start(sheets=["GOC", "OTHER"])

    def assert_refused_untouched(self, error):
        self.assertEqual(error.code, "COMMAND_FAILED")
        self.assertTrue(error.message)
        self.assertEqual(self.kinds("parse"), [])
        self.assertEqual(self.kinds("copy"), [])
        self.assertEqual(self.manager.sheet_names, ["GOC", "OTHER"])

    def test_no_paths(self):
        with self.assertRaises(RpcError) as caught:
            self.run_batch([])

        self.assert_refused_untouched(caught.exception)

    def test_a_source_sheet_the_workbook_does_not_have(self):
        with self.assertRaises(RpcError) as caught:
            self.run_batch([PDF_A], source="KHONG_CO")

        self.assert_refused_untouched(caught.exception)
        self.assertIn("KHONG_CO", caught.exception.message)

    def test_a_source_sheet_with_duplicate_sizes_lists_them(self):
        self.detector_factory = FakeDuplicateDetector

        with self.assertRaises(RpcError) as caught:
            self.run_batch([PDF_A])

        self.assert_refused_untouched(caught.exception)
        self.assertIn("038", caught.exception.message)
        self.assertIn("19", caught.exception.message)
        self.assertIn("25", caught.exception.message)

    def test_a_refused_batch_does_not_remember_the_source(self):
        with self.assertRaises(RpcError):
            self.run_batch([])

        self.assertIsNone(self.dialog_config.get_copy_source_sheet(EXCEL_PATH))


class TestExcelClosedMidBatch(BatchCase):

    def setUp(self):
        super().setUp()
        self.table[PDF_A] = pdf_data()
        self.table[PDF_B] = pdf_data(po="0009013570", po_number="9013570")
        self.table[PDF_C] = pdf_data(po="0009013571", po_number="9013571")
        self.start()

    def close_after_first(self, close):
        def after_validate(index):
            if index == 0:
                close()

        self.export.after_validate = after_validate

    def test_excel_gone_stops_the_batch_and_names_the_progress(self):
        self.close_after_first(lambda: setattr(self.manager, "excel_app", None))

        with self.assertRaises(RpcError) as caught:
            self.run_batch([PDF_A, PDF_B, PDF_C])

        self.assertEqual(caught.exception.code, "EXCEL_GONE")
        self.assertIn("1/3", caught.exception.message)
        self.assertIn("9013568", caught.exception.message)
        self.assertEqual(self.kinds("parse"), [("parse", PDF_A)])
        self.assertEqual(len(self.kinds("copy")), 1)

    def test_workbook_gone_stops_the_batch_and_names_the_progress(self):
        self.close_after_first(lambda: setattr(self.manager, "workbook", DeadWorkbook()))

        with self.assertRaises(RpcError) as caught:
            self.run_batch([PDF_A, PDF_B, PDF_C])

        self.assertEqual(caught.exception.code, "WORKBOOK_GONE")
        self.assertIn("1/3", caught.exception.message)
        self.assertIn("9013568", caught.exception.message)
        self.assertEqual(self.kinds("parse"), [("parse", PDF_A)])


class TestStateAfterTheBatch(BatchCase):

    def setUp(self):
        super().setUp()
        self.table[PDF_A] = pdf_data()
        self.table[PDF_B] = pdf_data(po="0009013570", po_number="9013570")

    def test_the_column_cache_and_the_retry_sessions_are_cleared(self):
        self.start()
        self.session.size_column_map = {"038": [7]}
        self.session.size_column_scan_ok = False

        self.run_batch([PDF_A, PDF_B])

        self.assertEqual(self.session.size_column_map, {})
        self.assertTrue(self.session.size_column_scan_ok)
        self.assertIsNone(self.session._box_export)
        self.assertIsNone(self.session._pdf_import)

    def test_the_retry_sessions_are_cleared_even_after_a_failed_pdf(self):
        self.start()
        self.display.fail_next = True

        self.run_batch([PDF_A, PDF_B])

        self.assertIsNone(self.session._box_export)
        self.assertIsNone(self.session._pdf_import)

    def test_with_no_sheet_made_the_current_sheet_is_the_source(self):
        self.table[PDF_A] = RuntimeError("Không đọc được file PDF")
        self.table[PDF_B] = RuntimeError("Không đọc được file PDF")
        self.start(sheets=["GOC", "OTHER"])
        self.manager.switch_sheet("OTHER")

        result = self.run_batch([PDF_A, PDF_B])

        self.assertEqual(result["done_count"], 0)
        self.assertEqual(result["failed_count"], 2)
        self.assertEqual(result["current_sheet"], "GOC")
        self.assertEqual(self.manager.current_sheet, "GOC")
        self.assertEqual(self.manager.sheet_names, ["GOC", "OTHER"])

    def test_with_no_sheet_made_the_source_is_not_remembered(self):
        self.table[PDF_A] = RuntimeError("Không đọc được file PDF")
        self.start()

        self.run_batch([PDF_A])

        self.assertIsNone(self.dialog_config.get_copy_source_sheet(EXCEL_PATH))


if __name__ == "__main__":
    unittest.main()


class TestWarningsReachTheSummaryMessage(BatchCase):

    def setUp(self):
        super().setUp()
        self.table[PDF_B] = pdf_data(po="0009013570", po_number="9013570")

    def assert_message_lists_warnings(self, result, warned_names):
        message = result["message"]
        listed = [item for item in result["items"] if item["status"] == "warning"]
        self.assertEqual([item["file_name"] for item in listed], warned_names)
        for item in listed:
            self.assertTrue(item["warnings"])
            self.assertIn(item["file_name"], message)
            self.assertIn(item["sheet_name"], message)
            for text in item["warnings"]:
                self.assertIn(text, message)

    def test_an_order_total_mismatch_is_in_the_message(self):
        self.table[PDF_A] = pdf_data(ordertotal_from_pdf=999, quantity_mismatch=True)
        self.start()

        self.assert_message_lists_warnings(self.run_batch([PDF_A, PDF_B]), ["a.pdf"])

    def test_a_missing_order_total_is_in_the_message(self):
        self.table[PDF_A] = pdf_data(ordertotal_from_pdf=None)
        self.start()

        self.assert_message_lists_warnings(self.run_batch([PDF_A, PDF_B]), ["a.pdf"])

    def test_missing_box_numbers_are_in_the_message(self):
        self.table[PDF_A] = pdf_data()
        self.start()
        self.export.first_validation = (False, 12, [3, 4])

        self.assert_message_lists_warnings(self.run_batch([PDF_A, PDF_B]), ["a.pdf"])

    def test_a_missing_total_quantity_column_is_in_the_message_for_every_sheet(self):
        self.table[PDF_A] = pdf_data()
        self.start()
        self.manager.total_qty_column = None

        self.assert_message_lists_warnings(
            self.run_batch([PDF_A, PDF_B]), ["a.pdf", "b.pdf"]
        )

    def test_a_renamed_sheet_is_in_the_message(self):
        self.table[PDF_A] = pdf_data()
        self.start(sheets=["GOC", "9013568"])

        result = self.run_batch([PDF_A])

        self.assert_message_lists_warnings(result, ["a.pdf"])
        self.assertIn("9013568 (2)", result["message"])

    def test_warnings_of_several_pdfs_are_all_in_the_message(self):
        self.table[PDF_A] = pdf_data(ordertotal_from_pdf=None)
        self.table[PDF_B] = pdf_data(
            po="0009013570", po_number="9013570", ordertotal_from_pdf=999,
            quantity_mismatch=True,
        )
        self.start()

        self.assert_message_lists_warnings(
            self.run_batch([PDF_A, PDF_B]), ["a.pdf", "b.pdf"]
        )

    def test_an_all_ok_batch_message_has_no_warning_lines(self):
        self.table[PDF_A] = pdf_data()
        self.start()

        result = self.run_batch([PDF_A, PDF_B])

        self.assertEqual([item["status"] for item in result["items"]], ["ok", "ok"])
        self.assertNotIn("cảnh báo", result["message"].lower())


class TestStyleMismatchInABatch(BatchCase):

    def setUp(self):
        super().setUp()
        self.table[PDF_A] = pdf_data()
        self.table[PDF_B] = pdf_data(
            po="0009013570", po_number="9013570", style_code="4230"
        )
        self.table[PDF_C] = pdf_data(po="0009013571", po_number="9013571")
        self.start()

    def assert_b_skipped(self, result):
        first, second, third = result["items"]
        self.assertEqual(first["status"], "ok")
        self.assertEqual(third["status"], "ok")
        self.assertEqual(second["status"], "failed")
        self.assertEqual(second["failed_step"], IMPORT_STEPS[0])
        self.assertIn("4230", second["error"])
        self.assertIn("6012", second["error"])
        self.assertIsNone(second.get("sheet_name"))
        self.assertEqual(len(self.kinds("copy")), 2)
        self.assertNotIn("9013570", self.manager.sheet_names)
        self.assertIn("b.pdf", result["message"])

    def test_by_default_a_pdf_of_another_style_is_skipped(self):
        self.assert_b_skipped(self.run_batch([PDF_A, PDF_B, PDF_C]))

    def test_skip_mode_skips_a_pdf_of_another_style(self):
        self.assert_b_skipped(
            self.run_batch([PDF_A, PDF_B, PDF_C], style_mismatch="skip")
        )

    def test_import_mode_still_imports_it_with_a_warning(self):
        result = self.run_batch([PDF_A, PDF_B, PDF_C], style_mismatch="import")

        second = result["items"][1]
        self.assertEqual(second["status"], "warning")
        self.assertEqual(second["sheet_name"], "9013570")
        self.assertTrue(any("4230" in text for text in second["warnings"]))
        self.assertIn("4230", result["message"])
        self.assertEqual(len(self.kinds("copy")), 3)

    def test_matching_pdfs_have_no_style_warning_in_import_mode(self):
        result = self.run_batch([PDF_A, PDF_C], style_mismatch="import")

        for item in result["items"]:
            self.assertEqual(item["status"], "ok")
            self.assertEqual(item["warnings"], [])

    def test_an_unknown_mode_is_refused_before_anything_is_written(self):
        with self.assertRaises(RpcError) as caught:
            self.run_batch([PDF_A, PDF_B], style_mismatch="maybe")

        self.assertEqual(caught.exception.code, "COMMAND_FAILED")
        self.assertEqual(self.kinds("copy"), [])
        self.assertEqual(self.kinds("parse"), [])
        self.assertEqual(self.manager.sheet_names, ["GOC"])
