import sys
import unittest
from pathlib import Path
from types import SimpleNamespace

sys.path.insert(0, str(Path(__file__).parent.parent))

from backend.excel_session import ExcelSession
from backend.rpc_server import RpcError


class FakeExcelApp:

    def __init__(self, alive=True):
        self.ScreenUpdating = True
        self.screen_updating_history = []
        self._alive = alive

    def __setattr__(self, name, value):
        if name == "ScreenUpdating" and "screen_updating_history" in self.__dict__:
            if not self._alive:
                raise OSError("Excel đã bị đóng")
            self.screen_updating_history.append(value)
        super().__setattr__(name, value)

    @property
    def Version(self):
        if not self._alive:
            raise OSError("Excel đã bị đóng")
        return "16.0"


class DeadWorkbook:

    @property
    def Name(self):
        raise OSError("Workbook đã bị đóng")


class FakeComManager:

    def __init__(self, config=None):
        self.config = config
        self.excel_app = None
        self.workbook = None
        self.worksheet = None
        self.current_file = None
        self.current_sheet = None
        self.sheet_names = ["GOC", "9013501"]
        self.closed = False
        self.insert_calls = []
        self.hidden = None
        self.detached = None
        self.cleared_sheets = []
        self.formatted_sheets = []
        self.ensured_columns = []
        self.columns_to_insert = 0

    def open_excel_file(self, file_path):
        self.excel_app = FakeExcelApp()
        self.workbook = SimpleNamespace(Name=Path(file_path).name)
        self.worksheet = SimpleNamespace(Name=self.sheet_names[0])
        self.current_file = file_path
        self.current_sheet = self.sheet_names[0]

    def get_sheet_names(self):
        return list(self.sheet_names)

    def switch_sheet(self, sheet_name):
        if sheet_name not in self.sheet_names:
            raise RuntimeError(f"Không tìm thấy sheet {sheet_name}")
        self.current_sheet = sheet_name
        self.worksheet = SimpleNamespace(Name=sheet_name)

    def scan_sizes(self, column=None, start_row=None, end_row=None):
        return ["038", "040", "042"]

    def detect_end_row(self, reference_column="A"):
        return 59

    def hide_rows_realtime(self, selected_sizes, column=None, start_row=None, end_row=None):
        self.hidden = list(selected_sizes)
        return 7

    def show_all_rows(self, start_row=None, end_row=None):
        self.hidden = []

    def insert_missing_size_rows(self, sizes):
        self.insert_calls.append(list(sizes))
        return [(size, 19 + index) for index, size in enumerate(sizes)]

    def ensure_box_columns(self, required_columns):
        self.ensured_columns.append(required_columns)
        return self.columns_to_insert

    def copy_sheet(self, sheet_name=None):
        source = sheet_name or self.current_sheet
        new_name = f"{source} (2)"
        self.sheet_names.append(new_name)
        return new_name

    def rename_sheet(self, old_name, new_name):
        if not new_name or not new_name.strip():
            raise ValueError("Tên sheet không được rỗng")
        if new_name in self.sheet_names:
            raise ValueError(f"Sheet '{new_name}' đã tồn tại")
        self.sheet_names[self.sheet_names.index(old_name)] = new_name
        if self.current_sheet == old_name:
            self.current_sheet = new_name

    def clear_quantity_columns(self, start_row=None, end_row=None, start_col=7, end_col=None):
        self.cleared_sheets.append(self.current_sheet)
        return 1353

    def format_header_row_no_decimal(self, header_row=18, start_col=7):
        self.formatted_sheets.append(self.current_sheet)
        return 33

    def close(self, save_changes=False):
        self.closed = True
        self.excel_app = None
        self.workbook = None
        self.worksheet = None

    def detach(self, save_changes=False):
        self.detached = save_changes
        self.workbook = None
        self.worksheet = None
        self.excel_app = None

    def _is_workbook_alive(self):
        if self.workbook is None:
            return False
        try:
            _ = self.workbook.Name
            return True
        except Exception:
            self.workbook = None
            self.worksheet = None
            return False

    def _is_excel_alive(self):
        if self.excel_app is None:
            return False
        try:
            _ = self.excel_app.Version
            return True
        except Exception:
            self.excel_app = None
            self.workbook = None
            self.worksheet = None
            return False


def open_session(manager=None):
    manager = manager or FakeComManager()
    session = ExcelSession(manager_factory=lambda config: manager)
    session.open_file({"path": "D:/du_lieu/6012.xlsx"})
    return session, manager


class TestNoWorkbook(unittest.TestCase):

    def test_refuses_every_command_before_a_file_is_opened(self):
        session = ExcelSession(manager_factory=lambda config: FakeComManager())

        with self.assertRaises(RpcError) as caught:
            session.get_sheet_names({})

        self.assertEqual(caught.exception.code, "NO_WORKBOOK")
        self.assertEqual(caught.exception.message, "Vui lòng mở file Excel trước!")

    def test_refuses_again_after_the_workbook_is_closed(self):
        session, _ = open_session()
        session.close({})

        with self.assertRaises(RpcError) as caught:
            session.get_sheet_names({})

        self.assertEqual(caught.exception.code, "NO_WORKBOOK")


    def test_asks_for_a_file_when_the_workbook_was_closed_inside_excel(self):
        session, manager = open_session()
        manager.workbook = None

        with self.assertRaises(RpcError) as caught:
            session.get_sheet_names({})

        self.assertEqual(caught.exception.code, "NO_WORKBOOK")


    def test_asks_for_a_file_when_only_the_workbook_died_but_excel_lives(self):
        session, manager = open_session()
        manager.workbook = DeadWorkbook()

        with self.assertRaises(RpcError) as ctx:
            session.get_sheet_names({})

        self.assertEqual(ctx.exception.code, "WORKBOOK_GONE")
        self.assertEqual(
            ctx.exception.message,
            "File Excel đã bị đóng. Vui lòng mở lại file."
        )


class TestDetach(unittest.TestCase):

    def test_lets_go_of_the_workbook_and_leaves_excel_running(self):
        session, manager = open_session()

        session.detach({})

        self.assertEqual(manager.detached, False)
        self.assertFalse(manager.closed)

    def test_saves_first_when_the_user_asked_to(self):
        session, manager = open_session()

        session.detach({"save_changes": True})

        self.assertEqual(manager.detached, True)
        self.assertFalse(manager.closed)

    def test_the_next_command_asks_for_a_file_again(self):
        session, _ = open_session()
        session.detach({})

        with self.assertRaises(RpcError) as caught:
            session.get_sheet_names({})

        self.assertEqual(caught.exception.code, "NO_WORKBOOK")

    def test_detaching_twice_is_harmless(self):
        session, _ = open_session()

        session.detach({})
        result = session.detach({})

        self.assertEqual(result, {"detached": True})

    def test_the_next_file_gets_a_fresh_manager(self):
        managers = []

        def factory(config):
            manager = FakeComManager(config)
            managers.append(manager)
            return manager

        session = ExcelSession(manager_factory=factory)
        session.open_file({"path": "D:/du_lieu/6012.xlsx"})
        session.detach({})

        session.open_file({"path": "D:/du_lieu/6012.xlsx"})

        self.assertEqual(len(managers), 2)

    def test_a_half_finished_export_is_dropped(self):
        session, manager, export_manager = open_box_session(fail_at=2)
        with self.assertRaises(RpcError):
            session.export_box_list({"selected_sizes": ["038"]})
        self.assertIsNotNone(session._box_export)

        session.detach({})

        self.assertIsNone(session._box_export)


class TestManagerLifetime(unittest.TestCase):

    def setUp(self):
        self.managers = []

        def factory(config):
            manager = FakeComManager(config)
            self.managers.append(manager)
            return manager

        self.session = ExcelSession(manager_factory=factory)
        self.session.open_file({"path": "D:/du_lieu/6012.xlsx"})

    def test_reuses_one_manager_while_the_workbook_is_healthy(self):
        self.session.open_file({"path": "D:/du_lieu/6012.xlsx"})

        self.assertEqual(len(self.managers), 1)

    def test_starts_a_fresh_manager_after_excel_died(self):
        self.managers[0].excel_app._alive = False
        with self.assertRaises(RpcError):
            self.session.get_sheet_names({})

        self.session.open_file({"path": "D:/du_lieu/6012.xlsx"})

        self.assertEqual(len(self.managers), 2)

    def test_starts_a_fresh_manager_after_an_explicit_close(self):
        self.session.close({})

        self.session.open_file({"path": "D:/du_lieu/6012.xlsx"})

        self.assertEqual(len(self.managers), 2)


class TestDomainErrors(unittest.TestCase):

    def test_leaves_a_domain_error_untouched(self):
        with self.assertRaises(RpcError) as caught:
            with ExcelSession.domain_errors():
                raise RpcError("EXPORT_FAILED", "Không xuất được", step=2)

        self.assertEqual(caught.exception.code, "EXPORT_FAILED")
        self.assertEqual(caught.exception.step, 2)

    def test_turns_anything_else_into_a_command_failure(self):
        with self.assertRaises(RpcError) as caught:
            with ExcelSession.domain_errors():
                raise ValueError("cột không hợp lệ")

        self.assertEqual(caught.exception.code, "COMMAND_FAILED")
        self.assertEqual(caught.exception.message, "cột không hợp lệ")


class TestOpenFile(unittest.TestCase):

    def test_answers_with_plain_data_only(self):
        session, _ = open_session()

        result = session.open_file({"path": "D:/du_lieu/6012.xlsx"})

        self.assertEqual(result["file_name"], "6012.xlsx")
        self.assertEqual(result["sheet_names"], ["GOC", "9013501"])
        self.assertEqual(result["current_sheet"], "GOC")

    def test_hands_back_nothing_that_belongs_to_excel(self):
        session, _ = open_session()

        result = session.open_file({"path": "D:/du_lieu/6012.xlsx"})

        for value in result.values():
            self.assertIsInstance(value, (str, int, list, bool, type(None)))


class TestExcelGone(unittest.TestCase):

    def test_reports_excel_gone_when_the_application_died(self):
        session, manager = open_session()
        manager.excel_app._alive = False

        with self.assertRaises(RpcError) as caught:
            session.get_sheet_names({})

        self.assertEqual(caught.exception.code, "EXCEL_GONE")
        self.assertEqual(
            caught.exception.message,
            "Excel đã bị đóng hoặc không còn phản hồi. Vui lòng mở lại file.",
        )

    def test_forgets_the_dead_workbook_so_the_next_call_asks_for_a_file(self):
        session, manager = open_session()
        manager.excel_app._alive = False

        with self.assertRaises(RpcError):
            session.get_sheet_names({})

        with self.assertRaises(RpcError) as caught:
            session.get_sheet_names({})

        self.assertEqual(caught.exception.code, "NO_WORKBOOK")


class TestScreenUpdating(unittest.TestCase):

    def test_turns_drawing_off_then_on_around_a_bulk_operation(self):
        session, manager = open_session()

        with session.bulk():
            pass

        self.assertEqual(manager.excel_app.screen_updating_history, [False, True])

    def test_turns_drawing_back_on_even_when_the_operation_fails(self):
        session, manager = open_session()

        with self.assertRaises(RuntimeError):
            with session.bulk():
                raise RuntimeError("gãy giữa chừng")

        self.assertEqual(manager.excel_app.screen_updating_history, [False, True])

    def test_a_dead_excel_does_not_mask_the_original_failure(self):
        session, manager = open_session()

        with self.assertRaises(RuntimeError):
            with session.bulk():
                manager.excel_app._alive = False
                raise RuntimeError("gãy giữa chừng")


class TestSwitchSheet(unittest.TestCase):

    def test_reports_the_sheet_it_moved_to(self):
        session, _ = open_session()

        result = session.switch_sheet({"sheet_name": "9013501"})

        self.assertEqual(result["current_sheet"], "9013501")

    def test_turns_a_missing_sheet_into_a_domain_error(self):
        session, _ = open_session()

        with self.assertRaises(RpcError) as caught:
            session.switch_sheet({"sheet_name": "KHONG_CO"})

        self.assertEqual(caught.exception.code, "COMMAND_FAILED")
        self.assertIn("Không tìm thấy sheet KHONG_CO", caught.exception.message)


class TestReloadSheets(unittest.TestCase):

    def test_reports_the_sheet_list_as_it_stands_now(self):
        session, manager = open_session()
        manager.sheet_names.append("9013502")

        result = session.reload_sheets({})

        self.assertEqual(result["sheet_names"], ["GOC", "9013501", "9013502"])
        self.assertEqual(result["current_sheet"], "GOC")


class TestCopySheet(unittest.TestCase):

    def test_names_the_copy_and_the_refreshed_sheet_list(self):
        session, _ = open_session()

        result = session.copy_sheet({"sheet_name": "9013501"})

        self.assertEqual(result["new_sheet_name"], "9013501 (2)")
        self.assertEqual(result["sheet_names"], ["GOC", "9013501", "9013501 (2)"])

    def test_copies_the_active_sheet_when_none_is_named(self):
        session, _ = open_session()

        result = session.copy_sheet({})

        self.assertEqual(result["new_sheet_name"], "GOC (2)")


class TestRenameSheet(unittest.TestCase):

    def test_reports_the_new_name_and_the_refreshed_list(self):
        session, _ = open_session()

        result = session.rename_sheet({"old_name": "9013501", "new_name": "9013599"})

        self.assertEqual(result["sheet_names"], ["GOC", "9013599"])

    def test_follows_the_rename_when_it_hits_the_active_sheet(self):
        session, _ = open_session()

        result = session.rename_sheet({"old_name": "GOC", "new_name": "GOC_CU"})

        self.assertEqual(result["current_sheet"], "GOC_CU")

    def test_turns_a_duplicate_name_into_a_domain_error(self):
        session, _ = open_session()

        with self.assertRaises(RpcError) as caught:
            session.rename_sheet({"old_name": "GOC", "new_name": "9013501"})

        self.assertEqual(caught.exception.code, "COMMAND_FAILED")
        self.assertIn("đã tồn tại", caught.exception.message)

    def test_turns_an_empty_name_into_a_domain_error(self):
        session, _ = open_session()

        with self.assertRaises(RpcError) as caught:
            session.rename_sheet({"old_name": "GOC", "new_name": "   "})

        self.assertIn("không được rỗng", caught.exception.message)


class TestPrepareCopiedSheet(unittest.TestCase):

    def test_moves_onto_the_copy_before_wiping_anything(self):
        session, manager = open_session()
        session.copy_sheet({"sheet_name": "9013501"})

        session.prepare_copied_sheet({"sheet_name": "9013501 (2)"})

        self.assertEqual(manager.current_sheet, "9013501 (2)")
        self.assertEqual(manager.cleared_sheets, ["9013501 (2)"])
        self.assertEqual(manager.formatted_sheets, ["9013501 (2)"])

    def test_reports_the_new_sheet_and_how_many_cells_it_wiped(self):
        session, _ = open_session()
        session.copy_sheet({"sheet_name": "9013501"})

        result = session.prepare_copied_sheet({"sheet_name": "9013501 (2)"})

        self.assertEqual(result["current_sheet"], "9013501 (2)")
        self.assertEqual(result["cleared_count"], 1353)
        self.assertEqual(result["sheet_names"], ["GOC", "9013501", "9013501 (2)"])

    def test_unhides_every_row_on_the_copy(self):
        session, manager = open_session()
        session.copy_sheet({"sheet_name": "9013501"})
        session.hide_rows({"selected_sizes": ["038"]})

        session.prepare_copied_sheet({"sheet_name": "9013501 (2)"})

        self.assertEqual(manager.hidden, [])

    def test_forgets_the_layout_cached_from_the_source_sheet(self):
        session, _ = open_session()
        session.copy_sheet({"sheet_name": "9013501"})
        session.size_column_map = {"038": [7, 8]}
        session.items_per_box = 12
        session.allocation_result = object()

        session.prepare_copied_sheet({"sheet_name": "9013501 (2)"})

        self.assertEqual(session.size_column_map, {})
        self.assertIsNone(session.items_per_box)
        self.assertIsNone(session.allocation_result)

    def test_turns_a_missing_sheet_into_a_domain_error(self):
        session, _ = open_session()

        with self.assertRaises(RpcError) as caught:
            session.prepare_copied_sheet({"sheet_name": "khong-co"})

        self.assertEqual(caught.exception.code, "COMMAND_FAILED")


class FakeDuplicateDetector:

    def __init__(self, com_manager):
        self.com_manager = com_manager
        self.duplicates = {"038": [19, 25]}
        self.deleted = None

    def detect_duplicates(self, column=None, start_row=None, end_row=None):
        return dict(self.duplicates)

    def delete_rows(self, rows):
        self.deleted = list(rows)
        return len(rows)


class TestSizeCommands(unittest.TestCase):

    def setUp(self):
        self.session, self.manager = open_session()

    def test_scan_reports_the_sizes_the_sheet_shows(self):
        result = self.session.scan_sizes({})

        self.assertEqual(result["sizes"], ["038", "040", "042"])
        self.assertEqual(result["end_row"], 59)

    def test_hide_rows_reports_how_many_it_hid(self):
        result = self.session.hide_rows({"selected_sizes": ["038", "040"]})

        self.assertEqual(result["hidden_count"], 7)
        self.assertEqual(self.manager.hidden, ["038", "040"])

    def test_hide_rows_draws_nothing_while_it_works(self):
        self.session.hide_rows({"selected_sizes": ["038"]})

        self.assertEqual(self.manager.excel_app.screen_updating_history, [False, True])

    def test_show_all_puts_every_row_back(self):
        self.session.hide_rows({"selected_sizes": ["038"]})

        self.session.show_all({})

        self.assertEqual(self.manager.hidden, [])

    def test_insert_missing_rows_names_each_row_it_added(self):
        result = self.session.insert_missing_rows({"sizes": ["044", "046"]})

        self.assertEqual(result["inserted"], [["044", 19], ["046", 20]])

    def test_insert_missing_rows_accepts_an_empty_list_without_touching_excel(self):
        result = self.session.insert_missing_rows({"sizes": []})

        self.assertEqual(result["inserted"], [])
        self.assertEqual(self.manager.insert_calls, [])
        self.assertEqual(self.manager.excel_app.screen_updating_history, [])


class TestDuplicateCommands(unittest.TestCase):

    def setUp(self):
        self.detectors = []

        def factory(com_manager):
            detector = FakeDuplicateDetector(com_manager)
            self.detectors.append(detector)
            return detector

        manager = FakeComManager()
        self.session = ExcelSession(
            manager_factory=lambda config: manager,
            detector_factory=factory,
        )
        self.session.open_file({"path": "D:/du_lieu/6012.xlsx"})
        self.manager = manager

    def test_detect_reports_each_size_with_its_rows(self):
        result = self.session.detect_duplicates({})

        self.assertEqual(result["duplicates"], {"038": [19, 25]})

    def test_delete_reports_how_many_rows_it_removed(self):
        result = self.session.delete_duplicate_rows({"rows": [25, 19]})

        self.assertEqual(result["deleted_count"], 2)
        self.assertEqual(self.detectors[-1].deleted, [25, 19])

    def test_delete_draws_nothing_while_it_works(self):
        self.session.delete_duplicate_rows({"rows": [25]})

        self.assertEqual(self.manager.excel_app.screen_updating_history, [False, True])


class RecordingDisplayManager:

    def __init__(self, config=None, written=2, columns_used=3, skipped=()):
        self._written = written
        self._columns_used = columns_used
        self.last_skipped_sizes = list(skipped)
        self.calls = []

    def get_current_quantities(self, worksheet, sizes, column, column_map=None):
        self.calls.append(("current", tuple(sizes), column, column_map))
        return {size: 0 for size in sizes}

    def write_allocated_quantities_to_excel(self, excel_app, worksheet, result, sizes, column):
        self.calls.append(("allocated", tuple(sizes), column))
        return self._written, self._columns_used

    def write_quantities_to_excel(self, excel_app, worksheet, sizes, quantities,
                                  current, column, column_map=None):
        self.calls.append(("plain", tuple(sizes), dict(quantities), column, column_map))
        return self._written


def open_quantity_session(display_manager=None, worksheet_values=None):
    manager = FakeComManager()
    display_manager = display_manager or RecordingDisplayManager()
    session = ExcelSession(
        manager_factory=lambda config: manager,
        display_manager_factory=lambda config: display_manager,
    )
    session.open_file({"path": "D:/du_lieu/6012.xlsx"})
    manager.worksheet = FakeQuantitySheet(worksheet_values or {})
    return session, manager, display_manager


class FakeQuantitySheet:

    def __init__(self, values):
        self._values = values
        self.UsedRange = SimpleNamespace(
            Column=1,
            Columns=SimpleNamespace(Count=8),
        )
        self.Name = "GOC"

    def Cells(self, row, column):
        return SimpleNamespace(
            Row=row,
            Column=column,
            Value=self._values.get((row, column)),
            Formula=self._values.get(("f", row, column)),
        )

    def Range(self, first, second):
        row = first.Row
        values = tuple(
            self._values.get((row, column))
            for column in range(first.Column, second.Column + 1)
        )
        return SimpleNamespace(Value=(values,))


class TestQuantityReadCommands(unittest.TestCase):

    def test_read_current_sends_the_remembered_column_map(self):
        session, _, display_manager = open_quantity_session()
        session.size_column_map = {"038": [7]}

        session.read_current_quantities({"selected_sizes": ["038"]})

        self.assertEqual(display_manager.calls[0][3], {"038": [7]})

    def test_read_current_sends_no_map_when_the_sheet_has_none(self):
        session, _, display_manager = open_quantity_session()

        session.read_current_quantities({"selected_sizes": ["038"]})

        self.assertIsNone(display_manager.calls[0][3])

    def test_read_items_per_box_pulls_the_divisor_out_of_g18(self):
        session, _, _ = open_quantity_session(
            worksheet_values={("f", 18, 7): "=SUM(G19:G59)/20"}
        )

        self.assertEqual(session.read_items_per_box({})["items_per_box"], 20)

    def test_read_total_qty_finds_the_total_row(self):
        session, _, _ = open_quantity_session(
            worksheet_values={(15, 3): "Tot QTY", (15, 8): 1200}
        )

        self.assertEqual(session.read_total_qty({})["total_qty"], 1200)

    def test_validate_answers_with_no_error_for_sound_input(self):
        session, _, _ = open_quantity_session()

        self.assertIsNone(session.validate_quantities({"raw_quantities": {"038": "45"}})["error"])

    def test_validate_names_the_offending_size(self):
        session, _, _ = open_quantity_session()

        error = session.validate_quantities({"raw_quantities": {"038": "9999"}})["error"]

        self.assertEqual(error["code"], "OUT_OF_RANGE")


class TestAllocateCommand(unittest.TestCase):

    def test_reports_the_box_breakdown(self):
        session, _, _ = open_quantity_session()

        summary = session.allocate({
            "raw_quantities": {"038": "45", "040": "35"},
            "items_per_box": 20,
        })

        self.assertEqual(summary["total_boxes"], 4)

    def test_remembers_the_allocation_for_the_next_write(self):
        session, _, display_manager = open_quantity_session()

        session.allocate({"raw_quantities": {"038": "45"}, "items_per_box": 20})
        session.write_quantities({
            "selected_sizes": ["038"],
            "raw_quantities": {"038": "45"},
        })

        self.assertIn("allocated", [call[0] for call in display_manager.calls])

    def test_forgets_the_allocation_when_the_box_size_is_unknown(self):
        session, _, display_manager = open_quantity_session()

        session.allocate({"raw_quantities": {"038": "45"}, "items_per_box": 20})
        session.allocate({"raw_quantities": {"038": "45"}, "items_per_box": None})
        session.write_quantities({
            "selected_sizes": ["038"],
            "raw_quantities": {"038": "45"},
        })

        self.assertIn("plain", [call[0] for call in display_manager.calls])

    def test_throws_away_a_stale_allocation_when_every_quantity_is_cleared(self):
        session, _, display_manager = open_quantity_session()

        session.allocate({"raw_quantities": {"038": "45"}, "items_per_box": 20})
        session.allocate({"raw_quantities": {"038": ""}, "items_per_box": 20})

        self.assertIsNone(session.allocation_result)


class TestQuantityWriteCommands(unittest.TestCase):

    def test_write_draws_nothing_while_it_works(self):
        session, manager, _ = open_quantity_session()

        session.write_quantities({
            "selected_sizes": ["038"],
            "raw_quantities": {"038": "45"},
        })

        self.assertEqual(manager.excel_app.screen_updating_history, [False, True])

    def test_write_turns_the_drawing_back_on_after_a_refusal(self):
        session, manager, _ = open_quantity_session()

        with self.assertRaises(RpcError):
            session.write_quantities({"selected_sizes": [], "raw_quantities": {}})

        self.assertEqual(manager.excel_app.screen_updating_history, [False, True])

    def test_write_refuses_when_the_layout_was_never_read(self):
        session, _, _ = open_quantity_session()
        session.size_column_scan_ok = False

        with self.assertRaises(RpcError) as caught:
            session.write_quantities({
                "selected_sizes": ["038"],
                "raw_quantities": {"038": "45"},
            })

        self.assertEqual(caught.exception.code, "LAYOUT_NOT_SCANNED")

    def test_auto_save_stays_quiet_when_there_is_nothing_to_save(self):
        session, _, _ = open_quantity_session()

        outcome = session.auto_save_quantities({
            "selected_sizes": ["038"],
            "raw_quantities": {"038": ""},
        })

        self.assertFalse(outcome["saved"])

    def test_dialog_write_uses_the_quantities_it_was_handed(self):
        session, _, display_manager = open_quantity_session()

        session.write_dialog_quantities({
            "selected_sizes": ["038"],
            "quantities": {"038": 45},
            "current_quantities": {"038": 0},
        })

        plain = [call for call in display_manager.calls if call[0] == "plain"][0]
        self.assertEqual(plain[2], {"038": 45})

    def test_dialog_write_does_not_reread_what_the_tab_already_read(self):
        session, _, display_manager = open_quantity_session()

        session.write_dialog_quantities({
            "selected_sizes": ["038"],
            "quantities": {"038": 45},
            "current_quantities": {"038": 0},
        })

        self.assertEqual([call[0] for call in display_manager.calls], ["plain"])

    def test_dialog_write_reads_for_itself_when_the_tab_hands_over_nothing(self):
        session, _, display_manager = open_quantity_session()

        session.write_dialog_quantities({
            "selected_sizes": ["038"],
            "quantities": {"038": 45},
        })

        self.assertEqual([call[0] for call in display_manager.calls], ["current", "plain"])


class FakeFieldManager:

    def __init__(self, config=None, current="PO-123", valid=True, message="", updated=41):
        self.config = config
        self.current = current
        self.valid = valid
        self.message = message
        self.updated = updated
        self.written = None

    def get_current_po(self, worksheet, column="A"):
        return self.current

    def validate_po(self, value):
        return self.valid, self.message

    def update_po_bulk(self, worksheet, value, column="A"):
        self.written = value
        return self.updated

    get_current_color_code = get_current_po
    validate_color_code = validate_po
    update_color_code_bulk = update_po_bulk


def open_field_session(po=None, color=None):
    manager = FakeComManager()
    po = po or FakeFieldManager()
    color = color or FakeFieldManager(current="BLACK")
    session = ExcelSession(
        manager_factory=lambda config: manager,
        po_manager_factory=lambda config: po,
        color_manager_factory=lambda config: color,
    )
    session.open_file({"path": "D:/du_lieu/6012.xlsx"})
    return session, manager, po, color


class TestPoCommands(unittest.TestCase):

    def test_reads_the_po_the_sheet_carries(self):
        session, _, _, _ = open_field_session()

        self.assertEqual(session.get_current_po({})["po"], "PO-123")

    def test_updates_every_data_row_and_says_how_many(self):
        session, _, po, _ = open_field_session()

        result = session.update_po({"po": "PO-999"})

        self.assertEqual(result["updated_count"], 41)
        self.assertEqual(po.written, "PO-999")

    def test_updating_draws_nothing_while_it_works(self):
        session, manager, _, _ = open_field_session()

        session.update_po({"po": "PO-999"})

        self.assertEqual(manager.excel_app.screen_updating_history, [False, True])

    def test_refuses_an_invalid_po_before_touching_excel(self):
        po = FakeFieldManager(valid=False, message="Giá trị không được để trống")
        session, manager, _, _ = open_field_session(po=po)

        with self.assertRaises(RpcError) as caught:
            session.update_po({"po": "   "})

        self.assertEqual(caught.exception.code, "INVALID_PO")
        self.assertEqual(caught.exception.message, "Giá trị không được để trống")
        self.assertIsNone(po.written)
        self.assertEqual(manager.excel_app.screen_updating_history, [])

    def test_validate_reports_without_writing(self):
        po = FakeFieldManager(valid=False, message="Giá trị không được để trống")
        session, _, _, _ = open_field_session(po=po)

        result = session.validate_po({"po": ""})

        self.assertFalse(result["valid"])
        self.assertEqual(result["message"], "Giá trị không được để trống")
        self.assertIsNone(po.written)


class TestColorCommands(unittest.TestCase):

    def test_reads_the_colour_the_sheet_carries(self):
        session, _, _, _ = open_field_session()

        self.assertEqual(session.get_current_color({})["color"], "BLACK")

    def test_updates_every_data_row_and_says_how_many(self):
        session, _, _, color = open_field_session()

        result = session.update_color({"color": "NAVY"})

        self.assertEqual(result["updated_count"], 41)
        self.assertEqual(color.written, "NAVY")

    def test_refuses_an_invalid_colour_before_touching_excel(self):
        color = FakeFieldManager(valid=False, message="Giá trị không được để trống")
        session, manager, _, _ = open_field_session(color=color)

        with self.assertRaises(RpcError) as caught:
            session.update_color({"color": ""})

        self.assertEqual(caught.exception.code, "INVALID_COLOR")
        self.assertIsNone(color.written)
        self.assertEqual(manager.excel_app.screen_updating_history, [])

    def test_the_two_fields_do_not_share_a_manager(self):
        session, _, po, color = open_field_session()

        session.update_po({"po": "PO-999"})

        self.assertIsNone(color.written)


class FakeBoxSheet:

    def __init__(self, name):
        self.Name = name
        self.deleted = False

    def Delete(self):
        self.deleted = True


class FakeExportManager:

    def __init__(self, config=None, fail_at=None):
        self.config = config
        self.fail_at = fail_at
        self.calls = []
        self.sheets = []

    def _maybe_fail(self, step):
        if self.fail_at == step:
            raise RuntimeError(f"Excel gãy ở bước {step}")

    def step_read_box_ranges(self, worksheet, selected_sizes):
        self.calls.append("read")
        self._maybe_fail(0)
        return {"038": [(1, 5)]}

    def step_analyze_and_build_result(self, workbook, worksheet, sizes, ranges, ipb):
        self.calls.append("analyze")
        self._maybe_fail(1)
        return SimpleNamespace(
            success=True,
            error_message="",
            text="noi dung",
            box_ranges=[("038", 1, 5)],
            allocations={},
            combined_cartons=[],
            get_summary=lambda: "Đã xuất 12 thùng",
        )

    def create_new_sheet(self, workbook, worksheet):
        self.calls.append("create")
        self._maybe_fail(2)
        sheet = FakeBoxSheet(f"Box List {len(self.sheets) + 1}")
        self.sheets.append(sheet)
        return sheet

    def paste_and_format_to_excel(self, workbook, worksheet, ranges, sheet, col, row, ipb):
        self.calls.append("paste")
        self._maybe_fail(3)
        return True

    def copy_to_clipboard(self, text):
        self.calls.append("clipboard")
        return True

    def validate_box_numbers(self, sheet):
        self.calls.append("validate")
        return True, 12, []


def open_box_session(fail_at=None):
    manager = FakeComManager()
    export_manager = FakeExportManager(fail_at=fail_at)
    session = ExcelSession(
        manager_factory=lambda config: manager,
        export_manager_factory=lambda config: export_manager,
    )
    session.open_file({"path": "D:/du_lieu/6012.xlsx"})
    manager.worksheet = FakeQuantitySheet({("f", 18, 7): "=SUM(G19:G59)/20"})
    return session, manager, export_manager


class TestBoxCommands(unittest.TestCase):

    def test_read_ranges_answers_with_plain_lists(self):
        session, _, _ = open_box_session()

        result = session.read_box_ranges({"selected_sizes": ["038"]})

        self.assertEqual(result["box_ranges"], {"038": [(1, 5)]})

    def test_export_runs_every_step_and_names_the_sheet(self):
        session, _, export_manager = open_box_session()

        result = session.export_box_list({"selected_sizes": ["038"]})

        self.assertEqual(
            export_manager.calls,
            ["read", "analyze", "create", "paste", "clipboard", "validate"],
        )
        self.assertEqual(result["sheet_name"], "Box List 1")

    def test_export_passes_progress_through_to_the_caller(self):
        session, _, _ = open_box_session()
        seen = []

        session.export_box_list(
            {"selected_sizes": ["038"]},
            progress=lambda step, total, label: seen.append((step, label)),
        )

        self.assertEqual(seen[0], (0, "Đọc dữ liệu thùng từ Excel"))
        self.assertEqual(len(seen), 6)

    def test_export_reads_the_box_size_off_the_sheet(self):
        session, _, _ = open_box_session()

        session.export_box_list({"selected_sizes": ["038"]})

        self.assertEqual(session._box_export.items_per_box, 20)

    def test_a_failed_step_reports_where_to_resume_from(self):
        session, _, _ = open_box_session(fail_at=2)

        with self.assertRaises(RpcError) as caught:
            session.export_box_list({"selected_sizes": ["038"]})

        self.assertEqual(caught.exception.code, "EXPORT_STEP_FAILED")
        self.assertEqual(caught.exception.step, 2)

    def test_resuming_keeps_the_work_the_first_attempt_finished(self):
        session, _, export_manager = open_box_session(fail_at=2)
        with self.assertRaises(RpcError):
            session.export_box_list({"selected_sizes": ["038"]})

        export_manager.fail_at = None
        export_manager.calls.clear()
        result = session.export_box_list({"selected_sizes": ["038"], "start_from": 2})

        self.assertEqual(export_manager.calls, ["create", "paste", "clipboard", "validate"])
        self.assertEqual(result["sheet_name"], "Box List 1")

    def test_starting_over_from_zero_forgets_the_earlier_attempt(self):
        session, _, export_manager = open_box_session(fail_at=2)
        with self.assertRaises(RpcError):
            session.export_box_list({"selected_sizes": ["038"]})
        first_export = session._box_export

        export_manager.fail_at = None
        session.export_box_list({"selected_sizes": ["038"], "start_from": 0})

        self.assertIsNot(session._box_export, first_export)

    def test_refuses_to_export_without_a_size(self):
        session, _, _ = open_box_session()

        with self.assertRaises(RpcError) as caught:
            session.export_box_list({"selected_sizes": []})

        self.assertEqual(caught.exception.code, "NO_SIZE_SELECTED")


class FakePdfParser:

    @staticmethod
    def parse(path):
        return SimpleNamespace(
            raw_po="PO 123",
            po_number="123",
            color_code="BLACK",
            size_quantities={"038": 45},
            total_quantity=45,
            source_file=path,
            ordertotal_from_pdf=45,
            quantity_mismatch=False,
        )


def _explode_once(display_manager):
    state = {"exploded": False}
    original = display_manager.write_quantities_to_excel

    def write(*args, **kwargs):
        if not state["exploded"]:
            state["exploded"] = True
            raise OSError("Excel bận")
        return original(*args, **kwargs)

    return write


class TestPdfCommands(unittest.TestCase):

    def setUp(self):
        self.manager = FakeComManager()
        self.display_manager = RecordingDisplayManager(written=3)
        self.po = FakeFieldManager()
        self.color = FakeFieldManager()
        self.session = ExcelSession(
            manager_factory=lambda config: self.manager,
            display_manager_factory=lambda config: self.display_manager,
            po_manager_factory=lambda config: self.po,
            color_manager_factory=lambda config: self.color,
            pdf_parser=FakePdfParser,
        )
        self.session.open_file({"path": "D:/du_lieu/6012.xlsx"})

    def test_parse_answers_with_plain_data(self):
        result = self.session.parse_pdf({"path": "D:/du_lieu/po.pdf"})

        self.assertEqual(result["po_number"], "123")
        self.assertEqual(result["size_quantities"], {"038": 45})
        self.assertNotIn("Data", str(type(result)))

    def test_apply_import_writes_po_colour_and_quantities(self):
        result = self.session.apply_import({
            "po": "123",
            "color": "BLACK",
            "size_quantities": {"038": 45},
        })

        self.assertEqual(self.po.written, "123")
        self.assertEqual(self.color.written, "BLACK")
        self.assertEqual(result["written_count"], 3)

    def test_apply_import_draws_nothing_while_it_works(self):
        self.session.apply_import({
            "po": "123", "color": "BLACK", "size_quantities": {"038": 45},
        })

        self.assertEqual(self.manager.excel_app.screen_updating_history, [False, True])

    def test_apply_import_forgets_a_column_map_from_the_previous_sheet(self):
        self.session.size_column_map = {"038": [7]}

        self.session.apply_import({
            "po": "123", "color": "BLACK", "size_quantities": {"038": 45},
        })

        self.assertEqual(self.session.size_column_map, {})

    def test_resuming_still_reports_the_rows_the_first_pass_inserted(self):
        self.manager.sizes_to_report = ["038"]
        self.manager.scan_sizes = lambda: list(self.manager.sizes_to_report)

        def insert(sizes):
            self.manager.sizes_to_report.extend(sizes)
            return [(size, 19 + index) for index, size in enumerate(sizes)]

        self.manager.insert_missing_size_rows = insert
        self.display_manager.write_quantities_to_excel = _explode_once(self.display_manager)

        with self.assertRaises(RpcError) as caught:
            self.session.apply_import({
                "po": "123", "color": "BLACK",
                "size_quantities": {"038": 45, "044": 20},
            })
        self.assertEqual(caught.exception.step, 7)

        result = self.session.apply_import({
            "po": "123", "color": "BLACK",
            "size_quantities": {"038": 45, "044": 20},
            "start_from": 7,
        })

        self.assertEqual(result["inserted"], [["044", 19]])

    def test_apply_import_can_resume_from_a_later_step(self):
        self.session.apply_import({
            "po": "123", "color": "BLACK", "size_quantities": {"038": 45},
        })
        self.po.written = None

        self.session.apply_import({
            "po": "123", "color": "BLACK", "size_quantities": {"038": 45},
            "start_from": 7,
        })

        self.assertIsNone(self.po.written)


class TestImportOntoAClearedSheet(unittest.TestCase):

    def setUp(self):
        self.manager = FakeComManager()
        self.display_manager = RecordingDisplayManager(written=3)
        self.session = ExcelSession(
            manager_factory=lambda config: self.manager,
            display_manager_factory=lambda config: self.display_manager,
            po_manager_factory=lambda config: FakeFieldManager(),
            color_manager_factory=lambda config: FakeFieldManager(),
            pdf_parser=FakePdfParser,
        )
        self.session.open_file({"path": "D:/du_lieu/6012.xlsx"})
        self.manager.worksheet = FakeQuantitySheet({("f", 18, 7): "=SUM(G19:G59)/12"})

    def _import(self):
        return self.session.apply_import({
            "po": "123",
            "color": "BLACK",
            "size_quantities": {"038": 45, "040": 35},
        })

    def test_spreads_the_pdf_quantities_across_carton_columns(self):
        self._import()

        modes = [call[0] for call in self.display_manager.calls]
        self.assertIn("allocated", modes)
        self.assertNotIn("plain", modes)

    def test_splits_each_size_by_the_carton_size_on_g18(self):
        self._import()

        allocations = self.session.allocation_result.allocations
        self.assertEqual(self.session.items_per_box, 12)
        self.assertEqual((allocations["038"].full_boxes, allocations["038"].remainder), (3, 9))
        self.assertEqual((allocations["040"].full_boxes, allocations["040"].remainder), (2, 11))

    def test_falls_back_to_a_plain_write_when_g18_says_nothing(self):
        self.manager.worksheet = FakeQuantitySheet({})

        self._import()

        modes = [call[0] for call in self.display_manager.calls]
        self.assertIn("plain", modes)
        self.assertNotIn("allocated", modes)

    def test_asks_the_sheet_for_the_columns_the_split_needs(self):
        self._import()

        self.assertEqual(self.manager.ensured_columns, [4])

    def test_reports_the_columns_the_sheet_actually_added(self):
        self.manager.columns_to_insert = 2

        result = self._import()

        self.assertEqual(result["inserted_columns"], 2)

    def test_asks_for_no_columns_when_there_is_no_carton_split(self):
        self.manager.worksheet = FakeQuantitySheet({})

        self._import()

        self.assertEqual(self.manager.ensured_columns, [])


class TestPdfTextCommands(unittest.TestCase):

    def setUp(self):
        self.session = ExcelSession(manager_factory=lambda config: FakeComManager())

    def test_reads_a_pdf_without_needing_a_workbook(self):
        import excel_automation.pdf.pdf_text_extractor as extractor
        original = extractor.extract_pdf_text
        extractor.extract_pdf_text = lambda path, on_progress=None, engine=None: "noi dung PDF"
        try:
            result = self.session.extract_pdf_text({"path": "D:/a.pdf"})
        finally:
            extractor.extract_pdf_text = original

        self.assertEqual(result["text"], "noi dung PDF")
        self.assertEqual(result["length"], len("noi dung PDF"))

    def test_passes_the_chosen_engine_through(self):
        import excel_automation.pdf.pdf_text_extractor as extractor
        seen = {}
        original = extractor.extract_pdf_text

        def spy(path, on_progress=None, engine=None):
            seen["engine"] = engine
            return ""

        extractor.extract_pdf_text = spy
        try:
            self.session.extract_pdf_text({"path": "D:/a.pdf", "engine": "pdfplumber"})
        finally:
            extractor.extract_pdf_text = original

        self.assertEqual(seen["engine"], "pdfplumber")

    def test_reports_page_progress_while_reading(self):
        import excel_automation.pdf.pdf_text_extractor as extractor
        original = extractor.extract_pdf_text

        def spy(path, on_progress=None, engine=None):
            on_progress(1, 3)
            on_progress(2, 3)
            return "x"

        extractor.extract_pdf_text = spy
        seen = []
        try:
            self.session.extract_pdf_text(
                {"path": "D:/a.pdf"},
                progress=lambda step, total, label: seen.append((step, total, label)),
            )
        finally:
            extractor.extract_pdf_text = original

        self.assertEqual(seen[0], (1, 3, "Đang đọc trang 1/3"))
        self.assertEqual(len(seen), 2)

    def test_a_broken_pdf_becomes_a_domain_error(self):
        import excel_automation.pdf.pdf_text_extractor as extractor
        original = extractor.extract_pdf_text

        def explode(path, on_progress=None, engine=None):
            raise RuntimeError("File PDF có mật khẩu bảo vệ")

        extractor.extract_pdf_text = explode
        try:
            with self.assertRaises(RpcError) as caught:
                self.session.extract_pdf_text({"path": "D:/a.pdf"})
        finally:
            extractor.extract_pdf_text = original

        self.assertEqual(caught.exception.code, "COMMAND_FAILED")
        self.assertIn("mật khẩu", caught.exception.message)


class TestConfigCommands(unittest.TestCase):

    def setUp(self):
        self.config = SimpleNamespace(
            _values={"column": "F", "start_row": 19, "end_row": 59, "sheet_name": "GOC"},
        )
        self.config.get_column = lambda: self.config._values["column"]
        self.config.get_start_row = lambda: self.config._values["start_row"]
        self.config.get_end_row = lambda: self.config._values["end_row"]
        self.config.get_sheet_name = lambda: self.config._values["sheet_name"]
        self.config.set_column = lambda v: self.config._values.__setitem__("column", v)
        self.config.set_start_row = lambda v: self.config._values.__setitem__("start_row", v)
        self.config.set_end_row = lambda v: self.config._values.__setitem__("end_row", v)
        self.config.set_sheet_name = lambda v: self.config._values.__setitem__("sheet_name", v)
        self.session = ExcelSession(
            manager_factory=lambda config: FakeComManager(),
            config=self.config,
        )

    def test_reads_the_current_settings_without_a_workbook(self):
        result = self.session.get_config({})

        self.assertEqual(result["size_filter"]["column"], "F")
        self.assertEqual(result["size_filter"]["end_row"], 59)

    def test_changes_only_the_settings_it_was_given(self):
        result = self.session.set_config({
            "section": "size_filter",
            "values": {"column": "G"},
        })

        self.assertEqual(result["size_filter"]["column"], "G")
        self.assertEqual(result["size_filter"]["start_row"], 19)

    def test_refuses_an_unknown_group(self):
        with self.assertRaises(RpcError) as caught:
            self.session.set_config({"section": "khong_co", "values": {}})

        self.assertEqual(caught.exception.code, "UNKNOWN_CONFIG")

    def test_refuses_an_unknown_setting(self):
        with self.assertRaises(RpcError) as caught:
            self.session.set_config({
                "section": "size_filter",
                "values": {"mau_sac": "do"},
            })

        self.assertEqual(caught.exception.code, "UNKNOWN_CONFIG")


class TestHeaderAndPoll(unittest.TestCase):

    def setUp(self):
        self.manager = FakeComManager()
        self.po = FakeFieldManager(current="PO-123")
        self.color = FakeFieldManager(current="BLACK")
        self.session = ExcelSession(
            manager_factory=lambda config: self.manager,
            po_manager_factory=lambda config: self.po,
            color_manager_factory=lambda config: self.color,
        )
        self.session.open_file({"path": "D:/du_lieu/6012.xlsx"})

    def test_header_names_the_file_sheet_po_and_colour(self):
        info = self.session.get_header_info({})

        self.assertEqual(info["ma_hang"], "6012")
        self.assertEqual(info["file_name"], "6012.xlsx")
        self.assertEqual(info["current_sheet"], "GOC")
        self.assertEqual(info["po"], "PO-123")
        self.assertEqual(info["color"], "BLACK")

    def test_header_still_answers_when_po_cannot_be_read(self):
        def explode(worksheet, column="A"):
            raise OSError("ô bị khoá")

        self.po.get_current_po = explode

        info = self.session.get_header_info({})

        self.assertEqual(info["ma_hang"], "6012")
        self.assertEqual(info["po"], "")

    def test_poll_answers_sizes_and_sheets_in_one_go(self):
        result = self.session.poll({})

        self.assertEqual(result["sizes"], ["038", "040", "042"])
        self.assertEqual(result["sheet_names"], ["GOC", "9013501"])
        self.assertEqual(result["current_sheet"], "GOC")

    def test_poll_reports_nothing_rather_than_an_empty_list_when_a_scan_fails(self):
        def explode(*args, **kwargs):
            raise OSError("sheet đang bận")

        self.manager.scan_sizes = explode

        result = self.session.poll({})

        self.assertIsNone(result["sizes"])
        self.assertEqual(result["sheet_names"], ["GOC", "9013501"])

    def test_poll_says_the_workbook_is_alive_while_it_is_open(self):
        result = self.session.poll({})

        self.assertTrue(result["workbook_alive"])

    def test_poll_reports_the_missing_workbook_instead_of_failing(self):
        session = ExcelSession(manager_factory=lambda config: FakeComManager())

        result = session.poll({})

        self.assertFalse(result["workbook_alive"])
        self.assertEqual(result["error_code"], "NO_WORKBOOK")
        self.assertIsNone(result["sheet_names"])

    def test_poll_reports_a_workbook_closed_inside_excel_instead_of_failing(self):
        self.manager.workbook = DeadWorkbook()

        result = self.session.poll({})

        self.assertFalse(result["workbook_alive"])
        self.assertEqual(result["error_code"], "WORKBOOK_GONE")


class TestColumnMapCommand(unittest.TestCase):

    def test_hands_back_the_layout_that_size_service_found(self):
        session, manager = open_session()

        result = session.get_column_map({"available_sizes": ["038", "040"]})

        self.assertIn("column_map", result)
        self.assertIn("scan_ok", result)
        self.assertIn("status", result)

    def test_remembers_the_layout_so_later_writes_can_use_it(self):
        session, manager = open_session()
        layout = {
            "scan_ok": True,
            "column_map": {"038": [7]},
            "quantities": {"038": 45},
            "multi_column_sizes": [],
            "box_column_count": 1,
            "status": "Đã load 1 size từ Excel",
        }
        session._load_layout = lambda worksheet, available_sizes: layout

        session.get_column_map({"available_sizes": ["038"]})

        self.assertEqual(session.size_column_map, {"038": [7]})
        self.assertTrue(session.size_column_scan_ok)

    def test_remembers_that_an_unreadable_sheet_blocks_writing(self):
        session, manager = open_session()
        session._load_layout = lambda worksheet, available_sizes: {
            "scan_ok": False,
            "column_map": {},
            "quantities": {},
            "multi_column_sizes": [],
            "box_column_count": 0,
            "status": "Lỗi khi đọc số liệu từ Excel",
        }

        session.get_column_map({"available_sizes": ["038"]})

        self.assertFalse(session.size_column_scan_ok)

    def test_starts_out_assuming_the_layout_is_readable_until_told_otherwise(self):
        session = ExcelSession(manager_factory=lambda config: FakeComManager())

        self.assertEqual(session.size_column_map, {})
        self.assertTrue(session.size_column_scan_ok)


if __name__ == "__main__":
    unittest.main()
