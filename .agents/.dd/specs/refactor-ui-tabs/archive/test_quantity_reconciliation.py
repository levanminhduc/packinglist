import sys
import unicodedata
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).parent.parent))

import ui.excel_realtime_controller as controller_module
from backend.quantity_service import (
    auto_save_quantities,
    write_dialog_quantities,
    write_imported_quantities,
    write_quantities,
)
from backend.rpc_server import RpcError
from excel_automation.carton_allocation_calculator import CartonAllocationCalculator
from ui.excel_realtime_controller import ExcelRealtimeController


class RecordingDisplayManager:

    def __init__(self, written=0, columns_used=0, skipped=()):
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

    def write_quantities_to_excel(
        self, excel_app, worksheet, sizes, quantities, current, column, column_map=None
    ):
        self.calls.append(("plain", tuple(sizes), dict(quantities), column, column_map))
        return self._written


class MessageRecorder:

    def __init__(self):
        self.info = []
        self.warning = []
        self.error = []

    def showinfo(self, title, message):
        self.info.append((title, message))

    def showwarning(self, title, message):
        self.warning.append((title, message))

    def showerror(self, title, message):
        self.error.append((title, message))


EXCEL_APP = object()
WORKSHEET = object()


def build_fake_controller(display_manager, checked, raw_quantities,
                          allocation_result=None, items_per_box=None,
                          size_column_map=None, size_column_scan_ok=True):
    fake = SimpleNamespace(
        com_manager=SimpleNamespace(excel_app=EXCEL_APP, worksheet=WORKSHEET),
        checkboxes={
            size: SimpleNamespace(get=lambda size=size: size in checked)
            for size in raw_quantities
        },
        quantity_entries={
            size: SimpleNamespace(
                get=lambda value=value: value,
                focus_set=lambda: None,
            )
            for size, value in raw_quantities.items()
        },
        size_column_scan_ok=size_column_scan_ok,
        size_column_map=size_column_map,
        allocation_result=allocation_result,
        items_per_box=items_per_box,
        config=SimpleNamespace(get_column=lambda: "F"),
        status_label=SimpleNamespace(config=lambda **kwargs: statuses.append(kwargs.get("text"))),
        root=SimpleNamespace(update=lambda: None),
    )
    statuses = []
    fake.status_texts = statuses
    fake._validate_quantities = lambda: ExcelRealtimeController._validate_quantities(fake)
    return fake


def run_old_path(display_manager, **kwargs):
    fake = build_fake_controller(display_manager, **kwargs)
    recorder = MessageRecorder()
    with patch.object(controller_module, "messagebox", recorder), \
         patch.object(controller_module, "SizeQuantityDisplayManager",
                      lambda config: display_manager):
        ExcelRealtimeController._write_quantities_to_excel(fake)
    return recorder, fake.status_texts


def run_new_path(display_manager, checked, raw_quantities,
                 allocation_result=None, items_per_box=None,
                 size_column_map=None, size_column_scan_ok=True):
    return write_quantities(
        excel_app=EXCEL_APP,
        worksheet=WORKSHEET,
        display_manager=display_manager,
        column="F",
        selected_sizes=[size for size in raw_quantities if size in checked],
        raw_quantities=raw_quantities,
        allocation_result=allocation_result,
        items_per_box=items_per_box,
        size_column_map=size_column_map,
        size_column_scan_ok=size_column_scan_ok,
    )


class ReconciliationCase(unittest.TestCase):

    def assert_paths_agree(self, **kwargs):
        old_manager = RecordingDisplayManager(**self.manager_kwargs)
        new_manager = RecordingDisplayManager(**self.manager_kwargs)

        recorder, old_statuses = run_old_path(old_manager, **kwargs)
        new_result = run_new_path(new_manager, **kwargs)

        self.assertEqual(new_manager.calls, old_manager.calls)
        self.assertEqual([recorder.info[-1][1]], [new_result["message"]])
        self.assertEqual(old_statuses[-1], new_result["status"])
        self.assertEqual(recorder.warning, [])
        self.assertEqual(recorder.error, [])

    def assert_paths_refuse_alike(self, **kwargs):
        old_manager = RecordingDisplayManager(**self.manager_kwargs)
        new_manager = RecordingDisplayManager(**self.manager_kwargs)

        recorder, _ = run_old_path(old_manager, **kwargs)
        with self.assertRaises(RpcError) as caught:
            run_new_path(new_manager, **kwargs)

        refusals = recorder.warning + recorder.error
        self.assertEqual(len(refusals), 1)
        self.assertEqual(refusals[0][1], caught.exception.message)
        self.assertEqual(new_manager.calls, old_manager.calls)


class TestPlainWriteAgrees(ReconciliationCase):

    manager_kwargs = {"written": 3}

    def test_writes_the_same_cells_and_says_the_same_thing(self):
        self.assert_paths_agree(
            checked={"038", "040"},
            raw_quantities={"038": "45", "040": "35", "042": ""},
        )

    def test_agrees_when_some_sizes_have_no_column(self):
        self.manager_kwargs = {"written": 1, "skipped": ["040", "042"]}

        self.assert_paths_agree(
            checked={"038", "040", "042"},
            raw_quantities={"038": "45", "040": "35", "042": "20"},
        )

    def test_agrees_on_the_stale_from_to_ctn_warning(self):
        self.assert_paths_agree(
            checked={"038"},
            raw_quantities={"038": "45"},
            size_column_map={"038": 7},
        )

    def test_agrees_when_unchecked_sizes_carry_values(self):
        self.assert_paths_agree(
            checked={"038"},
            raw_quantities={"038": "45", "040": "35"},
        )


class TestAllocatedWriteAgrees(ReconciliationCase):

    manager_kwargs = {"written": 8, "columns_used": 4}

    def test_writes_the_same_cells_and_says_the_same_thing(self):
        allocation = CartonAllocationCalculator(20).get_full_result({"038": 45, "040": 35})

        self.assert_paths_agree(
            checked={"038", "040"},
            raw_quantities={"038": "45", "040": "35"},
            allocation_result=allocation,
            items_per_box=20,
        )

    def test_agrees_on_falling_back_when_columns_are_mapped(self):
        allocation = CartonAllocationCalculator(20).get_full_result({"038": 45})

        self.assert_paths_agree(
            checked={"038"},
            raw_quantities={"038": "45"},
            allocation_result=allocation,
            items_per_box=20,
            size_column_map={"038": 7},
        )


class TestRefusalsAgree(ReconciliationCase):

    manager_kwargs = {"written": 3}

    def test_agree_when_nothing_is_selected(self):
        self.assert_paths_refuse_alike(
            checked=set(),
            raw_quantities={"038": "45"},
        )

    def test_agree_when_a_quantity_is_out_of_range(self):
        self.assert_paths_refuse_alike(
            checked={"038"},
            raw_quantities={"038": "9999"},
        )

    def test_agree_when_a_quantity_is_not_a_number(self):
        self.assert_paths_refuse_alike(
            checked={"038"},
            raw_quantities={"038": "abc"},
        )

    def test_agree_when_no_selected_size_has_a_quantity(self):
        self.assert_paths_refuse_alike(
            checked={"038"},
            raw_quantities={"038": "", "040": "45"},
        )

    def test_agree_when_the_layout_was_never_read(self):
        self.assert_paths_refuse_alike(
            checked={"038"},
            raw_quantities={"038": "45"},
            size_column_scan_ok=False,
        )


def strip_accents(text):
    return "".join(
        ch for ch in unicodedata.normalize("NFD", text.replace("Đ", "D").replace("đ", "d"))
        if unicodedata.category(ch) != "Mn"
    )


def build_auto_save_controller(display_manager, checked, raw_quantities,
                               allocation_result=None, items_per_box=None,
                               size_column_map=None, size_column_scan_ok=True):
    statuses = []
    fake = SimpleNamespace(
        _auto_save_timer_id=None,
        _auto_save_pending=True,
        com_manager=SimpleNamespace(excel_app=EXCEL_APP, worksheet=WORKSHEET),
        checkboxes={
            size: SimpleNamespace(get=lambda size=size: size in checked)
            for size in raw_quantities
        },
        quantity_entries={
            size: SimpleNamespace(get=lambda value=value: value)
            for size, value in raw_quantities.items()
        },
        size_column_scan_ok=size_column_scan_ok,
        size_column_map=size_column_map,
        allocation_result=allocation_result,
        items_per_box=items_per_box,
        config=SimpleNamespace(get_column=lambda: "F"),
        status_label=SimpleNamespace(config=lambda **kw: statuses.append(kw.get("text"))),
        root=SimpleNamespace(update=lambda: None),
    )
    fake.status_texts = statuses
    return fake


class TestAutoSaveAgrees(unittest.TestCase):

    def assert_agree(self, **kwargs):
        old_manager = RecordingDisplayManager(**self.manager_kwargs)
        new_manager = RecordingDisplayManager(**self.manager_kwargs)

        fake = build_auto_save_controller(old_manager, **kwargs)
        with patch.object(controller_module, "SizeQuantityDisplayManager",
                          lambda config: old_manager):
            controller_module.ExcelRealtimeController._perform_auto_save(fake)

        outcome = auto_save_quantities(
            excel_app=EXCEL_APP,
            worksheet=WORKSHEET,
            display_manager=new_manager,
            column="F",
            selected_sizes=[s for s in kwargs["raw_quantities"] if s in kwargs["checked"]],
            raw_quantities=kwargs["raw_quantities"],
            allocation_result=kwargs.get("allocation_result"),
            items_per_box=kwargs.get("items_per_box"),
            size_column_map=kwargs.get("size_column_map"),
            size_column_scan_ok=kwargs.get("size_column_scan_ok", True),
        )

        self.assertEqual(new_manager.calls, old_manager.calls)
        old_status = fake.status_texts[-1] if fake.status_texts else None
        expected = old_status if outcome["status"] is not None else None
        self.assertEqual(outcome["status"], expected)
        return outcome

    manager_kwargs = {"written": 2}

    def test_writes_the_same_cells_and_sets_the_same_status(self):
        outcome = self.assert_agree(
            checked={"038"},
            raw_quantities={"038": "45", "040": "35"},
        )

        self.assertTrue(outcome["saved"])

    def test_agrees_on_the_skipped_size_note(self):
        self.manager_kwargs = {"written": 1, "skipped": ["040"]}

        self.assert_agree(checked={"038"}, raw_quantities={"038": "45"})

    def test_agrees_on_staying_silent_when_nothing_was_typed(self):
        outcome = self.assert_agree(checked={"038"}, raw_quantities={"038": ""})

        self.assertFalse(outcome["saved"])

    def test_agrees_on_the_unreadable_layout_status(self):
        outcome = self.assert_agree(
            checked={"038"},
            raw_quantities={"038": "45"},
            size_column_scan_ok=False,
        )

        self.assertFalse(outcome["saved"])

    def test_agrees_on_the_allocated_branch(self):
        allocation = CartonAllocationCalculator(20).get_full_result({"038": 45})
        self.manager_kwargs = {"written": 8, "columns_used": 4}

        self.assert_agree(
            checked={"038"},
            raw_quantities={"038": "45"},
            allocation_result=allocation,
            items_per_box=20,
        )


def build_import_controller(display_manager, size_quantities, available_sizes,
                            allocation_result=None, items_per_box=None):
    fake = SimpleNamespace(
        com_manager=SimpleNamespace(
            excel_app=EXCEL_APP,
            worksheet=WORKSHEET,
            scan_sizes=lambda: list(available_sizes),
            insert_missing_size_rows=lambda sizes: [],
            hide_rows_realtime=lambda sizes: 0,
        ),
        checkboxes={size: SimpleNamespace(set=lambda value: None) for size in available_sizes},
        quantity_entries={},
        available_sizes=list(available_sizes),
        size_column_map=None,
        size_column_scan_ok=True,
        allocation_result=allocation_result,
        items_per_box=items_per_box,
        config=SimpleNamespace(get_column=lambda: "F"),
        status_label=SimpleNamespace(config=lambda **kw: None),
        root=SimpleNamespace(update=lambda: None, after_cancel=lambda tid: None),
        _auto_save_timer_id=None,
        _auto_save_pending=False,
        _scan_sizes=lambda: None,
        _apply_imported_sizes=lambda quantities: None,
        _update_po_color_display=lambda: None,
        _update_box_count_display=lambda: None,
    )
    return fake


class FakeImportProgress:

    def __init__(self, root):
        self.current_step = 0
        self.dialog = None

    def start_step(self, index):
        self.current_step = index

    def complete_step(self, index):
        pass

    def finish(self):
        pass

    def show_error(self, step, message, retry):
        raise AssertionError(f"buoc {step} loi: {message}")


class TestImportWriteAgrees(unittest.TestCase):

    def assert_agree(self, size_quantities, available_sizes,
                     allocation_result=None, items_per_box=None, written=3):
        old_manager = RecordingDisplayManager(written=written, columns_used=2)
        new_manager = RecordingDisplayManager(written=written, columns_used=2)

        fake = build_import_controller(
            old_manager, size_quantities, available_sizes,
            allocation_result, items_per_box,
        )
        import ui.pdf_import_dialog as pdf_module
        with patch.object(controller_module, "SizeQuantityDisplayManager",
                          lambda config: old_manager), \
             patch.object(controller_module, "POUpdateManager",
                          lambda config: SimpleNamespace(update_po_bulk=lambda ws, po: None)), \
             patch.object(controller_module, "ColorCodeUpdateManager",
                          lambda config: SimpleNamespace(update_color_code_bulk=lambda ws, c: None)), \
             patch.object(controller_module, "messagebox", MessageRecorder()), \
             patch.object(pdf_module, "ImportProgressDialog", FakeImportProgress):
            controller_module.ExcelRealtimeController._execute_import(
                fake, "PO123", "BLACK", size_quantities
            )

        outcome = write_imported_quantities(
            excel_app=EXCEL_APP,
            worksheet=WORKSHEET,
            display_manager=new_manager,
            column="F",
            size_quantities=size_quantities,
            available_sizes=available_sizes,
            allocation_result=allocation_result,
            items_per_box=items_per_box,
        )

        self.assertEqual(new_manager.calls, old_manager.calls)
        self.assertEqual(outcome["written_count"], written)

    def test_plain_write_matches(self):
        self.assert_agree({"038": 45, "040": 35}, ["038", "040"])

    def test_drops_sizes_the_sheet_does_not_have(self):
        self.assert_agree({"038": 45, "099": 10}, ["038", "040"])

    def test_allocated_write_matches_including_skipping_the_current_read(self):
        allocation = CartonAllocationCalculator(20).get_full_result({"038": 45})

        self.assert_agree(
            {"038": 45}, ["038"],
            allocation_result=allocation, items_per_box=20, written=8,
        )


class FakeInputDialog:

    def __init__(self, quantities, allocation_result, items_per_box):
        self._quantities = quantities
        self._allocation_result = allocation_result
        self._items_per_box = items_per_box

    def show(self):
        pass

    def get_quantities(self):
        return self._quantities

    def get_allocation_result(self):
        return self._allocation_result

    def get_items_per_box(self):
        return self._items_per_box


class TestDialogWriteAgrees(unittest.TestCase):

    def assert_agree_apart_from_accents(self, checked, quantities,
                                        allocation_result=None, items_per_box=None,
                                        size_column_map=None, written=2, columns_used=4):
        old_manager = RecordingDisplayManager(written=written, columns_used=columns_used)
        new_manager = RecordingDisplayManager(written=written, columns_used=columns_used)

        selected = sorted(checked)
        statuses = []
        fake = SimpleNamespace(
            com_manager=SimpleNamespace(excel_app=EXCEL_APP, worksheet=WORKSHEET),
            checkboxes={size: SimpleNamespace(get=lambda size=size: size in checked)
                        for size in selected},
            size_column_scan_ok=True,
            size_column_map=size_column_map,
            config=SimpleNamespace(get_column=lambda: "F"),
            status_label=SimpleNamespace(config=lambda **kw: statuses.append(kw.get("text"))),
            root=SimpleNamespace(update=lambda: None),
        )
        recorder = MessageRecorder()
        with patch.object(controller_module, "SizeQuantityDisplayManager",
                          lambda config: old_manager), \
             patch.object(controller_module, "messagebox", recorder), \
             patch.object(controller_module, "SizeQuantityInputDialog",
                          lambda *a: FakeInputDialog(quantities, allocation_result, items_per_box)):
            controller_module.ExcelRealtimeController._input_size_quantities(fake)

        current = new_manager.get_current_quantities(WORKSHEET, selected, "F",
                                                     column_map=size_column_map or None)

        outcome = write_dialog_quantities(
            excel_app=EXCEL_APP,
            worksheet=WORKSHEET,
            display_manager=new_manager,
            column="F",
            selected_sizes=selected,
            quantities=quantities,
            current_quantities=current,
            allocation_result=allocation_result,
            items_per_box=items_per_box,
            size_column_map=size_column_map,
        )

        self.assertEqual(new_manager.calls, old_manager.calls)
        self.assertEqual(
            strip_accents(outcome["message"]),
            strip_accents(recorder.info[-1][1]),
        )
        self.assertEqual(strip_accents(outcome["status"]), strip_accents(statuses[-1]))

    def test_plain_write_differs_only_by_accents(self):
        self.assert_agree_apart_from_accents({"038"}, {"038": 45})

    def test_a_cleared_size_differs_only_by_accents(self):
        self.assert_agree_apart_from_accents({"038", "040"}, {"038": 45, "040": None})

    def test_allocated_write_differs_only_by_accents(self):
        allocation = CartonAllocationCalculator(20).get_full_result({"038": 45, "040": 35})

        self.assert_agree_apart_from_accents(
            {"038", "040"}, {"038": 45, "040": 35},
            allocation_result=allocation, items_per_box=20, written=8,
        )

    def test_the_new_message_is_fully_accented(self):
        old_manager = RecordingDisplayManager(written=2)
        recorder = MessageRecorder()
        fake = SimpleNamespace(
            com_manager=SimpleNamespace(excel_app=EXCEL_APP, worksheet=WORKSHEET),
            checkboxes={"038": SimpleNamespace(get=lambda: True)},
            size_column_scan_ok=True,
            size_column_map=None,
            config=SimpleNamespace(get_column=lambda: "F"),
            status_label=SimpleNamespace(config=lambda **kw: None),
            root=SimpleNamespace(update=lambda: None),
        )
        with patch.object(controller_module, "SizeQuantityDisplayManager",
                          lambda config: old_manager), \
             patch.object(controller_module, "messagebox", recorder), \
             patch.object(controller_module, "SizeQuantityInputDialog",
                          lambda *a: FakeInputDialog({"038": 45}, None, None)):
            controller_module.ExcelRealtimeController._input_size_quantities(fake)

        outcome = write_dialog_quantities(
            excel_app=EXCEL_APP,
            worksheet=WORKSHEET,
            display_manager=RecordingDisplayManager(written=2),
            column="F",
            selected_sizes=["038"],
            quantities={"038": 45},
            current_quantities={},
        )

        self.assertIn("Da ghi", recorder.info[-1][1])
        self.assertNotIn("Da ghi", outcome["message"])
        self.assertIn("Đã ghi", outcome["message"])


if __name__ == "__main__":
    unittest.main()
