import json
import sys
from pathlib import Path
from types import SimpleNamespace
from typing import Any, Dict, List, Optional, Tuple

import pytest

sys.path.insert(0, str(Path(__file__).parent.parent))

import excel_automation.box.box_list_export_manager as box_manager_module
from backend.box_service import BoxExportSession
from backend.command_registry import build_handlers
from backend.errors import RpcError
from excel_automation.box.box_list_export_manager import BoxListExportManager
from excel_automation.com.com_state import bulk_mode
from excel_automation.com.excel_com_manager import ExcelCOMManager
from excel_automation.config.size_filter_config import SizeFilterConfig
from tests.fakes import FakeSizeFilterConfig
from tests.test_f014_data_safety import (
    FakeExcelApp,
    FakeSheet,
    FakeWorkbook,
    Rig,
    block_cells,
    build_rig,
    make_config,
    new_session,
    noop_progress,
    packing_sheet,
    parse_address,
)

SHEET_FORBIDDEN = ":\\/?*[]"


def make_manager(
    tmp_path: Path,
    sheet: FakeSheet,
    app: Optional[FakeExcelApp] = None,
    workbook: Optional[FakeWorkbook] = None,
) -> ExcelCOMManager:
    manager = ExcelCOMManager(make_config(tmp_path))
    manager.excel_app = app if app is not None else FakeExcelApp()
    manager.worksheet = sheet
    manager.workbook = workbook
    return manager


class TestBulkModeNesting:

    def test_inner_layer_does_not_turn_screen_updating_back_on(self) -> None:
        app = FakeExcelApp()

        with bulk_mode(app):
            with bulk_mode(app):
                assert app.ScreenUpdating is False
            assert app.ScreenUpdating is False
            assert app.Calculation == -4135

        assert app.ScreenUpdating is True
        assert app.Calculation == -4105

    def test_screen_updating_is_set_true_only_by_the_outermost_exit(self) -> None:
        app = FakeExcelApp()

        with bulk_mode(app):
            with bulk_mode(app):
                with bulk_mode(app, manual_calculation=False):
                    pass

        assert app.screen_history[-1] is True
        assert True not in app.screen_history[:-1]

    def test_outermost_layer_restores_a_manual_calculation_the_user_had(self) -> None:
        app = FakeExcelApp(calculation=-4135)

        with bulk_mode(app):
            with bulk_mode(app):
                pass

        assert app.Calculation == -4135
        assert app.ScreenUpdating is True

    def test_exception_in_inner_layer_still_restores_everything(self) -> None:
        app = FakeExcelApp()

        with pytest.raises(RuntimeError):
            with bulk_mode(app):
                with bulk_mode(app):
                    raise RuntimeError("Lỗi giữa chừng")

        assert app.ScreenUpdating is True
        assert app.Calculation == -4105

    def test_next_block_toggles_again_after_an_exception(self) -> None:
        app = FakeExcelApp()

        with pytest.raises(RuntimeError):
            with bulk_mode(app):
                raise RuntimeError("Lỗi")
        app.screen_history.clear()
        with bulk_mode(app):
            assert app.ScreenUpdating is False

        assert app.screen_history == [False, True]

    def test_sequential_blocks_each_toggle_once(self) -> None:
        app = FakeExcelApp()

        with bulk_mode(app):
            pass
        with bulk_mode(app):
            pass

        assert app.screen_history == [False, True, False, True]

    def test_none_excel_app_is_a_noop(self) -> None:
        with bulk_mode(None):
            with bulk_mode(None):
                pass


class TestManagerOperationsUseTheSameBulkMechanism:

    def test_clear_quantity_columns_keeps_the_outer_bulk_state(self, tmp_path: Path) -> None:
        app = FakeExcelApp()
        manager = make_manager(tmp_path, packing_sheet(), app)

        with bulk_mode(app):
            manager.clear_quantity_columns()
            assert app.ScreenUpdating is False
            assert app.Calculation == -4135

        assert app.ScreenUpdating is True
        assert app.Calculation == -4105

    def test_format_header_row_keeps_the_outer_bulk_state(self, tmp_path: Path) -> None:
        app = FakeExcelApp()
        manager = make_manager(tmp_path, packing_sheet(), app)

        with bulk_mode(app):
            manager.format_header_row_no_decimal()
            assert app.ScreenUpdating is False

        assert app.ScreenUpdating is True

    def test_clear_quantity_columns_keeps_a_manual_calculation_the_user_had(self, tmp_path: Path) -> None:
        app = FakeExcelApp(calculation=-4135)
        manager = make_manager(tmp_path, packing_sheet(), app)

        manager.clear_quantity_columns()

        assert app.Calculation == -4135
        assert app.ScreenUpdating is True

    def test_clear_quantity_columns_restores_screen_updating_on_error(self, tmp_path: Path) -> None:
        app = FakeExcelApp()
        sheet = packing_sheet()
        manager = make_manager(tmp_path, sheet, app)
        sheet.Range = lambda *args, **kwargs: (_ for _ in ()).throw(OSError("COM lỗi"))

        with pytest.raises(RuntimeError):
            manager.clear_quantity_columns(start_row=19, end_row=30, start_col=7, end_col=11)

        assert app.ScreenUpdating is True
        assert app.Calculation == -4105

    def test_session_bulk_keeps_the_outer_bulk_state(self, tmp_path: Path) -> None:
        rig = build_rig(tmp_path)

        with bulk_mode(rig.app):
            with rig.session.bulk():
                assert rig.app.ScreenUpdating is False
            assert rig.app.ScreenUpdating is False

        assert rig.app.screen_history[-1] is True
        assert True not in rig.app.screen_history[:-1]

    def test_session_bulk_restores_screen_updating_when_standalone(self, tmp_path: Path) -> None:
        rig = build_rig(tmp_path)

        with rig.session.bulk():
            assert rig.app.ScreenUpdating is False

        assert rig.app.ScreenUpdating is True

    def test_prepare_copied_sheet_turns_screen_updating_back_on_only_once_at_the_end(self, tmp_path: Path) -> None:
        rig = build_rig(tmp_path, [packing_sheet("GOC"), packing_sheet("GOC (2)")])

        rig.call("session.prepare_copied_sheet", {"sheet_name": "GOC (2)"})

        assert rig.app.screen_history[0] is False
        assert rig.app.screen_history[-1] is True
        assert True not in rig.app.screen_history[:-1]
        assert rig.app.Calculation == -4105


class FakeBoxResult:

    def __init__(self) -> None:
        self.success = True
        self.error_message = ""
        self.text = "noi dung thung"
        self.box_ranges = [("038", 1, 5)]

    def get_summary(self) -> str:
        return "Đã xuất 12 thùng cho 2 size"


class FakeExportManager:

    def __init__(self, clipboard_ok: bool = True, paste_error: Optional[Exception] = None):
        self.clipboard_ok = clipboard_ok
        self.paste_error = paste_error

    def step_read_box_ranges(self, worksheet: Any, selected_sizes: List[str]) -> Dict[str, Any]:
        return {"038": [(1, 5)]}

    def step_analyze_and_build_result(self, *args: Any) -> FakeBoxResult:
        return FakeBoxResult()

    def create_new_sheet(self, workbook: Any, worksheet: Any) -> Any:
        return SimpleNamespace(Name="Box List 1", Delete=lambda: None)

    def paste_and_format_to_excel(self, *args: Any) -> bool:
        if self.paste_error is not None:
            raise self.paste_error
        return True

    def copy_to_clipboard(self, text: str) -> bool:
        return self.clipboard_ok

    def validate_box_numbers(self, new_sheet: Any) -> Tuple[bool, int, List[int]]:
        return (True, 12, [])


def box_session(manager: FakeExportManager, app: FakeExcelApp) -> BoxExportSession:
    return BoxExportSession(
        manager=manager,
        excel_app=app,
        workbook=object(),
        worksheet=object(),
        selected_sizes=["038", "040"],
        items_per_box=20,
    )


class TestBoxExportBulk:

    def test_standalone_export_turns_screen_updating_off_then_on(self) -> None:
        app = FakeExcelApp()

        box_session(FakeExportManager(), app).run()

        assert app.screen_history[0] is False
        assert app.screen_history[-1] is True
        assert app.ScreenUpdating is True

    def test_export_inside_an_outer_bulk_leaves_screen_updating_off(self) -> None:
        app = FakeExcelApp()

        with bulk_mode(app):
            box_session(FakeExportManager(), app).run()
            assert app.ScreenUpdating is False
            assert True not in app.screen_history

        assert app.ScreenUpdating is True

    def test_failed_step_still_restores_screen_updating(self) -> None:
        app = FakeExcelApp()
        manager = FakeExportManager(paste_error=RuntimeError("Excel gãy"))

        with pytest.raises(RpcError):
            box_session(manager, app).run()

        assert app.ScreenUpdating is True
        assert app.Calculation == -4105


class TestBoxExportClipboardMessage:

    def test_message_adds_a_clipboard_line_when_copy_fails(self) -> None:
        result = box_session(FakeExportManager(clipboard_ok=False), FakeExcelApp()).run()

        assert "clipboard" in result["message"].lower()
        assert "Box List 1" in result["message"]
        assert result["sheet_name"] == "Box List 1"

    def test_message_has_no_clipboard_line_when_copy_works(self) -> None:
        result = box_session(FakeExportManager(clipboard_ok=True), FakeExcelApp()).run()

        assert "clipboard" not in result["message"].lower()

    def test_clipboard_failure_does_not_fail_the_export(self) -> None:
        result = box_session(FakeExportManager(clipboard_ok=False), FakeExcelApp()).run()

        assert result["is_complete"] is True
        assert result["max_box"] == 12


class FakeClipboard:
    CF_UNICODETEXT = 13

    def __init__(self, fail_on: Optional[str] = None):
        self.fail_on = fail_on
        self.calls: List[str] = []

    def _step(self, name: str) -> None:
        self.calls.append(name)
        if self.fail_on == name:
            raise OSError(f"Clipboard lỗi ở {name}")

    def OpenClipboard(self, *args: Any) -> None:
        self._step("open")

    def EmptyClipboard(self) -> None:
        self._step("empty")

    def SetClipboardText(self, *args: Any) -> None:
        self._step("set")

    def CloseClipboard(self) -> None:
        self._step("close")


class FakeBoxConfig:

    def get_po_cell_row(self) -> int:
        return 19

    def get_po_cell_column(self) -> str:
        return "A"

    def get_color_cell_row(self) -> int:
        return 19

    def get_color_cell_column(self) -> str:
        return "E"


def export_manager() -> BoxListExportManager:
    return BoxListExportManager(FakeBoxConfig(), FakeSizeFilterConfig())


class TestCopyToClipboard:

    def _manager_with(self, monkeypatch: pytest.MonkeyPatch, clipboard: FakeClipboard) -> BoxListExportManager:
        monkeypatch.setattr(box_manager_module, "win32clipboard", clipboard)
        return export_manager()

    def test_successful_copy_returns_true_and_closes_once(self, monkeypatch: pytest.MonkeyPatch) -> None:
        clipboard = FakeClipboard()

        copied = self._manager_with(monkeypatch, clipboard).copy_to_clipboard("abc")

        assert copied is True
        assert clipboard.calls == ["open", "empty", "set", "close"]

    def test_closes_clipboard_when_setting_text_fails(self, monkeypatch: pytest.MonkeyPatch) -> None:
        clipboard = FakeClipboard(fail_on="set")

        copied = self._manager_with(monkeypatch, clipboard).copy_to_clipboard("abc")

        assert copied is False
        assert clipboard.calls.count("close") == 1

    def test_closes_clipboard_when_emptying_fails(self, monkeypatch: pytest.MonkeyPatch) -> None:
        clipboard = FakeClipboard(fail_on="empty")

        copied = self._manager_with(monkeypatch, clipboard).copy_to_clipboard("abc")

        assert copied is False
        assert clipboard.calls.count("close") == 1

    def test_does_not_close_when_it_never_opened(self, monkeypatch: pytest.MonkeyPatch) -> None:
        clipboard = FakeClipboard(fail_on="open")

        copied = self._manager_with(monkeypatch, clipboard).copy_to_clipboard("abc")

        assert copied is False
        assert "close" not in clipboard.calls


def assert_valid_sheet_name(name: str, others: List[str]) -> None:
    assert name
    assert len(name) <= 31
    assert not any(char in SHEET_FORBIDDEN for char in name)
    assert not name.startswith("'") and not name.endswith("'")
    assert name.lower() not in [other.lower() for other in others]


def box_workbook(file_name: str, po: str) -> Tuple[FakeWorkbook, FakeSheet]:
    source = FakeSheet("GOC")
    source.cells[(19, 1)] = po
    workbook = FakeWorkbook("C:/data/placeholder.xlsx", [source], name=file_name)
    return workbook, source


class TestBoxListSheetName:

    def test_long_file_name_is_cut_to_31_characters(self) -> None:
        workbook, source = box_workbook("Bang-Ke-Thung-Rat-Dai-Cua-Ma-Hang-6012-Mau-Moi.xlsx", "1234567")

        new_sheet = export_manager().create_new_sheet(workbook, source)

        assert_valid_sheet_name(new_sheet.Name, ["GOC"])

    def test_forbidden_characters_are_removed(self) -> None:
        workbook, source = box_workbook("Mã[hàng]1.xlsx", "AB/12:34")

        new_sheet = export_manager().create_new_sheet(workbook, source)

        assert_valid_sheet_name(new_sheet.Name, ["GOC"])

    def test_duplicate_gets_a_numeric_suffix_within_31_characters(self) -> None:
        workbook, source = box_workbook("Bang-Ke-Thung-Rat-Dai-Cua-Ma-Hang-6012-Mau-Moi.xlsx", "1234567")
        manager = export_manager()

        first = manager.create_new_sheet(workbook, source)
        second = manager.create_new_sheet(workbook, source)

        assert_valid_sheet_name(first.Name, ["GOC"])
        assert_valid_sheet_name(second.Name, ["GOC", first.Name])
        assert second.Name.endswith("_1")

    def test_many_duplicates_stay_unique_and_valid(self) -> None:
        workbook, source = box_workbook("Bang-Ke-Thung-Rat-Dai-Cua-Ma-Hang-6012-Mau-Moi.xlsx", "1234567")
        manager = export_manager()
        names: List[str] = ["GOC"]

        for _ in range(12):
            created = manager.create_new_sheet(workbook, source)
            assert_valid_sheet_name(created.Name, names)
            names.append(created.Name)

        assert any(name.endswith("_10") for name in names)

    def test_short_name_keeps_the_existing_format(self) -> None:
        workbook, source = box_workbook("6012.xlsx", "PO123456")

        new_sheet = export_manager().create_new_sheet(workbook, source)

        assert new_sheet.Name == "6012_3456"

    def test_sheet_added_before_a_naming_failure_is_deleted(self) -> None:
        workbook, source = box_workbook("6012.xlsx", "PO123456")
        workbook.Sheets.fail_rename = OSError("Tên sheet không hợp lệ")

        with pytest.raises(Exception):
            export_manager().create_new_sheet(workbook, source)

        assert len(workbook.Sheets.added) == 1
        assert workbook.Sheets.added[0].deleted is True
        assert workbook.Sheets.Count == 1


INVALID_NAMES = [
    pytest.param("x" * 32, id="over-31-characters"),
    pytest.param("Ten:sheet", id="colon"),
    pytest.param("Ten\\sheet", id="backslash"),
    pytest.param("Ten/sheet", id="slash"),
    pytest.param("Ten?sheet", id="question-mark"),
    pytest.param("Ten*sheet", id="asterisk"),
    pytest.param("Ten[sheet", id="open-bracket"),
    pytest.param("Ten]sheet", id="close-bracket"),
    pytest.param("'Ten", id="leading-apostrophe"),
    pytest.param("Ten'", id="trailing-apostrophe"),
    pytest.param("9013501", id="duplicate-visible"),
    pytest.param("HIDDEN1", id="duplicate-hidden"),
    pytest.param("hidden1", id="duplicate-hidden-other-case"),
    pytest.param("very1", id="duplicate-very-hidden"),
]


def rename_rig(tmp_path: Path) -> Rig:
    sheets = [
        packing_sheet("GOC"),
        FakeSheet("9013501"),
        FakeSheet("Hidden1", visible=0),
        FakeSheet("Very1", visible=2),
    ]
    return build_rig(tmp_path, sheets)


class TestRenameSheetValidation:

    @pytest.mark.parametrize("new_name", INVALID_NAMES)
    def test_invalid_name_is_rejected_with_invalid_sheet_name_code(self, tmp_path: Path, new_name: str) -> None:
        rig = rename_rig(tmp_path)

        with pytest.raises(RpcError) as raised:
            rig.call("session.rename_sheet", {"old_name": "GOC", "new_name": new_name})

        assert raised.value.code == "INVALID_SHEET_NAME"
        assert raised.value.message
        assert rig.workbook.Sheets(1).Name == "GOC"

    def test_name_of_exactly_31_characters_is_accepted(self, tmp_path: Path) -> None:
        rig = rename_rig(tmp_path)
        new_name = "x" * 31

        result = rig.call("session.rename_sheet", {"old_name": "GOC", "new_name": new_name})

        assert result["current_sheet"] == new_name
        assert new_name in result["sheet_names"]

    def test_apostrophe_inside_the_name_is_accepted(self, tmp_path: Path) -> None:
        rig = rename_rig(tmp_path)

        result = rig.call("session.rename_sheet", {"old_name": "GOC", "new_name": "Ten'Sheet"})

        assert result["current_sheet"] == "Ten'Sheet"

    def test_valid_new_name_replaces_the_old_one_in_the_sheet_list(self, tmp_path: Path) -> None:
        rig = rename_rig(tmp_path)

        result = rig.call("session.rename_sheet", {"old_name": "GOC", "new_name": "Moi"})

        assert result["sheet_names"][0] == "Moi"


class TestDetachRaisesWhenSaveFails:

    def _manager(self, tmp_path: Path, save_error: Optional[Exception]) -> Tuple[ExcelCOMManager, FakeWorkbook]:
        sheet = packing_sheet()
        workbook = FakeWorkbook(str(tmp_path / "6012.xlsx"), [sheet], save_error=save_error)
        return make_manager(tmp_path, sheet, FakeExcelApp(), workbook), workbook

    def test_raises_runtime_error_and_releases_references(self, tmp_path: Path) -> None:
        manager, workbook = self._manager(tmp_path, OSError("File chỉ đọc"))

        with pytest.raises(RuntimeError) as raised:
            manager.detach(save_changes=True)

        assert str(raised.value)
        assert workbook.save_calls == 1
        assert manager.workbook is None
        assert manager.worksheet is None
        assert manager.excel_app is None

    def test_does_not_raise_when_saving_works(self, tmp_path: Path) -> None:
        manager, workbook = self._manager(tmp_path, None)

        manager.detach(save_changes=True)

        assert workbook.save_calls == 1
        assert manager.workbook is None
        assert manager.excel_app is None

    def test_does_not_save_or_raise_when_not_asked_to_save(self, tmp_path: Path) -> None:
        manager, workbook = self._manager(tmp_path, OSError("File chỉ đọc"))

        manager.detach(save_changes=False)

        assert workbook.save_calls == 0
        assert manager.workbook is None

    def test_never_closes_the_workbook_or_quits_excel(self, tmp_path: Path) -> None:
        manager, workbook = self._manager(tmp_path, OSError("File chỉ đọc"))
        app = manager.excel_app

        with pytest.raises(RuntimeError):
            manager.detach(save_changes=True)

        assert workbook.close_calls == []
        assert app.quit_calls == 0


class TestClearQuantityColumnsWithoutTotQty:

    def test_returns_zero_and_clears_nothing(self, tmp_path: Path) -> None:
        sheet = packing_sheet(tot_qty_column=None)
        manager = make_manager(tmp_path, sheet)

        cleared = manager.clear_quantity_columns()

        assert cleared == 0
        assert sheet.clear_events() == []
        assert sheet.cells[(19, 7)] == 9
        assert sheet.cells[(30, 11)] == 9

    def test_tot_qty_beyond_column_52_is_found(self, tmp_path: Path) -> None:
        sheet = packing_sheet(tot_qty_column=60)
        manager = make_manager(tmp_path, sheet)

        cleared = manager.clear_quantity_columns()

        assert cleared > 0
        assert sheet.cleared_cells() == block_cells(19, 30, 7, 59)
        assert sheet.cells[(16, 60)] == "Tot QTY"

    def test_total_qty_label_is_also_recognised(self, tmp_path: Path) -> None:
        sheet = packing_sheet(tot_qty_column=20)
        sheet.cells[(16, 20)] = "Total QTY"
        manager = make_manager(tmp_path, sheet)

        manager.clear_quantity_columns()

        assert sheet.cleared_cells() == block_cells(19, 30, 7, 19)

    def test_explicit_end_column_still_clears_without_detection(self, tmp_path: Path) -> None:
        sheet = packing_sheet(tot_qty_column=None)
        manager = make_manager(tmp_path, sheet)

        manager.clear_quantity_columns(start_row=19, end_row=30, start_col=7, end_col=25)

        assert sheet.cleared_cells() == block_cells(19, 30, 7, 25)

    def test_header_row_format_is_not_applied_to_a_guessed_column_51(self, tmp_path: Path) -> None:
        sheet = packing_sheet(tot_qty_column=None)
        manager = make_manager(tmp_path, sheet)

        manager.format_header_row_no_decimal()

        assert all(area[3] < 51 for area, _ in sheet.number_formats)


def config_values(path: Path) -> Dict[str, Any]:
    return json.loads(path.read_text(encoding="utf-8"))["size_filter_config"]


class TestConfigSetIsAtomic:

    def _handlers(self, tmp_path: Path) -> Tuple[Any, SizeFilterConfig, Path]:
        config = make_config(tmp_path)
        handlers = build_handlers(new_session(config))
        return handlers, config, Path(config.config_file)

    def _set(self, handlers: Any, values: Dict[str, Any]) -> Any:
        return handlers["config.set"]({"section": "size_filter", "values": values}, noop_progress)

    def test_raising_start_and_end_together_is_saved(self, tmp_path: Path) -> None:
        handlers, config, path = self._handlers(tmp_path)

        result = self._set(handlers, {"start_row": 70, "end_row": 90})

        assert result["size_filter"]["start_row"] == 70
        assert result["size_filter"]["end_row"] == 90
        saved = config_values(path)
        assert saved["start_row"] == 70
        assert saved["end_row"] == 90

    def test_lowering_end_before_start_in_key_order_is_saved(self, tmp_path: Path) -> None:
        handlers, config, path = self._handlers(tmp_path)

        self._set(handlers, {"end_row": 10, "start_row": 5})

        saved = config_values(path)
        assert saved["start_row"] == 5
        assert saved["end_row"] == 10
        assert config.get_start_row() == 5
        assert config.get_end_row() == 10

    def test_unknown_key_rejects_everything_and_leaves_the_file_unchanged(self, tmp_path: Path) -> None:
        handlers, config, path = self._handlers(tmp_path)
        before = path.read_bytes()

        with pytest.raises(RpcError) as raised:
            self._set(handlers, {"start_row": 5, "nope": 1})

        assert raised.value.code == "UNKNOWN_CONFIG"
        assert path.read_bytes() == before
        assert config.get_start_row() == 19

    def test_unknown_key_first_also_leaves_everything_unchanged(self, tmp_path: Path) -> None:
        handlers, config, path = self._handlers(tmp_path)
        before = path.read_bytes()

        with pytest.raises(RpcError) as raised:
            self._set(handlers, {"nope": 1, "start_row": 5})

        assert raised.value.code == "UNKNOWN_CONFIG"
        assert path.read_bytes() == before
        assert config.get_start_row() == 19

    def test_end_row_not_after_start_row_fails_without_changes(self, tmp_path: Path) -> None:
        handlers, config, path = self._handlers(tmp_path)
        before = path.read_bytes()

        with pytest.raises(RpcError) as raised:
            self._set(handlers, {"end_row": 10})

        assert raised.value.code == "COMMAND_FAILED"
        assert path.read_bytes() == before
        assert config.get_end_row() == 59

    def test_failure_after_a_valid_key_rolls_the_valid_key_back(self, tmp_path: Path) -> None:
        handlers, config, path = self._handlers(tmp_path)
        before = path.read_bytes()

        with pytest.raises(RpcError) as raised:
            self._set(handlers, {"column": "G", "end_row": 10})

        assert raised.value.code == "COMMAND_FAILED"
        assert path.read_bytes() == before
        assert config.get_column() == "F"
        assert SizeFilterConfig(str(path)).get_column() == "F"

    def test_unknown_section_is_still_rejected(self, tmp_path: Path) -> None:
        handlers, _, _ = self._handlers(tmp_path)

        with pytest.raises(RpcError) as raised:
            handlers["config.set"]({"section": "khac", "values": {}}, noop_progress)

        assert raised.value.code == "UNKNOWN_CONFIG"


class TestDeleteDuplicateRows:

    def _delete(self, rig: Rig, rows: List[int]) -> Dict[str, Any]:
        try:
            return rig.call("size.delete_duplicate_rows", {"rows": rows})
        except RpcError as error:
            pytest.fail(f"Xóa dòng trùng lỗi: {error.code} {error.message}")

    def _deleted_areas(self, sheet: FakeSheet) -> List[Tuple[int, int, int, int]]:
        areas: List[Tuple[int, int, int, int]] = []
        for address in sheet.delete_calls:
            areas.extend(parse_address(address))
        return areas

    def test_many_rows_are_deleted_with_short_range_addresses(self, tmp_path: Path) -> None:
        rig = build_rig(tmp_path)
        rows = list(range(100, 400, 2))

        result = self._delete(rig, rows)

        assert result["deleted_count"] == len(rows)
        assert rig.sheet.delete_calls
        assert all(len(address) <= 255 for address in rig.sheet.range_addresses)

    def test_every_requested_row_is_deleted_exactly_once(self, tmp_path: Path) -> None:
        rig = build_rig(tmp_path)
        rows = list(range(100, 400, 2))

        self._delete(rig, rows)

        deleted: List[int] = []
        for first_row, _, last_row, _ in self._deleted_areas(rig.sheet):
            deleted.extend(range(first_row, last_row + 1))
        assert sorted(deleted) == rows

    def test_rows_are_deleted_from_larger_to_smaller(self, tmp_path: Path) -> None:
        rig = build_rig(tmp_path)
        rows = list(range(100, 400, 2))

        self._delete(rig, rows)

        last_rows = [area[2] for area in self._deleted_areas(rig.sheet)]
        assert last_rows == sorted(last_rows, reverse=True)

    def test_unsorted_input_is_still_deleted_from_larger_to_smaller(self, tmp_path: Path) -> None:
        rig = build_rig(tmp_path)

        self._delete(rig, [25, 21, 23])

        last_rows = [area[2] for area in self._deleted_areas(rig.sheet)]
        assert last_rows == [25, 23, 21]

    def test_empty_list_deletes_nothing(self, tmp_path: Path) -> None:
        rig = build_rig(tmp_path)

        result = self._delete(rig, [])

        assert result["deleted_count"] == 0
        assert rig.sheet.delete_calls == []
