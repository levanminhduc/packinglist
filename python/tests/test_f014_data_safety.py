import json
import os
import re
import sys
from pathlib import Path
from types import SimpleNamespace
from typing import Any, Callable, Dict, List, Optional, Set, Tuple

import pytest

sys.path.insert(0, str(Path(__file__).parent.parent))

from backend.command_registry import build_handlers
from backend.errors import RpcError
from backend.excel_session import ExcelSession
from excel_automation.com.excel_com_manager import ExcelCOMManager
from excel_automation.config.size_filter_config import SizeFilterConfig
from excel_automation.quantity.carton_allocation_calculator import CartonAllocationCalculator
from tests.fakes import col_letter_to_number

Area = Tuple[int, int, int, int]

XL_TO_LEFT = -4159
MAX_COLUMN = 16384
ADDRESS_LIMIT = 255
SHEET_FORBIDDEN = ":\\/?*[]"
FIRST_ROW = 19
SIZE_COLUMN = 6
FIRST_BOX_COLUMN = 7
CELL_PATTERN = re.compile(r"^\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$")
ROWS_PATTERN = re.compile(r"^(\d+):(\d+)$")


def parse_address(address: str) -> List[Area]:
    areas: List[Area] = []
    for part in address.upper().split(","):
        part = part.strip()
        rows = ROWS_PATTERN.match(part)
        if rows:
            first, last = sorted((int(rows.group(1)), int(rows.group(2))))
            areas.append((first, 1, last, MAX_COLUMN))
            continue
        cells = CELL_PATTERN.match(part)
        if not cells:
            raise ValueError(f"Địa chỉ không hợp lệ: {address}")
        column_a = col_letter_to_number(cells.group(1))
        row_a = int(cells.group(2))
        column_b = col_letter_to_number(cells.group(3)) if cells.group(3) else column_a
        row_b = int(cells.group(4)) if cells.group(4) else row_a
        areas.append((min(row_a, row_b), min(column_a, column_b), max(row_a, row_b), max(column_a, column_b)))
    return areas


def check_sheet_name(name: str, others: List[str]) -> None:
    if not name or len(name) > 31:
        raise ValueError("Tên sheet phải có 1-31 ký tự")
    if any(char in SHEET_FORBIDDEN for char in name):
        raise ValueError("Tên sheet có ký tự cấm")
    if name.startswith("'") or name.endswith("'"):
        raise ValueError("Tên sheet không được bắt đầu hoặc kết thúc bằng dấu nháy")
    if name.lower() in [other.lower() for other in others]:
        raise ValueError("Tên sheet bị trùng")


class FakeCell:

    def __init__(self, sheet: "FakeSheet", row: int, column: int):
        self._sheet = sheet
        self.Row = row
        self.Column = column

    @property
    def Value(self) -> Any:
        return self._sheet.cells.get((self.Row, self.Column))

    @Value.setter
    def Value(self, value: Any) -> None:
        self._sheet.set_value(self.Row, self.Column, value)

    @property
    def Formula(self) -> Any:
        return self._sheet.formula_at(self.Row, self.Column)

    @Formula.setter
    def Formula(self, value: Any) -> None:
        self._sheet.formulas[(self.Row, self.Column)] = value

    @property
    def HasFormula(self) -> bool:
        return (self.Row, self.Column) in self._sheet.formulas

    def End(self, direction: int) -> "FakeCell":
        if direction != XL_TO_LEFT:
            raise ValueError(f"Hướng không hỗ trợ: {direction}")
        for column in range(self.Column, 0, -1):
            if self._sheet.cells.get((self.Row, column)) is not None:
                return FakeCell(self._sheet, self.Row, column)
        return FakeCell(self._sheet, self.Row, 1)


class FakeRowsHandle:

    def __init__(self, sheet: "FakeSheet", areas: List[Area]):
        self._sheet = sheet
        self._areas = areas

    @property
    def Hidden(self) -> bool:
        return False

    @Hidden.setter
    def Hidden(self, value: bool) -> None:
        for area in self._areas:
            self._sheet.hidden_calls.append((area, value))


class FakeRange:

    def __init__(self, sheet: "FakeSheet", areas: List[Area], address: str):
        self._sheet = sheet
        self._areas = areas
        self.address = address

    def _grid(self, reader: Callable[[int, int], Any]) -> Any:
        if len(self._areas) != 1:
            raise ValueError("Chỉ đọc được một vùng")
        row_a, column_a, row_b, column_b = self._areas[0]
        if row_a == row_b and column_a == column_b:
            return reader(row_a, column_a)
        return tuple(
            tuple(reader(row, column) for column in range(column_a, column_b + 1))
            for row in range(row_a, row_b + 1)
        )

    @property
    def Value(self) -> Any:
        return self._grid(lambda row, column: self._sheet.cells.get((row, column)))

    @Value.setter
    def Value(self, value: Any) -> None:
        for area in self._areas:
            self._sheet.range_writes.append((*area, value))
            self._sheet.events.append(("range_write", area, value))
            row_a, column_a, row_b, column_b = area
            if (row_b - row_a + 1) * (column_b - column_a + 1) > 100000:
                continue
            for row in range(row_a, row_b + 1):
                for column in range(column_a, column_b + 1):
                    self._sheet.cells[(row, column)] = value

    @property
    def Formula(self) -> Any:
        return self._grid(self._sheet.formula_at)

    @property
    def EntireRow(self) -> FakeRowsHandle:
        return FakeRowsHandle(self._sheet, self._areas)

    @property
    def NumberFormat(self) -> str:
        return "General"

    @NumberFormat.setter
    def NumberFormat(self, value: str) -> None:
        for area in self._areas:
            self._sheet.number_formats.append((area, value))

    def ClearContents(self) -> None:
        for area in self._areas:
            self._sheet.events.append(("clear", area))
            row_a, column_a, row_b, column_b = area
            for key in list(self._sheet.cells):
                if row_a <= key[0] <= row_b and column_a <= key[1] <= column_b:
                    del self._sheet.cells[key]

    def Delete(self, *args: Any, **kwargs: Any) -> None:
        self._sheet.delete_calls.append(self.address)
        self._sheet.events.append(("delete", self.address))


class FakeSheet:

    def __init__(self, name: str, visible: int = -1):
        self._name = name
        self.Visible = visible
        self.parent: Optional["FakeSheets"] = None
        self.deleted = False
        self.cells: Dict[Tuple[int, int], Any] = {}
        self.formulas: Dict[Tuple[int, int], Any] = {}
        self.Columns = SimpleNamespace(Count=MAX_COLUMN)
        self.reset_log()

    def reset_log(self) -> None:
        self.writes: List[Tuple[int, int, Any]] = []
        self.range_writes: List[Tuple[Any, ...]] = []
        self.events: List[Tuple[Any, ...]] = []
        self.delete_calls: List[str] = []
        self.hidden_calls: List[Tuple[Area, bool]] = []
        self.number_formats: List[Tuple[Area, str]] = []
        self.range_addresses: List[str] = []

    @property
    def Name(self) -> str:
        return self._name

    @Name.setter
    def Name(self, value: str) -> None:
        if self.parent is not None:
            if self.parent.fail_rename is not None:
                raise self.parent.fail_rename
            others = [sheet.Name for sheet in self.parent.items if sheet is not self]
        else:
            others = []
        check_sheet_name(value, others)
        self._name = value

    @property
    def UsedRange(self) -> Any:
        last = max([column for (_, column) in self.cells] + [1])
        return SimpleNamespace(Column=1, Columns=SimpleNamespace(Count=last))

    def set_value(self, row: int, column: int, value: Any) -> None:
        self.writes.append((row, column, value))
        self.events.append(("write", row, column, value))
        self.formulas.pop((row, column), None)
        if value is None:
            self.cells.pop((row, column), None)
        else:
            self.cells[(row, column)] = value

    def formula_at(self, row: int, column: int) -> Any:
        return self.formulas.get((row, column), self.cells.get((row, column)))

    def Cells(self, row: int, column: int) -> FakeCell:
        return FakeCell(self, row, column)

    def Range(self, first: Any, second: Any = None) -> FakeRange:
        if isinstance(first, str):
            if len(first) > ADDRESS_LIMIT:
                raise OSError("Địa chỉ Range dài quá 255 ký tự")
            self.range_addresses.append(first)
            return FakeRange(self, parse_address(first), first)
        area = (
            min(first.Row, second.Row),
            min(first.Column, second.Column),
            max(first.Row, second.Row),
            max(first.Column, second.Column),
        )
        return FakeRange(self, [area], "")

    def Activate(self) -> None:
        return None

    def Delete(self) -> None:
        self.deleted = True
        if self.parent is not None and self in self.parent.items:
            self.parent.items.remove(self)

    def cleared_cells(self) -> Set[Tuple[int, int]]:
        cleared: Set[Tuple[int, int]] = set()
        for event in self.events:
            if event[0] == "clear":
                row_a, column_a, row_b, column_b = event[1]
                for row in range(row_a, row_b + 1):
                    for column in range(column_a, column_b + 1):
                        cleared.add((row, column))
        return cleared

    def clear_events(self) -> List[Area]:
        return [event[1] for event in self.events if event[0] == "clear"]


class FakeSheets:

    def __init__(self, items: List[FakeSheet]):
        self.items = list(items)
        self.added: List[FakeSheet] = []
        self.fail_rename: Optional[Exception] = None
        for sheet in self.items:
            sheet.parent = self

    def __iter__(self) -> Any:
        return iter(list(self.items))

    @property
    def Count(self) -> int:
        return len(self.items)

    def __call__(self, key: Any) -> FakeSheet:
        if isinstance(key, int):
            return self.items[key - 1]
        for sheet in self.items:
            if sheet.Name.lower() == str(key).lower():
                return sheet
        raise OSError(f"Không có sheet {key}")

    def Add(self, *args: Any, **kwargs: Any) -> FakeSheet:
        number = len(self.items) + 1
        names = [sheet.Name.lower() for sheet in self.items]
        while f"sheet{number}" in names:
            number += 1
        sheet = FakeSheet(f"Sheet{number}")
        sheet.parent = self
        self.items.append(sheet)
        self.added.append(sheet)
        return sheet


class FakeWorkbook:

    def __init__(
        self,
        full_name: str,
        sheets: List[FakeSheet],
        save_error: Optional[Exception] = None,
        name: Optional[str] = None,
    ):
        self.FullName = full_name
        self.Name = name or Path(full_name).name
        self.Sheets = FakeSheets(sheets)
        self.Worksheets = self.Sheets
        self.save_error = save_error
        self.close_calls: List[Tuple[Any, Any]] = []
        self.save_calls = 0

    @property
    def ActiveSheet(self) -> FakeSheet:
        return self.Sheets.items[0]

    def Close(self, *args: Any, **kwargs: Any) -> None:
        self.close_calls.append((args, kwargs))

    def Save(self) -> None:
        self.save_calls += 1
        if self.save_error is not None:
            raise self.save_error

    def Activate(self) -> None:
        return None


def normalize_path(path: str) -> str:
    return os.path.normcase(os.path.abspath(path))


class FakeWorkbooks:

    def __init__(self, app: "FakeExcelApp"):
        self._app = app
        self.items: List[FakeWorkbook] = []
        self.open_calls: List[str] = []
        self.openable: Dict[str, FakeWorkbook] = {}
        self.open_error: Optional[Exception] = None

    def Open(self, path: str, *args: Any, **kwargs: Any) -> FakeWorkbook:
        self.open_calls.append(path)
        if self.open_error is not None:
            raise self.open_error
        workbook = self.openable[normalize_path(path)]
        self.items.append(workbook)
        return workbook

    @property
    def Count(self) -> int:
        return len(self.items)

    def __iter__(self) -> Any:
        return iter(list(self.items))

    def __call__(self, key: Any) -> FakeWorkbook:
        if isinstance(key, int):
            return self.items[key - 1]
        for workbook in self.items:
            if workbook.Name.lower() == str(key).lower():
                return workbook
        raise OSError(f"Không có workbook {key}")

    def Item(self, key: Any) -> FakeWorkbook:
        return self(key)


class FakeExcelApp:

    def __init__(self, calculation: int = -4105):
        self._screen_updating = True
        self._calculation = calculation
        self.screen_history: List[bool] = []
        self.calculation_history: List[int] = []
        self.Workbooks = FakeWorkbooks(self)
        self.quit_calls = 0
        self.DisplayAlerts = True
        self.Visible = False
        self.CutCopyMode = False
        self.Version = "16.0"

    @property
    def ScreenUpdating(self) -> bool:
        return self._screen_updating

    @ScreenUpdating.setter
    def ScreenUpdating(self, value: bool) -> None:
        self.screen_history.append(value)
        self._screen_updating = value

    @property
    def Calculation(self) -> int:
        return self._calculation

    @Calculation.setter
    def Calculation(self, value: int) -> None:
        self.calculation_history.append(value)
        self._calculation = value

    @property
    def ActiveWorkbook(self) -> Optional[FakeWorkbook]:
        return self.Workbooks.items[-1] if self.Workbooks.items else None

    def Quit(self) -> None:
        self.quit_calls += 1


def packing_sheet(
    name: str = "GOC",
    size_count: int = 12,
    a_rows: Optional[int] = None,
    tot_qty_column: Optional[int] = 12,
    sum_formula_column: Optional[int] = None,
    with_numbers: bool = True,
    half_size_first: bool = False,
) -> FakeSheet:
    sheet = FakeSheet(name)
    limit_column = tot_qty_column or sum_formula_column or 12
    last_row = FIRST_ROW + size_count - 1
    for index in range(size_count):
        sheet.cells[(FIRST_ROW + index, SIZE_COLUMN)] = 38.0 + 2 * index
    if half_size_first:
        sheet.cells[(FIRST_ROW, SIZE_COLUMN)] = 38.5
    for index in range(a_rows if a_rows is not None else size_count):
        sheet.cells[(FIRST_ROW + index, 1)] = f"PO{FIRST_ROW + index}"
    for column in range(FIRST_BOX_COLUMN, limit_column):
        sheet.cells[(15, column)] = column - 6
        sheet.cells[(16, column)] = column - 6
        if with_numbers:
            for row in range(FIRST_ROW, last_row + 1):
                sheet.cells[(row, column)] = 9
    if tot_qty_column:
        sheet.cells[(16, tot_qty_column)] = "Tot QTY"
    elif sum_formula_column:
        sheet.cells[(17, sum_formula_column)] = "Tổng"
        sheet.cells[(FIRST_ROW, sum_formula_column)] = 45
        sheet.formulas[(FIRST_ROW, sum_formula_column)] = "=SUM(G19:K19)"
    else:
        sheet.cells[(17, limit_column)] = "Ghi chú"
    return sheet


def block_cells(first_row: int, last_row: int, first_column: int, last_column: int) -> Set[Tuple[int, int]]:
    return {
        (row, column)
        for row in range(first_row, last_row + 1)
        for column in range(first_column, last_column + 1)
    }


def make_config(
    tmp_path: Path,
    column: str = "F",
    start_row: int = 19,
    end_row: int = 59,
    sheet_name: str = "GOC",
) -> SizeFilterConfig:
    path = tmp_path / "size_filter_config.json"
    path.write_text(
        json.dumps({
            "size_filter_config": {
                "column": column,
                "start_row": start_row,
                "end_row": end_row,
                "sheet_name": sheet_name,
            }
        }),
        encoding="utf-8",
    )
    return SizeFilterConfig(str(path))


def new_session(config: SizeFilterConfig, app: Optional[FakeExcelApp] = None) -> ExcelSession:
    def factory(manager_config: Any) -> ExcelCOMManager:
        manager = ExcelCOMManager(manager_config)
        manager.excel_app = app
        return manager

    return ExcelSession(
        manager_factory=factory,
        config=config,
        dialog_config=SimpleNamespace(),
    )


def noop_progress(*args: Any, **kwargs: Any) -> None:
    return None


class Rig:

    def __init__(
        self,
        session: ExcelSession,
        app: FakeExcelApp,
        workbook: FakeWorkbook,
        config: SizeFilterConfig,
        path: Path,
    ):
        self.session = session
        self.app = app
        self.workbook = workbook
        self.config = config
        self.path = path
        self.handlers = build_handlers(session)

    @property
    def sheet(self) -> FakeSheet:
        return self.workbook.Sheets(1)

    def call(self, name: str, params: Optional[Dict[str, Any]] = None) -> Any:
        return self.handlers[name](params or {}, noop_progress)


def build_rig(
    tmp_path: Path,
    sheets: Optional[List[FakeSheet]] = None,
    config: Optional[SizeFilterConfig] = None,
    app: Optional[FakeExcelApp] = None,
    save_error: Optional[Exception] = None,
    file_name: str = "6012.xlsx",
) -> Rig:
    app = app or FakeExcelApp()
    config = config or make_config(tmp_path)
    path = tmp_path / file_name
    path.write_bytes(b"")
    workbook = FakeWorkbook(str(path.absolute()), sheets or [packing_sheet()], save_error=save_error)
    app.Workbooks.openable[normalize_path(str(path))] = workbook
    session = new_session(config, app)
    rig = Rig(session, app, workbook, config, path)
    rig.call("session.open_file", {"path": str(path)})
    for sheet in workbook.Sheets:
        sheet.reset_log()
    app.screen_history.clear()
    app.calculation_history.clear()
    return rig


class TestBlankQuantityClearsCell:

    def test_blank_ui_quantity_writes_none_and_keeps_filled_one(self, tmp_path: Path) -> None:
        rig = build_rig(tmp_path)
        rig.session.size_column_map = {"038": [7], "040": [8]}

        result = rig.call("quantity.auto_save", {
            "selected_sizes": ["038", "040"],
            "raw_quantities": {"038": "", "040": "12"},
        })

        assert result["saved"] is True
        assert (19, 7, None) in rig.sheet.writes
        assert (20, 8, 12) in rig.sheet.writes
        assert rig.sheet.cells.get((19, 7)) is None
        assert rig.sheet.cells[(20, 8)] == 12

    def test_blank_quantity_does_not_touch_other_cells(self, tmp_path: Path) -> None:
        rig = build_rig(tmp_path)
        rig.session.size_column_map = {"038": [7], "040": [8]}

        rig.call("quantity.auto_save", {
            "selected_sizes": ["038", "040"],
            "raw_quantities": {"038": "", "040": "12"},
        })

        touched = {(row, column) for row, column, _ in rig.sheet.writes}
        assert touched == {(19, 7), (20, 8)}
        assert rig.sheet.cells[(19, 8)] == 9
        assert rig.sheet.cells[(20, 7)] == 9

    def test_all_blank_quantities_clear_every_single_column_cell(self, tmp_path: Path) -> None:
        rig = build_rig(tmp_path)
        rig.session.size_column_map = {"038": [7], "040": [8]}

        result = rig.call("quantity.auto_save", {
            "selected_sizes": ["038", "040"],
            "raw_quantities": {"038": "", "040": ""},
        })

        assert result["saved"] is True
        assert rig.sheet.cells.get((19, 7)) is None
        assert rig.sheet.cells.get((20, 8)) is None
        assert rig.sheet.cells[(19, 8)] == 9

    def test_all_blank_skips_sizes_that_span_several_columns(self, tmp_path: Path) -> None:
        rig = build_rig(tmp_path)
        rig.session.size_column_map = {"038": [7, 8], "040": [9]}

        result = rig.call("quantity.auto_save", {
            "selected_sizes": ["038", "040"],
            "raw_quantities": {"038": "", "040": ""},
        })

        assert result["saved"] is True
        assert rig.sheet.cells[(19, 7)] == 9
        assert rig.sheet.cells[(19, 8)] == 9
        assert rig.sheet.cells.get((20, 9)) is None

    def test_all_blank_writes_nothing_when_no_size_has_exactly_one_column(self, tmp_path: Path) -> None:
        rig = build_rig(tmp_path)
        rig.session.size_column_map = {"038": [7, 8]}

        rig.call("quantity.auto_save", {
            "selected_sizes": ["038", "040"],
            "raw_quantities": {"038": "", "040": ""},
        })

        assert rig.sheet.writes == []
        assert rig.sheet.clear_events() == []

    def test_size_missing_from_column_map_is_still_skipped(self, tmp_path: Path) -> None:
        rig = build_rig(tmp_path)
        rig.session.size_column_map = {"040": [8]}

        rig.call("quantity.auto_save", {
            "selected_sizes": ["038", "040"],
            "raw_quantities": {"038": "", "040": "12"},
        })

        assert rig.sheet.writes == [(20, 8, 12)]
        assert rig.sheet.cells[(19, 7)] == 9


class TestAllocatedWriteClearsOldBlock:

    def test_clears_box_block_before_writing_allocation(self, tmp_path: Path) -> None:
        rig = build_rig(tmp_path, [packing_sheet(tot_qty_column=12)])
        rig.session.size_column_map = {}
        rig.session.items_per_box = 4

        result = rig.call("quantity.auto_save", {
            "selected_sizes": ["038", "040"],
            "raw_quantities": {"038": "12", "040": "8"},
        })

        sheet = rig.sheet
        assert result["saved"] is True
        assert sheet.cleared_cells() == block_cells(19, 30, 7, 11)
        clear_index = next(i for i, event in enumerate(sheet.events) if event[0] == "clear")
        write_index = next(i for i, event in enumerate(sheet.events) if event == ("write", 19, 7, 12))
        assert clear_index < write_index

    def test_old_numbers_outside_new_allocation_are_gone(self, tmp_path: Path) -> None:
        rig = build_rig(tmp_path, [packing_sheet(tot_qty_column=12)])
        rig.session.size_column_map = {}
        rig.session.items_per_box = 4

        rig.call("quantity.auto_save", {
            "selected_sizes": ["038", "040"],
            "raw_quantities": {"038": "12", "040": "8"},
        })

        sheet = rig.sheet
        expected = {(19, 7): 12, (20, 8): 8}
        for cell in block_cells(19, 30, 7, 11):
            assert sheet.cells.get(cell) == expected.get(cell)

    def test_clear_block_stops_before_tot_qty_and_skips_header_rows(self, tmp_path: Path) -> None:
        rig = build_rig(tmp_path, [packing_sheet(tot_qty_column=12)])
        rig.session.size_column_map = {}
        rig.session.items_per_box = 4

        rig.call("quantity.auto_save", {
            "selected_sizes": ["038", "040"],
            "raw_quantities": {"038": "12", "040": "8"},
        })

        sheet = rig.sheet
        assert sheet.cleared_cells()
        assert (16, 12) not in sheet.cleared_cells()
        assert all(row >= 19 for row, _ in sheet.cleared_cells())
        assert sheet.cells[(16, 12)] == "Tot QTY"
        assert sheet.cells[(15, 7)] == 1

    def test_does_not_clear_when_tot_qty_is_not_found(self, tmp_path: Path) -> None:
        rig = build_rig(tmp_path, [packing_sheet(tot_qty_column=None)])
        rig.session.size_column_map = {}
        rig.session.items_per_box = 4

        result = rig.call("quantity.auto_save", {
            "selected_sizes": ["038", "040"],
            "raw_quantities": {"038": "12", "040": "8"},
        })

        assert result["saved"] is True
        assert rig.sheet.clear_events() == []
        assert (19, 7, 12) in rig.sheet.writes
        assert (20, 8, 8) in rig.sheet.writes

    def test_column_map_write_does_not_clear_a_block(self, tmp_path: Path) -> None:
        rig = build_rig(tmp_path, [packing_sheet(tot_qty_column=12)])
        rig.session.size_column_map = {"038": [7], "040": [8]}

        rig.call("quantity.auto_save", {
            "selected_sizes": ["038", "040"],
            "raw_quantities": {"038": "5", "040": "6"},
        })

        assert rig.sheet.clear_events() == []


class TestAutoSaveComputesItsOwnAllocation:

    def test_ignores_stale_allocation_from_another_quantity_set(self, tmp_path: Path) -> None:
        rig = build_rig(tmp_path, [packing_sheet(tot_qty_column=None, with_numbers=False)])
        rig.session.size_column_map = {}
        rig.session.items_per_box = 4
        rig.session.allocation_result = CartonAllocationCalculator(4).get_full_result(
            {"038": 3, "040": 8}
        )

        result = rig.call("quantity.auto_save", {
            "selected_sizes": ["038", "040"],
            "raw_quantities": {"038": "12", "040": "8"},
        })

        assert result["saved"] is True
        assert (19, 7, 12) in rig.sheet.writes
        assert (20, 8, 8) in rig.sheet.writes
        assert (20, 7, 8) not in rig.sheet.writes
        assert (19, 8, 3) not in rig.sheet.writes

    def test_works_without_a_previous_allocate_call(self, tmp_path: Path) -> None:
        rig = build_rig(tmp_path, [packing_sheet(tot_qty_column=None, with_numbers=False)])
        rig.session.size_column_map = {}
        rig.session.items_per_box = 4
        rig.session.allocation_result = None

        rig.call("quantity.auto_save", {
            "selected_sizes": ["038", "040"],
            "raw_quantities": {"038": "3", "040": "8"},
        })

        assert (20, 7, 8) in rig.sheet.writes
        assert (19, 8, 3) in rig.sheet.writes

    def test_reads_items_per_box_from_g18_when_session_has_none(self, tmp_path: Path) -> None:
        sheet = packing_sheet(tot_qty_column=None, with_numbers=False)
        sheet.formulas[(18, 7)] = "=G17/4"
        rig = build_rig(tmp_path, [sheet])
        rig.session.size_column_map = {}
        rig.session.items_per_box = None
        rig.session.allocation_result = None

        result = rig.call("quantity.auto_save", {
            "selected_sizes": ["038", "040"],
            "raw_quantities": {"038": "3", "040": "8"},
        })

        assert result["saved"] is True
        assert (20, 7, 8) in rig.sheet.writes
        assert (19, 8, 3) in rig.sheet.writes

    def test_second_save_with_new_numbers_follows_the_new_numbers(self, tmp_path: Path) -> None:
        rig = build_rig(tmp_path, [packing_sheet(tot_qty_column=None, with_numbers=False)])
        rig.session.size_column_map = {}
        rig.session.items_per_box = 4
        selected = ["038", "040"]

        rig.call("quantity.auto_save", {"selected_sizes": selected, "raw_quantities": {"038": "12", "040": "8"}})
        rig.sheet.reset_log()
        rig.call("quantity.auto_save", {"selected_sizes": selected, "raw_quantities": {"038": "3", "040": "8"}})

        assert (20, 7, 8) in rig.sheet.writes
        assert (19, 8, 3) in rig.sheet.writes


class TestPollIsReadOnly:

    def test_poll_writes_nothing_and_still_reports_rounded_size(self, tmp_path: Path) -> None:
        rig = build_rig(tmp_path, [packing_sheet(half_size_first=True)])

        result = rig.call("session.poll")

        sheet = rig.sheet
        assert result["workbook_alive"] is True
        assert "039" in result["sizes"]
        assert sheet.writes == []
        assert sheet.range_writes == []
        assert sheet.clear_events() == []
        assert sheet.cells[(19, 6)] == 38.5

    def test_size_scan_still_rounds_and_writes_back(self, tmp_path: Path) -> None:
        rig = build_rig(tmp_path, [packing_sheet(half_size_first=True)])

        result = rig.call("size.scan")

        assert "039" in result["sizes"]
        assert (19, 6, 39) in rig.sheet.writes


class TestOpenFileKeepsUserWorkbooks:

    def _two_files(self, tmp_path: Path) -> Tuple[Rig, FakeWorkbook, Path]:
        rig = build_rig(tmp_path, file_name="first.xlsx")
        second_path = tmp_path / "second.xlsx"
        second_path.write_bytes(b"")
        second = FakeWorkbook(str(second_path.absolute()), [packing_sheet()])
        rig.app.Workbooks.openable[normalize_path(str(second_path))] = second
        return rig, second, second_path

    def test_second_open_does_not_close_the_first_workbook(self, tmp_path: Path) -> None:
        rig, second, second_path = self._two_files(tmp_path)

        result = rig.call("session.open_file", {"path": str(second_path)})

        assert rig.workbook.close_calls == []
        assert second.close_calls == []
        assert rig.app.quit_calls == 0
        assert result["file_name"] == "second.xlsx"
        assert len(rig.app.Workbooks.open_calls) == 2

    def test_file_already_open_is_reused_without_calling_open(self, tmp_path: Path) -> None:
        app = FakeExcelApp()
        path = tmp_path / "6012.xlsx"
        path.write_bytes(b"")
        already_open = FakeWorkbook(str(path.absolute()).swapcase(), [packing_sheet()], name="6012.xlsx")
        app.Workbooks.items.append(already_open)
        app.Workbooks.openable[normalize_path(str(path))] = already_open
        session = new_session(make_config(tmp_path), app)
        handlers = build_handlers(session)

        result = handlers["session.open_file"]({"path": str(path)}, noop_progress)

        assert app.Workbooks.open_calls == []
        assert already_open.close_calls == []
        assert result["file_name"] == "6012.xlsx"
        assert result["sheet_names"] == ["GOC"]
        assert handlers["session.poll"]({}, noop_progress)["workbook_alive"] is True

    def test_open_failure_on_first_file_does_not_quit_excel(self, tmp_path: Path) -> None:
        app = FakeExcelApp()
        app.Workbooks.open_error = OSError("Không mở được file")
        path = tmp_path / "bad.xlsx"
        path.write_bytes(b"")
        handlers = build_handlers(new_session(make_config(tmp_path), app))

        with pytest.raises(RpcError):
            handlers["session.open_file"]({"path": str(path)}, noop_progress)

        assert app.quit_calls == 0

    def test_open_failure_on_second_file_closes_nothing_and_quits_nothing(self, tmp_path: Path) -> None:
        rig, _, second_path = self._two_files(tmp_path)
        rig.app.Workbooks.open_error = OSError("Không mở được file")

        with pytest.raises(RpcError):
            rig.call("session.open_file", {"path": str(second_path)})

        assert rig.app.quit_calls == 0
        assert rig.workbook.close_calls == []


class TestPdfImportClearsOldNumbers:

    def _import(self, rig: Rig, size_quantities: Dict[str, int]) -> Any:
        return rig.call("pdf.apply_import", {
            "po": "PO-9",
            "color": "BLK",
            "size_quantities": size_quantities,
        })

    def test_old_numbers_are_cleared_before_writing_without_items_per_box(self, tmp_path: Path) -> None:
        rig = build_rig(tmp_path, [packing_sheet(tot_qty_column=12)])

        self._import(rig, {"038": 12})

        sheet = rig.sheet
        assert sheet.cleared_cells() == block_cells(19, 30, 7, 11)
        clear_index = next(i for i, event in enumerate(sheet.events) if event[0] == "clear")
        write_index = next(i for i, event in enumerate(sheet.events) if event == ("write", 19, 7, 12))
        assert clear_index < write_index
        for cell in block_cells(19, 30, 7, 11):
            assert sheet.cells.get(cell) == (12 if cell == (19, 7) else None)

    def test_old_numbers_are_cleared_when_sheet_has_items_per_box(self, tmp_path: Path) -> None:
        sheet = packing_sheet(tot_qty_column=12)
        sheet.formulas[(18, 7)] = "=G17/4"
        rig = build_rig(tmp_path, [sheet])

        self._import(rig, {"038": 12, "040": 8})

        for cell in block_cells(19, 30, 7, 11):
            assert sheet.cells.get(cell) == {(19, 7): 12, (20, 8): 8}.get(cell)

    def test_nothing_is_cleared_when_tot_qty_is_not_found(self, tmp_path: Path) -> None:
        rig = build_rig(tmp_path, [packing_sheet(tot_qty_column=None)])

        self._import(rig, {"038": 12})

        assert rig.sheet.clear_events() == []
        assert (19, 7, 12) in rig.sheet.writes

    def test_po_and_color_are_still_written(self, tmp_path: Path) -> None:
        rig = build_rig(tmp_path, [packing_sheet(tot_qty_column=12)])

        self._import(rig, {"038": 12})

        values = [write[-1] for write in rig.sheet.range_writes]
        assert "PO-9" in values
        assert any(str(value).endswith("BLK") for value in values)


class TestSaveErrorOnDetach:

    def test_shutdown_reports_save_error_and_releases_the_workbook(self, tmp_path: Path) -> None:
        rig = build_rig(tmp_path, save_error=OSError("File chỉ đọc"))

        result = rig.call("sidecar.shutdown", {"save_changes": True})

        assert result["shutdown"] is True
        assert isinstance(result["save_error"], str) and result["save_error"]
        assert rig.workbook.save_calls == 1
        assert rig.call("session.poll")["workbook_alive"] is False

    def test_shutdown_with_successful_save_has_no_save_error(self, tmp_path: Path) -> None:
        rig = build_rig(tmp_path)

        result = rig.call("sidecar.shutdown", {"save_changes": True})

        assert result == {"shutdown": True, "save_error": None}
        assert rig.workbook.save_calls == 1

    def test_shutdown_without_saving_has_no_save_error_and_never_saves(self, tmp_path: Path) -> None:
        rig = build_rig(tmp_path, save_error=OSError("File chỉ đọc"))

        result = rig.call("sidecar.shutdown", {"save_changes": False})

        assert result == {"shutdown": True, "save_error": None}
        assert rig.workbook.save_calls == 0

    def test_shutdown_without_open_workbook_has_no_save_error(self, tmp_path: Path) -> None:
        handlers = build_handlers(new_session(make_config(tmp_path)))

        result = handlers["sidecar.shutdown"]({"save_changes": True}, noop_progress)

        assert result == {"shutdown": True, "save_error": None}

    def test_session_detach_reports_save_error(self, tmp_path: Path) -> None:
        rig = build_rig(tmp_path, save_error=OSError("File chỉ đọc"))

        result = rig.call("session.detach", {"save_changes": True})

        assert result["detached"] is True
        assert isinstance(result["save_error"], str) and result["save_error"]
        assert rig.call("session.poll")["workbook_alive"] is False

    def test_session_detach_with_successful_save_has_null_save_error(self, tmp_path: Path) -> None:
        rig = build_rig(tmp_path)

        result = rig.call("session.detach", {"save_changes": True})

        assert result["detached"] is True
        assert result["save_error"] is None

    def test_session_detach_without_workbook_has_null_save_error(self, tmp_path: Path) -> None:
        handlers = build_handlers(new_session(make_config(tmp_path)))

        result = handlers["session.detach"]({"save_changes": True}, noop_progress)

        assert result["detached"] is True
        assert result["save_error"] is None


class TestRowRangeFollowsSizeColumn:

    def _sheet(self, name: str = "GOC") -> FakeSheet:
        return packing_sheet(name, a_rows=2, tot_qty_column=12)

    def test_detect_end_row_uses_the_size_column_by_default(self, tmp_path: Path) -> None:
        rig = build_rig(tmp_path, [self._sheet()])

        assert rig.session.manager.detect_end_row() == 30

    def test_size_scan_reports_end_row_and_all_sizes(self, tmp_path: Path) -> None:
        rig = build_rig(tmp_path, [self._sheet()])

        result = rig.call("size.scan")

        assert result["end_row"] == 30
        assert len(result["sizes"]) == 12

    def test_import_fills_po_down_to_last_size_row(self, tmp_path: Path) -> None:
        rig = build_rig(tmp_path, [self._sheet()])

        rig.call("pdf.apply_import", {"po": "PO-9", "color": "BLK", "size_quantities": {"038": 5}})

        po_writes = [w for w in rig.sheet.range_writes if w[1] == 1 and w[3] == 1 and w[4] == "PO-9"]
        assert po_writes
        assert po_writes[0][0] == 19
        assert po_writes[0][2] == 30

    def test_import_fills_color_down_to_last_size_row(self, tmp_path: Path) -> None:
        rig = build_rig(tmp_path, [self._sheet()])

        rig.call("pdf.apply_import", {"po": "PO-9", "color": "BLK", "size_quantities": {"038": 5}})

        color_writes = [
            w for w in rig.sheet.range_writes
            if w[1] == 5 and w[3] == 5 and str(w[4]).endswith("BLK")
        ]
        assert color_writes
        assert color_writes[0][0] == 19
        assert color_writes[0][2] == 30

    def test_copied_sheet_quantity_clear_covers_every_size_row(self, tmp_path: Path) -> None:
        rig = build_rig(tmp_path, [self._sheet("GOC"), self._sheet("GOC (2)")])

        rig.call("session.prepare_copied_sheet", {"sheet_name": "GOC (2)"})

        copied = rig.workbook.Sheets("GOC (2)")
        assert copied.cleared_cells() == block_cells(19, 30, 7, 11)


class TestTotQtyDetection:

    def test_tot_qty_beyond_column_52_is_found(self, tmp_path: Path) -> None:
        rig = build_rig(tmp_path, [packing_sheet("GOC"), packing_sheet("GOC (2)", tot_qty_column=60)])

        result = rig.call("session.prepare_copied_sheet", {"sheet_name": "GOC (2)"})

        copied = rig.workbook.Sheets("GOC (2)")
        assert copied.cleared_cells() == block_cells(19, 30, 7, 59)
        assert result["warning"] is None
        assert result["cleared_count"] > 0

    def test_normal_sheet_has_null_warning(self, tmp_path: Path) -> None:
        rig = build_rig(tmp_path, [packing_sheet("GOC"), packing_sheet("GOC (2)")])

        result = rig.call("session.prepare_copied_sheet", {"sheet_name": "GOC (2)"})

        assert "warning" in result
        assert result["warning"] is None
        assert result["cleared_count"] > 0
        assert rig.workbook.Sheets("GOC (2)").cleared_cells() == block_cells(19, 30, 7, 11)

    def test_missing_tot_qty_clears_nothing_and_warns_in_vietnamese(self, tmp_path: Path) -> None:
        rig = build_rig(tmp_path, [packing_sheet("GOC"), packing_sheet("GOC (2)", tot_qty_column=None)])

        result = rig.call("session.prepare_copied_sheet", {"sheet_name": "GOC (2)"})

        copied = rig.workbook.Sheets("GOC (2)")
        assert copied.clear_events() == []
        assert copied.cells[(19, 7)] == 9
        assert result["cleared_count"] == 0
        assert isinstance(result["warning"], str)
        assert "Tot QTY" in result["warning"]

    def test_sum_formula_in_first_size_row_still_counts_as_end_of_box_block(self, tmp_path: Path) -> None:
        sheets = [packing_sheet("GOC"), packing_sheet("GOC (2)", tot_qty_column=None, sum_formula_column=12)]
        rig = build_rig(tmp_path, sheets)

        result = rig.call("session.prepare_copied_sheet", {"sheet_name": "GOC (2)"})

        copied = rig.workbook.Sheets("GOC (2)")
        assert copied.cleared_cells() == block_cells(19, 30, 7, 11)
        assert result["warning"] is None
