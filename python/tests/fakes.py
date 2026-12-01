import re
from types import SimpleNamespace
from typing import Any, Dict, Optional, Tuple


def col_letter_to_number(letter: str) -> int:
    result = 0
    for char in letter.upper():
        result = result * 26 + (ord(char) - ord('A') + 1)
    return result


XL_TO_LEFT = -4159


class FakeCell:
    def __init__(self, row: int, column: int, worksheet: Optional[Any] = None):
        self.Row = row
        self.Column = column
        self._worksheet = worksheet

    def End(self, direction: int) -> "FakeCell":
        if direction != XL_TO_LEFT or self._worksheet is None:
            raise ValueError(f"Huong khong ho tro: {direction}")
        for column in range(self.Column, 0, -1):
            if self._worksheet.cells.get((self.Row, column)) is not None:
                return FakeCell(self.Row, column, self._worksheet)
        return FakeCell(self.Row, 1, self._worksheet)


class FakeRange:
    def __init__(self, value: Any):
        self.Value = value


class FakeWorksheet:
    RANGE_PATTERN = re.compile(r'^([A-Z]+)(\d+):([A-Z]+)(\d+)$')

    def __init__(self, cells: Dict[Tuple[int, int], Any], used_last_column: int = 38):
        self.cells = cells
        self.Name = "GOC"
        self.UsedRange = SimpleNamespace(
            Column=1,
            Columns=SimpleNamespace(Count=used_last_column)
        )
        self.Columns = SimpleNamespace(Count=16384)

    def Cells(self, row: int, column: int) -> FakeCell:
        return FakeCell(row, column, self)

    def Range(self, first: Any, second: Optional[Any] = None) -> FakeRange:
        if second is None:
            match = self.RANGE_PATTERN.match(str(first).upper())
            if not match:
                raise ValueError(f"Range khong hop le: {first}")
            start_col = col_letter_to_number(match.group(1))
            start_row = int(match.group(2))
            end_col = col_letter_to_number(match.group(3))
            end_row = int(match.group(4))
        else:
            start_row, start_col = first.Row, first.Column
            end_row, end_col = second.Row, second.Column

        if start_row == end_row and start_col == end_col:
            return FakeRange(self.cells.get((start_row, start_col)))

        values = tuple(
            tuple(self.cells.get((row, col)) for col in range(start_col, end_col + 1))
            for row in range(start_row, end_row + 1)
        )
        return FakeRange(values)


class FakeSizeFilterConfig:
    def __init__(self, column: str = "F", start_row: int = 19, end_row: int = 59):
        self._column = column
        self._start_row = start_row
        self._end_row = end_row

    def get_column(self) -> str:
        return self._column

    def get_start_row(self) -> int:
        return self._start_row

    def get_end_row(self) -> int:
        return self._end_row


def fill_column_a(cells: Dict[Tuple[int, int], Any], start_row: int, end_row: int) -> None:
    for row in range(start_row, end_row + 1):
        cells[(row, 1)] = f"r{row}"
