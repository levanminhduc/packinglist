import pytest

from excel_automation.sheet_utils import find_size_insert_row


class TestFindSizeInsertRow:

    def test_insert_between_numeric_sizes(self):
        rows = [(19, "044"), (20, "046"), (48, "252"), (49, "260")]
        assert find_size_insert_row(rows, "254") == 49
        assert find_size_insert_row(rows, "256") == 49

    def test_insert_in_middle_gap(self):
        rows = [(19, "044"), (20, "048"), (21, "052")]
        assert find_size_insert_row(rows, "046") == 20
        assert find_size_insert_row(rows, "050") == 21

    def test_insert_before_first(self):
        rows = [(19, "044"), (20, "046")]
        assert find_size_insert_row(rows, "040") == 19

    def test_insert_after_last_returns_none(self):
        rows = [(19, "044"), (49, "260")]
        assert find_size_insert_row(rows, "300") is None

    def test_empty_rows_returns_none(self):
        assert find_size_insert_row([], "254") is None

    def test_letter_sizes(self):
        rows = [(19, "XS"), (20, "M"), (21, "XL")]
        assert find_size_insert_row(rows, "S") == 20
        assert find_size_insert_row(rows, "XXL") is None

    def test_letter_before_numeric(self):
        rows = [(19, "XS"), (20, "044")]
        assert find_size_insert_row(rows, "M") == 20


if __name__ == "__main__":
    pytest.main([__file__, "-v"])
