import unittest
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent.parent))

from excel_automation.com.com_state import (
    XL_CALCULATION_AUTOMATIC,
    XL_CALCULATION_MANUAL,
    bulk_mode,
    force_interactive,
    read_calculation,
    restore_state,
)


class FakeExcelApp:

    def __init__(self, calculation=XL_CALCULATION_AUTOMATIC, screen_updating=True):
        self.Calculation = calculation
        self.ScreenUpdating = screen_updating
        self.DisplayAlerts = False
        self.EnableEvents = True


class UnreadableCalculationApp(FakeExcelApp):

    @property
    def Calculation(self):
        raise RuntimeError("Không đọc được Calculation")

    @Calculation.setter
    def Calculation(self, value):
        self.written_calculation = value


class BrokenApp:

    def __setattr__(self, name, value):
        raise RuntimeError("COM đã chết")

    def __getattr__(self, name):
        raise RuntimeError("COM đã chết")


class TestReadCalculation(unittest.TestCase):

    def test_none_app_returns_none(self):
        self.assertIsNone(read_calculation(None))

    def test_reads_int_value(self):
        app = FakeExcelApp(calculation=-4135.0)
        self.assertEqual(read_calculation(app), XL_CALCULATION_MANUAL)

    def test_unreadable_returns_none(self):
        self.assertIsNone(read_calculation(UnreadableCalculationApp()))


class TestRestoreState(unittest.TestCase):

    def test_none_app_does_not_raise(self):
        restore_state(None, XL_CALCULATION_MANUAL, True)

    def test_restores_calculation_and_screen_updating(self):
        app = FakeExcelApp(calculation=XL_CALCULATION_AUTOMATIC, screen_updating=False)
        restore_state(app, XL_CALCULATION_MANUAL)
        self.assertEqual(app.Calculation, XL_CALCULATION_MANUAL)
        self.assertTrue(app.ScreenUpdating)

    def test_skips_calculation_when_none(self):
        app = FakeExcelApp(calculation=XL_CALCULATION_MANUAL, screen_updating=False)
        restore_state(app, None)
        self.assertEqual(app.Calculation, XL_CALCULATION_MANUAL)
        self.assertTrue(app.ScreenUpdating)

    def test_swallows_errors(self):
        restore_state(BrokenApp(), XL_CALCULATION_MANUAL, True)


class TestBulkMode(unittest.TestCase):

    def test_bulk_mode_restores_previous_calculation(self):
        app = FakeExcelApp(calculation=XL_CALCULATION_MANUAL)
        with bulk_mode(app):
            pass
        self.assertEqual(app.Calculation, XL_CALCULATION_MANUAL)

    def test_bulk_mode_restores_automatic_calculation(self):
        app = FakeExcelApp(calculation=XL_CALCULATION_AUTOMATIC)
        with bulk_mode(app):
            pass
        self.assertEqual(app.Calculation, XL_CALCULATION_AUTOMATIC)

    def test_bulk_mode_sets_manual_inside(self):
        app = FakeExcelApp(calculation=XL_CALCULATION_AUTOMATIC)
        with bulk_mode(app):
            self.assertEqual(app.Calculation, XL_CALCULATION_MANUAL)
            self.assertIs(app.ScreenUpdating, False)
        self.assertIs(app.ScreenUpdating, True)

    def test_bulk_mode_restores_on_exception(self):
        app = FakeExcelApp(calculation=XL_CALCULATION_MANUAL)
        with self.assertRaises(ValueError):
            with bulk_mode(app):
                raise ValueError("lỗi gốc")
        self.assertIs(app.ScreenUpdating, True)
        self.assertEqual(app.Calculation, XL_CALCULATION_MANUAL)

    def test_bulk_mode_none_app(self):
        entered = False
        with bulk_mode(None):
            entered = True
        self.assertTrue(entered)

    def test_bulk_mode_calculation_unreadable(self):
        app = UnreadableCalculationApp()
        app.written_calculation = None
        with bulk_mode(app):
            self.assertIsNone(app.written_calculation)
        self.assertIsNone(app.written_calculation)
        self.assertIs(app.ScreenUpdating, True)

    def test_bulk_mode_manual_calculation_false(self):
        app = FakeExcelApp(calculation=XL_CALCULATION_AUTOMATIC)
        with bulk_mode(app, manual_calculation=False):
            self.assertEqual(app.Calculation, XL_CALCULATION_AUTOMATIC)
            self.assertIs(app.ScreenUpdating, False)
        self.assertEqual(app.Calculation, XL_CALCULATION_AUTOMATIC)
        self.assertIs(app.ScreenUpdating, True)


class TestForceInteractive(unittest.TestCase):

    def test_force_interactive_sets_flags(self):
        app = FakeExcelApp(calculation=XL_CALCULATION_MANUAL, screen_updating=False)
        force_interactive(app)
        self.assertIs(app.ScreenUpdating, True)
        self.assertIs(app.DisplayAlerts, False)
        self.assertEqual(app.Calculation, XL_CALCULATION_MANUAL)

    def test_force_interactive_restores_alerts_when_asked(self):
        app = FakeExcelApp(screen_updating=False)
        force_interactive(app, restore_alerts=True)
        self.assertIs(app.ScreenUpdating, True)
        self.assertIs(app.DisplayAlerts, True)

    def test_force_interactive_none_app(self):
        force_interactive(None, restore_alerts=True)

    def test_force_interactive_swallow_errors(self):
        force_interactive(BrokenApp(), restore_alerts=True)


if __name__ == "__main__":
    unittest.main()
