import logging
from contextlib import contextmanager
from typing import Any, Dict, Iterator, Optional

logger = logging.getLogger(__name__)

XL_CALCULATION_MANUAL = -4135
XL_CALCULATION_AUTOMATIC = -4105


def read_calculation(excel_app: Optional[Any]) -> Optional[int]:
    if excel_app is None:
        return None
    try:
        return int(excel_app.Calculation)
    except Exception:
        return None


def restore_state(
    excel_app: Optional[Any],
    calculation: Optional[int] = None,
    screen_updating: Optional[bool] = None,
) -> None:
    if excel_app is None:
        return
    if calculation is not None:
        try:
            excel_app.Calculation = calculation
        except Exception as error:
            logger.warning("Không khôi phục được Calculation: %s", error)
    try:
        excel_app.ScreenUpdating = True if screen_updating is None else screen_updating
    except Exception as error:
        logger.warning("Không bật lại được ScreenUpdating: %s", error)


def force_interactive(excel_app: Optional[Any], restore_alerts: bool = False) -> None:
    if excel_app is None:
        return
    try:
        excel_app.ScreenUpdating = True
    except Exception as error:
        logger.warning("Không đặt lại được ScreenUpdating: %s", error)
    if restore_alerts:
        try:
            excel_app.DisplayAlerts = True
        except Exception as error:
            logger.warning("Không đặt lại được DisplayAlerts: %s", error)


class _BulkState:

    def __init__(self, calculation: Optional[int]):
        self.calculation = calculation


_active_states: Dict[int, _BulkState] = {}


def _set_manual_calculation(excel_app: Any) -> Optional[int]:
    previous_calculation = read_calculation(excel_app)
    if previous_calculation is None:
        return None
    try:
        excel_app.Calculation = XL_CALCULATION_MANUAL
    except Exception as error:
        logger.warning("Không đặt được Calculation thủ công: %s", error)
    return previous_calculation


def _enter_outermost(excel_app: Any, manual_calculation: bool) -> _BulkState:
    previous_calculation: Optional[int] = None
    try:
        excel_app.ScreenUpdating = False
    except Exception as error:
        logger.warning("Không đặt được chế độ bulk: %s", error)
    if manual_calculation:
        previous_calculation = _set_manual_calculation(excel_app)
    return _BulkState(previous_calculation)


@contextmanager
def bulk_mode(excel_app: Optional[Any], manual_calculation: bool = True) -> Iterator[None]:
    if excel_app is None:
        yield
        return

    key = id(excel_app)
    state = _active_states.get(key)

    if state is None:
        state = _enter_outermost(excel_app, manual_calculation)
        _active_states[key] = state
        try:
            yield
        finally:
            _active_states.pop(key, None)
            restore_state(excel_app, state.calculation, True)
        return

    inner_calculation: Optional[int] = None
    if manual_calculation and state.calculation is None:
        inner_calculation = _set_manual_calculation(excel_app)
    try:
        yield
    finally:
        if inner_calculation is not None:
            try:
                excel_app.Calculation = inner_calculation
            except Exception as error:
                logger.warning("Không khôi phục được Calculation: %s", error)
