import logging
from contextlib import contextmanager
from typing import Any, Iterator, Optional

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


@contextmanager
def bulk_mode(excel_app: Optional[Any], manual_calculation: bool = True) -> Iterator[None]:
    if excel_app is None:
        yield
        return

    previous_calculation = read_calculation(excel_app) if manual_calculation else None

    try:
        excel_app.ScreenUpdating = False
        if previous_calculation is not None:
            excel_app.Calculation = XL_CALCULATION_MANUAL
    except Exception as error:
        logger.warning("Không đặt được chế độ bulk: %s", error)

    try:
        yield
    finally:
        restore_state(excel_app, previous_calculation, True)
