import logging
from contextlib import contextmanager
from typing import Any, Callable, Dict, Iterator, Optional

from backend.box_service import BoxExportSession
from backend.pdf_service import PdfImportSession
from backend.errors import RpcError
from excel_automation.box.box_list_export_config import BoxListExportConfig
from excel_automation.box.box_list_export_manager import BoxListExportManager
from excel_automation.po_color.color_code_update_manager import ColorCodeUpdateManager
from excel_automation.config.dialog_config_manager import DialogConfigManager
from excel_automation.sizes.duplicate_size_detector import DuplicateSizeDetector
from excel_automation.com.excel_com_manager import ExcelCOMManager
from excel_automation.pdf.pdf_po_parser import PDFPOParser
from excel_automation.po_color.po_update_manager import POUpdateManager
from excel_automation.config.size_filter_config import SizeFilterConfig
from excel_automation.quantity.size_quantity_display_manager import SizeQuantityDisplayManager

logger = logging.getLogger(__name__)

NO_WORKBOOK_MESSAGE = "Vui lòng mở file Excel trước!"
EXCEL_GONE_MESSAGE = "Excel đã bị đóng hoặc không còn phản hồi. Vui lòng mở lại file."
WORKBOOK_GONE_MESSAGE = "File Excel đã bị đóng. Vui lòng mở lại file."


def _default_export_manager(config: Any) -> Any:
    return BoxListExportManager(BoxListExportConfig(), config)


class SessionCore:

    def __init__(
        self,
        manager_factory: Callable[[Any], Any] = ExcelCOMManager,
        config: Optional[Any] = None,
        detector_factory: Callable[[Any], Any] = DuplicateSizeDetector,
        display_manager_factory: Callable[[Any], Any] = SizeQuantityDisplayManager,
        po_manager_factory: Callable[[Any], Any] = POUpdateManager,
        color_manager_factory: Callable[[Any], Any] = ColorCodeUpdateManager,
        export_manager_factory: Optional[Callable[[Any], Any]] = None,
        pdf_parser: Any = None,
        dialog_config: Any = None,
    ):
        self._export_manager_factory = export_manager_factory or _default_export_manager
        self._pdf_parser = pdf_parser or PDFPOParser
        self._dialog_config = dialog_config or DialogConfigManager()
        self._manager_factory = manager_factory
        self._detector_factory = detector_factory
        self._display_manager_factory = display_manager_factory
        self._po_manager_factory = po_manager_factory
        self._color_manager_factory = color_manager_factory
        self.config = config or SizeFilterConfig()
        self._manager: Optional[Any] = None
        self.size_column_map: Dict[str, Any] = {}
        self.size_column_scan_ok: bool = True
        self.allocation_result: Any = None
        self.items_per_box: Optional[int] = None
        self._box_export: Optional[BoxExportSession] = None
        self._pdf_import: Optional[PdfImportSession] = None

    @property
    def manager(self) -> Any:
        if self._manager is None or self._manager.workbook is None:
            raise RpcError("NO_WORKBOOK", NO_WORKBOOK_MESSAGE)
        if not self._manager._is_excel_alive():
            self._manager = None
            raise RpcError("EXCEL_GONE", EXCEL_GONE_MESSAGE)
        if not self._manager._is_workbook_alive():
            raise RpcError("WORKBOOK_GONE", WORKBOOK_GONE_MESSAGE)
        return self._manager

    @property
    def worksheet(self) -> Any:
        return self.manager.worksheet

    @contextmanager
    def bulk(self) -> Iterator[None]:
        excel_app = self.manager.excel_app
        excel_app.ScreenUpdating = False
        try:
            yield
        finally:
            try:
                excel_app.ScreenUpdating = True
            except Exception:
                logger.warning("Không bật lại được ScreenUpdating")

    @staticmethod
    @contextmanager
    def domain_errors() -> Iterator[None]:
        try:
            yield
        except RpcError:
            raise
        except Exception as error:
            raise RpcError("COMMAND_FAILED", str(error))

    def _display_manager(self) -> Any:
        return self._display_manager_factory(self.config)
