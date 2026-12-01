import logging
from contextlib import contextmanager
from pathlib import Path
from typing import Any, Callable, Dict, Iterator, List, Optional

from backend import quantity_service
from backend.box_service import BoxExportSession
from backend.pdf_service import FIRST_WRITE_STEP, PdfImportSession
from backend.rpc_server import RpcError
from backend.size_service import load_size_layout
from excel_automation.quantity.box_column_planner import count_box_columns, plan_box_columns
from excel_automation.box.box_list_export_config import BoxListExportConfig
from excel_automation.box.box_list_export_manager import BoxListExportManager
from excel_automation.quantity.carton_allocation_calculator import CartonAllocationCalculator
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


class _SessionSheetOps:

    def __init__(self, session: "ExcelSession"):
        self._session = session

    def scan_sizes(self) -> List[str]:
        return self._session.manager.scan_sizes()

    def insert_missing_size_rows(self, sizes: List[str]) -> List[Any]:
        return self._session.manager.insert_missing_size_rows(sizes)

    def update_po(self, po: str) -> None:
        session = self._session
        session._po_manager_factory(session.config).update_po_bulk(
            session.manager.worksheet, po
        )

    def update_color(self, color: str) -> None:
        session = self._session
        session._color_manager_factory(session.config).update_color_code_bulk(
            session.manager.worksheet, color
        )

    def apply_imported_quantities(self, size_quantities: Dict[str, int]) -> Optional[int]:
        session = self._session
        items_per_box = (
            quantity_service.read_items_per_box(session.manager.worksheet)
            or session.items_per_box
        )
        session.items_per_box = items_per_box
        session.allocation_result = (
            CartonAllocationCalculator(items_per_box).get_full_result(size_quantities)
            if items_per_box and size_quantities
            else None
        )
        return items_per_box

    def ensure_box_columns(self, selected_sizes: List[str]) -> int:
        session = self._session
        if not session.allocation_result:
            return 0

        assignments = plan_box_columns(session.allocation_result, selected_sizes)
        required = count_box_columns(assignments)
        if required <= 0:
            return 0

        return session.manager.ensure_box_columns(required)

    def write_quantities(
        self, size_quantities: Dict[str, int], available_sizes: List[str]
    ) -> int:
        session = self._session
        session.size_column_map = {}
        session.size_column_scan_ok = True
        outcome = quantity_service.write_imported_quantities(
            excel_app=session.manager.excel_app,
            worksheet=session.manager.worksheet,
            display_manager=session._display_manager(),
            column=session.config.get_column(),
            size_quantities=size_quantities,
            available_sizes=available_sizes,
            allocation_result=session.allocation_result,
            items_per_box=session.items_per_box,
        )
        return outcome["written_count"]

    def hide_rows(self, selected_sizes: List[str]) -> int:
        return self._session.manager.hide_rows_realtime(selected_sizes)


class ExcelSession:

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

    def open_file(self, params: Dict[str, Any]) -> Dict[str, Any]:
        path = params["path"]
        if self._manager is None:
            self._manager = self._manager_factory(self.config)

        with self.domain_errors():
            self._manager.open_excel_file(path)

        return {
            "file_path": path,
            "file_name": Path(path).name,
            "sheet_names": self._manager.get_sheet_names(),
            "current_sheet": self._manager.current_sheet,
        }

    def get_sheet_names(self, params: Dict[str, Any]) -> Dict[str, Any]:
        manager = self.manager
        with self.domain_errors():
            return {
                "sheet_names": manager.get_sheet_names(),
                "current_sheet": manager.current_sheet,
            }

    def switch_sheet(self, params: Dict[str, Any]) -> Dict[str, Any]:
        manager = self.manager
        with self.domain_errors():
            manager.switch_sheet(params["sheet_name"])
        return {"current_sheet": manager.current_sheet}

    def reload_sheets(self, params: Dict[str, Any]) -> Dict[str, Any]:
        return self.get_sheet_names(params)

    def copy_sheet(self, params: Dict[str, Any]) -> Dict[str, Any]:
        manager = self.manager
        with self.domain_errors():
            new_sheet_name = manager.copy_sheet(params.get("sheet_name"))
            return {
                "new_sheet_name": new_sheet_name,
                "sheet_names": manager.get_sheet_names(),
                "current_sheet": manager.current_sheet,
            }

    def prepare_copied_sheet(self, params: Dict[str, Any]) -> Dict[str, Any]:
        manager = self.manager
        with self.bulk(), self.domain_errors():
            manager.switch_sheet(params["sheet_name"])
            cleared_count = manager.clear_quantity_columns()
            manager.format_header_row_no_decimal()
            manager.show_all_rows()

        self.size_column_map = {}
        self.size_column_scan_ok = True
        self.allocation_result = None
        self.items_per_box = None

        return {
            "current_sheet": manager.current_sheet,
            "cleared_count": cleared_count,
            "sheet_names": manager.get_sheet_names(),
        }

    def rename_sheet(self, params: Dict[str, Any]) -> Dict[str, Any]:
        manager = self.manager
        with self.domain_errors():
            manager.rename_sheet(params["old_name"], params["new_name"])
            return {
                "sheet_names": manager.get_sheet_names(),
                "current_sheet": manager.current_sheet,
            }

    def scan_sizes(self, params: Dict[str, Any]) -> Dict[str, Any]:
        manager = self.manager
        with self.domain_errors():
            return {
                "sizes": manager.scan_sizes(),
                "end_row": manager.detect_end_row(),
            }

    def _load_layout(self, worksheet: Any, available_sizes: List[str]) -> Dict[str, Any]:
        return load_size_layout(
            worksheet=worksheet,
            column=self.config.get_column(),
            start_row=self.config.get_start_row(),
            end_row=self.manager.detect_end_row(),
            available_sizes=available_sizes,
        )

    def get_column_map(self, params: Dict[str, Any]) -> Dict[str, Any]:
        manager = self.manager
        layout = self._load_layout(manager.worksheet, params.get("available_sizes", []))
        self.size_column_map = layout["column_map"]
        self.size_column_scan_ok = layout["scan_ok"]
        return layout

    def hide_rows(self, params: Dict[str, Any]) -> Dict[str, Any]:
        manager = self.manager
        with self.bulk(), self.domain_errors():
            hidden_count = manager.hide_rows_realtime(params["selected_sizes"])
        return {"hidden_count": hidden_count}

    def show_all(self, params: Dict[str, Any]) -> Dict[str, Any]:
        manager = self.manager
        with self.bulk(), self.domain_errors():
            manager.show_all_rows()
        return {"shown": True}

    def insert_missing_rows(self, params: Dict[str, Any]) -> Dict[str, Any]:
        sizes = params.get("sizes") or []
        if not sizes:
            return {"inserted": []}

        manager = self.manager
        with self.bulk(), self.domain_errors():
            inserted = manager.insert_missing_size_rows(sizes)
        return {"inserted": [[size, row] for size, row in inserted]}

    def detect_duplicates(self, params: Dict[str, Any]) -> Dict[str, Any]:
        detector = self._detector_factory(self.manager)
        with self.domain_errors():
            return {"duplicates": detector.detect_duplicates()}

    def delete_duplicate_rows(self, params: Dict[str, Any]) -> Dict[str, Any]:
        detector = self._detector_factory(self.manager)
        with self.bulk(), self.domain_errors():
            deleted_count = detector.delete_rows(params["rows"])
        return {"deleted_count": deleted_count}

    def _display_manager(self) -> Any:
        return self._display_manager_factory(self.config)

    def read_current_quantities(self, params: Dict[str, Any]) -> Dict[str, Any]:
        manager = self.manager
        display_manager = self._display_manager()
        with self.domain_errors():
            current = display_manager.get_current_quantities(
                manager.worksheet,
                params["selected_sizes"],
                self.config.get_column(),
                column_map=self.size_column_map or None,
            )
        return {"quantities": current}

    def validate_quantities(self, params: Dict[str, Any]) -> Dict[str, Any]:
        invalid = quantity_service.validate_quantities(params["raw_quantities"])
        return {"error": invalid}

    def read_items_per_box(self, params: Dict[str, Any]) -> Dict[str, Any]:
        manager = self.manager
        return {"items_per_box": quantity_service.read_items_per_box(manager.worksheet)}

    def read_total_qty(self, params: Dict[str, Any]) -> Dict[str, Any]:
        manager = self.manager
        return {"total_qty": quantity_service.read_total_qty(manager.worksheet)}

    def compute_summary(self, params: Dict[str, Any]) -> Dict[str, Any]:
        quantities = quantity_service.parse_quantities(params["raw_quantities"])
        return quantity_service.compute_box_summary(quantities, params.get("items_per_box"))

    def allocate(self, params: Dict[str, Any]) -> Dict[str, Any]:
        items_per_box = params.get("items_per_box")
        quantities = quantity_service.parse_quantities(params["raw_quantities"])
        with self.domain_errors():
            self.allocation_result = (
                CartonAllocationCalculator(items_per_box).get_full_result(quantities)
                if items_per_box and quantities
                else None
            )
        self.items_per_box = items_per_box
        return quantity_service.compute_box_summary(quantities, items_per_box)

    def write_quantities(self, params: Dict[str, Any]) -> Dict[str, Any]:
        manager = self.manager
        with self.bulk():
            return quantity_service.write_quantities(
                excel_app=manager.excel_app,
                worksheet=manager.worksheet,
                display_manager=self._display_manager(),
                column=self.config.get_column(),
                selected_sizes=params["selected_sizes"],
                raw_quantities=params["raw_quantities"],
                allocation_result=self.allocation_result,
                items_per_box=self.items_per_box,
                size_column_map=self.size_column_map,
                size_column_scan_ok=self.size_column_scan_ok,
            )

    def auto_save_quantities(self, params: Dict[str, Any]) -> Dict[str, Any]:
        manager = self.manager
        with self.bulk():
            return quantity_service.auto_save_quantities(
                excel_app=manager.excel_app,
                worksheet=manager.worksheet,
                display_manager=self._display_manager(),
                column=self.config.get_column(),
                selected_sizes=params["selected_sizes"],
                raw_quantities=params["raw_quantities"],
                allocation_result=self.allocation_result,
                items_per_box=self.items_per_box,
                size_column_map=self.size_column_map,
                size_column_scan_ok=self.size_column_scan_ok,
            )

    def write_dialog_quantities(self, params: Dict[str, Any]) -> Dict[str, Any]:
        manager = self.manager
        with self.bulk():
            return quantity_service.write_dialog_quantities(
                excel_app=manager.excel_app,
                worksheet=manager.worksheet,
                display_manager=self._display_manager(),
                column=self.config.get_column(),
                selected_sizes=params["selected_sizes"],
                quantities=params["quantities"],
                current_quantities=params.get("current_quantities"),
                allocation_result=self.allocation_result,
                items_per_box=self.items_per_box,
                size_column_map=self.size_column_map,
                size_column_scan_ok=self.size_column_scan_ok,
            )

    def get_current_po(self, params: Dict[str, Any]) -> Dict[str, Any]:
        manager = self.manager
        with self.domain_errors():
            return {"po": self._po_manager_factory(self.config).get_current_po(manager.worksheet)}

    def validate_po(self, params: Dict[str, Any]) -> Dict[str, Any]:
        is_valid, message = self._po_manager_factory(self.config).validate_po(params["po"])
        return {"valid": is_valid, "message": message}

    def update_po(self, params: Dict[str, Any]) -> Dict[str, Any]:
        po_manager = self._po_manager_factory(self.config)
        is_valid, message = po_manager.validate_po(params["po"])
        if not is_valid:
            raise RpcError("INVALID_PO", message)

        manager = self.manager
        with self.bulk(), self.domain_errors():
            updated_count = po_manager.update_po_bulk(manager.worksheet, params["po"])
        return {"updated_count": updated_count, "po": params["po"]}

    def get_current_color(self, params: Dict[str, Any]) -> Dict[str, Any]:
        manager = self.manager
        with self.domain_errors():
            color_manager = self._color_manager_factory(self.config)
            return {"color": color_manager.get_current_color_code(manager.worksheet)}

    def validate_color(self, params: Dict[str, Any]) -> Dict[str, Any]:
        color_manager = self._color_manager_factory(self.config)
        is_valid, message = color_manager.validate_color_code(params["color"])
        return {"valid": is_valid, "message": message}

    def update_color(self, params: Dict[str, Any]) -> Dict[str, Any]:
        color_manager = self._color_manager_factory(self.config)
        is_valid, message = color_manager.validate_color_code(params["color"])
        if not is_valid:
            raise RpcError("INVALID_COLOR", message)

        manager = self.manager
        with self.bulk(), self.domain_errors():
            updated_count = color_manager.update_color_code_bulk(
                manager.worksheet, params["color"]
            )
        return {"updated_count": updated_count, "color": params["color"]}

    def read_box_ranges(self, params: Dict[str, Any]) -> Dict[str, Any]:
        manager = self.manager
        export_manager = self._export_manager_factory(self.config)
        with self.domain_errors():
            ranges = export_manager.step_read_box_ranges(
                manager.worksheet, params["selected_sizes"]
            )
        return {"box_ranges": {size: list(rows) for size, rows in ranges.items()}}

    def export_box_list(
        self,
        params: Dict[str, Any],
        progress: Optional[Callable[[int, int, str], None]] = None,
    ) -> Dict[str, Any]:
        manager = self.manager
        start_from = int(params.get("start_from", 0))

        if start_from == 0 or self._box_export is None:
            self._box_export = BoxExportSession(
                manager=self._export_manager_factory(self.config),
                excel_app=manager.excel_app,
                workbook=manager.workbook,
                worksheet=manager.worksheet,
                selected_sizes=params["selected_sizes"],
                items_per_box=quantity_service.read_items_per_box(manager.worksheet),
            )

        return self._box_export.run(start_from=start_from, progress=progress)

    def parse_pdf(self, params: Dict[str, Any]) -> Dict[str, Any]:
        with self.domain_errors():
            data = self._pdf_parser.parse(params["path"])
        return {
            "raw_po": data.raw_po,
            "po_number": data.po_number,
            "color_code": data.color_code,
            "size_quantities": dict(data.size_quantities),
            "total_quantity": data.total_quantity,
            "source_file": data.source_file,
            "ordertotal_from_pdf": data.ordertotal_from_pdf,
            "quantity_mismatch": data.quantity_mismatch,
        }

    def extract_pdf_text(
        self,
        params: Dict[str, Any],
        progress: Optional[Callable[[int, int, str], None]] = None,
    ) -> Dict[str, Any]:
        from excel_automation.pdf.pdf_text_extractor import extract_pdf_text

        def on_progress(current: int, total: int, label: str = "") -> None:
            if progress is not None:
                progress(current, total, label or f"Đang đọc trang {current}/{total}")

        with self.domain_errors():
            text = extract_pdf_text(
                params["path"],
                on_progress=on_progress if progress is not None else None,
                engine=params.get("engine"),
            )
        return {"text": text, "length": len(text)}

    def check_ocr(self, params: Dict[str, Any]) -> Dict[str, Any]:
        from excel_automation.pdf.pdf_text_extractor import check_ocr_available

        with self.domain_errors():
            return check_ocr_available()

    def _import_ops(self) -> Any:
        return _SessionSheetOps(self)

    def apply_import(
        self,
        params: Dict[str, Any],
        progress: Optional[Callable[[int, int, str], None]] = None,
    ) -> Dict[str, Any]:
        self.manager
        start_from = int(params.get("start_from", FIRST_WRITE_STEP))

        if start_from <= FIRST_WRITE_STEP or self._pdf_import is None:
            self._pdf_import = PdfImportSession(
                ops=self._import_ops(),
                po=params["po"],
                color=params["color"],
                size_quantities=params["size_quantities"],
            )

        with self.bulk():
            return self._pdf_import.run(start_from=start_from, progress=progress)

    def get_dialog_geometry(self, params: Dict[str, Any]) -> Dict[str, Any]:
        width, height, x, y = self._dialog_config.get_dialog_geometry(params["dialog_name"])
        return {"width": width, "height": height, "x": x, "y": y}

    def save_dialog_geometry(self, params: Dict[str, Any]) -> Dict[str, Any]:
        with self.domain_errors():
            self._dialog_config.save_dialog_geometry(
                params["dialog_name"],
                int(params["width"]),
                int(params["height"]),
                int(params["x"]),
                int(params["y"]),
            )
        return {"saved": True}

    def get_last_dir(self, params: Dict[str, Any]) -> Dict[str, Any]:
        return {"path": self._dialog_config.get_last_dir(params["kind"])}

    def save_last_dir(self, params: Dict[str, Any]) -> Dict[str, Any]:
        with self.domain_errors():
            self._dialog_config.save_last_dir(params["kind"], params["path"])
        return {"saved": True}

    def get_config(self, params: Dict[str, Any]) -> Dict[str, Any]:
        return {
            "size_filter": {
                "column": self.config.get_column(),
                "start_row": self.config.get_start_row(),
                "end_row": self.config.get_end_row(),
                "sheet_name": self.config.get_sheet_name(),
            },
        }

    def set_config(self, params: Dict[str, Any]) -> Dict[str, Any]:
        section = params["section"]
        if section != "size_filter":
            raise RpcError("UNKNOWN_CONFIG", f"Không có nhóm cấu hình '{section}'")

        setters = {
            "column": self.config.set_column,
            "start_row": self.config.set_start_row,
            "end_row": self.config.set_end_row,
            "sheet_name": self.config.set_sheet_name,
        }

        with self.domain_errors():
            for key, value in params["values"].items():
                if key not in setters:
                    raise RpcError("UNKNOWN_CONFIG", f"Không có mục cấu hình '{key}'")
                setters[key](value)

        return self.get_config({})

    def get_header_info(self, params: Dict[str, Any]) -> Dict[str, Any]:
        manager = self.manager
        file_path = manager.current_file or ""
        info: Dict[str, Any] = {
            "file_path": file_path,
            "file_name": Path(file_path).name if file_path else "",
            "ma_hang": Path(file_path).stem if file_path else "",
            "current_sheet": manager.current_sheet,
            "po": "",
            "color": "",
        }
        try:
            info["po"] = self._po_manager_factory(self.config).get_current_po(
                manager.worksheet
            )
            info["color"] = self._color_manager_factory(self.config).get_current_color_code(
                manager.worksheet
            )
        except Exception as error:
            logger.error("Lỗi khi đọc PO/Color cho header: %s", error)
        return info

    def poll(self, params: Dict[str, Any]) -> Dict[str, Any]:
        try:
            manager = self.manager
        except RpcError as error:
            logger.info("Poll: không còn workbook để đọc (%s)", error.code)
            return {
                "workbook_alive": False,
                "error_code": error.code,
                "sizes": None,
                "sheet_names": None,
                "current_sheet": None,
            }

        result: Dict[str, Any] = {
            "workbook_alive": True,
            "error_code": None,
            "sizes": None,
            "sheet_names": None,
        }
        try:
            result["sizes"] = manager.scan_sizes()
        except Exception as error:
            logger.warning("Poll: không quét được size: %s", error)
        try:
            result["sheet_names"] = manager.get_sheet_names()
        except Exception as error:
            logger.warning("Poll: không đọc được danh sách sheet: %s", error)
        result["current_sheet"] = manager.current_sheet
        return result

    def detach(self, params: Dict[str, Any]) -> Dict[str, Any]:
        if self._manager is not None:
            try:
                self._manager.detach(save_changes=bool(params.get("save_changes", False)))
            except Exception as error:
                logger.warning("Lỗi khi nhả workbook: %s", error)
            self._manager = None
            self._box_export = None
            self._pdf_import = None
        return {"detached": True}

    def close(self, params: Dict[str, Any]) -> Dict[str, Any]:
        if self._manager is not None:
            try:
                self._manager.close(save_changes=bool(params.get("save_changes", False)))
            except Exception as error:
                logger.warning("Lỗi khi đóng workbook: %s", error)
            self._manager = None
        return {"closed": True}
