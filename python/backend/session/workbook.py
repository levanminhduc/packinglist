import logging
from pathlib import Path
from typing import Any, Dict, Optional

from backend.errors import RpcError
from excel_automation.com.excel_com_manager import InvalidSheetNameError

logger = logging.getLogger(__name__)

TOT_QTY_MISSING_WARNING = (
    "Không tìm thấy cột Tot QTY trên sheet này nên chưa xóa số lượng cũ. "
    "Hãy kiểm tra và xóa tay trong Excel."
)


class WorkbookCommands:

    def open_file(self, params: Dict[str, Any]) -> Dict[str, Any]:
        path = params["path"]
        if self._manager is None:
            self._manager = self._manager_factory(self.config)

        with self.domain_errors():
            self._manager.open_excel_file(path)

        self._box_export = None
        self._pdf_import = None
        self.size_column_map = {}
        self.size_column_scan_ok = True
        self.items_per_box = None

        remembered_sheet = self._jump_to_remembered_sheet(path)

        return {
            "file_path": path,
            "file_name": Path(path).name,
            "sheet_names": self._manager.get_sheet_names(),
            "current_sheet": self._manager.current_sheet,
            "remembered_sheet": remembered_sheet,
        }

    def _jump_to_remembered_sheet(self, path: str) -> Optional[str]:
        try:
            remembered = self._dialog_config.get_copy_source_sheet(path)
            if not remembered or remembered not in self._manager.get_sheet_names():
                return None
            self._manager.switch_sheet(remembered)
            return remembered
        except Exception as error:
            logger.warning("Không chuyển được tới sheet nguồn đã nhớ: %s", error)
            return None

    def switch_sheet(self, params: Dict[str, Any]) -> Dict[str, Any]:
        manager = self.manager
        with self.domain_errors():
            manager.switch_sheet(params["sheet_name"])
        return {"current_sheet": manager.current_sheet}

    def reload_sheets(self, params: Dict[str, Any]) -> Dict[str, Any]:
        manager = self.manager
        with self.domain_errors():
            return {
                "sheet_names": manager.get_sheet_names(),
                "current_sheet": manager.current_sheet,
            }

    def copy_sheet(self, params: Dict[str, Any]) -> Dict[str, Any]:
        manager = self.manager
        with self.domain_errors():
            source_sheet = params.get("sheet_name") or manager.current_sheet
            new_sheet_name = manager.copy_sheet(params.get("sheet_name"))
            self._remember_copy_source(manager.current_file, source_sheet)
            return {
                "new_sheet_name": new_sheet_name,
                "sheet_names": manager.get_sheet_names(),
                "current_sheet": manager.current_sheet,
            }

    def _remember_copy_source(self, file_path: Optional[str], sheet_name: Optional[str]) -> None:
        if not file_path or not sheet_name:
            return
        try:
            self._dialog_config.save_copy_source_sheet(file_path, sheet_name)
        except Exception as error:
            logger.warning("Không lưu được sheet nguồn đã nhớ: %s", error)

    def prepare_copied_sheet(self, params: Dict[str, Any]) -> Dict[str, Any]:
        manager = self.manager
        with self.bulk(), self.domain_errors():
            manager.switch_sheet(params["sheet_name"])
            total_qty_column = manager.find_total_qty_column()
            cleared_count = 0
            if total_qty_column is not None:
                cleared_count = manager.clear_quantity_columns(end_col=total_qty_column - 1)
            manager.format_header_row_no_decimal()
            manager.show_all_rows()

        self.size_column_map = {}
        self.size_column_scan_ok = True
        self.items_per_box = None

        return {
            "current_sheet": manager.current_sheet,
            "cleared_count": cleared_count,
            "warning": None if total_qty_column is not None else TOT_QTY_MISSING_WARNING,
            "sheet_names": manager.get_sheet_names(),
        }

    def rename_sheet(self, params: Dict[str, Any]) -> Dict[str, Any]:
        manager = self.manager
        with self.domain_errors():
            try:
                manager.rename_sheet(params["old_name"], params["new_name"])
            except InvalidSheetNameError as error:
                raise RpcError("INVALID_SHEET_NAME", str(error))
            self._follow_renamed_source(manager.current_file, params["old_name"], params["new_name"])
            return {
                "sheet_names": manager.get_sheet_names(),
                "current_sheet": manager.current_sheet,
            }

    def _follow_renamed_source(self, file_path: Optional[str], old_name: str, new_name: str) -> None:
        if not file_path:
            return
        try:
            if self._dialog_config.get_copy_source_sheet(file_path) == old_name:
                self._dialog_config.save_copy_source_sheet(file_path, new_name)
        except Exception as error:
            logger.warning("Không cập nhật được sheet nguồn đã nhớ: %s", error)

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
            result["sizes"] = manager.scan_sizes(fix_decimals=False)
        except Exception as error:
            logger.warning("Poll: không quét được size: %s", error)
        try:
            result["sheet_names"] = manager.get_sheet_names()
        except Exception as error:
            logger.warning("Poll: không đọc được danh sách sheet: %s", error)
        result["current_sheet"] = manager.current_sheet
        return result

    def detach(self, params: Dict[str, Any]) -> Dict[str, Any]:
        save_error = None
        if self._manager is not None:
            try:
                self._manager.detach(save_changes=bool(params.get("save_changes", False)))
            except Exception as error:
                logger.error("Lỗi khi nhả workbook: %s", error)
                save_error = str(error)
            self._manager = None
            self._box_export = None
            self._pdf_import = None
        return {"detached": True, "save_error": save_error}

    def close(self, params: Dict[str, Any]) -> Dict[str, Any]:
        if self._manager is not None:
            try:
                self._manager.close(save_changes=bool(params.get("save_changes", False)))
            except Exception as error:
                logger.warning("Lỗi khi đóng workbook: %s", error)
            self._manager = None
        return {"closed": True}
