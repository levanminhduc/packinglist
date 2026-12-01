import logging
from typing import Any, Callable, Dict, List

from backend.rpc_server import SIDECAR_VERSION

logger = logging.getLogger(__name__)

COMMANDS: Dict[str, str] = {
    "session.open_file": "open_file",
    "session.get_sheet_names": "get_sheet_names",
    "session.switch_sheet": "switch_sheet",
    "session.reload_sheets": "reload_sheets",
    "session.copy_sheet": "copy_sheet",
    "session.rename_sheet": "rename_sheet",
    "session.prepare_copied_sheet": "prepare_copied_sheet",
    "session.close": "close",
    "session.detach": "detach",
    "session.poll": "poll",
    "session.get_header_info": "get_header_info",

    "size.scan": "scan_sizes",
    "size.get_column_map": "get_column_map",
    "size.hide_rows": "hide_rows",
    "size.show_all": "show_all",
    "size.detect_duplicates": "detect_duplicates",
    "size.delete_duplicate_rows": "delete_duplicate_rows",
    "size.insert_missing_rows": "insert_missing_rows",

    "quantity.read_current": "read_current_quantities",
    "quantity.validate": "validate_quantities",
    "quantity.write": "write_quantities",
    "quantity.auto_save": "auto_save_quantities",
    "quantity.write_dialog": "write_dialog_quantities",
    "quantity.read_items_per_box": "read_items_per_box",
    "quantity.read_total_qty": "read_total_qty",
    "quantity.compute_summary": "compute_summary",
    "quantity.allocate": "allocate",

    "po.get_current": "get_current_po",
    "po.update": "update_po",
    "po.validate": "validate_po",
    "color.get_current": "get_current_color",
    "color.update": "update_color",
    "color.validate": "validate_color",

    "box.read_ranges": "read_box_ranges",
    "box.export": "export_box_list",

    "pdf.parse": "parse_pdf",
    "pdf.extract_text": "extract_pdf_text",
    "pdf.check_ocr": "check_ocr",
    "pdf.apply_import": "apply_import",

    "config.get": "get_config",
    "config.set": "set_config",
    "config.get_dialog_geometry": "get_dialog_geometry",
    "config.save_dialog_geometry": "save_dialog_geometry",
    "config.get_last_dir": "get_last_dir",
    "config.save_last_dir": "save_last_dir",
}

PROGRESS_METHODS = frozenset({"box.export", "pdf.apply_import", "pdf.extract_text"})

LONG_RUNNING_METHODS = PROGRESS_METHODS | frozenset({
    "session.open_file",
    "session.prepare_copied_sheet",
    "size.insert_missing_rows",
})


def command_names() -> List[str]:
    return list(COMMANDS)


def _bind(session: Any, attribute: str, wants_progress: bool) -> Callable[..., Any]:
    def handler(params: Dict[str, Any], progress: Any) -> Any:
        command = getattr(session, attribute)
        if wants_progress:
            return command(params, progress=progress)
        return command(params)

    return handler


def build_handlers(session: Any) -> Dict[str, Callable[..., Any]]:
    handlers: Dict[str, Callable[..., Any]] = {
        name: _bind(session, attribute, name in PROGRESS_METHODS)
        for name, attribute in COMMANDS.items()
    }

    handlers["sidecar.ping"] = lambda params, progress: "pong"
    handlers["sidecar.version"] = lambda params, progress: SIDECAR_VERSION
    handlers["sidecar.shutdown"] = lambda params, progress: _shutdown(session, params)
    return handlers


def _shutdown(session: Any, params: Dict[str, Any]) -> Dict[str, Any]:
    try:
        session.detach({"save_changes": bool(params.get("save_changes", False))})
    except Exception as error:
        logger.warning("Lỗi khi nhả workbook lúc tắt sidecar: %s", error)
    return {"shutdown": True}
