import logging
from typing import Any, Callable, Dict, List

from backend.errors import SIDECAR_VERSION

logger = logging.getLogger(__name__)

COMMANDS: Dict[str, str] = {
    "session.open_file": "open_file",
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
    "size.detect_duplicates": "detect_duplicates",
    "size.delete_duplicate_rows": "delete_duplicate_rows",

    "quantity.auto_save": "auto_save_quantities",
    "quantity.read_items_per_box": "read_items_per_box",
    "quantity.allocate": "allocate",

    "box.export": "export_box_list",

    "pdf.parse": "parse_pdf",
    "pdf.apply_import": "apply_import",
    "pdf.import_batch": "import_batch",
    "pdf.check_batch": "check_batch",

    "config.get": "get_config",
    "config.set": "set_config",
    "config.get_last_dir": "get_last_dir",
    "config.save_last_dir": "save_last_dir",
}

PROGRESS_METHODS = frozenset({"box.export", "pdf.apply_import", "pdf.import_batch"})

LONG_RUNNING_METHODS = PROGRESS_METHODS | frozenset({
    "session.open_file",
    "session.prepare_copied_sheet",
    "pdf.parse",
    "pdf.check_batch",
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
    save_error = None
    try:
        detached = session.detach({"save_changes": bool(params.get("save_changes", False))})
        save_error = detached.get("save_error")
    except Exception as error:
        logger.error("Lỗi khi nhả workbook lúc tắt sidecar: %s", error)
        save_error = str(error)
    return {"shutdown": True, "save_error": save_error}
