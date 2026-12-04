import logging
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional

from backend import quantity_service
from backend.box_service import EXPORT_STEPS, BoxExportSession, build_validation_message
from backend.errors import RpcError
from backend.pdf_service import FIRST_WRITE_STEP, IMPORT_STEPS, PdfImportSession
from backend.pdf_style_check import build_style_mismatch_message, open_workbook_path

logger = logging.getLogger(__name__)

COPY_STEP = "Sao chép sheet nguồn"
RENAME_STEP = "Đổi tên sheet theo số PO"
CLEAN_STEP = "Dọn sheet mới"
EXPORT_STEP = "Xuất danh sách thùng"

GONE_CODES = frozenset({"EXCEL_GONE", "WORKBOOK_GONE", "NO_WORKBOOK"})
STYLE_MISMATCH_MODES = frozenset({"skip", "import"})

ProgressCallback = Callable[[int, int, str], None]


def unique_sheet_name(base: str, existing: List[str]) -> str:
    taken = {name.lower() for name in existing}
    if base.lower() not in taken:
        return base
    number = 2
    while f"{base} ({number})".lower() in taken:
        number += 1
    return f"{base} ({number})"


def step_name(error: RpcError, steps: List[str], fallback: str) -> str:
    if error.step is not None and 0 <= error.step < len(steps):
        return steps[error.step]
    return fallback


def build_duplicate_message(sheet_name: str, duplicates: Dict[str, List[int]]) -> str:
    details = "; ".join(
        f"size {size} ở dòng {', '.join(str(row) for row in rows)}"
        for size, rows in duplicates.items()
    )
    return (
        f"Sheet nguồn '{sheet_name}' có size bị trùng ({details}). "
        "Hãy xóa dòng trùng rồi nhập lại."
    )


def check_batch_request(
    session: Any, paths: List[str], source_sheet: str, style_mismatch: str
) -> None:
    if not paths:
        raise RpcError("COMMAND_FAILED", "Chưa chọn file PDF nào để nhập.")
    if style_mismatch not in STYLE_MISMATCH_MODES:
        raise RpcError("COMMAND_FAILED", f"Chế độ xử lý PDF lệch mã hàng '{style_mismatch}' không hợp lệ.")
    manager = session.manager
    if source_sheet not in manager.get_sheet_names():
        raise RpcError(
            "COMMAND_FAILED", f"Không tìm thấy sheet nguồn '{source_sheet}' trong file Excel."
        )
    with session.domain_errors():
        manager.switch_sheet(source_sheet)
    duplicates = session.detect_duplicates({})["duplicates"]
    if duplicates:
        raise RpcError("COMMAND_FAILED", build_duplicate_message(source_sheet, duplicates))


def build_summary(
    total: int, done_count: int, failed_count: int, notes: List[str]
) -> Dict[str, str]:
    status = f"Đã nhập {done_count}/{total} PDF"
    if failed_count:
        status += f", {failed_count} PDF lỗi"
    lines = [status + "."] + notes
    return {"status": status, "message": "\n".join(lines)}


class _StepFailure(Exception):

    def __init__(self, step: str, message: str, box_only: bool = False):
        super().__init__(message)
        self.step = step
        self.message = message
        self.box_only = box_only


class PdfBatchRunner:

    def __init__(
        self,
        session: Any,
        paths: List[str],
        source_sheet: str,
        progress: Optional[ProgressCallback] = None,
        style_mismatch: str = "skip",
    ):
        self.session = session
        self.paths = paths
        self.source_sheet = source_sheet
        self.progress = progress
        self.style_mismatch = style_mismatch
        self.index = 0
        self.items: List[Dict[str, Any]] = []
        self.created: List[str] = []
        self.notes: List[str] = []

    def run(self) -> Dict[str, Any]:
        try:
            for index, path in enumerate(self.paths):
                self.index = index
                self._process(path)
        except RpcError as error:
            if error.code in GONE_CODES:
                raise RpcError(error.code, self._gone_message(error), step=error.step)
            raise
        return self._finish()

    def _gone_message(self, error: RpcError) -> str:
        done = self._done_count()
        message = f"{error.message} Đã xong {done}/{len(self.paths)} PDF."
        if self.created:
            message += f" Sheet đã tạo: {', '.join(self.created)}."
        return message

    def _done_count(self) -> int:
        return sum(1 for item in self.items if item["status"] != "failed")

    def _report(self, label: str) -> None:
        if self.progress is not None:
            self.progress(self.index, len(self.paths), label)

    def _relay(self, step: int, total: int, label: str) -> None:
        self._report(label)

    def _process(self, path: str) -> None:
        item = self._new_item(path)
        self.items.append(item)
        try:
            with self.session.bulk():
                self._run_pdf(path, item)
        except _StepFailure as failure:
            self._record_failure(item, failure)
        except RpcError:
            item["status"] = "failed"
            raise
        item["status"] = self._status_of(item)
        self.session.manager

    @staticmethod
    def _new_item(path: str) -> Dict[str, Any]:
        return {
            "file_name": Path(path).name,
            "status": "ok",
            "po_number": None,
            "sheet_name": None,
            "box_sheet_name": None,
            "failed_step": None,
            "error": None,
            "warnings": [],
        }

    @staticmethod
    def _status_of(item: Dict[str, Any]) -> str:
        if item["failed_step"] is not None:
            return "failed"
        return "warning" if item["warnings"] else "ok"

    def _record_failure(self, item: Dict[str, Any], failure: _StepFailure) -> None:
        item["failed_step"] = failure.step
        item["error"] = failure.message
        file_name = item["file_name"]
        reason = f"lỗi ở bước '{failure.step}': {failure.message}"
        if failure.box_only:
            note = (
                f"- {file_name}: packing list đã nhập xong ở sheet '{item['sheet_name']}', "
                f"chỉ thiếu danh sách thùng ({reason})"
            )
        elif item["sheet_name"]:
            note = f"- {file_name}: {reason} (sheet '{item['sheet_name']}' được giữ lại)"
        else:
            note = f"- {file_name}: {reason}"
        self.notes.append(note)

    def _run_pdf(self, path: str, item: Dict[str, Any]) -> None:
        data = self._read_pdf(path)
        item["po_number"] = data["po_number"]
        self._collect_pdf_warnings(data, item["warnings"])
        self._collect_style_warning(data, item)
        self._make_sheet(data["po_number"], item)
        self._clean_sheet(item)
        selected = self._import_sizes(data)
        self._export_boxes(selected, item)

    def _read_pdf(self, path: str) -> Dict[str, Any]:
        self._report(IMPORT_STEPS[0])
        data = self._call(
            IMPORT_STEPS[0],
            self.session.parse_pdf,
            {"path": path, "allow_style_mismatch": self.style_mismatch == "import"},
        )
        if not str(data["po_number"] or "").strip():
            raise _StepFailure(IMPORT_STEPS[1], "Không tìm thấy số PO trong file PDF.")
        if not data["size_quantities"]:
            raise _StepFailure(IMPORT_STEPS[1], "Không tìm thấy size nào trong file PDF.")
        return data

    @staticmethod
    def _collect_pdf_warnings(data: Dict[str, Any], warnings: List[str]) -> None:
        if data["ordertotal_from_pdf"] is None:
            warnings.append(
                "Không thấy 'Order total' trong PDF nên chưa đối chiếu được tổng số lượng."
            )
        elif data["quantity_mismatch"]:
            warnings.append(
                f"Tổng số lượng các size ({data['total_quantity']:,}) lệch với "
                f"Order total trong PDF ({data['ordertotal_from_pdf']:,})."
            )

    def _collect_style_warning(self, data: Dict[str, Any], item: Dict[str, Any]) -> None:
        if not data["style_mismatch"]:
            return
        workbook_name = Path(open_workbook_path(self.session)).name
        item["warnings"].append(
            build_style_mismatch_message(
                item["file_name"], data["style_code"], workbook_name, data["workbook_style"]
            )
        )

    @staticmethod
    def _call(step: str, action: Callable[..., Any], *args: Any) -> Any:
        try:
            return action(*args)
        except RpcError as error:
            raise _StepFailure(step, error.message)
        except Exception as error:
            raise _StepFailure(step, str(error) or "Lỗi không xác định.")

    def _make_sheet(self, po_number: str, item: Dict[str, Any]) -> None:
        manager = self.session.manager
        self._report(COPY_STEP)
        copy_name = self._call(COPY_STEP, manager.copy_sheet, self.source_sheet)
        self.created.append(copy_name)
        item["sheet_name"] = copy_name

        self._report(RENAME_STEP)
        final_name = unique_sheet_name(po_number, manager.get_sheet_names())
        self._call(RENAME_STEP, manager.rename_sheet, copy_name, final_name)
        self.created[-1] = final_name
        item["sheet_name"] = final_name
        if final_name != po_number:
            item["warnings"].append(
                f"Đã có sheet '{po_number}' nên sheet mới được đặt tên '{final_name}'."
            )

    def _clean_sheet(self, item: Dict[str, Any]) -> None:
        self._report(CLEAN_STEP)
        result = self._call(
            CLEAN_STEP, self.session.prepare_copied_sheet, {"sheet_name": item["sheet_name"]}
        )
        if result.get("warning"):
            item["warnings"].append(result["warning"])

    def _import_sizes(self, data: Dict[str, Any]) -> List[str]:
        importer = PdfImportSession(
            ops=self.session._import_ops(),
            po=data["po_number"],
            color=data["color_code"],
            size_quantities=data["size_quantities"],
        )
        try:
            importer.run(start_from=FIRST_WRITE_STEP, progress=self._relay)
        except RpcError as error:
            raise _StepFailure(step_name(error, IMPORT_STEPS, IMPORT_STEPS[7]), error.message)
        return importer.selected_sizes

    def _export_boxes(self, selected_sizes: List[str], item: Dict[str, Any]) -> None:
        session = self.session
        manager = session.manager
        exporter = BoxExportSession(
            manager=session._export_manager_factory(session.config),
            excel_app=manager.excel_app,
            workbook=manager.workbook,
            worksheet=manager.worksheet,
            selected_sizes=selected_sizes,
            items_per_box=quantity_service.read_items_per_box(manager.worksheet),
        )
        try:
            result = exporter.run(progress=self._relay)
        except RpcError as error:
            raise _StepFailure(
                step_name(error, EXPORT_STEPS, EXPORT_STEP), error.message, box_only=True
            )
        item["box_sheet_name"] = result["sheet_name"]
        if not result["is_complete"] and result["max_box"] != 0:
            item["warnings"].append(
                build_validation_message(False, result["max_box"], result["missing"])
            )

    def _finish(self) -> Dict[str, Any]:
        manager = self.session.manager
        done_count = self._done_count()
        failed_count = len(self.items) - done_count
        self._land_on_sheet(manager)
        summary = build_summary(
            len(self.paths), done_count, failed_count, self.notes + self._warning_notes()
        )
        return {
            "items": self.items,
            "done_count": done_count,
            "failed_count": failed_count,
            "status": summary["status"],
            "message": summary["message"],
            "sheet_names": manager.get_sheet_names(),
            "current_sheet": manager.current_sheet,
        }

    def _warning_notes(self) -> List[str]:
        return [
            f"- {item['file_name']}: cần lưu ý ở sheet '{item['sheet_name']}': "
            + " ".join(item["warnings"])
            for item in self.items
            if item["status"] == "warning"
        ]

    def _land_on_sheet(self, manager: Any) -> None:
        target = self.created[-1] if self.created else self.source_sheet
        if manager.current_sheet != target:
            manager.switch_sheet(target)
