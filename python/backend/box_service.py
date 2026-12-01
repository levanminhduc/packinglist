import logging
from typing import Any, Callable, Dict, List, Optional

from backend.errors import RpcError
from excel_automation.com.com_state import bulk_mode

logger = logging.getLogger(__name__)

EXPORT_STEPS = [
    "Đọc dữ liệu thùng từ Excel",
    "Phân tích & gộp sizes",
    "Tạo sheet mới",
    "Ghi danh sách thùng vào sheet",
    "Copy vào clipboard",
    "Hoàn tất",
]

MAX_MISSING_SHOWN = 10
CLIPBOARD_FAILED_MESSAGE = "⚠ Chưa copy được danh sách vào clipboard, hãy copy thủ công từ sheet mới."

ProgressCallback = Callable[[int, int, str], None]


def build_validation_message(is_complete: bool, max_box: int, missing: List[int]) -> str:
    if is_complete and max_box > 0:
        return f"✅ Xuất đủ {max_box} Thùng (1-{max_box})"

    if max_box > 0:
        missing_str = ", ".join(str(n) for n in missing[:MAX_MISSING_SHOWN])
        if len(missing) > MAX_MISSING_SHOWN:
            missing_str += f"... (+{len(missing) - MAX_MISSING_SHOWN} số khác)"
        return f"⚠ Thiếu {len(missing)} thùng: {missing_str}"

    return ""


class BoxExportSession:

    def __init__(
        self,
        manager: Any,
        excel_app: Any,
        workbook: Any,
        worksheet: Any,
        selected_sizes: List[str],
        items_per_box: Optional[int],
    ):
        self.manager = manager
        self.excel_app = excel_app
        self.workbook = workbook
        self.worksheet = worksheet
        self.selected_sizes = selected_sizes
        self.items_per_box = items_per_box

        self.box_ranges_dict: Optional[Dict[str, Any]] = None
        self.result: Any = None
        self.new_sheet: Any = None
        self.clipboard_copied = True

    def _drop_new_sheet(self) -> None:
        try:
            self.new_sheet.Delete()
        except Exception:
            pass
        self.new_sheet = None

    def run(self, start_from: int = 0, progress: Optional[ProgressCallback] = None) -> Dict[str, Any]:
        if not self.selected_sizes:
            raise RpcError(
                "NO_SIZE_SELECTED",
                "Vui lòng chọn ít nhất một size để xuất danh sách thùng!",
            )

        total = len(EXPORT_STEPS)

        def report(step: int) -> None:
            if progress is not None:
                progress(step, total, EXPORT_STEPS[step])

        step = start_from
        try:
            with bulk_mode(self.excel_app, manual_calculation=False):
                if start_from <= 0:
                    step = 0
                    report(0)
                    self.box_ranges_dict = self.manager.step_read_box_ranges(
                        self.worksheet, self.selected_sizes
                    )

                if start_from <= 1:
                    step = 1
                    report(1)
                    self.result = self.manager.step_analyze_and_build_result(
                        self.workbook,
                        self.worksheet,
                        self.selected_sizes,
                        self.box_ranges_dict,
                        self.items_per_box,
                    )

                    if not self.result.success:
                        raise RpcError(
                            "EXPORT_FAILED",
                            f"Không thể xuất danh sách thùng:\n\n{self.result.error_message}",
                        )

                if start_from <= 2:
                    step = 2
                    report(2)
                    self.new_sheet = self.manager.create_new_sheet(self.workbook, self.worksheet)

                if start_from <= 3:
                    step = 3
                    report(3)
                    paste_success = self.manager.paste_and_format_to_excel(
                        self.workbook,
                        self.worksheet,
                        self.result.box_ranges,
                        self.new_sheet,
                        "A",
                        1,
                        self.items_per_box,
                    )
                    if not paste_success:
                        raise RuntimeError("Không thể ghi dữ liệu vào sheet mới")

                if start_from <= 4:
                    step = 4
                    report(4)
                    self.clipboard_copied = bool(
                        self.manager.copy_to_clipboard(self.result.text)
                    )

            step = 5
            report(5)
            is_complete, max_box, missing = self.manager.validate_box_numbers(self.new_sheet)

        except RpcError:
            raise
        except Exception as error:
            retry_from = step
            if step == 3 and self.new_sheet is not None:
                retry_from = 2
                self._drop_new_sheet()
            logger.error(
                "Lỗi khi xuất danh sách thùng tại bước %s: %s", step, error, exc_info=True
            )
            raise RpcError("EXPORT_STEP_FAILED", str(error), step=retry_from)

        summary = self.result.get_summary()
        sheet_name = self.new_sheet.Name
        validation_msg = build_validation_message(is_complete, max_box, missing)

        logger.info("Xuất danh sách thùng thành công: %s", summary)

        message = (
            f"{summary}\n\n"
            f"Danh sách thùng đã được xuất vào sheet mới: {sheet_name}\n"
            f"Tất cả nội dung đã được căn giữa tự động.\n\n"
            f"{validation_msg}"
        )
        if not self.clipboard_copied:
            message += f"\n\n{CLIPBOARD_FAILED_MESSAGE}"

        return {
            "status": summary,
            "sheet_name": sheet_name,
            "is_complete": is_complete,
            "max_box": max_box,
            "missing": list(missing),
            "message": message,
        }
