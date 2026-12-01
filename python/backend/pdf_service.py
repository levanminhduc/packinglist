import logging
from typing import Any, Callable, Dict, List, Optional, Tuple

from backend.rpc_server import RpcError

logger = logging.getLogger(__name__)

IMPORT_STEPS = [
    "Đọc file PDF",
    "Trích xuất dữ liệu PO, Color, Sizes",
    "Scan sizes từ Excel",
    "Chèn dòng size thiếu",
    "Ghi PO vào Excel",
    "Ghi Color Code vào Excel",
    "Cập nhật Sizes & Quantities",
    "Ghi Sizes & Quantities vào Excel",
    "Ẩn dòng không chọn",
    "Hoàn tất",
]

FIRST_WRITE_STEP = 3

ProgressCallback = Callable[[int, int, str], None]


class PdfImportSession:

    def __init__(
        self,
        ops: Any,
        po: str,
        color: str,
        size_quantities: Dict[str, int],
    ):
        self.ops = ops
        self.po = po
        self.color = color
        self.size_quantities = size_quantities

        self.inserted_rows: List[Tuple[str, int]] = []
        self.available_sizes: List[str] = []
        self.selected_sizes: List[str] = []
        self.written_count = 0
        self.hidden_count = 0
        self.inserted_columns = 0
        self.items_per_box: Optional[int] = None

    def run(
        self,
        start_from: int = FIRST_WRITE_STEP,
        progress: Optional[ProgressCallback] = None,
    ) -> Dict[str, Any]:
        total = len(IMPORT_STEPS)

        def report(step: int) -> None:
            if progress is not None:
                progress(step, total, IMPORT_STEPS[step])

        step = start_from
        try:
            if start_from <= 3:
                step = 3
                report(3)
                self.available_sizes = self.ops.scan_sizes()
                missing_sizes = [
                    size for size in self.size_quantities
                    if size not in self.available_sizes
                ]
                if missing_sizes:
                    self.inserted_rows = self.ops.insert_missing_size_rows(missing_sizes)
                    self.available_sizes = self.ops.scan_sizes()

            if start_from <= 4:
                step = 4
                report(4)
                self.ops.update_po(self.po)

            if start_from <= 5:
                step = 5
                report(5)
                self.ops.update_color(self.color)

            if start_from <= 6:
                step = 6
                report(6)
                self.selected_sizes = [
                    size for size in self.size_quantities
                    if size in self.available_sizes
                ]
                self.items_per_box = self.ops.apply_imported_quantities(
                    {
                        size: self.size_quantities[size]
                        for size in self.selected_sizes
                    }
                )
                self.inserted_columns = self.ops.ensure_box_columns(self.selected_sizes)

            if start_from <= 7:
                step = 7
                report(7)
                self.written_count = self.ops.write_quantities(
                    self.size_quantities, self.available_sizes
                )

            if start_from <= 8:
                step = 8
                report(8)
                self.hidden_count = self.ops.hide_rows(self.selected_sizes)

            step = 9
            report(9)

        except Exception as error:
            logger.error("Lỗi tại bước %s: %s", step, error, exc_info=True)
            raise RpcError("IMPORT_STEP_FAILED", str(error), step=step)

        inserted_note = ""
        if self.inserted_rows:
            inserted_note = (
                f"Đã chèn {len(self.inserted_rows)} dòng mới: "
                f"{', '.join(size for size, _ in self.inserted_rows)}\n"
            )

        columns_note = ""
        if self.inserted_columns:
            columns_note = f"Đã chèn {self.inserted_columns} cột thùng mới\n"

        logger.info(
            "Import PDF thành công: PO=%s, Color=%s, %s sizes",
            self.po, self.color, len(self.size_quantities),
        )

        return {
            "written_count": self.written_count,
            "hidden_count": self.hidden_count,
            "inserted": [[size, row] for size, row in self.inserted_rows],
            "inserted_columns": self.inserted_columns,
            "status": (
                f"Import thành công: PO={self.po}, Color={self.color}, "
                f"{len(self.size_quantities)} sizes"
            ),
            "message": (
                f"Đã import PO từ PDF:\n\n"
                f"PO: {self.po}\n"
                f"Color: {self.color}\n"
                f"Sizes: {len(self.size_quantities)}\n"
                f"Total Qty: {sum(self.size_quantities.values()):,}\n"
                f"{inserted_note}"
                f"{columns_note}"
                f"Đã ghi {self.written_count} cells vào Excel\n"
                f"Đã ẩn {self.hidden_count} dòng"
            ),
        }
