import logging
import math
import re
from typing import Any, Dict, List, Optional

from backend.errors import RpcError
from excel_automation.quantity.carton_allocation_calculator import CartonAllocationCalculator
from excel_automation.template_layout import ITEMS_PER_BOX_COLUMN, ITEMS_PER_BOX_ROW

logger = logging.getLogger(__name__)

TOTAL_QTY_ROWS = (15, 16)
TOTAL_QTY_LABELS = ("Tot QTY", "Total QTY")

DIVISOR_PATTERN = re.compile(r'/\s*(\d+)\s*$')


def read_items_per_box(worksheet: Any) -> Optional[int]:
    try:
        formula = worksheet.Cells(ITEMS_PER_BOX_ROW, ITEMS_PER_BOX_COLUMN).Formula

        if not formula or not isinstance(formula, str):
            logger.warning("Ô G18 không chứa công thức")
            return None

        match = DIVISOR_PATTERN.search(formula)
        if not match:
            logger.warning("Không parse được số chia từ công thức G18: %s", formula)
            return None

        divisor = int(match.group(1))
        logger.info("Extract được items per box từ công thức G18: %s", divisor)
        return divisor

    except Exception as error:
        logger.warning("Không thể đọc items_per_box từ G18: %s", error)
        return None


def _read_row_values(worksheet: Any, row: int, last_column: int) -> tuple:
    raw = worksheet.Range(
        worksheet.Cells(row, 1),
        worksheet.Cells(row, last_column)
    ).Value
    if raw is None:
        return ()
    if not isinstance(raw, tuple):
        return (raw,)
    first = raw[0]
    return first if isinstance(first, tuple) else raw


def read_total_qty(worksheet: Any) -> Optional[int]:
    try:
        used_range = worksheet.UsedRange
        last_column = used_range.Column + used_range.Columns.Count - 1

        for row in TOTAL_QTY_ROWS:
            values = _read_row_values(worksheet, row, last_column)
            if not values:
                continue

            has_label = any(
                isinstance(value, str) and any(label in value for label in TOTAL_QTY_LABELS)
                for value in values
            )
            if not has_label:
                continue

            total_value = values[last_column - 1] if len(values) >= last_column else None
            if total_value is None:
                continue
            try:
                total_qty = int(total_value)
            except (ValueError, TypeError):
                logger.warning("Giá trị Tot QTY không hợp lệ ở hàng %s: %s", row, total_value)
                continue

            logger.info("Đọc được Tot QTY từ hàng %s: %s", row, total_qty)
            return total_qty

        logger.warning("Không tìm thấy Tot QTY trong hàng 15/16")
        return None

    except Exception as error:
        logger.error("Lỗi khi đọc Tot QTY từ Excel: %s", error, exc_info=True)
        return None


MIN_QUANTITY = 1
MAX_QUANTITY = 5000


def validate_quantities(raw_quantities: Dict[str, str]) -> Optional[Dict[str, str]]:
    for size, raw in raw_quantities.items():
        value = (raw or "").strip()
        if value == "":
            continue

        try:
            quantity = int(value)
        except ValueError:
            return {
                "size": size,
                "code": "NOT_A_NUMBER",
                "message": f"Size {size}: Số lượng phải là số nguyên!\n\nGiá trị nhập: '{value}'",
            }

        if quantity < MIN_QUANTITY or quantity > MAX_QUANTITY:
            return {
                "size": size,
                "code": "OUT_OF_RANGE",
                "message": (
                    f"Size {size}: Số lượng phải từ {MIN_QUANTITY} đến {MAX_QUANTITY}!"
                    f"\n\nGiá trị nhập: {quantity}"
                ),
            }

    return None


def parse_quantities(raw_quantities: Dict[str, str]) -> Dict[str, int]:
    quantities: Dict[str, int] = {}
    for size, raw in raw_quantities.items():
        value = (raw or "").strip()
        if value.isdigit() and int(value) > 0:
            quantities[size] = int(value)
    return quantities


def compute_box_count(quantities: Dict[str, int], items_per_box: Optional[int]) -> int:
    if not items_per_box:
        return 0
    return math.ceil(sum(quantities.values()) / items_per_box)


def compute_box_summary(
    quantities: Dict[str, int],
    items_per_box: Optional[int],
) -> Dict[str, Any]:
    total_qty = sum(quantities.values())
    summary: Dict[str, Any] = {
        "total_qty": total_qty,
        "items_per_box": items_per_box or None,
        "total_boxes": 0,
        "full_boxes": 0,
        "combined_boxes": 0,
        "allocations": [],
        "combined_cartons": [],
    }

    if not items_per_box or not quantities:
        return summary

    result = CartonAllocationCalculator(items_per_box).get_full_result(quantities)

    summary["total_boxes"] = result.total_boxes
    summary["full_boxes"] = result.total_full_boxes
    summary["combined_boxes"] = result.total_combined_boxes
    summary["allocations"] = [
        {
            "size": alloc.size,
            "total_pcs": alloc.total_pcs,
            "full_boxes": alloc.full_boxes,
            "full_qty": alloc.full_qty,
            "remainder": alloc.remainder,
        }
        for alloc in result.allocations.values()
    ]
    summary["combined_cartons"] = [
        {
            "sizes": list(carton.sizes),
            "quantities": dict(carton.quantities),
            "total_pcs": carton.total_pcs,
            "is_full": carton.is_full(items_per_box),
        }
        for carton in result.combined_cartons
    ]
    return summary


LAYOUT_NOT_SCANNED_MESSAGE = (
    "Chưa đọc được layout thùng của sheet này (lỗi đọc Excel).\n\n"
    "Để tránh ghi sai cột, thao tác đã bị hủy.\n"
    "Vui lòng bấm '🔄 Refresh Số Liệu' rồi thử lại."
)


def _allocation_details(result: Any) -> str:
    lines: List[str] = []
    for size, alloc in result.allocations.items():
        if alloc.remainder > 0:
            lines.append(
                f"  {size}: {alloc.total_pcs} pcs -> {alloc.full_boxes} thùng + {alloc.remainder} dư"
            )
        else:
            lines.append(f"  {size}: {alloc.total_pcs} pcs -> {alloc.full_boxes} thùng")

    if result.combined_cartons:
        lines.append("\nThùng ghép:")
        for index, carton in enumerate(result.combined_cartons, 1):
            detail = ' + '.join([f'{s}({q})' for s, q in carton.quantities.items()])
            lines.append(f"  Thùng {index}: {detail} = {carton.total_pcs} pcs")

    return "\n".join(lines)


def check_write_preconditions(
    selected_sizes: List[str],
    raw_quantities: Dict[str, str],
    size_column_scan_ok: bool = True,
) -> Optional[Dict[str, str]]:
    if not selected_sizes:
        return {
            "code": "NO_SIZE_SELECTED",
            "message": "Vui lòng chọn ít nhất một size để ghi số lượng!",
        }

    invalid = validate_quantities(raw_quantities)
    if invalid is not None:
        return invalid

    if not select_quantities(selected_sizes, raw_quantities):
        return {
            "code": "NO_QUANTITY_ENTERED",
            "message": "Vui lòng nhập số lượng cho ít nhất một size!",
        }

    if not size_column_scan_ok:
        return {"code": "LAYOUT_NOT_SCANNED", "message": LAYOUT_NOT_SCANNED_MESSAGE}

    return None


def select_quantities(
    selected_sizes: List[str],
    raw_quantities: Dict[str, str],
) -> Dict[str, int]:
    return parse_quantities({size: raw_quantities.get(size, "") for size in selected_sizes})


def perform_write(
    excel_app: Any,
    worksheet: Any,
    display_manager: Any,
    column: str,
    selected_sizes: List[str],
    size_quantities: Dict[str, int],
    allocation_result: Any = None,
    items_per_box: Optional[int] = None,
    size_column_map: Optional[Dict[str, int]] = None,
    read_current: bool = True,
    current_quantities: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    column_map = size_column_map or None
    use_allocation = bool(allocation_result and items_per_box and not size_column_map)

    if current_quantities is None:
        current_quantities = {}
        if read_current:
            current_quantities = display_manager.get_current_quantities(
                worksheet,
                selected_sizes,
                column,
                column_map=column_map,
            )

    if use_allocation:
        written_count, columns_used = display_manager.write_allocated_quantities_to_excel(
            excel_app,
            worksheet,
            allocation_result,
            selected_sizes,
            column,
        )
        logger.info(
            "Đã ghi %s cells, %s thùng thành công", written_count, allocation_result.total_boxes
        )
        return {
            "mode": "allocated",
            "written_count": written_count,
            "columns_used": columns_used,
            "skipped_sizes": [],
        }

    written_count = display_manager.write_quantities_to_excel(
        excel_app,
        worksheet,
        selected_sizes,
        size_quantities,
        current_quantities,
        column,
        column_map=column_map,
    )
    logger.info("Đã ghi %s cells số lượng thành công", written_count)
    return {
        "mode": "plain",
        "written_count": written_count,
        "columns_used": None,
        "skipped_sizes": list(display_manager.last_skipped_sizes),
    }


def render_write_message(
    outcome: Dict[str, Any],
    size_quantities: Dict[str, Any],
    allocation_result: Any = None,
    size_column_map: Optional[Dict[str, int]] = None,
) -> Dict[str, str]:
    written_count = outcome["written_count"]

    if outcome["mode"] == "allocated":
        breakdown = (
            f"{allocation_result.total_boxes} thùng "
            f"({allocation_result.total_full_boxes} nguyên "
            f"+ {allocation_result.total_combined_boxes} ghép)"
        )
        return {
            "message": (
                f"Đã ghi {written_count} cells, {outcome['columns_used']} cột!\n"
                f"Tổng: {breakdown}\n\n"
                f"Chi tiết:\n{_allocation_details(allocation_result)}"
            ),
            "status": f"Đã ghi {breakdown}",
        }

    details = "\n".join([
        f"  Size {size}: {qty if qty is not None else 'Đã xóa'} pcs"
        for size, qty in size_quantities.items()
    ])

    skipped_sizes = outcome["skipped_sizes"]
    skipped_note = ""
    if skipped_sizes:
        skipped_note = (
            f"\n\n⚠ CHƯA GHI được {len(skipped_sizes)} size: "
            f"{', '.join(skipped_sizes)}\n"
            f"Các size này không có cột thùng riêng trong sheet.\n"
            f"Hãy thêm cột thùng trong Excel rồi bấm "
            f"'🔄 Refresh Số Liệu', hoặc nhập trực tiếp trong Excel."
        )

    stale_note = ""
    if size_column_map and written_count > 0:
        stale_note = (
            "\n\n⚠ Số lượng đã ghi vào các cột sẵn có. "
            "Dòng 15/16 (From/To Ctn) KHÔNG được cập nhật lại, "
            "nên số thùng có thể không còn khớp. "
            "Vui lòng kiểm tra lại From/To Ctn trước khi xuất Box List."
        )

    status = f"Đã ghi {written_count} cells số lượng"
    if skipped_sizes:
        status += f" - Bỏ qua {len(skipped_sizes)} size: {', '.join(skipped_sizes)}"

    return {
        "message": (
            f"Đã ghi {written_count} cells số lượng vào Excel!\n\n"
            f"Chi tiết:\n{details}"
            f"{skipped_note}"
            f"{stale_note}"
        ),
        "status": status,
    }


AUTO_SAVE_LAYOUT_MESSAGE = (
    "Chưa đọc được layout sheet - bỏ qua tự động lưu, hãy bấm 🔄 Refresh Số Liệu"
)


def auto_save_quantities(
    excel_app: Any,
    worksheet: Any,
    display_manager: Any,
    column: str,
    selected_sizes: List[str],
    raw_quantities: Dict[str, str],
    allocation_result: Any = None,
    items_per_box: Optional[int] = None,
    size_column_map: Optional[Dict[str, int]] = None,
    size_column_scan_ok: bool = True,
) -> Dict[str, Any]:
    size_quantities = parse_quantities(raw_quantities)
    if not size_quantities or not selected_sizes:
        return {"saved": False, "status": None}

    if not size_column_scan_ok:
        logger.warning("Bỏ qua auto-save vì chưa đọc được layout sheet")
        return {"saved": False, "status": AUTO_SAVE_LAYOUT_MESSAGE}

    outcome = perform_write(
        excel_app,
        worksheet,
        display_manager,
        column,
        selected_sizes,
        size_quantities,
        allocation_result=allocation_result,
        items_per_box=items_per_box,
        size_column_map=size_column_map,
    )

    skipped_sizes = outcome["skipped_sizes"]
    skipped_note = ""
    if skipped_sizes:
        skipped_note = f" - Bỏ qua {len(skipped_sizes)} size: {', '.join(skipped_sizes)}"

    return {
        "saved": True,
        "written_count": outcome["written_count"],
        "status": f"✓ Đã tự động lưu {outcome['written_count']} cells vào Excel{skipped_note}",
    }


def write_imported_quantities(
    excel_app: Any,
    worksheet: Any,
    display_manager: Any,
    column: str,
    size_quantities: Dict[str, int],
    available_sizes: List[str],
    allocation_result: Any = None,
    items_per_box: Optional[int] = None,
) -> Dict[str, Any]:
    selected_sizes = [size for size in size_quantities if size in available_sizes]
    use_allocation = bool(allocation_result and items_per_box)

    outcome = perform_write(
        excel_app,
        worksheet,
        display_manager,
        column,
        selected_sizes,
        size_quantities,
        allocation_result=allocation_result,
        items_per_box=items_per_box,
        size_column_map=None,
        read_current=not use_allocation,
    )

    return {"written_count": outcome["written_count"], "selected_sizes": selected_sizes}


def write_dialog_quantities(
    excel_app: Any,
    worksheet: Any,
    display_manager: Any,
    column: str,
    selected_sizes: List[str],
    quantities: Dict[str, Optional[int]],
    current_quantities: Optional[Dict[str, Any]] = None,
    allocation_result: Any = None,
    items_per_box: Optional[int] = None,
    size_column_map: Optional[Dict[str, int]] = None,
    size_column_scan_ok: bool = True,
) -> Dict[str, Any]:
    if not selected_sizes:
        raise RpcError("NO_SIZE_SELECTED", "Vui lòng chọn ít nhất một size để nhập số lượng!")

    if not size_column_scan_ok:
        raise RpcError("LAYOUT_NOT_SCANNED", LAYOUT_NOT_SCANNED_MESSAGE)

    outcome = perform_write(
        excel_app,
        worksheet,
        display_manager,
        column,
        selected_sizes,
        quantities,
        allocation_result=allocation_result,
        items_per_box=items_per_box,
        size_column_map=size_column_map,
        current_quantities=current_quantities,
    )

    return {
        **outcome,
        **render_write_message(
            outcome,
            quantities,
            allocation_result=allocation_result,
            size_column_map=size_column_map,
        ),
    }


def write_quantities(
    excel_app: Any,
    worksheet: Any,
    display_manager: Any,
    column: str,
    selected_sizes: List[str],
    raw_quantities: Dict[str, str],
    allocation_result: Any = None,
    items_per_box: Optional[int] = None,
    size_column_map: Optional[Dict[str, int]] = None,
    size_column_scan_ok: bool = True,
) -> Dict[str, Any]:
    refusal = check_write_preconditions(selected_sizes, raw_quantities, size_column_scan_ok)
    if refusal is not None:
        raise RpcError(refusal["code"], refusal["message"])

    size_quantities = select_quantities(selected_sizes, raw_quantities)

    outcome = perform_write(
        excel_app,
        worksheet,
        display_manager,
        column,
        selected_sizes,
        size_quantities,
        allocation_result=allocation_result,
        items_per_box=items_per_box,
        size_column_map=size_column_map,
    )

    return {
        **outcome,
        **render_write_message(
            outcome,
            size_quantities,
            allocation_result=allocation_result,
            size_column_map=size_column_map,
        ),
    }
