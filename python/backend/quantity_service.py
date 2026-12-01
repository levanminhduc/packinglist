import logging
import re
from dataclasses import dataclass
from typing import Any, Callable, Dict, List, Optional

from excel_automation.quantity.carton_allocation_calculator import CartonAllocationCalculator
from excel_automation.template_layout import ITEMS_PER_BOX_COLUMN, ITEMS_PER_BOX_ROW

logger = logging.getLogger(__name__)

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


def parse_quantities(raw_quantities: Dict[str, str]) -> Dict[str, int]:
    quantities: Dict[str, int] = {}
    for size, raw in raw_quantities.items():
        value = (raw or "").strip()
        if value.isdigit() and int(value) > 0:
            quantities[size] = int(value)
    return quantities


def build_allocation(quantities: Dict[str, int], items_per_box: Optional[int]) -> Any:
    if not items_per_box or not quantities:
        return None
    return CartonAllocationCalculator(items_per_box).get_full_result(quantities)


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

    result = build_allocation(quantities, items_per_box)
    if result is None:
        return summary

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


AUTO_SAVE_LAYOUT_MESSAGE = (
    "Chưa đọc được layout sheet - bỏ qua tự động lưu, hãy bấm 🔄 Refresh Số Liệu"
)

ClearBlock = Callable[[], int]


@dataclass(frozen=True)
class WriteTarget:
    excel_app: Any
    worksheet: Any
    display_manager: Any
    size_column: str


def blank_sizes(selected_sizes: List[str], raw_quantities: Dict[str, str]) -> List[str]:
    return [
        size for size in selected_sizes
        if not (raw_quantities.get(size) or "").strip()
    ]


def _has_single_column(size: str, size_column_map: Dict[str, Any]) -> bool:
    columns = size_column_map.get(size)
    return bool(columns) and len(columns) == 1


def _write_plain(
    target: WriteTarget,
    selected_sizes: List[str],
    quantities: Dict[str, Optional[int]],
    size_column_map: Optional[Dict[str, Any]],
) -> Dict[str, Any]:
    written_count = target.display_manager.write_quantities_to_excel(
        target.excel_app,
        target.worksheet,
        selected_sizes,
        quantities,
        target.size_column,
        column_map=size_column_map or None,
    )
    return {
        "written_count": written_count,
        "skipped_sizes": list(target.display_manager.last_skipped_sizes),
    }


def _write_allocated(
    target: WriteTarget,
    selected_sizes: List[str],
    allocation: Any,
    clear_block: Optional[ClearBlock],
) -> Dict[str, Any]:
    if clear_block is not None:
        clear_block()
    written_count, _ = target.display_manager.write_allocated_quantities_to_excel(
        target.excel_app,
        target.worksheet,
        allocation,
        selected_sizes,
        target.size_column,
    )
    return {"written_count": written_count, "skipped_sizes": []}


def auto_save_quantities(
    target: WriteTarget,
    selected_sizes: List[str],
    raw_quantities: Dict[str, str],
    items_per_box: Optional[int] = None,
    size_column_map: Optional[Dict[str, Any]] = None,
    size_column_scan_ok: bool = True,
    clear_block: Optional[ClearBlock] = None,
) -> Dict[str, Any]:
    column_map = size_column_map or {}
    quantities = parse_quantities(raw_quantities)
    blanks = blank_sizes(selected_sizes, raw_quantities)
    clearable = [size for size in blanks if _has_single_column(size, column_map)]

    if not selected_sizes or not (quantities or clearable):
        return {"saved": False, "status": None}

    if not size_column_scan_ok:
        logger.warning("Bỏ qua auto-save vì chưa đọc được layout sheet")
        return {"saved": False, "status": AUTO_SAVE_LAYOUT_MESSAGE}

    allocation = None if column_map else build_allocation(quantities, items_per_box)
    if allocation is not None:
        outcome = _write_allocated(target, selected_sizes, allocation, clear_block)
    else:
        requested: Dict[str, Optional[int]] = {**quantities, **{size: None for size in blanks}}
        outcome = _write_plain(target, selected_sizes, requested, column_map)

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
    target: WriteTarget,
    size_quantities: Dict[str, int],
    available_sizes: List[str],
    allocation: Any = None,
    clear_block: Optional[ClearBlock] = None,
) -> Dict[str, Any]:
    selected_sizes = [size for size in size_quantities if size in available_sizes]

    if allocation is not None:
        outcome = _write_allocated(target, selected_sizes, allocation, clear_block)
    else:
        if clear_block is not None:
            clear_block()
        outcome = _write_plain(target, selected_sizes, dict(size_quantities), None)

    return {"written_count": outcome["written_count"], "selected_sizes": selected_sizes}
