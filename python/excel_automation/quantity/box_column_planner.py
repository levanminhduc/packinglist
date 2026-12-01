from dataclasses import dataclass
from typing import List
import logging

from excel_automation.quantity.carton_allocation_calculator import AllocationResult
from excel_automation.sheet_utils import get_size_sort_key
from excel_automation.template_layout import DEFAULT_BOX_START_COLUMN

logger = logging.getLogger(__name__)


@dataclass
class ColumnAssignment:
    size: str
    column: int
    quantity: int
    box_start: int
    box_end: int
    is_combined: bool = False


def plan_box_columns(
    allocation_result: AllocationResult,
    selected_sizes: List[str],
    start_column: int = DEFAULT_BOX_START_COLUMN
) -> List[ColumnAssignment]:
    assignments: List[ColumnAssignment] = []
    current_box = 1
    current_column = start_column

    for size in sorted(selected_sizes, key=get_size_sort_key):
        alloc = allocation_result.allocations.get(size)

        if alloc is None or alloc.full_boxes <= 0:
            continue

        box_end = current_box + alloc.full_boxes - 1
        assignments.append(ColumnAssignment(
            size=size,
            column=current_column,
            quantity=alloc.full_qty,
            box_start=current_box,
            box_end=box_end
        ))
        current_box = box_end + 1
        current_column += 1

    for carton in allocation_result.combined_cartons:
        for size in carton.sizes:
            assignments.append(ColumnAssignment(
                size=size,
                column=current_column,
                quantity=carton.quantities[size],
                box_start=current_box,
                box_end=current_box,
                is_combined=True
            ))
        current_box += 1
        current_column += 1

    return assignments


def count_box_columns(assignments: List[ColumnAssignment]) -> int:
    return len({assignment.column for assignment in assignments})
