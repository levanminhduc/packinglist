from typing import Any, Callable, Dict, List, Optional

from backend import quantity_service
from backend.pdf_service import FIRST_WRITE_STEP, PdfImportSession
from excel_automation.quantity.box_column_planner import count_box_columns, plan_box_columns
from excel_automation.quantity.carton_allocation_calculator import CartonAllocationCalculator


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


class PdfCommands:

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
