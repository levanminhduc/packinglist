from pathlib import Path
from typing import Any, Callable, Dict, List, Optional

from backend import pdf_style_check, quantity_service
from backend.errors import RpcError
from backend.pdf_batch_service import PdfBatchRunner, check_batch_request
from backend.pdf_service import FIRST_WRITE_STEP, PdfImportSession
from excel_automation.quantity.box_column_planner import count_box_columns, plan_box_columns


class _SessionSheetOps:

    def __init__(self, session: "ExcelSession"):
        self._session = session
        self.allocation: Any = None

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
        self.allocation = quantity_service.build_allocation(size_quantities, items_per_box)
        return items_per_box

    def ensure_box_columns(self, selected_sizes: List[str]) -> int:
        if self.allocation is None:
            return 0

        required = count_box_columns(plan_box_columns(self.allocation, selected_sizes))
        if required <= 0:
            return 0

        return self._session.manager.ensure_box_columns(required)

    def write_quantities(
        self, size_quantities: Dict[str, int], available_sizes: List[str]
    ) -> int:
        session = self._session
        manager = session.manager
        session.size_column_map = {}
        session.size_column_scan_ok = True
        outcome = quantity_service.write_imported_quantities(
            quantity_service.WriteTarget(
                excel_app=manager.excel_app,
                worksheet=manager.worksheet,
                display_manager=session._display_manager(),
                size_column=session.config.get_column(),
            ),
            size_quantities=size_quantities,
            available_sizes=available_sizes,
            allocation=self.allocation,
            clear_block=manager.clear_quantity_columns,
        )
        return outcome["written_count"]

    def hide_rows(self, selected_sizes: List[str]) -> int:
        return self._session.manager.hide_rows_realtime(selected_sizes)


class PdfCommands:

    def parse_pdf(self, params: Dict[str, Any]) -> Dict[str, Any]:
        with self.domain_errors():
            data = self._pdf_parser.parse(params["path"])
        style_code = getattr(data, "style_code", "") or ""
        workbook_path = pdf_style_check.open_workbook_path(self)
        workbook_style = pdf_style_check.file_style_code(workbook_path)
        mismatch = pdf_style_check.is_style_mismatch(style_code, workbook_style)
        if mismatch and not params.get("allow_style_mismatch", False):
            raise RpcError(
                "STYLE_MISMATCH",
                pdf_style_check.build_style_mismatch_message(
                    Path(params["path"]).name, style_code, Path(workbook_path).name, workbook_style
                ),
            )
        return {
            "raw_po": data.raw_po,
            "po_number": data.po_number,
            "color_code": data.color_code,
            "size_quantities": dict(data.size_quantities),
            "total_quantity": data.total_quantity,
            "source_file": data.source_file,
            "ordertotal_from_pdf": data.ordertotal_from_pdf,
            "quantity_mismatch": data.quantity_mismatch,
            "style_code": style_code,
            "workbook_style": workbook_style,
            "style_mismatch": mismatch,
        }

    def check_batch(self, params: Dict[str, Any]) -> Dict[str, Any]:
        return pdf_style_check.check_batch(self, list(params.get("paths") or []))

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

    def import_batch(
        self,
        params: Dict[str, Any],
        progress: Optional[Callable[[int, int, str], None]] = None,
    ) -> Dict[str, Any]:
        paths = list(params.get("paths") or [])
        source_sheet = params.get("source_sheet") or ""
        style_mismatch = params.get("style_mismatch") or "skip"
        check_batch_request(self, paths, source_sheet, style_mismatch)
        runner = PdfBatchRunner(self, paths, source_sheet, progress, style_mismatch)
        try:
            result = runner.run()
        finally:
            self._reset_after_batch()
        if runner.created:
            self._remember_copy_source(self.manager.current_file, source_sheet)
        return result

    def _reset_after_batch(self) -> None:
        self.size_column_map = {}
        self.size_column_scan_ok = True
        self._box_export = None
        self._pdf_import = None
