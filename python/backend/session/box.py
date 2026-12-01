from typing import Any, Callable, Dict, Optional

from backend import quantity_service
from backend.box_service import BoxExportSession


class BoxCommands:

    def read_box_ranges(self, params: Dict[str, Any]) -> Dict[str, Any]:
        manager = self.manager
        export_manager = self._export_manager_factory(self.config)
        with self.domain_errors():
            ranges = export_manager.step_read_box_ranges(
                manager.worksheet, params["selected_sizes"]
            )
        return {"box_ranges": {size: list(rows) for size, rows in ranges.items()}}

    def export_box_list(
        self,
        params: Dict[str, Any],
        progress: Optional[Callable[[int, int, str], None]] = None,
    ) -> Dict[str, Any]:
        manager = self.manager
        start_from = int(params.get("start_from", 0))

        if start_from == 0 or self._box_export is None:
            self._box_export = BoxExportSession(
                manager=self._export_manager_factory(self.config),
                excel_app=manager.excel_app,
                workbook=manager.workbook,
                worksheet=manager.worksheet,
                selected_sizes=params["selected_sizes"],
                items_per_box=quantity_service.read_items_per_box(manager.worksheet),
            )

        return self._box_export.run(start_from=start_from, progress=progress)
