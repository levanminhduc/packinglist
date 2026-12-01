from typing import Any, Dict

from backend import quantity_service


class QuantityCommands:

    def read_items_per_box(self, params: Dict[str, Any]) -> Dict[str, Any]:
        manager = self.manager
        return {"items_per_box": quantity_service.read_items_per_box(manager.worksheet)}

    def allocate(self, params: Dict[str, Any]) -> Dict[str, Any]:
        items_per_box = params.get("items_per_box")
        quantities = quantity_service.parse_quantities(params["raw_quantities"])
        with self.domain_errors():
            summary = quantity_service.compute_box_summary(quantities, items_per_box)
        self.items_per_box = items_per_box
        return summary

    def _write_target(self) -> quantity_service.WriteTarget:
        manager = self.manager
        return quantity_service.WriteTarget(
            excel_app=manager.excel_app,
            worksheet=manager.worksheet,
            display_manager=self._display_manager(),
            size_column=self.config.get_column(),
        )

    def _items_per_box_for_write(self) -> Any:
        if self.size_column_map:
            return None
        return self.items_per_box or quantity_service.read_items_per_box(self.manager.worksheet)

    def auto_save_quantities(self, params: Dict[str, Any]) -> Dict[str, Any]:
        manager = self.manager
        with self.bulk(), self.domain_errors():
            return quantity_service.auto_save_quantities(
                self._write_target(),
                selected_sizes=params["selected_sizes"],
                raw_quantities=params["raw_quantities"],
                items_per_box=self._items_per_box_for_write(),
                size_column_map=self.size_column_map,
                size_column_scan_ok=self.size_column_scan_ok,
                clear_block=manager.clear_quantity_columns,
            )
