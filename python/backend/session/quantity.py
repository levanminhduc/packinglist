from typing import Any, Dict

from backend import quantity_service
from excel_automation.quantity.carton_allocation_calculator import CartonAllocationCalculator


class QuantityCommands:

    def read_current_quantities(self, params: Dict[str, Any]) -> Dict[str, Any]:
        manager = self.manager
        display_manager = self._display_manager()
        with self.domain_errors():
            current = display_manager.get_current_quantities(
                manager.worksheet,
                params["selected_sizes"],
                self.config.get_column(),
                column_map=self.size_column_map or None,
            )
        return {"quantities": current}

    def validate_quantities(self, params: Dict[str, Any]) -> Dict[str, Any]:
        invalid = quantity_service.validate_quantities(params["raw_quantities"])
        return {"error": invalid}

    def read_items_per_box(self, params: Dict[str, Any]) -> Dict[str, Any]:
        manager = self.manager
        return {"items_per_box": quantity_service.read_items_per_box(manager.worksheet)}

    def read_total_qty(self, params: Dict[str, Any]) -> Dict[str, Any]:
        manager = self.manager
        return {"total_qty": quantity_service.read_total_qty(manager.worksheet)}

    def compute_summary(self, params: Dict[str, Any]) -> Dict[str, Any]:
        quantities = quantity_service.parse_quantities(params["raw_quantities"])
        return quantity_service.compute_box_summary(quantities, params.get("items_per_box"))

    def allocate(self, params: Dict[str, Any]) -> Dict[str, Any]:
        items_per_box = params.get("items_per_box")
        quantities = quantity_service.parse_quantities(params["raw_quantities"])
        with self.domain_errors():
            self.allocation_result = (
                CartonAllocationCalculator(items_per_box).get_full_result(quantities)
                if items_per_box and quantities
                else None
            )
        self.items_per_box = items_per_box
        return quantity_service.compute_box_summary(quantities, items_per_box)

    def write_quantities(self, params: Dict[str, Any]) -> Dict[str, Any]:
        manager = self.manager
        with self.bulk():
            return quantity_service.write_quantities(
                excel_app=manager.excel_app,
                worksheet=manager.worksheet,
                display_manager=self._display_manager(),
                column=self.config.get_column(),
                selected_sizes=params["selected_sizes"],
                raw_quantities=params["raw_quantities"],
                allocation_result=self.allocation_result,
                items_per_box=self.items_per_box,
                size_column_map=self.size_column_map,
                size_column_scan_ok=self.size_column_scan_ok,
            )

    def auto_save_quantities(self, params: Dict[str, Any]) -> Dict[str, Any]:
        manager = self.manager
        with self.bulk():
            return quantity_service.auto_save_quantities(
                excel_app=manager.excel_app,
                worksheet=manager.worksheet,
                display_manager=self._display_manager(),
                column=self.config.get_column(),
                selected_sizes=params["selected_sizes"],
                raw_quantities=params["raw_quantities"],
                allocation_result=self.allocation_result,
                items_per_box=self.items_per_box,
                size_column_map=self.size_column_map,
                size_column_scan_ok=self.size_column_scan_ok,
            )

    def write_dialog_quantities(self, params: Dict[str, Any]) -> Dict[str, Any]:
        manager = self.manager
        with self.bulk():
            return quantity_service.write_dialog_quantities(
                excel_app=manager.excel_app,
                worksheet=manager.worksheet,
                display_manager=self._display_manager(),
                column=self.config.get_column(),
                selected_sizes=params["selected_sizes"],
                quantities=params["quantities"],
                current_quantities=params.get("current_quantities"),
                allocation_result=self.allocation_result,
                items_per_box=self.items_per_box,
                size_column_map=self.size_column_map,
                size_column_scan_ok=self.size_column_scan_ok,
            )
