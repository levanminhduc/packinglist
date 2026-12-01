from typing import Any, Dict

from backend.errors import RpcError


class PoColorCommands:

    def get_current_po(self, params: Dict[str, Any]) -> Dict[str, Any]:
        manager = self.manager
        with self.domain_errors():
            return {"po": self._po_manager_factory(self.config).get_current_po(manager.worksheet)}

    def validate_po(self, params: Dict[str, Any]) -> Dict[str, Any]:
        is_valid, message = self._po_manager_factory(self.config).validate_po(params["po"])
        return {"valid": is_valid, "message": message}

    def update_po(self, params: Dict[str, Any]) -> Dict[str, Any]:
        po_manager = self._po_manager_factory(self.config)
        is_valid, message = po_manager.validate_po(params["po"])
        if not is_valid:
            raise RpcError("INVALID_PO", message)

        manager = self.manager
        with self.bulk(), self.domain_errors():
            updated_count = po_manager.update_po_bulk(manager.worksheet, params["po"])
        return {"updated_count": updated_count, "po": params["po"]}

    def get_current_color(self, params: Dict[str, Any]) -> Dict[str, Any]:
        manager = self.manager
        with self.domain_errors():
            color_manager = self._color_manager_factory(self.config)
            return {"color": color_manager.get_current_color_code(manager.worksheet)}

    def validate_color(self, params: Dict[str, Any]) -> Dict[str, Any]:
        color_manager = self._color_manager_factory(self.config)
        is_valid, message = color_manager.validate_color_code(params["color"])
        return {"valid": is_valid, "message": message}

    def update_color(self, params: Dict[str, Any]) -> Dict[str, Any]:
        color_manager = self._color_manager_factory(self.config)
        is_valid, message = color_manager.validate_color_code(params["color"])
        if not is_valid:
            raise RpcError("INVALID_COLOR", message)

        manager = self.manager
        with self.bulk(), self.domain_errors():
            updated_count = color_manager.update_color_code_bulk(
                manager.worksheet, params["color"]
            )
        return {"updated_count": updated_count, "color": params["color"]}
