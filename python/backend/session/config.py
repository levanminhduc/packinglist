from typing import Any, Dict

from backend.errors import RpcError


class ConfigCommands:

    def get_dialog_geometry(self, params: Dict[str, Any]) -> Dict[str, Any]:
        width, height, x, y = self._dialog_config.get_dialog_geometry(params["dialog_name"])
        return {"width": width, "height": height, "x": x, "y": y}

    def save_dialog_geometry(self, params: Dict[str, Any]) -> Dict[str, Any]:
        with self.domain_errors():
            self._dialog_config.save_dialog_geometry(
                params["dialog_name"],
                int(params["width"]),
                int(params["height"]),
                int(params["x"]),
                int(params["y"]),
            )
        return {"saved": True}

    def get_last_dir(self, params: Dict[str, Any]) -> Dict[str, Any]:
        return {"path": self._dialog_config.get_last_dir(params["kind"])}

    def save_last_dir(self, params: Dict[str, Any]) -> Dict[str, Any]:
        with self.domain_errors():
            self._dialog_config.save_last_dir(params["kind"], params["path"])
        return {"saved": True}

    def get_config(self, params: Dict[str, Any]) -> Dict[str, Any]:
        return {
            "size_filter": {
                "column": self.config.get_column(),
                "start_row": self.config.get_start_row(),
                "end_row": self.config.get_end_row(),
                "sheet_name": self.config.get_sheet_name(),
            },
        }

    def set_config(self, params: Dict[str, Any]) -> Dict[str, Any]:
        section = params["section"]
        if section != "size_filter":
            raise RpcError("UNKNOWN_CONFIG", f"Không có nhóm cấu hình '{section}'")

        setters = {
            "column": self.config.set_column,
            "start_row": self.config.set_start_row,
            "end_row": self.config.set_end_row,
            "sheet_name": self.config.set_sheet_name,
        }

        with self.domain_errors():
            for key, value in params["values"].items():
                if key not in setters:
                    raise RpcError("UNKNOWN_CONFIG", f"Không có mục cấu hình '{key}'")
                setters[key](value)

        return self.get_config({})
