from typing import Any, Dict

from backend.errors import RpcError


class ConfigCommands:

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

        merged = dict(self.get_config({})["size_filter"])
        for key, value in params["values"].items():
            if key not in merged:
                raise RpcError("UNKNOWN_CONFIG", f"Không có mục cấu hình '{key}'")
            merged[key] = value

        with self.domain_errors():
            self.config.update_config(**merged)

        return self.get_config({})
