from typing import Any, Dict, List

from backend.size_service import load_size_layout


class SizeCommands:

    def scan_sizes(self, params: Dict[str, Any]) -> Dict[str, Any]:
        manager = self.manager
        with self.domain_errors():
            return {
                "sizes": manager.scan_sizes(),
                "end_row": manager.detect_end_row(),
            }

    def _load_layout(self, worksheet: Any, available_sizes: List[str]) -> Dict[str, Any]:
        return load_size_layout(
            worksheet=worksheet,
            column=self.config.get_column(),
            start_row=self.config.get_start_row(),
            end_row=self.manager.detect_end_row(),
            available_sizes=available_sizes,
        )

    def get_column_map(self, params: Dict[str, Any]) -> Dict[str, Any]:
        manager = self.manager
        layout = self._load_layout(manager.worksheet, params.get("available_sizes", []))
        self.size_column_map = layout["column_map"]
        self.size_column_scan_ok = layout["scan_ok"]
        return layout

    def hide_rows(self, params: Dict[str, Any]) -> Dict[str, Any]:
        manager = self.manager
        with self.bulk(), self.domain_errors():
            hidden_count = manager.hide_rows_realtime(params["selected_sizes"])
        return {"hidden_count": hidden_count}

    def show_all(self, params: Dict[str, Any]) -> Dict[str, Any]:
        manager = self.manager
        with self.bulk(), self.domain_errors():
            manager.show_all_rows()
        return {"shown": True}

    def insert_missing_rows(self, params: Dict[str, Any]) -> Dict[str, Any]:
        sizes = params.get("sizes") or []
        if not sizes:
            return {"inserted": []}

        manager = self.manager
        with self.bulk(), self.domain_errors():
            inserted = manager.insert_missing_size_rows(sizes)
        return {"inserted": [[size, row] for size, row in inserted]}

    def detect_duplicates(self, params: Dict[str, Any]) -> Dict[str, Any]:
        detector = self._detector_factory(self.manager)
        with self.domain_errors():
            return {"duplicates": detector.detect_duplicates()}

    def delete_duplicate_rows(self, params: Dict[str, Any]) -> Dict[str, Any]:
        detector = self._detector_factory(self.manager)
        with self.bulk(), self.domain_errors():
            deleted_count = detector.delete_rows(params["rows"])
        return {"deleted_count": deleted_count}
