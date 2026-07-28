"""
Excel Automation Package

Package cung cấp các công cụ để đọc, ghi và xử lý file Excel tự động.
"""

import importlib
from typing import Any

__version__ = "1.0.0"
__author__ = "Your Name"

_LAZY_EXPORTS = {
    "ExcelReader": "excel_automation.reader",
    "ExcelWriter": "excel_automation.writer",
    "ExcelProcessor": "excel_automation.processor",
    "ExcelFormatter": "excel_automation.formatter",
    "DataValidator": "excel_automation.validator",
    "ValidationResult": "excel_automation.validator",
    "ValidationError": "excel_automation.validator",
    "ValidationRule": "excel_automation.validation_rules",
    "RequiredRule": "excel_automation.validation_rules",
    "TypeRule": "excel_automation.validation_rules",
    "RangeRule": "excel_automation.validation_rules",
    "RegexRule": "excel_automation.validation_rules",
    "LengthRule": "excel_automation.validation_rules",
    "DateRule": "excel_automation.validation_rules",
    "UniqueRule": "excel_automation.validation_rules",
    "InSetRule": "excel_automation.validation_rules",
    "CustomRule": "excel_automation.validation_rules",
    "SizeFilterManager": "excel_automation.size_filter",
    "SizeFilterConfig": "excel_automation.size_filter_config",
    "ExcelCOMManager": "excel_automation.excel_com_manager",
    "DuplicateSizeDetector": "excel_automation.duplicate_size_detector",
    "get_size_sort_key": "excel_automation.utils",
    "extract_pdf_text": "excel_automation.pdf_text_extractor",
    "extract_text_from_pdf": "excel_automation.pdf_reader",
    "check_ocr_available": "excel_automation.pdf_reader",
    "is_scanned_page": "excel_automation.pdf_reader",
    "extract_page_text": "excel_automation.pdf_reader",
    "CartonAllocationCalculator": "excel_automation.carton_allocation_calculator",
    "SizeAllocation": "excel_automation.carton_allocation_calculator",
    "CombinedCarton": "excel_automation.carton_allocation_calculator",
    "AllocationResult": "excel_automation.carton_allocation_calculator",
}

__all__ = list(_LAZY_EXPORTS.keys())


def __getattr__(name: str) -> Any:
    module_name = _LAZY_EXPORTS.get(name)
    if module_name is None:
        raise AttributeError(f"module {__name__!r} has no attribute {name!r}")

    module = importlib.import_module(module_name)
    value = getattr(module, name)
    globals()[name] = value
    return value


def __dir__() -> list:
    return sorted(set(globals()) | set(__all__))
