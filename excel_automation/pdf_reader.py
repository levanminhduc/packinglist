"""
PDF Reader compatibility module.

The shared extraction logic lives in `excel_automation.pdf_text_extractor`.
This module keeps the previous public API stable for UI code and tests.
"""

from typing import Callable, Optional

from excel_automation.pdf_text_extractor import (
    check_ocr_available,
    extract_page_text,
    extract_pdf_text,
    is_scanned_page,
)


def extract_text_from_pdf(
    file_path: str,
    on_progress: Optional[Callable] = None,
) -> str:
    return extract_pdf_text(file_path, on_progress=on_progress)
