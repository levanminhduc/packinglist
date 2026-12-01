"""
Shared PDF text extraction adapter.

LiteParse is the primary engine. The existing pdfplumber/pdf2image/
pytesseract path stays as fallback and compatibility surface.
"""

import logging
import os
import re
import shutil
from pathlib import Path
from typing import Callable, Optional

from excel_automation.config.settings import settings

logger = logging.getLogger(__name__)

MIN_TEXT_LENGTH = 10
VALID_ENGINES = {"auto", "liteparse", "pdfplumber"}
PAGE_MARKER_PATTERN = re.compile(r"^---\s*Trang\s+\d+\s*---$")


def _validate_pdf_path(file_path: str) -> Path:
    path = Path(file_path)
    if not path.exists():
        raise FileNotFoundError(f"File không tồn tại: {file_path}")
    if path.suffix.lower() != ".pdf":
        raise ValueError(f"File không phải PDF: {file_path}")
    return path


def _normalize_engine(engine: Optional[str]) -> str:
    selected = (engine or settings.PDF_TEXT_ENGINE or "auto").lower().strip()
    if selected not in VALID_ENGINES:
        raise ValueError(
            f"PDF_TEXT_ENGINE không hợp lệ: {selected}. "
            f"Chỉ hỗ trợ: {', '.join(sorted(VALID_ENGINES))}"
        )
    return selected


def _get_liteparse_class():
    from liteparse import LiteParse

    return LiteParse


def _get_tessdata_path() -> Optional[str]:
    configured = getattr(settings, "PDF_TESSDATA_PATH", "").strip()
    return configured or os.getenv("TESSDATA_PREFIX", "").strip() or None


def _has_usable_text(text: str) -> bool:
    if not text:
        return False

    for line in text.splitlines():
        stripped = line.strip()
        if stripped and not PAGE_MARKER_PATTERN.match(stripped):
            return True
    return False


def _exception_chain(exc: BaseException):
    seen = set()
    current = exc
    while current is not None and id(current) not in seen:
        seen.add(id(current))
        yield current
        current = current.__cause__ or current.__context__


def _is_password_error(exc: BaseException) -> bool:
    for current in _exception_chain(exc):
        name = type(current).__name__.lower()
        msg = str(current).lower()
        has_password_context = (
            "password" in msg
            or "encrypted" in msg
            or "mật khẩu" in msg
            or "mat khau" in msg
        )
        if (
            "password" in name
            or "incorrect" in name
            or has_password_context
        ):
            return True
    return False


def _password_error() -> RuntimeError:
    return RuntimeError(
        "File PDF được bảo vệ bằng mật khẩu (password). "
        "Vui lòng mở khóa PDF hoặc chọn file không có mật khẩu."
    )


def _page_text_from_liteparse_page(page) -> str:
    text = getattr(page, "text", None)
    if text:
        return str(text).strip()

    text_items = getattr(page, "text_items", None) or []
    parts = []
    for item in text_items:
        if isinstance(item, dict):
            value = item.get("text", "")
        else:
            value = getattr(item, "text", "")
        if value:
            parts.append(str(value))
    return "\n".join(parts).strip()


def _with_page_markers(page_texts: list[str]) -> str:
    if not page_texts:
        return ""

    parts = []
    for index, text in enumerate(page_texts, start=1):
        parts.append(f"--- Trang {index} ---")
        parts.append(text.strip() if text else "")
    return "\n".join(parts)


def _format_liteparse_result(result, on_progress: Optional[Callable] = None) -> str:
    pages = list(getattr(result, "pages", None) or [])
    if pages:
        page_texts = [_page_text_from_liteparse_page(page) for page in pages]
        total_pages = len(page_texts)
        if on_progress:
            for index in range(1, total_pages + 1):
                on_progress(index, total_pages, False)
        return _with_page_markers(page_texts)

    text = str(getattr(result, "text", "") or "").strip()
    if not text:
        return ""

    if on_progress:
        on_progress(1, 1, False)
    return _with_page_markers([text])


def _extract_with_liteparse(
    path: Path,
    on_progress: Optional[Callable] = None,
    ocr_enabled: Optional[bool] = None,
) -> str:
    LiteParse = _get_liteparse_class()
    parser = LiteParse(
        ocr_enabled=settings.PDF_OCR_ENABLED if ocr_enabled is None else ocr_enabled,
        ocr_language=settings.PDF_OCR_LANGUAGE,
        dpi=settings.PDF_OCR_DPI,
        num_workers=settings.PDF_OCR_WORKERS,
        tessdata_path=_get_tessdata_path(),
        quiet=True,
    )
    result = parser.parse(str(path))
    return _format_liteparse_result(result, on_progress=on_progress)


def check_ocr_available() -> dict:
    """
    Kiểm tra Tesseract OCR và Poppler đã cài đặt chưa.
    """
    result = {"tesseract": False, "poppler": False}

    try:
        import pytesseract

        pytesseract.get_tesseract_version()
        result["tesseract"] = True
    except Exception:
        pass

    if shutil.which("pdftoppm") is not None:
        result["poppler"] = True

    return result


def is_scanned_page(page) -> bool:
    """
    Kiểm tra trang PDF có phải là trang scan (ảnh) hay không.
    """
    try:
        text = page.extract_text()
        if text is None:
            return True
        stripped = text.strip()
        if len(stripped) < MIN_TEXT_LENGTH:
            return True
        return False
    except Exception:
        return True


def extract_page_text(page, page_number: int) -> str:
    """
    Extract text từ 1 trang PDF.
    """
    if not is_scanned_page(page):
        return page.extract_text() or ""

    if not settings.PDF_OCR_ENABLED:
        return f"[Trang {page_number}: OCR đang tắt qua PDF_OCR_ENABLED=False]"

    ocr_status = check_ocr_available()

    if not ocr_status["poppler"]:
        return (
            f"[Trang {page_number}: Cần cài Poppler để đọc trang scan. "
            f"Download tại: https://github.com/oschwartz10612/poppler-windows/releases "
            f"và thêm thư mục bin/ vào PATH]"
        )

    if not ocr_status["tesseract"]:
        return (
            f"[Trang {page_number}: Cần cài Tesseract OCR để đọc trang scan. "
            f"Download tại: https://github.com/UB-Mannheim/tesseract/wiki "
            f"và chọn thêm language pack phù hợp khi cài]"
        )

    try:
        from pdf2image import convert_from_path
        import pytesseract

        images = convert_from_path(
            page.pdf.stream.name,
            first_page=page_number,
            last_page=page_number,
            dpi=settings.PDF_OCR_DPI,
        )

        if not images:
            return f"[Trang {page_number}: Không thể convert trang sang ảnh]"

        text = pytesseract.image_to_string(images[0], lang=settings.PDF_OCR_LANGUAGE)
        return text.strip() if text else f"[Trang {page_number}: OCR không detect được text]"

    except Exception as exc:
        logger.error(f"Lỗi OCR trang {page_number}: {exc}")
        return f"[Trang {page_number}: Lỗi khi OCR - {exc}]"


def _extract_with_pdfplumber(
    path: Path,
    on_progress: Optional[Callable] = None,
) -> str:
    import pdfplumber

    all_text_parts = []

    try:
        with pdfplumber.open(str(path)) as pdf:
            total_pages = len(pdf.pages)

            if total_pages == 0:
                return ""

            for index, page in enumerate(pdf.pages):
                page_number = index + 1
                is_ocr = is_scanned_page(page)

                if on_progress:
                    on_progress(page_number, total_pages, is_ocr)

                page_text = extract_page_text(page, page_number)
                all_text_parts.append(f"--- Trang {page_number} ---")
                all_text_parts.append(page_text if page_text else "")

        return "\n".join(all_text_parts)

    except Exception as exc:
        if _is_password_error(exc):
            raise _password_error() from exc
        raise


def extract_pdf_text(
    file_path: str,
    on_progress: Optional[Callable] = None,
    engine: Optional[str] = None,
) -> str:
    """
    Extract toàn bộ text từ file PDF bằng LiteParse hoặc pdfplumber.
    """
    path = _validate_pdf_path(file_path)
    selected_engine = _normalize_engine(engine)

    if selected_engine == "liteparse":
        try:
            return _extract_with_liteparse(path, on_progress=on_progress)
        except Exception as exc:
            if _is_password_error(exc):
                raise _password_error() from exc
            raise RuntimeError(f"Lỗi khi đọc PDF bằng LiteParse: {exc}") from exc

    if selected_engine == "pdfplumber":
        try:
            return _extract_with_pdfplumber(path, on_progress=on_progress)
        except Exception as exc:
            if isinstance(exc, RuntimeError) and _is_password_error(exc):
                raise
            raise RuntimeError(f"Lỗi khi đọc PDF bằng pdfplumber: {exc}") from exc

    liteparse_error = None
    try:
        text = _extract_with_liteparse(path, on_progress=on_progress, ocr_enabled=False)
        if _has_usable_text(text):
            return text
    except Exception as exc:
        liteparse_error = exc
        logger.warning(f"LiteParse failed for {path}; falling back to pdfplumber: {exc}")

    tessdata_path = _get_tessdata_path()
    if settings.PDF_OCR_ENABLED and tessdata_path:
        try:
            text = _extract_with_liteparse(path, on_progress=on_progress, ocr_enabled=True)
            if _has_usable_text(text):
                return text
            logger.warning(
                f"LiteParse OCR returned empty text for {path}; falling back to pdfplumber"
            )
        except Exception as exc:
            liteparse_error = exc
            logger.warning(
                f"LiteParse OCR failed for {path}; falling back to pdfplumber: {exc}"
            )

    try:
        return _extract_with_pdfplumber(path, on_progress=on_progress)
    except Exception as fallback_error:
        if _is_password_error(fallback_error) or _is_password_error(liteparse_error):
            raise _password_error() from fallback_error
        raise RuntimeError(
            "Lỗi khi đọc PDF bằng LiteParse "
            f"({liteparse_error}) và pdfplumber ({fallback_error})"
        ) from fallback_error
