# LiteParse PDF Adapter Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Add LiteParse as the primary PDF text extraction engine for both PDF reader and PO import flows, with the existing pdfplumber-based path as fallback.

**Architecture:** Create a shared `excel_automation/pdf_text_extractor.py` adapter that owns PDF validation, engine selection, LiteParse parsing, and pdfplumber fallback. Keep `excel_automation/pdf_reader.py` as a compatibility facade for the existing UI/tests, and make `PDFPOParser` call the shared adapter instead of opening PDFs directly.

**Tech Stack:** Python 3.13, LiteParse Python bindings, pdfplumber, pdf2image, pytesseract, Pillow, pytest, PyInstaller.

---

## File Map

- Create: `excel_automation/pdf_text_extractor.py`
  - Shared PDF text extraction adapter.
  - Exposes `extract_pdf_text`, `check_ocr_available`, `is_scanned_page`, and `extract_page_text`.
  - Uses LiteParse first when engine is `auto`.
  - Falls back to the legacy pdfplumber/pdf2image/pytesseract path.
- Create: `tests/test_pdf_text_extractor.py`
  - Unit tests for LiteParse success, LiteParse failure fallback, missing LiteParse fallback, OCR language config, and invalid engine handling.
- Modify: `requirements.txt`
  - Add `liteparse>=2.0.1`.
- Modify: `.env.example`
  - Document PDF extraction settings.
- Modify: `config/settings.py`
  - Add PDF extraction settings read from environment variables.
- Modify: `excel_automation/pdf_reader.py`
  - Replace implementation with a compatibility facade that delegates to `pdf_text_extractor`.
- Modify: `excel_automation/pdf_po_parser.py`
  - Replace direct `pdfplumber.open(...)` extraction with `extract_pdf_text(...)`.
- Modify: `excel_automation/__init__.py`
  - Export `extract_pdf_text` in addition to existing PDF reader compatibility functions.
- Modify: `excel_realtime_controller.spec`
  - Add hidden imports for the new adapter and LiteParse.

---

### Task 1: Add LiteParse Dependency And PDF Settings

**Files:**
- Modify: `requirements.txt`
- Modify: `.env.example`
- Modify: `config/settings.py`

- [ ] **Step 1: Confirm LiteParse package availability**

Run:

```powershell
python -m pip index versions liteparse
```

Expected: output includes `liteparse (2.0.1)` or a newer version. Keep the plan's `liteparse>=2.0.1` line unless the package index reports that version is unavailable.

- [ ] **Step 2: Add dependency to `requirements.txt`**

Add this line after `Pillow>=10.0.0`:

```text
liteparse>=2.0.1
```

- [ ] **Step 3: Add PDF settings to `.env.example`**

Add this section after the Excel settings:

```text
# PDF Text Extraction
PDF_TEXT_ENGINE=auto
PDF_OCR_ENABLED=True
PDF_OCR_LANGUAGE=eng
PDF_OCR_DPI=150
PDF_OCR_WORKERS=4
```

- [ ] **Step 4: Add settings to `config/settings.py`**

Add these class attributes after `EXCEL_ENGINE`:

```python
    PDF_TEXT_ENGINE: str = os.getenv("PDF_TEXT_ENGINE", "auto").lower().strip()
    PDF_OCR_ENABLED: bool = os.getenv("PDF_OCR_ENABLED", "True").lower() == "true"
    PDF_OCR_LANGUAGE: str = os.getenv("PDF_OCR_LANGUAGE", "eng").strip() or "eng"
    PDF_OCR_DPI: int = int(os.getenv("PDF_OCR_DPI", "150"))
    PDF_OCR_WORKERS: int = int(os.getenv("PDF_OCR_WORKERS", "4"))
```

- [ ] **Step 5: Verify settings import**

Run:

```powershell
@'
from config.settings import Settings

assert Settings.PDF_TEXT_ENGINE == "auto"
assert Settings.PDF_OCR_ENABLED is True
assert Settings.PDF_OCR_LANGUAGE == "eng"
assert Settings.PDF_OCR_DPI == 150
assert Settings.PDF_OCR_WORKERS == 4
print("PDF settings OK")
'@ | python -
```

Expected: prints `PDF settings OK`.

- [ ] **Step 6: Commit config and dependency changes**

Run:

```powershell
git add requirements.txt .env.example config/settings.py
git commit -m "chore: add liteparse pdf settings"
```

Expected: commit succeeds with only those three files staged.

---

### Task 2: Write Adapter Unit Tests

**Files:**
- Create: `tests/test_pdf_text_extractor.py`

- [ ] **Step 1: Create failing tests for the shared adapter**

Create `tests/test_pdf_text_extractor.py` with this content:

```python
from types import SimpleNamespace
from unittest.mock import MagicMock

import pytest

from excel_automation import pdf_text_extractor as extractor


def _sample_pdf(tmp_path):
    path = tmp_path / "sample.pdf"
    path.write_bytes(b"%PDF-1.4\n% test file for mocked parser\n")
    return str(path)


def test_liteparse_success_uses_page_text_and_progress(tmp_path, monkeypatch):
    pdf_path = _sample_pdf(tmp_path)
    fake_parser = MagicMock()
    fake_parser.parse.return_value = SimpleNamespace(
        text="First page\nSecond page",
        pages=[
            SimpleNamespace(page_num=1, text="First page"),
            SimpleNamespace(page_num=2, text="Second page"),
        ],
    )
    fake_liteparse = MagicMock(return_value=fake_parser)
    monkeypatch.setattr(extractor, "_get_liteparse_class", lambda: fake_liteparse)

    progress_calls = []

    result = extractor.extract_pdf_text(
        pdf_path,
        on_progress=lambda page, total, is_ocr: progress_calls.append((page, total, is_ocr)),
        engine="liteparse",
    )

    assert result == "--- Trang 1 ---\nFirst page\n--- Trang 2 ---\nSecond page"
    assert progress_calls == [(1, 2, False), (2, 2, False)]
    fake_liteparse.assert_called_once()
    _, kwargs = fake_liteparse.call_args
    assert kwargs["ocr_enabled"] is True
    assert kwargs["ocr_language"] == "eng"
    assert kwargs["dpi"] == 150
    assert kwargs["num_workers"] == 4
    assert kwargs["quiet"] is True
    fake_parser.parse.assert_called_once_with(pdf_path)


def test_liteparse_success_falls_back_to_result_text_when_pages_missing(tmp_path, monkeypatch):
    pdf_path = _sample_pdf(tmp_path)
    fake_parser = MagicMock()
    fake_parser.parse.return_value = SimpleNamespace(text="Combined text only", pages=[])
    fake_liteparse = MagicMock(return_value=fake_parser)
    monkeypatch.setattr(extractor, "_get_liteparse_class", lambda: fake_liteparse)

    result = extractor.extract_pdf_text(pdf_path, engine="liteparse")

    assert result == "--- Trang 1 ---\nCombined text only"


def test_auto_falls_back_to_pdfplumber_when_liteparse_fails(tmp_path, monkeypatch):
    pdf_path = _sample_pdf(tmp_path)

    def fail_liteparse(path, on_progress=None):
        raise RuntimeError("native parser failed")

    monkeypatch.setattr(extractor, "_extract_with_liteparse", fail_liteparse)
    monkeypatch.setattr(
        extractor,
        "_extract_with_pdfplumber",
        lambda path, on_progress=None: "--- Trang 1 ---\nfallback text",
    )

    result = extractor.extract_pdf_text(pdf_path, engine="auto")

    assert result == "--- Trang 1 ---\nfallback text"


def test_auto_falls_back_when_liteparse_is_not_importable(tmp_path, monkeypatch):
    pdf_path = _sample_pdf(tmp_path)

    def missing_liteparse():
        raise ImportError("No module named liteparse")

    monkeypatch.setattr(extractor, "_get_liteparse_class", missing_liteparse)
    monkeypatch.setattr(
        extractor,
        "_extract_with_pdfplumber",
        lambda path, on_progress=None: "--- Trang 1 ---\nlegacy text",
    )

    result = extractor.extract_pdf_text(pdf_path, engine="auto")

    assert result == "--- Trang 1 ---\nlegacy text"


def test_ocr_language_setting_is_passed_to_liteparse(tmp_path, monkeypatch):
    pdf_path = _sample_pdf(tmp_path)
    fake_parser = MagicMock()
    fake_parser.parse.return_value = SimpleNamespace(text="Xin chao", pages=[])
    fake_liteparse = MagicMock(return_value=fake_parser)
    monkeypatch.setattr(extractor, "_get_liteparse_class", lambda: fake_liteparse)
    monkeypatch.setattr(extractor.settings, "PDF_OCR_LANGUAGE", "vie")

    result = extractor.extract_pdf_text(pdf_path, engine="liteparse")

    assert result == "--- Trang 1 ---\nXin chao"
    _, kwargs = fake_liteparse.call_args
    assert kwargs["ocr_language"] == "vie"


def test_invalid_engine_raises_value_error(tmp_path):
    pdf_path = _sample_pdf(tmp_path)

    with pytest.raises(ValueError, match="PDF_TEXT_ENGINE"):
        extractor.extract_pdf_text(pdf_path, engine="unknown")
```

- [ ] **Step 2: Run adapter tests to verify they fail before implementation**

Run:

```powershell
python -m pytest tests/test_pdf_text_extractor.py -v
```

Expected: FAIL during collection with `ImportError` or `ModuleNotFoundError` for `excel_automation.pdf_text_extractor`.

- [ ] **Step 3: Keep failing tests staged for the implementation task**

Run:

```powershell
git status --short
```

Expected: output includes `?? tests/test_pdf_text_extractor.py` or `A  tests/test_pdf_text_extractor.py`. Do not commit the failing tests yet; Task 3 commits them together with the implementation after the tests pass.

---

### Task 3: Implement Shared PDF Text Extractor

**Files:**
- Create: `excel_automation/pdf_text_extractor.py`

- [ ] **Step 1: Add adapter implementation**

Create `excel_automation/pdf_text_extractor.py` with this content:

```python
"""
Shared PDF text extraction adapter.

LiteParse is the primary engine. The existing pdfplumber/pdf2image/
pytesseract path stays as fallback and compatibility surface.
"""

import logging
import shutil
from pathlib import Path
from typing import Callable, Optional

from config.settings import settings

logger = logging.getLogger(__name__)

MIN_TEXT_LENGTH = 10
VALID_ENGINES = {"auto", "liteparse", "pdfplumber"}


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
        if (
            "password" in name
            or "password" in msg
            or "encrypted" in msg
            or "incorrect" in name
            or "incorrect" in msg
            or "mật khẩu" in msg
            or "mat khau" in msg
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
    non_empty_pages = [text.strip() for text in page_texts if text and text.strip()]
    if not non_empty_pages:
        return ""

    parts = []
    for index, text in enumerate(non_empty_pages, start=1):
        parts.append(f"--- Trang {index} ---")
        parts.append(text)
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
) -> str:
    LiteParse = _get_liteparse_class()
    parser = LiteParse(
        ocr_enabled=settings.PDF_OCR_ENABLED,
        ocr_language=settings.PDF_OCR_LANGUAGE,
        dpi=settings.PDF_OCR_DPI,
        num_workers=settings.PDF_OCR_WORKERS,
        quiet=True,
    )
    result = parser.parse(str(path))
    return _format_liteparse_result(result, on_progress=on_progress)


def check_ocr_available() -> dict:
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
        return _extract_with_liteparse(path, on_progress=on_progress)
    except Exception as exc:
        liteparse_error = exc
        logger.warning(f"LiteParse failed for {path}; falling back to pdfplumber: {exc}")

    try:
        return _extract_with_pdfplumber(path, on_progress=on_progress)
    except Exception as fallback_error:
        if _is_password_error(fallback_error) or _is_password_error(liteparse_error):
            raise _password_error() from fallback_error
        raise RuntimeError(
            "Lỗi khi đọc PDF bằng LiteParse "
            f"({liteparse_error}) và pdfplumber ({fallback_error})"
        ) from fallback_error
```

- [ ] **Step 2: Run adapter tests to verify green**

Run:

```powershell
python -m pytest tests/test_pdf_text_extractor.py -v
```

Expected: all tests in `tests/test_pdf_text_extractor.py` pass.

- [ ] **Step 3: Commit adapter implementation**

Run:

```powershell
git add excel_automation/pdf_text_extractor.py tests/test_pdf_text_extractor.py
git commit -m "feat: add shared pdf text extractor"
```

Expected: commit succeeds with the adapter and test file.

---

### Task 4: Route Existing PDF Reader Through Adapter

**Files:**
- Modify: `excel_automation/pdf_reader.py`
- Test: `tests/test_pdf_reader.py`

- [ ] **Step 1: Replace `pdf_reader.py` with compatibility facade**

Replace the full content of `excel_automation/pdf_reader.py` with:

```python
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
```

- [ ] **Step 2: Run existing PDF reader tests**

Run:

```powershell
python -m pytest tests/test_pdf_reader.py -v
```

Expected: all tests in `tests/test_pdf_reader.py` pass. The password-protected PDF test must still match `password` or `mật khẩu`.

- [ ] **Step 3: Commit PDF reader routing**

Run:

```powershell
git add excel_automation/pdf_reader.py
git commit -m "refactor: route pdf reader through shared extractor"
```

Expected: commit succeeds with only `excel_automation/pdf_reader.py`.

---

### Task 5: Route PO PDF Parser Through Adapter

**Files:**
- Modify: `excel_automation/pdf_po_parser.py`
- Test: `tests/test_pdf_po_parser.py`

- [ ] **Step 1: Change imports in `pdf_po_parser.py`**

Remove this import:

```python
import pdfplumber
```

Add this import after the standard library imports:

```python
from excel_automation.pdf_text_extractor import extract_pdf_text
```

- [ ] **Step 2: Replace direct pdfplumber extraction in `PDFPOParser.parse`**

Replace this block:

```python
        try:
            full_text = ""
            with pdfplumber.open(str(path)) as pdf:
                for page in pdf.pages:
                    page_text = page.extract_text()
                    if page_text:
                        full_text += page_text + "\n"
        except Exception as e:
            logger.error(f"Lỗi khi đọc file PDF: {e}")
            raise RuntimeError(f"Không thể đọc file PDF: {str(e)}")
```

With this block:

```python
        try:
            full_text = extract_pdf_text(str(path))
        except Exception as e:
            logger.error(f"Lỗi khi đọc file PDF: {e}")
            raise RuntimeError(f"Không thể đọc file PDF: {str(e)}")
```

- [ ] **Step 3: Run PO parser tests**

Run:

```powershell
python -m pytest tests/test_pdf_po_parser.py -v
```

Expected: all tests in `tests/test_pdf_po_parser.py` pass, including `TestFullParse::test_parse_test_pdf`.

- [ ] **Step 4: Commit PO parser routing**

Run:

```powershell
git add excel_automation/pdf_po_parser.py
git commit -m "refactor: route po pdf parser through shared extractor"
```

Expected: commit succeeds with only `excel_automation/pdf_po_parser.py`.

---

### Task 6: Export Adapter And Update PyInstaller Hidden Imports

**Files:**
- Modify: `excel_automation/__init__.py`
- Modify: `excel_realtime_controller.spec`

- [ ] **Step 1: Export `extract_pdf_text` from package root**

Change the PDF reader import block in `excel_automation/__init__.py` from:

```python
from excel_automation.pdf_reader import (
    extract_text_from_pdf,
    check_ocr_available,
    is_scanned_page,
    extract_page_text,
)
```

To:

```python
from excel_automation.pdf_text_extractor import extract_pdf_text
from excel_automation.pdf_reader import (
    extract_text_from_pdf,
    check_ocr_available,
    is_scanned_page,
    extract_page_text,
)
```

Add `"extract_pdf_text"` to `__all__` immediately before `"extract_text_from_pdf"`:

```python
    "extract_pdf_text",
    "extract_text_from_pdf",
```

- [ ] **Step 2: Add hidden imports in `excel_realtime_controller.spec`**

In the `hiddenimports` list, add the new adapter import after `excel_automation.pdf_reader`:

```python
        'excel_automation.pdf_text_extractor',
```

Add LiteParse after the existing PDF/OCR imports:

```python
        'liteparse',
```

- [ ] **Step 3: Verify imports**

Run:

```powershell
@'
from excel_automation import extract_pdf_text, extract_text_from_pdf

assert callable(extract_pdf_text)
assert callable(extract_text_from_pdf)
print("PDF exports OK")
'@ | python -
```

Expected: prints `PDF exports OK`.

- [ ] **Step 4: Install dependencies and verify LiteParse import**

Run:

```powershell
python -m pip install -r requirements.txt
@'
from liteparse import LiteParse

assert LiteParse is not None
print("LiteParse import OK")
'@ | python -
```

Expected: both commands exit with code 0 and the second command prints `LiteParse import OK`.

- [ ] **Step 5: Commit exports and packaging changes**

Run:

```powershell
git add excel_automation/__init__.py excel_realtime_controller.spec
git commit -m "chore: expose liteparse pdf adapter for packaging"
```

Expected: commit succeeds with the package export and spec update.

---

### Task 7: Run Targeted And Full Verification

**Files:**
- Verify: `tests/test_pdf_text_extractor.py`
- Verify: `tests/test_pdf_reader.py`
- Verify: `tests/test_pdf_po_parser.py`
- Verify: full test suite

- [ ] **Step 1: Run targeted PDF tests**

Run:

```powershell
python -m pytest tests/test_pdf_text_extractor.py tests/test_pdf_reader.py tests/test_pdf_po_parser.py -v
```

Expected: all targeted PDF tests pass.

- [ ] **Step 2: Run full test suite**

Run:

```powershell
python -m pytest -q
```

Expected: full test suite passes.

- [ ] **Step 3: Smoke test both public extraction entry points on `Test.pdf`**

Run:

```powershell
@'
from excel_automation.pdf_reader import extract_text_from_pdf
from excel_automation.pdf_po_parser import PDFPOParser

text = extract_text_from_pdf("Test.pdf")
assert "--- Trang 1 ---" in text

data = PDFPOParser.parse("Test.pdf")
assert data.po_number == "9013330"
assert data.color_code == "3104"
assert data.total_quantity == 1030
assert data.quantity_mismatch is False
print("PDF smoke OK")
'@ | python -
```

Expected: prints `PDF smoke OK`.

- [ ] **Step 4: Check worktree and final diff**

Run:

```powershell
git status --short
git log --oneline -6
```

Expected: worktree is clean after the task commits, and recent commits include the LiteParse adapter commits.

- [ ] **Step 5: Report verification results**

Report the exact commands run and whether they passed. Include any skipped tests or environment issues such as missing LiteParse wheel, missing Poppler, or missing Tesseract.

---

## Self-Review Checklist

- Spec coverage:
  - Shared adapter: Task 3.
  - LiteParse primary engine: Task 3.
  - pdfplumber fallback: Task 3.
  - Reader dialog compatibility: Task 4.
  - PO import integration: Task 5.
  - OCR env/settings defaulting to `eng`: Task 1 and Task 2.
  - PyInstaller hidden imports: Task 6.
  - Targeted and full verification: Task 7.
- Type consistency:
  - Public adapter function is `extract_pdf_text(file_path, on_progress=None, engine=None)`.
  - Existing compatibility function remains `extract_text_from_pdf(file_path, on_progress=None)`.
  - Existing compatibility helpers remain `check_ocr_available`, `is_scanned_page`, and `extract_page_text`.
- Scope control:
  - No bounding-box PO parsing changes.
  - No LiteParse screenshot or JSON UI work.
  - No removal of legacy PDF dependencies in this implementation.
