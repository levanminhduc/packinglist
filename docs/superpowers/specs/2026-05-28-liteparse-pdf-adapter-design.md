# LiteParse PDF Adapter Design

Date: 2026-05-28

## Goal

Integrate `liteparse` as the primary PDF text extraction engine for both PDF reader flows:

- The "Đọc PDF" dialog, currently served by `excel_automation/pdf_reader.py`.
- The "Import PO từ PDF" workflow, currently served by `excel_automation/pdf_po_parser.py`.

The integration must keep `pdfplumber` as a fallback so the app continues to work when `liteparse` is unavailable, fails on a specific file, or has packaging issues in the desktop build.

## Context

The current PDF stack is:

- `pdfplumber` for digital PDF text extraction.
- `pdf2image` plus `pytesseract` for scanned pages in the standalone PDF reader.
- `pdf_po_parser.py` only uses `pdfplumber`, so scanned PO files currently have no OCR fallback there.

`liteparse` provides Python bindings over a Rust core. It uses PDFium for fast spatial text extraction and has OCR support through Tesseract. It exposes a Python API through `LiteParse().parse(...)`, returning plain text and structured pages.

## Scope

In scope:

- Add `liteparse` to project dependencies.
- Add a shared adapter module for PDF text extraction.
- Route `pdf_reader.py` and `pdf_po_parser.py` through the adapter.
- Configure OCR language through environment/settings, defaulting to `eng`.
- Preserve existing public functions and UI behavior where possible.
- Keep `pdfplumber` fallback active.
- Add focused unit and regression tests.

Out of scope:

- Rewriting PO parsing regexes around bounding boxes.
- Using LiteParse screenshots or structured JSON in the UI.
- Supporting non-PDF formats such as DOCX, XLSX, PPTX, or image files.
- Adding an HTTP OCR server such as PaddleOCR or EasyOCR.

## Architecture

Add `excel_automation/pdf_text_extractor.py` as the shared adapter.

Proposed public API:

```python
def extract_pdf_text(
    file_path: str,
    on_progress: Optional[Callable[[int, int, bool], None]] = None,
    engine: str = "auto",
) -> str:
    ...
```

Engine behavior:

- `engine="auto"` tries LiteParse first, then falls back to `pdfplumber`.
- `engine="liteparse"` uses LiteParse only and raises if it fails.
- `engine="pdfplumber"` uses the legacy fallback only.

The default app path should call `engine="auto"`.

The adapter should also expose narrow helpers only if tests need them, such as:

- `_extract_with_liteparse(...)`
- `_extract_with_pdfplumber(...)`
- `_is_password_error(...)`

These helpers remain private implementation details.

## Configuration

Add settings in `config/settings.py` and `.env.example`:

- `PDF_TEXT_ENGINE=auto`
- `PDF_OCR_ENABLED=True`
- `PDF_OCR_LANGUAGE=eng`
- `PDF_OCR_DPI=150`
- `PDF_OCR_WORKERS=4`

`PDF_OCR_LANGUAGE` is configurable so users can set `vie` for Vietnamese OCR when needed. The default remains `eng` because the PO workflow is mostly English labels and numeric data, and this is the most likely out-of-the-box path for LiteParse.

The adapter reads from settings by default, but function arguments take precedence in tests if a narrow override is needed.

## Data Flow

PDF reader dialog:

1. `ui/pdf_reader_dialog.py` calls `extract_text_from_pdf(...)`.
2. `excel_automation/pdf_reader.py` validates compatibility and delegates to `pdf_text_extractor.extract_pdf_text(...)`.
3. The adapter returns text with page markers.
4. The UI displays the text as it does today.

Import PO workflow:

1. `ui/excel_realtime_controller.py` calls `PDFPOParser.parse(file_path)`.
2. `PDFPOParser.parse(...)` delegates text extraction to `pdf_text_extractor.extract_pdf_text(...)`.
3. Existing regex extraction for PO number, color code, size quantities, and Ordertotal runs unchanged.
4. Existing mismatch checks and dialog behavior remain unchanged.

## Output Format

The adapter should preserve page markers for compatibility:

```text
--- Trang 1 ---
...
--- Trang 2 ---
...
```

For LiteParse, if the returned `result.pages` include page text, page markers should be built per page. If the package only exposes `result.text` for a given version, the adapter can return `result.text` with a single `--- Trang 1 ---` marker as a fallback. This keeps UI behavior stable without depending too heavily on a single LiteParse result shape.

The PO parser already works on full text and ignores page markers, so markers are acceptable there.

## Error Handling

Validation should stay consistent with current behavior:

- Missing file: raise `FileNotFoundError` from `pdf_reader.py`; raise `RuntimeError` with the existing message from `PDFPOParser.parse(...)`.
- Non-PDF file: raise `ValueError` in reader flow.
- Password-protected PDF: raise `RuntimeError` with a clear password/mật khẩu message.
- LiteParse import error or parse error in `auto`: log a warning and fall back to `pdfplumber`.
- Fallback failure after LiteParse failure: raise `RuntimeError` including both engine contexts in a concise message.

The adapter should avoid crashing the UI with raw native extension errors.

## Packaging

The PyInstaller spec should include `liteparse` as a hidden import if needed. The existing spec already includes PDF-related hidden imports, so implementation should update that list after verifying the installed package name and import behavior.

The first implementation does not remove `pdfplumber`, `pdf2image`, `pytesseract`, or `Pillow`. Removing legacy dependencies can be a later cleanup after the LiteParse path has been exercised in the packaged app.

## Tests

Add or update tests for:

- LiteParse success path: mocked `LiteParse.parse(...)` result is returned.
- LiteParse failure in `auto`: mocked failure falls back to `pdfplumber`.
- Missing LiteParse import in `auto`: fallback path still works.
- OCR language config: `PDF_OCR_LANGUAGE=vie` is passed into `LiteParse`.
- Existing `extract_text_from_pdf(...)` behavior still includes page markers.
- Existing `PDFPOParser.parse(Test.pdf)` still extracts the expected PO data.

The tests should mock LiteParse for unit coverage so CI does not depend on native binary availability. Existing real-PDF regression tests continue to validate the fallback and parser behavior.

## Rollout

1. Add dependency and config keys.
2. Add the adapter with LiteParse-first extraction and `pdfplumber` fallback.
3. Route the PDF reader through the adapter while preserving `extract_text_from_pdf(...)`.
4. Route `PDFPOParser.parse(...)` through the adapter.
5. Run targeted tests for PDF reader and PO parsing.
6. Run the broader test suite if targeted tests pass.
7. Verify packaging imports before building a release executable.

## Risks

- LiteParse Python package may expose small API differences across versions. The adapter should isolate that risk.
- Native wheel availability may differ by Python version or Windows architecture.
- OCR language `vie` may require tessdata configuration depending on LiteParse/Tesseract packaging.
- LiteParse layout-preserved text may differ from `pdfplumber`, which can affect current regex assumptions. Regression tests with `Test.pdf` are required before accepting the change.

## Success Criteria

- Both PDF reader and PO import use the shared adapter.
- App behavior remains unchanged for existing digital PDF tests.
- `Test.pdf` PO import still passes.
- If LiteParse is unavailable or fails, the app falls back to `pdfplumber` without user-facing breakage.
- OCR language can be switched from `eng` to `vie` through env/settings.
