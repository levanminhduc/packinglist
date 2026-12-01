from types import SimpleNamespace
from unittest.mock import MagicMock

import pytest

from excel_automation.pdf import pdf_text_extractor as extractor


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


def test_liteparse_preserves_blank_page_markers(tmp_path, monkeypatch):
    pdf_path = _sample_pdf(tmp_path)
    fake_parser = MagicMock()
    fake_parser.parse.return_value = SimpleNamespace(
        text="Second page",
        pages=[
            SimpleNamespace(page_num=1, text=""),
            SimpleNamespace(page_num=2, text="Second page"),
        ],
    )
    fake_liteparse = MagicMock(return_value=fake_parser)
    monkeypatch.setattr(extractor, "_get_liteparse_class", lambda: fake_liteparse)

    result = extractor.extract_pdf_text(pdf_path, engine="liteparse")

    assert result == "--- Trang 1 ---\n\n--- Trang 2 ---\nSecond page"


def test_auto_falls_back_to_pdfplumber_when_liteparse_fails(tmp_path, monkeypatch):
    pdf_path = _sample_pdf(tmp_path)

    def fail_liteparse(path, on_progress=None, ocr_enabled=None):
        raise RuntimeError("native parser failed")

    monkeypatch.setattr(extractor, "_extract_with_liteparse", fail_liteparse)
    monkeypatch.setattr(
        extractor,
        "_extract_with_pdfplumber",
        lambda path, on_progress=None: "--- Trang 1 ---\nfallback text",
    )

    result = extractor.extract_pdf_text(pdf_path, engine="auto")

    assert result == "--- Trang 1 ---\nfallback text"


def test_auto_falls_back_on_empty_liteparse_output_without_tessdata(tmp_path, monkeypatch):
    pdf_path = _sample_pdf(tmp_path)
    liteparse_calls = []
    fallback = MagicMock(return_value="--- Trang 1 ---\nfallback text")

    def empty_liteparse(path, on_progress=None, ocr_enabled=None):
        liteparse_calls.append(ocr_enabled)
        return ""

    monkeypatch.setattr(extractor, "_extract_with_liteparse", empty_liteparse)
    monkeypatch.setattr(extractor, "_extract_with_pdfplumber", fallback)
    monkeypatch.setattr(extractor.settings, "PDF_OCR_ENABLED", True)
    monkeypatch.setattr(extractor.settings, "PDF_TESSDATA_PATH", "")
    monkeypatch.delenv("TESSDATA_PREFIX", raising=False)

    result = extractor.extract_pdf_text(pdf_path, engine="auto")

    assert result == "--- Trang 1 ---\nfallback text"
    assert liteparse_calls == [False]
    fallback.assert_called_once()


def test_auto_falls_back_on_marker_only_liteparse_output_without_tessdata(
    tmp_path, monkeypatch
):
    pdf_path = _sample_pdf(tmp_path)
    liteparse_calls = []
    fallback = MagicMock(return_value="--- Trang 1 ---\nfallback text")

    def marker_only_liteparse(path, on_progress=None, ocr_enabled=None):
        liteparse_calls.append(ocr_enabled)
        return "--- Trang 1 ---\n\n--- Trang 2 ---\n"

    monkeypatch.setattr(extractor, "_extract_with_liteparse", marker_only_liteparse)
    monkeypatch.setattr(extractor, "_extract_with_pdfplumber", fallback)
    monkeypatch.setattr(extractor.settings, "PDF_OCR_ENABLED", True)
    monkeypatch.setattr(extractor.settings, "PDF_TESSDATA_PATH", "")
    monkeypatch.delenv("TESSDATA_PREFIX", raising=False)

    result = extractor.extract_pdf_text(pdf_path, engine="auto")

    assert result == "--- Trang 1 ---\nfallback text"
    assert liteparse_calls == [False]
    fallback.assert_called_once()


def test_auto_tries_liteparse_ocr_when_tessdata_configured(tmp_path, monkeypatch):
    pdf_path = _sample_pdf(tmp_path)
    liteparse_calls = []
    fallback = MagicMock(return_value="--- Trang 1 ---\nfallback text")

    def liteparse(path, on_progress=None, ocr_enabled=None):
        liteparse_calls.append(ocr_enabled)
        if ocr_enabled:
            return "--- Trang 1 ---\nocr text"
        return ""

    monkeypatch.setattr(extractor, "_extract_with_liteparse", liteparse)
    monkeypatch.setattr(extractor, "_extract_with_pdfplumber", fallback)
    monkeypatch.setattr(extractor.settings, "PDF_OCR_ENABLED", True)
    monkeypatch.setattr(extractor.settings, "PDF_TESSDATA_PATH", "C:/tessdata")

    result = extractor.extract_pdf_text(pdf_path, engine="auto")

    assert result == "--- Trang 1 ---\nocr text"
    assert liteparse_calls == [False, True]
    fallback.assert_not_called()


def test_auto_falls_back_when_liteparse_ocr_output_is_marker_only(
    tmp_path, monkeypatch
):
    pdf_path = _sample_pdf(tmp_path)
    liteparse_calls = []
    fallback = MagicMock(return_value="--- Trang 1 ---\nfallback text")

    def marker_only_liteparse(path, on_progress=None, ocr_enabled=None):
        liteparse_calls.append(ocr_enabled)
        return "--- Trang 1 ---\n\n--- Trang 2 ---\n"

    monkeypatch.setattr(extractor, "_extract_with_liteparse", marker_only_liteparse)
    monkeypatch.setattr(extractor, "_extract_with_pdfplumber", fallback)
    monkeypatch.setattr(extractor.settings, "PDF_OCR_ENABLED", True)
    monkeypatch.setattr(extractor.settings, "PDF_TESSDATA_PATH", "C:/tessdata")

    result = extractor.extract_pdf_text(pdf_path, engine="auto")

    assert result == "--- Trang 1 ---\nfallback text"
    assert liteparse_calls == [False, True]
    fallback.assert_called_once()


def test_liteparse_engine_does_not_fallback_to_pdfplumber(tmp_path, monkeypatch):
    pdf_path = _sample_pdf(tmp_path)
    fallback = MagicMock(return_value="--- Trang 1 ---\nfallback text")

    def fail_liteparse(path, on_progress=None):
        raise RuntimeError("native parser failed")

    monkeypatch.setattr(extractor, "_extract_with_liteparse", fail_liteparse)
    monkeypatch.setattr(extractor, "_extract_with_pdfplumber", fallback)

    with pytest.raises(RuntimeError, match="LiteParse"):
        extractor.extract_pdf_text(pdf_path, engine="liteparse")

    fallback.assert_not_called()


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


def test_liteparse_password_error_is_normalized(tmp_path, monkeypatch):
    pdf_path = _sample_pdf(tmp_path)

    def fail_liteparse(path, on_progress=None):
        raise RuntimeError("password required")

    monkeypatch.setattr(extractor, "_extract_with_liteparse", fail_liteparse)

    with pytest.raises(RuntimeError, match="[Pp]assword|mật khẩu"):
        extractor.extract_pdf_text(pdf_path, engine="liteparse")


def test_auto_pdfplumber_password_fallback_error_is_normalized(tmp_path, monkeypatch):
    pdf_path = _sample_pdf(tmp_path)

    monkeypatch.setattr(
        extractor,
        "_extract_with_liteparse",
        lambda path, on_progress=None, ocr_enabled=None: (_ for _ in ()).throw(
            RuntimeError("native parser failed")
        ),
    )
    monkeypatch.setattr(
        extractor,
        "_extract_with_pdfplumber",
        lambda path, on_progress=None: (_ for _ in ()).throw(RuntimeError("encrypted pdf")),
    )

    with pytest.raises(RuntimeError, match="[Pp]assword|mật khẩu"):
        extractor.extract_pdf_text(pdf_path, engine="auto")


def test_liteparse_incorrect_generic_error_is_not_password_normalized(tmp_path, monkeypatch):
    pdf_path = _sample_pdf(tmp_path)

    def fail_liteparse(path, on_progress=None):
        raise RuntimeError("incorrect xref table")

    monkeypatch.setattr(extractor, "_extract_with_liteparse", fail_liteparse)

    with pytest.raises(RuntimeError) as exc_info:
        extractor.extract_pdf_text(pdf_path, engine="liteparse")

    message = str(exc_info.value)
    assert "LiteParse" in message
    assert "incorrect xref table" in message
    assert "password" not in message.lower()
    assert "mật khẩu" not in message.lower()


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


def test_liteparse_engine_passes_configured_tessdata_path(tmp_path, monkeypatch):
    pdf_path = _sample_pdf(tmp_path)
    fake_parser = MagicMock()
    fake_parser.parse.return_value = SimpleNamespace(text="OCR text", pages=[])
    fake_liteparse = MagicMock(return_value=fake_parser)
    monkeypatch.setattr(extractor, "_get_liteparse_class", lambda: fake_liteparse)
    monkeypatch.setattr(extractor.settings, "PDF_TESSDATA_PATH", "C:/tessdata")
    monkeypatch.setattr(extractor.settings, "PDF_OCR_ENABLED", True)

    result = extractor.extract_pdf_text(pdf_path, engine="liteparse")

    assert result == "--- Trang 1 ---\nOCR text"
    _, kwargs = fake_liteparse.call_args
    assert kwargs["tessdata_path"] == "C:/tessdata"
    assert kwargs["ocr_enabled"] is True


def test_invalid_engine_raises_value_error(tmp_path):
    pdf_path = _sample_pdf(tmp_path)

    with pytest.raises(ValueError, match="PDF_TEXT_ENGINE"):
        extractor.extract_pdf_text(pdf_path, engine="unknown")
