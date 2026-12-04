import json
import time
from pathlib import Path
from unittest.mock import patch

import pytest

from excel_automation.pdf import pdf_po_parser
from excel_automation.pdf.pdf_po_parser import PDFPOData, PDFPOParser

SAMPLE_TEXT = """
0012345 12340404567 ARTICLE DESC 40 10.5 1,234.00 USD
Size: 254
9013501-1 header
Ordertotal 40 x
"""

FULL_SAMPLE_TEXT = """
9013501-1 po line
0012345 12340404567 ARTICLE DESC 40 10.5 1,234.00 USD
Size: 254
Order total 40 x
"""


@pytest.fixture
def isolated_cache(tmp_path, monkeypatch):
    def fake_get_config_path(relative_path: str) -> Path:
        p = tmp_path / relative_path
        p.parent.mkdir(parents=True, exist_ok=True)
        return p

    monkeypatch.setattr(pdf_po_parser, "get_config_path", fake_get_config_path)
    pdf_po_parser._memory_cache.clear()
    yield tmp_path
    pdf_po_parser._memory_cache.clear()


def make_pdf_data(po: str = "9013501") -> PDFPOData:
    return PDFPOData(
        raw_po="0009013501-1",
        po_number=po,
        color_code="0404",
        size_quantities={"254": 10, "256": 10},
        total_quantity=20,
        source_file="x.pdf",
        ordertotal_from_pdf=20,
        quantity_mismatch=False,
    )


class TestCacheKey:

    def test_key_contains_path_mtime_size(self, tmp_path):
        f = tmp_path / "a.pdf"
        f.write_bytes(b"abc")
        key = pdf_po_parser._build_cache_key(f)
        stat = f.stat()
        assert str(f.resolve()) in key
        assert str(stat.st_mtime_ns) in key
        assert key.endswith("|3")

    def test_key_changes_when_content_changes(self, tmp_path):
        f = tmp_path / "a.pdf"
        f.write_bytes(b"abc")
        key1 = pdf_po_parser._build_cache_key(f)
        time.sleep(0.01)
        f.write_bytes(b"abcdef")
        key2 = pdf_po_parser._build_cache_key(f)
        assert key1 != key2


class TestCacheRoundTrip:

    def test_store_and_get_from_memory(self, isolated_cache):
        data = make_pdf_data()
        pdf_po_parser._store_cached_parse("key1", data)
        assert pdf_po_parser._get_cached_parse("key1") is data

    def test_store_and_get_from_disk(self, isolated_cache):
        data = make_pdf_data()
        pdf_po_parser._store_cached_parse("key1", data)
        pdf_po_parser._memory_cache.clear()

        restored = pdf_po_parser._get_cached_parse("key1")
        assert restored is not None
        assert restored.po_number == data.po_number
        assert restored.color_code == data.color_code
        assert restored.size_quantities == data.size_quantities
        assert restored.total_quantity == data.total_quantity
        assert restored.ordertotal_from_pdf == data.ordertotal_from_pdf
        assert restored.quantity_mismatch == data.quantity_mismatch

    def test_get_missing_returns_none(self, isolated_cache):
        assert pdf_po_parser._get_cached_parse("missing") is None

    def test_corrupt_disk_cache_ignored(self, isolated_cache):
        cache_file = pdf_po_parser.get_config_path(pdf_po_parser._PARSE_CACHE_FILE)
        cache_file.write_text("not json", encoding="utf-8")
        assert pdf_po_parser._get_cached_parse("key1") is None


class TestCacheEviction:

    def test_disk_cache_capped_at_max_entries(self, isolated_cache):
        for i in range(pdf_po_parser._PARSE_CACHE_MAX_ENTRIES + 5):
            pdf_po_parser._store_cached_parse(f"key{i}", make_pdf_data(po=str(i)))

        cache_file = pdf_po_parser.get_config_path(pdf_po_parser._PARSE_CACHE_FILE)
        with open(cache_file, "r", encoding="utf-8") as f:
            disk = json.load(f)

        assert len(disk) <= pdf_po_parser._PARSE_CACHE_MAX_ENTRIES
        assert "key0" not in disk
        assert f"key{pdf_po_parser._PARSE_CACHE_MAX_ENTRIES + 4}" in disk


class TestParseUsesCache:

    def test_second_parse_hits_cache(self, isolated_cache, tmp_path):
        pdf_file = tmp_path / "order.pdf"
        pdf_file.write_bytes(b"%PDF-fake")

        with patch.object(
            pdf_po_parser, "extract_pdf_text", return_value=FULL_SAMPLE_TEXT
        ) as mock_extract:
            first = PDFPOParser.parse(str(pdf_file))
            second = PDFPOParser.parse(str(pdf_file))

        assert mock_extract.call_count == 1
        assert first.po_number == second.po_number
        assert first.size_quantities == second.size_quantities

    def test_modified_file_reparsed(self, isolated_cache, tmp_path):
        pdf_file = tmp_path / "order.pdf"
        pdf_file.write_bytes(b"%PDF-fake")

        with patch.object(
            pdf_po_parser, "extract_pdf_text", return_value=FULL_SAMPLE_TEXT
        ) as mock_extract:
            PDFPOParser.parse(str(pdf_file))
            time.sleep(0.01)
            pdf_file.write_bytes(b"%PDF-fake-changed")
            PDFPOParser.parse(str(pdf_file))

        assert mock_extract.call_count == 2


class TestStyleCodeAndCacheVersion:

    def test_cache_version_is_3_and_keys_start_with_v3(self, tmp_path):
        f = tmp_path / "a.pdf"
        f.write_bytes(b"abc")
        assert pdf_po_parser._PARSE_CACHE_VERSION == 3
        assert pdf_po_parser._build_cache_key(f).startswith("v3|")

    def test_entry_written_under_a_v2_key_is_not_reused(self, isolated_cache, tmp_path):
        pdf_file = tmp_path / "order.pdf"
        pdf_file.write_bytes(b"%PDF-fake")
        v3_key = pdf_po_parser._build_cache_key(pdf_file)
        v2_key = "v2|" + v3_key.split("|", 1)[1]
        pdf_po_parser._store_cached_parse(v2_key, make_pdf_data(po="1111111"))
        pdf_po_parser._memory_cache.clear()

        with patch.object(
            pdf_po_parser, "extract_pdf_text", return_value=FULL_SAMPLE_TEXT
        ) as mock_extract:
            result = PDFPOParser.parse(str(pdf_file))

        assert mock_extract.call_count == 1
        assert result.po_number == "9013501"

    def test_parse_returns_the_style_code_from_the_article_no(self, isolated_cache, tmp_path):
        pdf_file = tmp_path / "order.pdf"
        pdf_file.write_bytes(b"%PDF-fake")

        with patch.object(pdf_po_parser, "extract_pdf_text", return_value=FULL_SAMPLE_TEXT):
            result = PDFPOParser.parse(str(pdf_file))

        assert result.style_code == "1234"
        assert result.color_code == "0404"

    def test_style_code_survives_the_disk_cache(self, isolated_cache):
        data = make_pdf_data()
        data.style_code = "4230"
        pdf_po_parser._store_cached_parse("key1", data)
        pdf_po_parser._memory_cache.clear()

        assert pdf_po_parser._get_cached_parse("key1").style_code == "4230"


if __name__ == "__main__":
    pytest.main([__file__, "-v"])
