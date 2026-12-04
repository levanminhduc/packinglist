from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Dict, Optional
import json
import logging
import re
import time

from excel_automation.pdf.pdf_text_extractor import extract_pdf_text
from excel_automation.config.path_helper import get_config_path

logger = logging.getLogger(__name__)

_PARSE_CACHE_FILE = "data/cache/pdf_parse_cache.json"
_PARSE_CACHE_MAX_ENTRIES = 20
_PARSE_CACHE_VERSION = 3
_memory_cache: Dict[str, "PDFPOData"] = {}


@dataclass
class PDFPOData:
    raw_po: str
    po_number: str
    color_code: str
    size_quantities: Dict[str, int] = field(default_factory=dict)
    total_quantity: int = 0
    source_file: str = ""
    ordertotal_from_pdf: Optional[int] = None
    quantity_mismatch: bool = False
    style_code: str = ""


def _build_cache_key(path: Path) -> str:
    stat = path.stat()
    return f"v{_PARSE_CACHE_VERSION}|{path.resolve()}|{stat.st_mtime_ns}|{stat.st_size}"


def _load_disk_cache() -> Dict[str, dict]:
    try:
        cache_file = get_config_path(_PARSE_CACHE_FILE)
        if not cache_file.exists():
            return {}
        with open(cache_file, "r", encoding="utf-8") as f:
            data = json.load(f)
        if isinstance(data, dict):
            return data
        return {}
    except Exception as e:
        logger.warning(f"Không đọc được cache parse PDF: {e}")
        return {}


def _save_disk_cache(cache: Dict[str, dict]) -> None:
    try:
        if len(cache) > _PARSE_CACHE_MAX_ENTRIES:
            oldest_first = sorted(
                cache.items(),
                key=lambda item: item[1].get("cached_at", 0)
            )
            cache = dict(oldest_first[-_PARSE_CACHE_MAX_ENTRIES:])

        cache_file = get_config_path(_PARSE_CACHE_FILE)
        with open(cache_file, "w", encoding="utf-8") as f:
            json.dump(cache, f, ensure_ascii=False)
    except Exception as e:
        logger.warning(f"Không ghi được cache parse PDF: {e}")


def _get_cached_parse(cache_key: str) -> Optional["PDFPOData"]:
    if cache_key in _memory_cache:
        logger.info(f"Cache hit (memory) cho parse PDF: {cache_key}")
        return _memory_cache[cache_key]

    disk_cache = _load_disk_cache()
    entry = disk_cache.get(cache_key)
    if entry is None:
        return None

    try:
        payload = {k: v for k, v in entry.items() if k != "cached_at"}
        data = PDFPOData(**payload)
        _memory_cache[cache_key] = data
        logger.info(f"Cache hit (disk) cho parse PDF: {cache_key}")
        return data
    except Exception as e:
        logger.warning(f"Cache parse PDF không hợp lệ, bỏ qua: {e}")
        return None


def _store_cached_parse(cache_key: str, data: "PDFPOData") -> None:
    _memory_cache[cache_key] = data

    disk_cache = _load_disk_cache()
    entry = asdict(data)
    entry["cached_at"] = time.time()
    disk_cache[cache_key] = entry
    _save_disk_cache(disk_cache)


class PDFPOParser:

    @staticmethod
    def _extract_po_number(full_text: str) -> tuple:
        pattern = r'(\d{7,}-\d+)\s'
        match = re.search(pattern, full_text)
        if not match:
            raise RuntimeError("Không tìm thấy PO Number trong file PDF")

        raw_po = match.group(1).strip()
        po_part = raw_po.split('-')[0]
        cleaned = po_part.lstrip('0') or '0'
        return (raw_po, cleaned)

    @staticmethod
    def _find_article_no(full_text: str) -> str:
        match = re.search(r'(?:^|\s)(\d{11,})\s', full_text)
        if not match:
            raise RuntimeError("Không tìm thấy Article Number trong file PDF")
        return match.group(1)

    @staticmethod
    def _extract_color_code(full_text: str) -> str:
        return PDFPOParser._find_article_no(full_text)[4:8]

    @staticmethod
    def _extract_style_code(full_text: str) -> str:
        return PDFPOParser._find_article_no(full_text)[:4]

    @staticmethod
    def _normalize_size(size_str: str) -> str:
        size_str = size_str.strip()
        try:
            size_num = int(size_str)
            return str(size_num).zfill(3)
        except ValueError:
            return size_str

    @staticmethod
    def _extract_size_quantities(full_text: str) -> Dict[str, int]:
        lines = full_text.split('\n')
        size_quantities: Dict[str, int] = {}

        current_qty = None
        for line in lines:
            line = line.strip()

            qty_match = re.match(
                r'^0{2,}\d+\s+\d{11,}\s+.*\s+(\d+)\s+\d[\d.]*\s+[\d,.\s]+\w{3}$',
                line
            )
            if qty_match:
                current_qty = int(qty_match.group(1))
                continue

            size_match = re.match(r'^Size:\s*(.+)$', line)
            if size_match and current_qty is not None:
                raw_size = size_match.group(1).strip()
                normalized = PDFPOParser._normalize_size(raw_size)
                size_quantities[normalized] = current_qty
                current_qty = None

        if not size_quantities:
            raise RuntimeError("Không tìm thấy dữ liệu Size/Quantity trong file PDF")

        return size_quantities

    @staticmethod
    def _extract_ordertotal(full_text: str) -> Optional[int]:
        pattern = r'Order\s*total\s+(\d+)\s+'
        match = re.search(pattern, full_text)
        if not match:
            logger.warning("Không tìm thấy dòng Ordertotal trong PDF")
            return None
        return int(match.group(1))

    @staticmethod
    def parse(file_path: str) -> "PDFPOData":
        path = Path(file_path)
        if not path.exists():
            raise RuntimeError(f"Không thể đọc file PDF: File không tồn tại: {file_path}")

        cache_key: Optional[str] = None
        try:
            cache_key = _build_cache_key(path)
            cached = _get_cached_parse(cache_key)
            if cached is not None:
                return cached
        except Exception as e:
            logger.warning(f"Lỗi khi kiểm tra cache parse PDF: {e}")

        try:
            full_text = extract_pdf_text(str(path))
        except Exception as e:
            logger.error(f"Lỗi khi đọc file PDF: {e}")
            raise RuntimeError(f"Không thể đọc file PDF: {str(e)}")

        if not full_text.strip():
            raise RuntimeError("File PDF không chứa nội dung text")

        raw_po, po_number = PDFPOParser._extract_po_number(full_text)
        color_code = PDFPOParser._extract_color_code(full_text)
        size_quantities = PDFPOParser._extract_size_quantities(full_text)
        total_quantity = sum(size_quantities.values())

        ordertotal = PDFPOParser._extract_ordertotal(full_text)
        mismatch = ordertotal is not None and total_quantity != ordertotal
        if mismatch:
            logger.warning(
                f"Chênh lệch qty! Parse={total_quantity}, Ordertotal PDF={ordertotal}, "
                f"thiếu={ordertotal - total_quantity}"
            )

        logger.info(
            f"Parse PDF thành công: PO={po_number}, Color={color_code}, "
            f"{len(size_quantities)} sizes, total={total_quantity}"
        )

        data = PDFPOData(
            raw_po=raw_po,
            po_number=po_number,
            color_code=color_code,
            size_quantities=size_quantities,
            total_quantity=total_quantity,
            source_file=str(path),
            ordertotal_from_pdf=ordertotal,
            quantity_mismatch=mismatch,
            style_code=PDFPOParser._extract_style_code(full_text)
        )

        if cache_key is not None:
            try:
                _store_cached_parse(cache_key, data)
            except Exception as e:
                logger.warning(f"Lỗi khi lưu cache parse PDF: {e}")

        return data
