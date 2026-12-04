import logging
import re
from pathlib import Path
from typing import Any, Dict, List

from backend.errors import RpcError

logger = logging.getLogger(__name__)


def file_style_code(file_path: str) -> str:
    match = re.search(r"\d+", Path(file_path).stem) if file_path else None
    return match.group(0) if match else ""


def is_style_mismatch(pdf_style: str, file_style: str) -> bool:
    return bool(pdf_style) and bool(file_style) and pdf_style != file_style


def build_style_mismatch_message(
    pdf_name: str, pdf_style: str, workbook_name: str, file_style: str
) -> str:
    return (
        f"File PDF '{pdf_name}' thuộc mã hàng {pdf_style} nhưng file Excel đang mở "
        f"'{workbook_name}' thuộc mã hàng {file_style}. Hãy mở đúng file Excel của mã hàng "
        f"{pdf_style} hoặc chọn đúng file PDF."
    )


def open_workbook_path(session: Any) -> str:
    manager = session._manager
    if manager is None or manager.workbook is None:
        return ""
    return manager.current_file or ""


def check_batch(session: Any, paths: List[str]) -> Dict[str, Any]:
    if not paths:
        raise RpcError("COMMAND_FAILED", "Chưa chọn file PDF nào để kiểm tra.")
    workbook_path = session.manager.current_file or ""
    workbook_style = file_style_code(workbook_path)
    mismatched: List[Dict[str, str]] = []
    matched_count = 0
    for path in paths:
        try:
            pdf_style = getattr(session._pdf_parser.parse(path), "style_code", "") or ""
        except Exception as error:
            logger.warning(f"Không đọc được {path} khi kiểm tra mã hàng: {error}")
            continue
        if is_style_mismatch(pdf_style, workbook_style):
            mismatched.append({"file_name": Path(path).name, "style_code": pdf_style})
        else:
            matched_count += 1
    return {
        "workbook_style": workbook_style,
        "mismatched": mismatched,
        "matched_count": matched_count,
        "message": _build_batch_message(Path(workbook_path).name, workbook_style, mismatched),
    }


def _build_batch_message(
    workbook_name: str, workbook_style: str, mismatched: List[Dict[str, str]]
) -> str:
    if not mismatched:
        return ""
    lines = [
        f"File Excel đang mở '{workbook_name}' thuộc mã hàng {workbook_style}.",
        f"Có {len(mismatched)} file PDF khác mã hàng:",
    ]
    lines.extend(f"- {item['file_name']} (mã hàng {item['style_code']})" for item in mismatched)
    return "\n".join(lines)
