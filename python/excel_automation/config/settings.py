import os
from dotenv import load_dotenv

load_dotenv()


class Settings:
    PDF_TEXT_ENGINE: str = os.getenv("PDF_TEXT_ENGINE", "auto").lower().strip()
    PDF_OCR_ENABLED: bool = os.getenv("PDF_OCR_ENABLED", "True").lower() == "true"
    PDF_OCR_LANGUAGE: str = os.getenv("PDF_OCR_LANGUAGE", "eng").strip() or "eng"
    PDF_OCR_DPI: int = int(os.getenv("PDF_OCR_DPI", "150"))
    PDF_OCR_WORKERS: int = int(os.getenv("PDF_OCR_WORKERS", "4"))
    PDF_TESSDATA_PATH: str = os.getenv("PDF_TESSDATA_PATH", "").strip()


settings = Settings()
