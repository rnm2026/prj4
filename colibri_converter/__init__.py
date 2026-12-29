"""colibri-converter — локальная конвертация DOCX <-> PDF, OCR Indra (CPU, портативно) и экспорт в Excel (.xlsx)."""

__version__ = "0.4.1"

from .engine import (
    IMAGE_INPUT,
    OCR_ENGINES,
    OCR_SORT_MODES,
    ConversionError,
    ConversionResult,
    convert,
    docx_to_pdf,
    docx_to_xlsx,
    image_to_docx,
    image_to_pdf,
    image_to_xlsx,
    pdf_to_docx,
    pdf_to_xlsx,
)
from .validate import FidelityReport, audit, roundtrip_audit

__all__ = [
    "convert",
    "docx_to_pdf",
    "docx_to_xlsx",
    "image_to_docx",
    "image_to_pdf",
    "image_to_xlsx",
    "pdf_to_docx",
    "pdf_to_xlsx",
    "ConversionError",
    "ConversionResult",
    "IMAGE_INPUT",
    "OCR_ENGINES",
    "OCR_SORT_MODES",
    "audit",
    "roundtrip_audit",
    "FidelityReport",
]
