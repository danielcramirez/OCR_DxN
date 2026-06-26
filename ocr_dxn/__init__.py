"""Herramientas para extraer tablas de PDFs electorales."""

from .extractor import ExtractionConfig, ExtractionResult, run_extraction

__all__ = ["ExtractionConfig", "ExtractionResult", "run_extraction"]
