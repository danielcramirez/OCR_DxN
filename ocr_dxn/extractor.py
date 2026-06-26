from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
import re
import shutil
import time
from typing import Any, Callable, Literal

import pandas as pd
import pdfplumber
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.shared import Inches, Pt

Mode = Literal["auto", "lineas", "texto", "todos"]
PageFormat = Literal["csv", "xlsx"]
OutputFormat = Literal["csv", "xlsx", "docx"]
ExtractionKind = Literal["todas", "columnas_objetivo", "documento_ocr"]
DocumentLayoutMode = Literal["text", "structured"]
ProgressCallback = Callable[[str, str], None]

COLUMNAS_OBJETIVO = [
    "dd",
    "mm",
    "zz",
    "pp",
    "departamento",
    "municipio",
    "puesto",
    "comuna",
    "direccion",
    "mujeres",
    "hombres",
    "total",
    "mesas domingo",
]


@dataclass(slots=True)
class ExtractionConfig:
    pdf_path: Path
    output_file: Path
    pages_dir: Path
    start_page: int = 1
    end_page: int = 0
    mode: Mode = "todos"
    page_format: PageFormat = "csv"
    extraction_kind: ExtractionKind = "columnas_objetivo"
    resume: bool = True
    restart: bool = False
    merge_pages: bool = True
    stop_on_error: bool = False
    document_layout: DocumentLayoutMode = "text"


@dataclass(slots=True)
class ExtractionResult:
    output_file: Path | None
    pages_dir: Path
    total_pages: int
    processed_pages: int = 0
    pages_with_data: int = 0
    pages_without_data: int = 0
    rows_extracted: int = 0
    severe_errors: list[str] = field(default_factory=list)
    elapsed_seconds: float = 0.0


class ExtractionCancelled(RuntimeError):
    pass


def log_message(callback: ProgressCallback | None, level: str, message: str) -> None:
    if callback:
        callback(level, message)


def normalize_column_name(text: Any) -> str:
    if text is None:
        return ""
    value = str(text).lower().strip()
    replacements = {
        "á": "a",
        "à": "a",
        "ä": "a",
        "â": "a",
        "é": "e",
        "è": "e",
        "ë": "e",
        "ê": "e",
        "í": "i",
        "ì": "i",
        "ï": "i",
        "î": "i",
        "ó": "o",
        "ò": "o",
        "ö": "o",
        "ô": "o",
        "ú": "u",
        "ù": "u",
        "ü": "u",
        "û": "u",
        "ñ": "n",
    }
    for source, target in replacements.items():
        value = value.replace(source, target)
    value = re.sub(r"\s+", " ", value)
    return value


def unique_headers(row: list[Any]) -> list[str]:
    headers: list[str] = []
    seen: dict[str, int] = {}

    for index, value in enumerate(row, start=1):
        text = str(value).strip() if value is not None else ""
        base = text or f"col_{index}"
        count = seen.get(base, 0) + 1
        seen[base] = count
        headers.append(base if count == 1 else f"{base}_{count}")

    return headers


def is_column_variant(name: str, target: str) -> bool:
    name_norm = normalize_column_name(name)
    target_norm = normalize_column_name(target)

    if not name_norm:
        return False
    if target_norm in name_norm or name_norm in target_norm:
        return True

    variants = {
        "direccion": ["dir", "direccion", "domicilio", "ubicacion"],
        "mujeres": ["mujeres", "fem", "f"],
        "hombres": ["hombres", "masc", "h"],
        "total": ["total", "tot", "suma"],
        "mesas domingo": ["mesas domingo", "mesas", "dom", "domingo"],
        "departamento": ["departamento", "depto", "dpto"],
        "municipio": ["municipio", "mpio", "mcpio"],
        "puesto": ["puesto", "sitio", "local"],
        "comuna": ["comuna", "corregimiento", "localidad"],
    }
    return any(variant in name_norm for variant in variants.get(target_norm, []))


def map_target_columns(headers: list[str]) -> dict[str, int]:
    mapping: dict[str, int] = {}
    for target in COLUMNAS_OBJETIVO:
        for index, header in enumerate(headers):
            if is_column_variant(header, target):
                mapping[target] = index
                break
    return mapping


def table_to_all_records(table: list[list[Any]], page_num: int, table_index: int) -> list[dict[str, Any]]:
    if not table or len(table) < 2 or not table[0]:
        return []

    headers = unique_headers(table[0])
    records: list[dict[str, Any]] = []

    for row_index, row in enumerate(table[1:], start=1):
        values = list(row)
        if len(values) < len(headers):
            values.extend([None] * (len(headers) - len(values)))
        elif len(values) > len(headers):
            values = values[: len(headers)]

        record = {headers[index]: values[index] for index in range(len(headers))}
        record["pagina"] = page_num
        record["tabla"] = table_index
        record["fila_tabla"] = row_index
        records.append(record)

    return records


def table_to_target_records(table: list[list[Any]], page_num: int) -> list[dict[str, Any]]:
    if not table or len(table) < 2:
        return []

    headers = [str(header).strip() if header else "" for header in table[0]]
    mapping = map_target_columns(headers)
    if not mapping:
        return []

    records: list[dict[str, Any]] = []
    for row in table[1:]:
        values = [str(value).strip() if value is not None else "" for value in row]
        record: dict[str, Any] = {"pagina": page_num}

        for target in COLUMNAS_OBJETIVO:
            index = mapping.get(target)
            record[target] = values[index] if index is not None and index < len(values) else ""

        if any(value for key, value in record.items() if key != "pagina"):
            records.append(record)

    return records


def extract_tables(page: Any, mode: str) -> tuple[list[list[list[Any]]], str | None]:
    settings_by_mode: dict[str, dict[str, Any] | None] = {
        "auto": None,
        "lineas": {
            "vertical_strategy": "lines",
            "horizontal_strategy": "lines",
            "snap_tolerance": 3,
            "intersection_tolerance": 3,
        },
        "texto": {
            "vertical_strategy": "text",
            "horizontal_strategy": "text",
            "text_tolerance": 3,
            "snap_tolerance": 3,
        },
    }

    settings = settings_by_mode[mode]
    try:
        tables = page.extract_tables(settings) if settings else page.extract_tables()
        return tables or [], None
    except Exception as exc:  # noqa: BLE001
        return [], str(exc)


def extract_page_records(
    page: Any,
    page_num: int,
    modes: list[str],
    extraction_kind: ExtractionKind,
) -> tuple[list[dict[str, Any]], str, list[str]]:
    errors: list[str] = []
    best_records: list[dict[str, Any]] = []
    best_mode = "sin-datos"

    for mode in modes:
        tables, error = extract_tables(page, mode)
        if error:
            errors.append(f"modo={mode}: {error}")
            continue

        mode_records: list[dict[str, Any]] = []
        for table_index, table in enumerate(tables, start=1):
            if extraction_kind == "todas":
                mode_records.extend(table_to_all_records(table, page_num, table_index))
            else:
                mode_records.extend(table_to_target_records(table, page_num))

        if len(mode_records) > len(best_records):
            best_records = mode_records
            best_mode = mode

    return best_records, best_mode, errors


def write_records(records: list[dict[str, Any]], page_file: Path, page_format: PageFormat) -> int:
    df = pd.DataFrame.from_records(records)
    if page_format == "csv":
        df.to_csv(page_file, index=False, encoding="utf-8-sig")
    else:
        df.to_excel(page_file, index=False)
    return len(df)


def write_empty_page(page_file: Path, page_format: PageFormat) -> None:
    empty_df = pd.DataFrame(columns=["pagina", "tabla", "fila_tabla"])
    if page_format == "csv":
        empty_df.to_csv(page_file, index=False, encoding="utf-8-sig")
    else:
        empty_df.to_excel(page_file, index=False)


def list_page_files(pages_dir: Path, page_format: PageFormat) -> list[Path]:
    return sorted(pages_dir.glob(f"pagina_*.{page_format}"))


def merge_page_files(page_files: list[Path], output_file: Path, page_format: PageFormat) -> int:
    frames: list[pd.DataFrame] = []
    for page_file in page_files:
        if page_format == "csv":
            frames.append(pd.read_csv(page_file))
        else:
            frames.append(pd.read_excel(page_file))

    if not frames:
        return 0

    final_df = pd.concat(frames, ignore_index=True, sort=False)
    output_file.parent.mkdir(parents=True, exist_ok=True)
    suffix = output_file.suffix.lower()
    if suffix == ".csv":
        final_df.to_csv(output_file, index=False, encoding="utf-8-sig")
    elif suffix == ".xlsx":
        final_df.to_excel(output_file, index=False)
    elif suffix == ".docx":
        dataframe_to_docx(final_df, output_file)
    else:
        raise ValueError("El archivo final debe terminar en .csv, .xlsx o .docx.")
    return len(final_df)


def dataframe_to_docx(df: pd.DataFrame, output_file: Path) -> None:
    document = Document()
    section = document.sections[0]
    section.orientation = WD_ORIENT.LANDSCAPE
    section.page_width, section.page_height = section.page_height, section.page_width
    section.left_margin = Inches(0.35)
    section.right_margin = Inches(0.35)
    section.top_margin = Inches(0.45)
    section.bottom_margin = Inches(0.45)

    document.add_heading("Datos extraidos OCR DxN", level=1)
    document.add_paragraph(f"Filas: {len(df)}")
    document.add_paragraph(f"Columnas: {len(df.columns)}")

    table = document.add_table(rows=1, cols=len(df.columns))
    table.style = "Table Grid"

    header_cells = table.rows[0].cells
    for index, column in enumerate(df.columns):
        header_cells[index].text = str(column)

    for row in df.itertuples(index=False, name=None):
        cells = table.add_row().cells
        for index, value in enumerate(row):
            cells[index].text = "" if pd.isna(value) else str(value)

    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                for run in paragraph.runs:
                    run.font.size = Pt(7)

    document.save(output_file)


def clean_pages_dir(pages_dir: Path) -> None:
    if pages_dir.exists():
        for page_file in pages_dir.glob("pagina_*.*"):
            page_file.unlink(missing_ok=True)
    else:
        pages_dir.mkdir(parents=True, exist_ok=True)


def modes_for(config: ExtractionConfig) -> list[str]:
    return ["auto", "lineas", "texto"] if config.mode == "todos" else [config.mode]


def validate_config(config: ExtractionConfig) -> None:
    if not config.pdf_path.exists():
        raise FileNotFoundError(f"No se encontro el PDF: {config.pdf_path}")
    if config.start_page < 1:
        raise ValueError("La pagina inicial debe ser mayor o igual a 1.")
    if config.page_format not in {"csv", "xlsx"}:
        raise ValueError("Formato de pagina no soportado.")
    if config.extraction_kind == "documento_ocr":
        if config.output_file.suffix.lower() not in {".docx", ".txt"}:
            raise ValueError("El modo documento_ocr debe guardar el archivo final como .docx o .txt.")
    elif config.merge_pages and config.output_file.suffix.lower() not in {".csv", ".xlsx", ".docx"}:
        raise ValueError("El archivo final debe terminar en .csv, .xlsx o .docx.")


def run_extraction(
    config: ExtractionConfig,
    progress: ProgressCallback | None = None,
    should_cancel: Callable[[], bool] | None = None,
) -> ExtractionResult:
    validate_config(config)
    start_time = time.perf_counter()
    config.pages_dir.mkdir(parents=True, exist_ok=True)

    if config.extraction_kind == "documento_ocr":
        from .document_converter import convert_document_to_text

        conversion = convert_document_to_text(
            config.pdf_path,
            config.output_file,
            start_page=config.start_page,
            end_page=config.end_page,
            enable_ocr=True,
            layout_mode=config.document_layout,
            progress=progress,
            should_cancel=should_cancel,
        )
        return ExtractionResult(
            output_file=conversion.output_file,
            pages_dir=config.pages_dir,
            total_pages=conversion.total_pages,
            processed_pages=conversion.total_pages,
            pages_with_data=conversion.total_pages,
            rows_extracted=conversion.text_items + conversion.ocr_items,
            elapsed_seconds=time.perf_counter() - start_time,
        )

    if config.restart:
        log_message(progress, "INFO", "Limpiando paginas generadas previamente...")
        clean_pages_dir(config.pages_dir)

    result = ExtractionResult(output_file=config.output_file if config.merge_pages else None, pages_dir=config.pages_dir, total_pages=0)
    modes = modes_for(config)

    log_message(progress, "INFO", f"Abriendo PDF: {config.pdf_path}")
    log_message(progress, "INFO", f"Modos activos: {', '.join(modes)}")

    with pdfplumber.open(config.pdf_path) as pdf:
        total_pages = len(pdf.pages)
        result.total_pages = total_pages
        end_page = total_pages if config.end_page == 0 else config.end_page

        if end_page > total_pages or config.start_page > end_page:
            raise ValueError(f"Rango invalido: inicio={config.start_page}, fin={end_page}, total={total_pages}")

        log_message(progress, "INFO", f"Procesando paginas {config.start_page}-{end_page} de {total_pages}")

        for page_num in range(config.start_page, end_page + 1):
            if should_cancel and should_cancel():
                raise ExtractionCancelled("Proceso cancelado por el usuario.")

            page_file = config.pages_dir / f"pagina_{page_num:04d}.{config.page_format}"
            if config.resume and page_file.exists():
                result.processed_pages += 1
                log_message(progress, "INFO", f"Pagina {page_num}: ya existe, se omite.")
                continue

            log_message(progress, "INFO", f"Pagina {page_num}: extrayendo...")
            try:
                page = pdf.pages[page_num - 1]
                records, used_mode, partial_errors = extract_page_records(
                    page,
                    page_num,
                    modes,
                    config.extraction_kind,
                )

                for error in partial_errors:
                    log_message(progress, "WARN", f"Pagina {page_num}: {error}")

                if not records:
                    result.pages_without_data += 1
                    write_empty_page(page_file, config.page_format)
                    log_message(progress, "WARN", f"Pagina {page_num}: sin datos detectados.")
                    continue

                rows = write_records(records, page_file, config.page_format)
                result.pages_with_data += 1
                result.rows_extracted += rows
                log_message(progress, "OK", f"Pagina {page_num}: {rows} filas guardadas (modo={used_mode}).")
            except Exception as exc:  # noqa: BLE001
                message = f"Pagina {page_num}: error grave -> {exc}"
                result.severe_errors.append(message)
                log_message(progress, "ERROR", message)
                if config.stop_on_error:
                    raise
            finally:
                result.processed_pages += 1

    page_files = list_page_files(config.pages_dir, config.page_format)
    log_message(progress, "INFO", f"Paginas exportadas detectadas: {len(page_files)}")

    if config.merge_pages:
        log_message(progress, "INFO", f"Uniendo paginas en {config.output_file}...")
        merged_rows = merge_page_files(page_files, config.output_file, config.page_format)
        log_message(progress, "OK", f"Union completada: {merged_rows} filas.")

    result.elapsed_seconds = time.perf_counter() - start_time
    log_message(progress, "INFO", f"Tiempo total: {result.elapsed_seconds:.1f}s")
    return result


def copy_example_pdf(source: Path, destination_dir: Path) -> Path:
    destination_dir.mkdir(parents=True, exist_ok=True)
    destination = destination_dir / source.name
    if source.resolve() != destination.resolve():
        shutil.copy2(source, destination)
    return destination
