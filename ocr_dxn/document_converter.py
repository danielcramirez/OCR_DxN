from __future__ import annotations

from dataclasses import dataclass, field
from io import BytesIO
import os
from pathlib import Path
import re
import tempfile
from typing import Any, Callable, Literal

import fitz
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt
from PIL import Image

ProgressCallback = Callable[[str, str], None]
DocumentLayoutMode = Literal["text", "structured"]

IMAGE_EXTENSIONS = {".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp", ".webp"}


@dataclass(slots=True)
class LayoutItem:
    kind: str
    page: int
    bbox: tuple[float, float, float, float]
    text: str
    meta: dict[str, Any] = field(default_factory=dict)


@dataclass(slots=True)
class DocumentConversionResult:
    output_file: Path
    total_pages: int
    text_items: int = 0
    image_items: int = 0
    table_items: int = 0
    ocr_items: int = 0
    ignored_items: int = 0


def log(progress: ProgressCallback | None, level: str, message: str) -> None:
    if progress:
        progress(level, message)


def normalize_text(text: str) -> str:
    return re.sub(r"\s+", " ", text).strip()


def is_probable_watermark(item: LayoutItem, page_width: float, page_height: float, repeated_texts: set[str]) -> bool:
    text = normalize_text(item.text).lower()
    if not text:
        return True

    x0, y0, x1, y1 = item.bbox
    width = max(1.0, x1 - x0)
    height = max(1.0, y1 - y0)
    area_ratio = (width * height) / max(1.0, page_width * page_height)
    center_x = (x0 + x1) / 2
    center_y = (y0 + y1) / 2
    centered = page_width * 0.20 < center_x < page_width * 0.80 and page_height * 0.20 < center_y < page_height * 0.80

    if text in repeated_texts and centered:
        return True
    if len(text) <= 2 and item.kind == "text":
        return True
    if centered and area_ratio > 0.22 and len(text.split()) <= 8:
        return True

    return False


def tesseract_available() -> bool:
    try:
        import pytesseract

        pytesseract.get_tesseract_version()
        return True
    except Exception:  # noqa: BLE001
        return False


def rapidocr_available() -> bool:
    try:
        from rapidocr_onnxruntime import RapidOCR

        RapidOCR()
        return True
    except Exception:  # noqa: BLE001
        return False


def ocr_image_with_rapidocr(image: Image.Image) -> list[tuple[tuple[float, float, float, float], str]]:
    import numpy as np
    from rapidocr_onnxruntime import RapidOCR

    ocr = RapidOCR()
    result, _elapsed = ocr(np.array(image.convert("RGB")))
    words: list[tuple[tuple[float, float, float, float], str]] = []
    if not result:
        return words

    for line in result:
        if len(line) < 3:
            continue
        box, text, confidence = line[0], normalize_text(str(line[1])), float(line[2])
        if not text or confidence < 0.35:
            continue
        xs = [float(point[0]) for point in box]
        ys = [float(point[1]) for point in box]
        words.append(((min(xs), min(ys), max(xs), max(ys)), text))
    return words


def ocr_image_with_tesseract(image: Image.Image) -> list[tuple[tuple[float, float, float, float], str]]:
    import pytesseract

    data = pytesseract.image_to_data(image, lang="spa+eng", output_type=pytesseract.Output.DICT)
    words: list[tuple[tuple[float, float, float, float], str]] = []
    for index, text in enumerate(data.get("text", [])):
        clean = normalize_text(text)
        confidence = float(data.get("conf", ["-1"])[index])
        if not clean or confidence < 35:
            continue
        x = float(data["left"][index])
        y = float(data["top"][index])
        w = float(data["width"][index])
        h = float(data["height"][index])
        words.append(((x, y, x + w, y + h), clean))
    return words


def ocr_image(image: Image.Image) -> list[tuple[tuple[float, float, float, float], str]]:
    try:
        return ocr_image_with_rapidocr(image)
    except Exception:  # noqa: BLE001
        if tesseract_available():
            return ocr_image_with_tesseract(image)
        raise


def ocr_engine_available() -> bool:
    return rapidocr_available() or tesseract_available()


def words_to_lines(words: list[tuple[tuple[float, float, float, float], str]], page_num: int) -> list[LayoutItem]:
    if not words:
        return []

    sorted_words = sorted(words, key=lambda word: (word[0][1], word[0][0]))
    lines: list[list[tuple[tuple[float, float, float, float], str]]] = []

    for word in sorted_words:
        bbox, _text = word
        y_mid = (bbox[1] + bbox[3]) / 2
        if not lines:
            lines.append([word])
            continue
        last_line = lines[-1]
        last_mid = sum((item[0][1] + item[0][3]) / 2 for item in last_line) / len(last_line)
        if abs(y_mid - last_mid) <= 8:
            last_line.append(word)
        else:
            lines.append([word])

    items: list[LayoutItem] = []
    for line in lines:
        line_sorted = sorted(line, key=lambda word: word[0][0])
        text = " ".join(word[1] for word in line_sorted)
        x0 = min(word[0][0] for word in line_sorted)
        y0 = min(word[0][1] for word in line_sorted)
        x1 = max(word[0][2] for word in line_sorted)
        y1 = max(word[0][3] for word in line_sorted)
        items.append(LayoutItem("ocr", page_num, (x0, y0, x1, y1), text))
    return items


def extract_text_items_from_page(page: fitz.Page, page_num: int) -> list[LayoutItem]:
    page_dict = page.get_text("dict", sort=True)
    items: list[LayoutItem] = []

    for block in page_dict.get("blocks", []):
        block_type = block.get("type")
        bbox = tuple(float(value) for value in block.get("bbox", (0, 0, 0, 0)))

        if block_type == 1:
            items.append(
                LayoutItem(
                    "image",
                    page_num,
                    bbox,
                    "[imagen detectada]",
                    {
                        "ext": block.get("ext", "png"),
                        "image": block.get("image"),
                    },
                )
            )
            continue

        if block_type != 0:
            continue

        for line in block.get("lines", []):
            line_bbox = tuple(float(value) for value in line.get("bbox", bbox))
            spans = line.get("spans", [])
            text = normalize_text(" ".join(span.get("text", "") for span in spans))
            if text:
                items.append(LayoutItem("text", page_num, line_bbox, text))

    return items


def extract_table_items(pdf_path: Path, page_num: int) -> list[LayoutItem]:
    try:
        import pdfplumber

        with pdfplumber.open(pdf_path) as pdf:
            page = pdf.pages[page_num - 1]
            tables = page.find_tables()
            items: list[LayoutItem] = []
            for index, table in enumerate(tables, start=1):
                rows = table.extract()
                if not rows:
                    continue
                text_rows = [" | ".join(normalize_text(str(cell or "")) for cell in row) for row in rows]
                text = "\n".join(row for row in text_rows if row.strip(" |"))
                if text:
                    items.append(LayoutItem("table", page_num, tuple(float(value) for value in table.bbox), text, {"index": index}))
            return items
    except Exception:  # noqa: BLE001
        return []


def bbox_center_inside(inner: tuple[float, float, float, float], outer: tuple[float, float, float, float]) -> bool:
    x_mid = (inner[0] + inner[2]) / 2
    y_mid = (inner[1] + inner[3]) / 2
    return outer[0] <= x_mid <= outer[2] and outer[1] <= y_mid <= outer[3]


def remove_text_inside_tables(items: list[LayoutItem]) -> list[LayoutItem]:
    table_boxes = [item.bbox for item in items if item.kind == "table"]
    if not table_boxes:
        return items

    filtered: list[LayoutItem] = []
    for item in items:
        if item.kind in {"text", "ocr"} and any(bbox_center_inside(item.bbox, table_box) for table_box in table_boxes):
            continue
        filtered.append(item)
    return filtered


def is_probable_background_image(item: LayoutItem, page_width: float, page_height: float) -> bool:
    x0, y0, x1, y1 = item.bbox
    width = max(1.0, x1 - x0)
    height = max(1.0, y1 - y0)
    area_ratio = (width * height) / max(1.0, page_width * page_height)
    page_coverage_x = width / max(1.0, page_width)
    page_coverage_y = height / max(1.0, page_height)
    centered_x = page_width * 0.12 <= (x0 + x1) / 2 <= page_width * 0.88
    centered_y = page_height * 0.12 <= (y0 + y1) / 2 <= page_height * 0.88

    if area_ratio > 0.35 and centered_x and centered_y:
        return True
    if page_coverage_x > 0.75 and page_coverage_y > 0.45:
        return True
    return False


def collect_pdf_items(
    input_file: Path,
    start_page: int,
    end_page: int,
    enable_ocr: bool,
    progress: ProgressCallback | None,
    should_cancel: Callable[[], bool] | None,
) -> tuple[list[LayoutItem], dict[int, tuple[float, float]], int]:
    items: list[LayoutItem] = []
    page_sizes: dict[int, tuple[float, float]] = {}
    has_ocr = ocr_engine_available() if enable_ocr else False

    with fitz.open(input_file) as document:
        total_pages = document.page_count
        final_page = total_pages if end_page == 0 else min(end_page, total_pages)
        if start_page < 1 or start_page > final_page:
            raise ValueError(f"Rango invalido: inicio={start_page}, fin={final_page}, total={total_pages}")

        if enable_ocr and not has_ocr:
            log(progress, "WARN", "OCR para paginas escaneadas requiere RapidOCR o Tesseract.")

        for page_index in range(start_page - 1, final_page):
            if should_cancel and should_cancel():
                raise RuntimeError("Proceso cancelado por el usuario.")

            page_num = page_index + 1
            page = document.load_page(page_index)
            rect = page.rect
            page_sizes[page_num] = (float(rect.width), float(rect.height))
            log(progress, "INFO", f"Pagina {page_num}: analizando texto, imagenes y coordenadas...")

            page_items = extract_text_items_from_page(page, page_num)
            text_length = sum(len(item.text) for item in page_items if item.kind == "text")
            page_items.extend(extract_table_items(input_file, page_num))
            page_items = remove_text_inside_tables(page_items)

            if enable_ocr and has_ocr and text_length < 40:
                pixmap = page.get_pixmap(matrix=fitz.Matrix(2, 2), alpha=False)
                fd, tmp_name = tempfile.mkstemp(suffix=".png")
                os.close(fd)
                tmp_path = Path(tmp_name)
                pixmap.save(tmp_path)
                try:
                    with Image.open(tmp_path) as image:
                        ocr_words = ocr_image(image)
                    page_items.extend(words_to_lines(ocr_words, page_num))
                finally:
                    tmp_path.unlink(missing_ok=True)

            items.extend(page_items)

    return items, page_sizes, total_pages


def collect_image_items(input_file: Path, enable_ocr: bool, progress: ProgressCallback | None) -> tuple[list[LayoutItem], dict[int, tuple[float, float]], int]:
    with Image.open(input_file) as image:
        width, height = image.size
        page_sizes = {1: (float(width), float(height))}
        log(progress, "INFO", "Imagen: detectando texto por OCR...")
        if not enable_ocr or not ocr_engine_available():
            log(progress, "WARN", "Para imagenes se necesita RapidOCR o Tesseract.")
            return [LayoutItem("image", 1, (0, 0, width, height), "[imagen sin OCR disponible]")], page_sizes, 1
        words = ocr_image(image)
        return words_to_lines(words, 1), page_sizes, 1


def repeated_text_candidates(items: list[LayoutItem], total_pages: int) -> set[str]:
    by_text: dict[str, set[int]] = {}
    for item in items:
        if item.kind not in {"text", "ocr"}:
            continue
        text = normalize_text(item.text).lower()
        if len(text) < 4:
            continue
        by_text.setdefault(text, set()).add(item.page)
    threshold = max(2, int(total_pages * 0.55))
    return {text for text, pages in by_text.items() if len(pages) >= threshold}


def filter_background_items(items: list[LayoutItem], page_sizes: dict[int, tuple[float, float]], total_pages: int) -> tuple[list[LayoutItem], int]:
    repeated = repeated_text_candidates(items, total_pages)
    kept: list[LayoutItem] = []
    ignored = 0

    for item in items:
        width, height = page_sizes.get(item.page, (1.0, 1.0))
        if item.kind in {"text", "ocr"} and is_probable_watermark(item, width, height, repeated):
            ignored += 1
            continue
        if item.kind == "image" and is_probable_background_image(item, width, height):
            ignored += 1
            continue
        kept.append(item)

    return kept, ignored


def layout_items_to_text(items: list[LayoutItem], page_sizes: dict[int, tuple[float, float]]) -> str:
    parts: list[str] = []
    pages = sorted({item.page for item in items})

    for page in pages:
        width, _height = page_sizes.get(page, (612.0, 792.0))
        parts.append(f"\n===== PAGINA {page} =====\n")
        page_items = sorted((item for item in items if item.page == page), key=lambda item: (item.bbox[1], item.bbox[0], item.kind))
        last_y: float | None = None

        for item in page_items:
            if last_y is not None and item.bbox[1] - last_y > 18:
                parts.append("")
            last_y = item.bbox[1]
            indent = " " * min(40, max(0, int((item.bbox[0] / max(width, 1.0)) * 40)))
            if item.kind == "image":
                parts.append(f"{indent}[IMAGEN] bbox={format_bbox(item.bbox)}")
            elif item.kind == "table":
                parts.append(f"{indent}[TABLA]")
                parts.extend(f"{indent}{line}" for line in item.text.splitlines())
            else:
                parts.append(f"{indent}{item.text}")

    return "\n".join(parts).strip() + "\n"


def format_bbox(bbox: tuple[float, float, float, float]) -> str:
    return ",".join(str(round(value, 1)) for value in bbox)


def write_layout_docx(items: list[LayoutItem], page_sizes: dict[int, tuple[float, float]], output_file: Path) -> None:
    document = Document()
    section = document.sections[0]
    section.left_margin = Inches(0.55)
    section.right_margin = Inches(0.55)
    section.top_margin = Inches(0.5)
    section.bottom_margin = Inches(0.5)

    document.add_heading("Texto extraido del documento", level=1)
    current_page: int | None = None

    for item in sorted(items, key=lambda value: (value.page, value.bbox[1], value.bbox[0], value.kind)):
        if current_page != item.page:
            current_page = item.page
            if current_page != 1:
                document.add_page_break()
            document.add_heading(f"Pagina {item.page}", level=2)

        paragraph = document.add_paragraph()
        page_width, _page_height = page_sizes.get(item.page, (612.0, 792.0))
        paragraph.paragraph_format.left_indent = Inches(min(3.5, max(0.0, item.bbox[0] / max(page_width, 1.0) * 4.5)))
        if item.kind == "image":
            run = paragraph.add_run(f"[IMAGEN DETECTADA] bbox={format_bbox(item.bbox)}")
            run.italic = True
        elif item.kind == "table":
            run = paragraph.add_run("[TABLA DETECTADA]")
            run.bold = True
            for line in item.text.splitlines():
                document.add_paragraph(line)
        else:
            paragraph.add_run(item.text)

        for run in paragraph.runs:
            run.font.size = Pt(9)

    document.save(output_file)


def points_to_inches(value: float) -> float:
    return value / 72.0


def region_for(item: LayoutItem, page_height: float) -> str:
    y_mid = (item.bbox[1] + item.bbox[3]) / 2
    if y_mid <= page_height * 0.16:
        return "header"
    if y_mid >= page_height * 0.86:
        return "footer"
    return "body"


def add_text_paragraph(container: Any, item: LayoutItem, page_width: float, font_size: int = 8) -> None:
    paragraph = container.add_paragraph()
    paragraph.paragraph_format.space_after = Pt(1)
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.left_indent = Inches(min(4.5, max(0.0, item.bbox[0] / max(page_width, 1.0) * 5.8)))
    run = paragraph.add_run(item.text)
    run.font.name = "Arial"
    run.font.size = Pt(font_size)


def add_image_paragraph(container: Any, item: LayoutItem, page_width: float) -> bool:
    image_bytes = item.meta.get("image")
    if not image_bytes:
        paragraph = container.add_paragraph()
        paragraph.add_run(f"[IMAGEN DETECTADA] bbox={format_bbox(item.bbox)}").italic = True
        return False

    image_width_points = max(12.0, item.bbox[2] - item.bbox[0])
    target_width = min(2.4, max(0.35, points_to_inches(image_width_points)))
    paragraph = container.add_paragraph()
    paragraph.paragraph_format.left_indent = Inches(min(4.5, max(0.0, item.bbox[0] / max(page_width, 1.0) * 5.8)))
    if item.bbox[0] > page_width * 0.66:
        paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    elif item.bbox[0] > page_width * 0.33:
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    else:
        paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run = paragraph.add_run()
    run.add_picture(BytesIO(image_bytes), width=Inches(target_width))
    return True


def add_table_text(container: Any, item: LayoutItem) -> None:
    paragraph = container.add_paragraph()
    run = paragraph.add_run("[TABLA DETECTADA]")
    run.bold = True
    run.font.name = "Arial"
    run.font.size = Pt(8)

    for line in item.text.splitlines():
        row_paragraph = container.add_paragraph()
        row_paragraph.paragraph_format.space_after = Pt(0)
        row = row_paragraph.add_run(line)
        row.font.name = "Courier New"
        row.font.size = Pt(6)


def add_structured_item(container: Any, item: LayoutItem, page_width: float) -> None:
    if item.kind == "image":
        add_image_paragraph(container, item, page_width)
    elif item.kind == "table":
        add_table_text(container, item)
    else:
        add_text_paragraph(container, item, page_width)


def configure_section(section: Any, page_size: tuple[float, float]) -> None:
    width, height = page_size
    section.page_width = Inches(points_to_inches(width))
    section.page_height = Inches(points_to_inches(height))
    section.left_margin = Inches(0.35)
    section.right_margin = Inches(0.35)
    section.top_margin = Inches(0.45)
    section.bottom_margin = Inches(0.45)
    section.header_distance = Inches(0.12)
    section.footer_distance = Inches(0.12)


def clear_default_paragraph(container: Any) -> None:
    if container.paragraphs and not container.paragraphs[0].text:
        paragraph = container.paragraphs[0]
        element = paragraph._element
        element.getparent().remove(element)


def write_structured_docx(items: list[LayoutItem], page_sizes: dict[int, tuple[float, float]], output_file: Path) -> None:
    document = Document()
    pages = sorted(page_sizes)

    for page_index, page in enumerate(pages):
        section = document.sections[0] if page_index == 0 else document.add_section(WD_SECTION.NEW_PAGE)
        configure_section(section, page_sizes[page])

        if page_index > 0:
            section.header.is_linked_to_previous = False
            section.footer.is_linked_to_previous = False

        page_width, page_height = page_sizes[page]
        page_items = sorted((item for item in items if item.page == page), key=lambda value: (value.bbox[1], value.bbox[0], value.kind))
        header_items = [item for item in page_items if region_for(item, page_height) == "header"]
        body_items = [item for item in page_items if region_for(item, page_height) == "body"]
        footer_items = [item for item in page_items if region_for(item, page_height) == "footer"]

        clear_default_paragraph(section.header)
        clear_default_paragraph(section.footer)

        for item in header_items:
            add_structured_item(section.header, item, page_width)

        if page_index > 0 and not document.paragraphs[-1].text:
            document.paragraphs[-1].paragraph_format.space_after = Pt(0)

        body_title = document.add_paragraph()
        body_title.paragraph_format.space_after = Pt(3)
        title_run = body_title.add_run(f"Pagina {page}")
        title_run.bold = True
        title_run.font.name = "Arial"
        title_run.font.size = Pt(9)

        for item in body_items:
            add_structured_item(document, item, page_width)

        for item in footer_items:
            add_structured_item(section.footer, item, page_width)

    document.save(output_file)


def write_output(
    items: list[LayoutItem],
    page_sizes: dict[int, tuple[float, float]],
    output_file: Path,
    layout_mode: DocumentLayoutMode,
) -> None:
    output_file.parent.mkdir(parents=True, exist_ok=True)
    suffix = output_file.suffix.lower()
    if suffix == ".txt":
        output_file.write_text(layout_items_to_text(items, page_sizes), encoding="utf-8")
    elif suffix == ".docx":
        if layout_mode == "structured":
            write_structured_docx(items, page_sizes, output_file)
        else:
            write_layout_docx(items, page_sizes, output_file)
    else:
        raise ValueError("El modo documento_ocr solo permite salida .docx o .txt.")


def convert_document_to_text(
    input_file: Path,
    output_file: Path,
    start_page: int = 1,
    end_page: int = 0,
    enable_ocr: bool = True,
    layout_mode: DocumentLayoutMode = "text",
    progress: ProgressCallback | None = None,
    should_cancel: Callable[[], bool] | None = None,
) -> DocumentConversionResult:
    suffix = input_file.suffix.lower()
    if suffix == ".pdf":
        items, page_sizes, total_pages = collect_pdf_items(input_file, start_page, end_page, enable_ocr, progress, should_cancel)
    elif suffix in IMAGE_EXTENSIONS:
        items, page_sizes, total_pages = collect_image_items(input_file, enable_ocr, progress)
    else:
        raise ValueError("Entrada no soportada. Usa PDF o imagen: png, jpg, jpeg, tif, bmp, webp.")

    filtered_items, ignored = filter_background_items(items, page_sizes, total_pages)
    write_output(filtered_items, page_sizes, output_file, layout_mode)

    result = DocumentConversionResult(output_file=output_file, total_pages=total_pages, ignored_items=ignored)
    result.text_items = sum(1 for item in filtered_items if item.kind == "text")
    result.image_items = sum(1 for item in filtered_items if item.kind == "image")
    result.table_items = sum(1 for item in filtered_items if item.kind == "table")
    result.ocr_items = sum(1 for item in filtered_items if item.kind == "ocr")
    log(progress, "OK", f"Documento generado: {output_file}")
    log(progress, "INFO", f"Elementos: texto={result.text_items}, OCR={result.ocr_items}, imagenes={result.image_items}, tablas={result.table_items}, ignorados={ignored}")
    return result
