from __future__ import annotations

import argparse
from pathlib import Path

from ocr_dxn import ExtractionConfig, run_extraction


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Convierte PDF/imagenes a texto estructurado o extrae tablas.")
    parser.add_argument("--pdf", required=True, help="Ruta del PDF o imagen de entrada.")
    parser.add_argument("--salida", default="salida/documento_convertido.docx", help="Archivo final .docx, .txt, .csv o .xlsx.")
    parser.add_argument("--carpeta-paginas", default="salida/paginas", help="Carpeta de paginas exportadas.")
    parser.add_argument("--inicio", type=int, default=1, help="Pagina inicial.")
    parser.add_argument("--fin", type=int, default=0, help="Pagina final. 0 = ultima.")
    parser.add_argument("--modo", choices=["auto", "lineas", "texto", "todos"], default="todos")
    parser.add_argument("--formato-pagina", choices=["csv", "xlsx"], default="csv")
    parser.add_argument("--tipo", choices=["documento_ocr", "columnas_objetivo", "todas"], default="documento_ocr")
    parser.add_argument(
        "--diseno-word",
        choices=["text", "structured"],
        default="text",
        help="Para documento_ocr en DOCX: text = solo texto, structured = pagina con estructura, encabezado, pie y logos.",
    )
    parser.add_argument("--reanudar", action="store_true")
    parser.add_argument("--reiniciar", action="store_true")
    parser.add_argument("--sin-unir", action="store_true")
    parser.add_argument("--detener-en-error", action="store_true")
    return parser.parse_args()


def print_progress(level: str, message: str) -> None:
    print(f"[{level}] {message}")


def main() -> int:
    args = parse_args()
    config = ExtractionConfig(
        pdf_path=Path(args.pdf),
        output_file=Path(args.salida),
        pages_dir=Path(args.carpeta_paginas),
        start_page=args.inicio,
        end_page=args.fin,
        mode=args.modo,
        page_format=args.formato_pagina,
        extraction_kind=args.tipo,
        resume=args.reanudar,
        restart=args.reiniciar,
        merge_pages=not args.sin_unir,
        stop_on_error=args.detener_en_error,
        document_layout=args.diseno_word,
    )
    run_extraction(config, print_progress)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
