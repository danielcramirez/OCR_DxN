from __future__ import annotations

from pathlib import Path
import os
import queue
import re
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from typing import Callable

from ocr_dxn import ExtractionConfig, run_extraction
from ocr_dxn.extractor import ExtractionCancelled


class OcrDxnApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("OCR DxN - Extractor PDF")
        self.geometry("980x680")
        self.minsize(860, 620)

        self.message_queue: queue.Queue[tuple[str, str]] = queue.Queue()
        self.worker: threading.Thread | None = None
        self.cancel_requested = False
        self.total_pages_to_process = 0
        self.completed_pages = 0

        self.pdf_path = tk.StringVar()
        self.output_dir = tk.StringVar(value=str(Path.cwd() / "salida"))
        self.output_name = tk.StringVar(value="documento_convertido.docx")
        self.pages_dir_name = tk.StringVar(value="paginas")
        self.start_page = tk.IntVar(value=1)
        self.end_page = tk.IntVar(value=0)
        self.mode = tk.StringVar(value="todos")
        self.page_format = tk.StringVar(value="csv")
        self.extraction_kind = tk.StringVar(value="documento_ocr")
        self.document_layout = tk.StringVar(value="text")
        self.resume = tk.BooleanVar(value=True)
        self.restart = tk.BooleanVar(value=False)
        self.merge_pages = tk.BooleanVar(value=True)
        self.stop_on_error = tk.BooleanVar(value=False)
        self.progress_value = tk.DoubleVar(value=0)
        self.status_text = tk.StringVar(value="Listo")

        self._build_ui()
        self.after(150, self._drain_queue)

    def _build_ui(self) -> None:
        self.columnconfigure(0, weight=1)
        self.rowconfigure(1, weight=1)

        header = ttk.Frame(self, padding=(18, 16, 18, 8))
        header.grid(row=0, column=0, sticky="ew")
        header.columnconfigure(0, weight=1)

        ttk.Label(header, text="OCR DxN", font=("Segoe UI", 18, "bold")).grid(row=0, column=0, sticky="w")
        ttk.Label(header, text="Conversion de PDF o imagen a texto estructurado, con soporte para tablas", font=("Segoe UI", 10)).grid(row=1, column=0, sticky="w")

        body = ttk.Frame(self, padding=(18, 8, 18, 12))
        body.grid(row=1, column=0, sticky="nsew")
        body.columnconfigure(0, weight=0)
        body.columnconfigure(1, weight=1)
        body.rowconfigure(0, weight=1)

        form = ttk.LabelFrame(body, text="Configuracion", padding=12)
        form.grid(row=0, column=0, sticky="nsw", padx=(0, 12))
        form.columnconfigure(1, weight=1)

        self._path_row(form, 0, "PDF/Imagen", self.pdf_path, self._browse_pdf)
        self._path_row(form, 1, "Salida", self.output_dir, self._browse_output_dir)

        ttk.Label(form, text="Archivo final").grid(row=2, column=0, sticky="w", pady=6)
        ttk.Entry(form, textvariable=self.output_name, width=34).grid(row=2, column=1, sticky="ew", pady=6)

        ttk.Label(form, text="Formato final").grid(row=3, column=0, sticky="w", pady=6)
        self.output_format = tk.StringVar(value="docx")
        ttk.Combobox(
            form,
            textvariable=self.output_format,
            values=("docx", "txt", "csv", "xlsx"),
            state="readonly",
        ).grid(row=3, column=1, sticky="ew", pady=6)
        self.output_format.trace_add("write", self._sync_output_extension)

        ttk.Label(form, text="Carpeta paginas").grid(row=4, column=0, sticky="w", pady=6)
        ttk.Entry(form, textvariable=self.pages_dir_name).grid(row=4, column=1, sticky="ew", pady=6)

        range_frame = ttk.Frame(form)
        range_frame.grid(row=5, column=0, columnspan=2, sticky="ew", pady=6)
        ttk.Label(range_frame, text="Paginas").pack(side="left")
        ttk.Spinbox(range_frame, from_=1, to=99999, textvariable=self.start_page, width=8).pack(side="left", padx=(12, 6))
        ttk.Label(range_frame, text="a").pack(side="left")
        ttk.Spinbox(range_frame, from_=0, to=99999, textvariable=self.end_page, width=8).pack(side="left", padx=6)
        ttk.Label(range_frame, text="0 = ultima").pack(side="left", padx=(8, 0))

        ttk.Label(form, text="Tipo").grid(row=6, column=0, sticky="w", pady=6)
        ttk.Combobox(
            form,
            textvariable=self.extraction_kind,
            values=("documento_ocr", "columnas_objetivo", "todas"),
            state="readonly",
        ).grid(row=6, column=1, sticky="ew", pady=6)
        self.extraction_kind.trace_add("write", self._sync_mode_format)

        ttk.Label(form, text="Word").grid(row=7, column=0, sticky="w", pady=6)
        layout_frame = ttk.Frame(form)
        layout_frame.grid(row=7, column=1, sticky="ew", pady=6)
        ttk.Radiobutton(layout_frame, text="Solo texto", variable=self.document_layout, value="text").pack(side="left")
        ttk.Radiobutton(layout_frame, text="Pagina con estructura", variable=self.document_layout, value="structured").pack(side="left", padx=(10, 0))

        ttk.Label(form, text="Modo").grid(row=8, column=0, sticky="w", pady=6)
        ttk.Combobox(
            form,
            textvariable=self.mode,
            values=("todos", "auto", "lineas", "texto"),
            state="readonly",
        ).grid(row=8, column=1, sticky="ew", pady=6)

        ttk.Label(form, text="Formato paginas").grid(row=9, column=0, sticky="w", pady=6)
        ttk.Combobox(
            form,
            textvariable=self.page_format,
            values=("csv", "xlsx"),
            state="readonly",
        ).grid(row=9, column=1, sticky="ew", pady=6)

        checks = ttk.Frame(form)
        checks.grid(row=10, column=0, columnspan=2, sticky="ew", pady=(10, 4))
        ttk.Checkbutton(checks, text="Reanudar", variable=self.resume).grid(row=0, column=0, sticky="w")
        ttk.Checkbutton(checks, text="Reiniciar paginas", variable=self.restart).grid(row=1, column=0, sticky="w")
        ttk.Checkbutton(checks, text="Unir al final", variable=self.merge_pages).grid(row=2, column=0, sticky="w")
        ttk.Checkbutton(checks, text="Detener en error", variable=self.stop_on_error).grid(row=3, column=0, sticky="w")

        actions = ttk.Frame(form)
        actions.grid(row=11, column=0, columnspan=2, sticky="ew", pady=(14, 0))
        actions.columnconfigure(0, weight=1)
        actions.columnconfigure(1, weight=1)
        self.start_button = ttk.Button(actions, text="Iniciar", command=self._start)
        self.start_button.grid(row=0, column=0, sticky="ew", padx=(0, 6))
        self.cancel_button = ttk.Button(actions, text="Cancelar", command=self._cancel, state="disabled")
        self.cancel_button.grid(row=0, column=1, sticky="ew", padx=(6, 0))

        ttk.Button(form, text="Abrir carpeta salida", command=self._open_output_dir).grid(
            row=12,
            column=0,
            columnspan=2,
            sticky="ew",
            pady=(10, 0),
        )

        console_frame = ttk.LabelFrame(body, text="Progreso", padding=12)
        console_frame.grid(row=0, column=1, sticky="nsew")
        console_frame.columnconfigure(0, weight=1)
        console_frame.rowconfigure(1, weight=1)

        ttk.Progressbar(console_frame, variable=self.progress_value, maximum=100).grid(row=0, column=0, sticky="ew")

        self.log_text = tk.Text(console_frame, wrap="word", height=18, state="disabled", font=("Consolas", 10))
        self.log_text.grid(row=1, column=0, sticky="nsew", pady=(10, 0))
        scrollbar = ttk.Scrollbar(console_frame, orient="vertical", command=self.log_text.yview)
        scrollbar.grid(row=1, column=1, sticky="ns", pady=(10, 0))
        self.log_text.configure(yscrollcommand=scrollbar.set)

        footer = ttk.Frame(self, padding=(18, 0, 18, 14))
        footer.grid(row=2, column=0, sticky="ew")
        footer.columnconfigure(0, weight=1)
        ttk.Label(footer, textvariable=self.status_text).grid(row=0, column=0, sticky="w")

    def _path_row(self, parent: ttk.Frame, row: int, label: str, variable: tk.StringVar, command: Callable[[], None]) -> None:
        ttk.Label(parent, text=label).grid(row=row, column=0, sticky="w", pady=6)
        ttk.Entry(parent, textvariable=variable, width=34).grid(row=row, column=1, sticky="ew", pady=6, padx=(0, 6))
        ttk.Button(parent, text="Buscar", command=command).grid(row=row, column=2, sticky="e", pady=6)

    def _browse_pdf(self) -> None:
        path = filedialog.askopenfilename(
            title="Seleccionar PDF o imagen",
            filetypes=[
                ("PDF o imagen", "*.pdf *.png *.jpg *.jpeg *.tif *.tiff *.bmp *.webp"),
                ("PDF", "*.pdf"),
                ("Imagenes", "*.png *.jpg *.jpeg *.tif *.tiff *.bmp *.webp"),
                ("Todos", "*.*"),
            ],
        )
        if path:
            self.pdf_path.set(path)

    def _browse_output_dir(self) -> None:
        path = filedialog.askdirectory(title="Seleccionar carpeta de salida")
        if path:
            self.output_dir.set(path)

    def _sync_output_extension(self, *_args: object) -> None:
        name = self.output_name.get().strip() or "datos_finales.csv"
        path = Path(name)
        suffix = f".{self.output_format.get()}"
        self.output_name.set(str(path.with_suffix(suffix)))

    def _sync_mode_format(self, *_args: object) -> None:
        kind = self.extraction_kind.get()
        current_format = self.output_format.get()
        if kind == "documento_ocr" and current_format not in {"docx", "txt"}:
            self.output_format.set("docx")
        elif kind != "documento_ocr" and current_format == "txt":
            self.output_format.set("csv")

    def _open_output_dir(self) -> None:
        path = Path(self.output_dir.get())
        path.mkdir(parents=True, exist_ok=True)
        os.startfile(path)  # noqa: S606

    def _append_log(self, level: str, message: str) -> None:
        self.log_text.configure(state="normal")
        self.log_text.insert("end", f"[{level}] {message}\n")
        self.log_text.see("end")
        self.log_text.configure(state="disabled")
        self.status_text.set(message)

    def _progress(self, level: str, message: str) -> None:
        self.message_queue.put((level, message))

    def _build_config(self) -> ExtractionConfig:
        output_dir = Path(self.output_dir.get()).expanduser()
        output_name = self.output_name.get().strip()
        if not output_name:
            output_name = f"documento_convertido.{self.output_format.get()}"
        else:
            output_name = str(Path(output_name).with_suffix(f".{self.output_format.get()}"))

        return ExtractionConfig(
            pdf_path=Path(self.pdf_path.get()).expanduser(),
            output_file=output_dir / output_name,
            pages_dir=output_dir / self.pages_dir_name.get().strip(),
            start_page=int(self.start_page.get()),
            end_page=int(self.end_page.get()),
            mode=self.mode.get(),  # type: ignore[arg-type]
            page_format=self.page_format.get(),  # type: ignore[arg-type]
            extraction_kind=self.extraction_kind.get(),  # type: ignore[arg-type]
            resume=bool(self.resume.get()),
            restart=bool(self.restart.get()),
            merge_pages=bool(self.merge_pages.get()),
            stop_on_error=bool(self.stop_on_error.get()),
            document_layout=self.document_layout.get(),  # type: ignore[arg-type]
        )

    def _start(self) -> None:
        if self.worker and self.worker.is_alive():
            return

        try:
            config = self._build_config()
        except Exception as exc:  # noqa: BLE001
            messagebox.showerror("Configuracion invalida", str(exc))
            return

        self.cancel_requested = False
        self.total_pages_to_process = 0
        self.completed_pages = 0
        self.progress_value.set(0)
        self.start_button.configure(state="disabled")
        self.cancel_button.configure(state="normal")
        self._append_log("INFO", "Iniciando proceso...")

        self.worker = threading.Thread(target=self._run_worker, args=(config,), daemon=True)
        self.worker.start()

    def _run_worker(self, config: ExtractionConfig) -> None:
        try:
            result = run_extraction(config, self._progress, lambda: self.cancel_requested)
            self.message_queue.put(("DONE", f"Finalizado: {result.rows_extracted} filas extraidas."))
        except ExtractionCancelled as exc:
            self.message_queue.put(("CANCELLED", str(exc)))
        except Exception as exc:  # noqa: BLE001
            self.message_queue.put(("FAILED", str(exc)))

    def _cancel(self) -> None:
        self.cancel_requested = True
        self.status_text.set("Cancelando al terminar la pagina actual...")

    def _drain_queue(self) -> None:
        try:
            while True:
                level, message = self.message_queue.get_nowait()
                if level in {"DONE", "CANCELLED", "FAILED"}:
                    self._append_log(level, message)
                    self.start_button.configure(state="normal")
                    self.cancel_button.configure(state="disabled")
                    self.progress_value.set(100 if level == "DONE" else self.progress_value.get())
                    if level == "FAILED":
                        messagebox.showerror("Error", message)
                    elif level == "DONE":
                        messagebox.showinfo("Proceso finalizado", message)
                else:
                    self._append_log(level, message)
                    self._update_progress_from_message(message)
        except queue.Empty:
            pass
        self.after(150, self._drain_queue)

    def _update_progress_from_message(self, message: str) -> None:
        range_match = re.search(r"Procesando paginas (\d+)-(\d+)", message)
        if range_match:
            start = int(range_match.group(1))
            end = int(range_match.group(2))
            self.total_pages_to_process = max(1, end - start + 1)
            self.completed_pages = 0
            self.progress_value.set(0)
            return

        completed_markers = (
            "ya existe, se omite",
            "filas guardadas",
            "sin datos detectados",
            "error grave",
        )
        if message.startswith("Pagina ") and any(marker in message for marker in completed_markers):
            self.completed_pages += 1
            if self.total_pages_to_process:
                percent = (self.completed_pages / self.total_pages_to_process) * 100
                self.progress_value.set(min(99, percent))


def main() -> None:
    app = OcrDxnApp()
    app.mainloop()


if __name__ == "__main__":
    main()
