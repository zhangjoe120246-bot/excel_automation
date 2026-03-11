from __future__ import annotations

from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from app.config import OUTPUT_DIR, SAMPLE_DATA_DIR
from app.excel_service import bootstrap_assets, create_sample_assets, export_quote_to_excel, parse_quote_input
from app.exceptions import QuoteAutomationError
from app.messages import (
    APP_TITLE,
    HELPER_TEXT,
    READY_TEXT,
    UI_BROWSE,
    UI_ERROR_TITLE,
    UI_EXPORT_PDF,
    UI_GENERATE,
    UI_INPUT_LABEL,
    UI_OUTPUT_LABEL,
    UI_SUCCESS_TITLE,
    UI_UNEXPECTED_TITLE,
    UI_VERSION_LABEL,
)
from app.pdf_service import export_quote_to_pdf
from app.config import SETTINGS


class QuoteAutomationApp:
    def __init__(self) -> None:
        bootstrap_assets()
        self.root = tk.Tk()
        self.root.title(APP_TITLE)
        self.root.geometry("640x320")
        self.input_path = tk.StringVar(value=str(create_sample_assets(SAMPLE_DATA_DIR / "sample_quote_input.xlsx")))
        self.output_dir = tk.StringVar(value=str(OUTPUT_DIR))
        self.export_pdf = tk.BooleanVar(value=False)
        self.status_text = tk.StringVar(value=READY_TEXT)
        self._build()

    def _build(self) -> None:
        frame = ttk.Frame(self.root, padding=16)
        frame.pack(fill="both", expand=True)

        ttk.Label(frame, text=UI_INPUT_LABEL).grid(row=0, column=0, sticky="w")
        ttk.Entry(frame, textvariable=self.input_path, width=60).grid(row=1, column=0, sticky="ew", padx=(0, 8))
        ttk.Button(frame, text=UI_BROWSE, command=self._pick_input).grid(row=1, column=1, sticky="ew")

        ttk.Label(frame, text=UI_OUTPUT_LABEL).grid(row=2, column=0, sticky="w", pady=(16, 0))
        ttk.Entry(frame, textvariable=self.output_dir, width=60).grid(row=3, column=0, sticky="ew", padx=(0, 8))
        ttk.Button(frame, text=UI_BROWSE, command=self._pick_output).grid(row=3, column=1, sticky="ew")

        ttk.Checkbutton(frame, text=UI_EXPORT_PDF, variable=self.export_pdf).grid(row=4, column=0, sticky="w", pady=(16, 0))
        ttk.Button(frame, text=UI_GENERATE, command=self._generate_quote).grid(row=5, column=0, sticky="w", pady=(20, 0))
        ttk.Label(frame, textvariable=self.status_text, foreground="#1F4E78").grid(row=6, column=0, columnspan=2, sticky="w", pady=(20, 0))
        ttk.Label(frame, text=UI_VERSION_LABEL.format(version=SETTINGS.version)).grid(row=7, column=0, sticky="w", pady=(8, 0))
        ttk.Label(frame, text=HELPER_TEXT, justify="left").grid(row=8, column=0, columnspan=2, sticky="w", pady=(12, 0))

        frame.columnconfigure(0, weight=1)

    def _pick_input(self) -> None:
        file_path = filedialog.askopenfilename(filetypes=[("Excel Files", "*.xlsx")])
        if file_path:
            self.input_path.set(file_path)

    def _pick_output(self) -> None:
        directory = filedialog.askdirectory()
        if directory:
            self.output_dir.set(directory)

    def _generate_quote(self) -> None:
        try:
            document = parse_quote_input(Path(self.input_path.get()))
            excel_path = export_quote_to_excel(document, Path(self.output_dir.get()))
            extra_message = ""
            if self.export_pdf.get():
                pdf_path = excel_path.with_suffix(".pdf")
                export_quote_to_pdf(document, pdf_path)
                extra_message = f"\nPDF: {pdf_path}"
            self.status_text.set(f"报价单已生成：{excel_path}")
            messagebox.showinfo(UI_SUCCESS_TITLE, f"报价单生成成功。\nExcel: {excel_path}{extra_message}")
        except QuoteAutomationError as exc:
            self.status_text.set(str(exc))
            messagebox.showerror(UI_ERROR_TITLE, str(exc))
        except Exception as exc:  # pragma: no cover
            self.status_text.set(str(exc))
            messagebox.showerror(UI_UNEXPECTED_TITLE, str(exc))

    def run(self) -> None:
        self.root.mainloop()


def run_ui() -> None:
    QuoteAutomationApp().run()
