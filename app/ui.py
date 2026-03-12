from __future__ import annotations

from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from app.config import OUTPUT_DIR, SAMPLE_DATA_DIR, SETTINGS
from app.docx_service import export_quote_to_docx
from app.excel_service import bootstrap_assets, create_sample_assets, export_quote_to_excel, parse_quote_input
from app.exceptions import QuoteAutomationError
from app.html_service import export_quote_to_html
from app.messages import (
    APP_TITLE,
    HELPER_TEXT,
    READY_TEXT,
    UI_BROWSE,
    UI_ERROR_TITLE,
    UI_EXPORT_DOCX,
    UI_EXPORT_HTML,
    UI_EXPORT_PDF,
    UI_EXPORT_PNG,
    UI_GENERATE,
    UI_INPUT_LABEL,
    UI_OUTPUT_LABEL,
    UI_SUCCESS_TITLE,
    UI_TEMPLATE_LABEL,
    UI_UNEXPECTED_TITLE,
    UI_VERSION_LABEL,
)
from app.output_utils import build_output_filename
from app.pdf_service import export_quote_to_pdf
from app.png_service import export_quote_to_png
from app.template_registry import list_templates


class QuoteAutomationApp:
    def __init__(self) -> None:
        bootstrap_assets()
        self.root = tk.Tk()
        self.root.title(APP_TITLE)
        self.root.geometry("780x400")
        self.input_path = tk.StringVar(value=str(create_sample_assets(SAMPLE_DATA_DIR / "sample_quote_input.xlsx")))
        self.output_dir = tk.StringVar(value=str(OUTPUT_DIR))
        self.template_name = tk.StringVar(value="simple")
        self.export_pdf = tk.BooleanVar(value=True)
        self.export_html = tk.BooleanVar(value=True)
        self.export_docx = tk.BooleanVar(value=False)
        self.export_png = tk.BooleanVar(value=False)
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

        ttk.Label(frame, text=UI_TEMPLATE_LABEL).grid(row=4, column=0, sticky="w", pady=(16, 0))
        template_box = ttk.Combobox(
            frame,
            state="readonly",
            textvariable=self.template_name,
            values=[template.name for template in list_templates()],
        )
        template_box.grid(row=5, column=0, sticky="w")

        options_frame = ttk.Frame(frame)
        options_frame.grid(row=6, column=0, columnspan=2, sticky="w", pady=(16, 0))
        ttk.Checkbutton(options_frame, text=UI_EXPORT_PDF, variable=self.export_pdf).pack(side="left", padx=(0, 12))
        ttk.Checkbutton(options_frame, text=UI_EXPORT_HTML, variable=self.export_html).pack(side="left", padx=(0, 12))
        ttk.Checkbutton(options_frame, text=UI_EXPORT_DOCX, variable=self.export_docx).pack(side="left", padx=(0, 12))
        ttk.Checkbutton(options_frame, text=UI_EXPORT_PNG, variable=self.export_png).pack(side="left")

        ttk.Button(frame, text=UI_GENERATE, command=self._generate_quote).grid(row=7, column=0, sticky="w", pady=(20, 0))
        ttk.Label(frame, textvariable=self.status_text, foreground="#1F4E78").grid(row=8, column=0, columnspan=2, sticky="w", pady=(20, 0))
        ttk.Label(frame, text=UI_VERSION_LABEL.format(version=SETTINGS.version)).grid(row=9, column=0, sticky="w", pady=(8, 0))
        ttk.Label(frame, text=HELPER_TEXT, justify="left").grid(row=10, column=0, columnspan=2, sticky="w", pady=(12, 0))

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
            document = parse_quote_input(Path(self.input_path.get()), template_name=self.template_name.get())
            base_output_dir = Path(self.output_dir.get())
            generated_paths = [str(export_quote_to_excel(document, base_output_dir))]
            if self.export_pdf.get():
                pdf_name = build_output_filename(document.customer_name, document.template_name, "pdf")
                generated_paths.append(str(export_quote_to_pdf(document, base_output_dir / pdf_name)))
            if self.export_html.get():
                generated_paths.append(str(export_quote_to_html(document, base_output_dir)))
            if self.export_docx.get():
                generated_paths.append(str(export_quote_to_docx(document, base_output_dir)))
            if self.export_png.get():
                generated_paths.append(str(export_quote_to_png(document, base_output_dir)))
            self.status_text.set("已生成文件：" + " | ".join(generated_paths))
            messagebox.showinfo(UI_SUCCESS_TITLE, "报价单生成成功。\n" + "\n".join(generated_paths))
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
