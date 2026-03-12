from __future__ import annotations

from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from app.config import OUTPUT_DIR, SAMPLE_DATA_DIR, SETTINGS
from app.docx_service import export_quote_to_docx
from app.excel_service import analyze_quote_input, bootstrap_assets, create_sample_assets, export_quote_to_excel, parse_quote_input
from app.exceptions import QuoteAutomationError
from app.html_service import export_quote_to_html
from app.messages import (
    APP_TITLE,
    READY_TEXT,
    UI_BROWSE,
    UI_ANALYZE,
    UI_ANALYZE_TITLE,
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
from app.template_registry import get_template, list_templates


TEMPLATE_COPY = {
    "simple": {
        "headline": "标准商务版式",
        "summary": "信息层级清楚、留白克制，适合日常正式报价与客户确认。",
        "chips": ("标准报价", "信息清晰", "直接发送"),
    },
    "apple": {
        "headline": "强调展示版式",
        "summary": "对比更强、品牌感更明显，适合方案演示与销售推进场景。",
        "chips": ("强调品牌", "更强对比", "展示优先"),
    },
}


class QuoteAutomationApp:
    def __init__(self) -> None:
        bootstrap_assets()
        self.root = tk.Tk()
        self.root.title(APP_TITLE)
        self.root.geometry("1180x860")
        self.root.minsize(1080, 780)

        self.base_bg = "#EEE5DB"
        self.shell_bg = "#F6F0E8"
        self.card_bg = "#FCF8F3"
        self.card_edge = "#D8C8B8"
        self.deep_ink = "#1F1713"
        self.muted_ink = "#51453F"
        self.hero_bg = "#1B232C"
        self.hero_edge = "#4A5966"

        sample_path = create_sample_assets(SAMPLE_DATA_DIR / "sample_quote_input.xlsx")
        self.input_path = tk.StringVar(value=str(sample_path))
        self.output_dir = tk.StringVar(value=str(OUTPUT_DIR))
        self.template_name = tk.StringVar(value="simple")
        self.template_display = tk.StringVar()
        self.export_pdf = tk.BooleanVar(value=True)
        self.export_html = tk.BooleanVar(value=True)
        self.export_docx = tk.BooleanVar(value=False)
        self.export_png = tk.BooleanVar(value=False)
        self.status_text = tk.StringVar(value=READY_TEXT)
        self.template_meta = {template.name: template for template in list_templates()}
        self.template_display_to_name = {
            self._template_selector_label(template): template.name for template in self.template_meta.values()
        }

        self.template_badge_label: tk.Label | None = None
        self.template_title_label: tk.Label | None = None
        self.template_summary_label: tk.Label | None = None
        self.template_preview_panel: tk.Frame | None = None
        self.template_preview_sheet: tk.Frame | None = None
        self.template_swatch: tk.Frame | None = None
        self.template_chip_labels: list[tk.Label] = []
        self.preview_brand_label: tk.Label | None = None
        self.preview_company_name_label: tk.Label | None = None
        self.preview_company_meta_label: tk.Label | None = None
        self.preview_quote_title_label: tk.Label | None = None
        self.preview_info_panel: tk.Frame | None = None
        self.preview_customer_title_label: tk.Label | None = None
        self.preview_customer_value_label: tk.Label | None = None
        self.preview_head_value_label: tk.Label | None = None
        self.preview_item_header_labels: list[tk.Label] = []
        self.preview_item_rows: list[tuple[tk.Label, tk.Label, tk.Label, tk.Label, tk.Label]] = []
        self.preview_total_name_label: tk.Label | None = None
        self.preview_total_value_label: tk.Label | None = None
        self.preview_notes_label: tk.Label | None = None
        self.preview_accept_label: tk.Label | None = None
        self.template_combobox: ttk.Combobox | None = None
        self.export_summary_label: tk.Label | None = None
        self.path_summary_label: tk.Label | None = None
        self.output_summary_label: tk.Label | None = None
        self.status_banner: tk.Label | None = None
        self.generate_button: tk.Button | None = None
        self.analyze_button: tk.Button | None = None
        self.hero_metric_label: tk.Label | None = None
        self.hero_caption_label: tk.Label | None = None
        self.scroll_canvas: tk.Canvas | None = None
        self.analysis_summary_label: tk.Label | None = None
        self.compatibility_label: tk.Label | None = None
        self.recent_outputs_label: tk.Label | None = None

        self._build()

    def _build(self) -> None:
        self._configure_styles()
        self.root.configure(bg=self.base_bg)

        viewport = tk.Frame(self.root, bg=self.base_bg)
        viewport.pack(fill="both", expand=True)

        canvas = tk.Canvas(viewport, bg=self.base_bg, highlightthickness=0, bd=0)
        scrollbar = ttk.Scrollbar(viewport, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        self.scroll_canvas = canvas

        shell = tk.Frame(canvas, bg=self.shell_bg, padx=22, pady=20)
        shell.bind(
            "<Configure>",
            lambda _event: canvas.configure(scrollregion=canvas.bbox("all")),
        )
        shell.bind("<Enter>", self._bind_mousewheel)
        shell.bind("<Leave>", self._unbind_mousewheel)
        canvas.bind(
            "<Configure>",
            lambda event: canvas.itemconfigure("shell_window", width=event.width),
        )
        canvas.create_window((0, 0), window=shell, anchor="nw", tags=("shell_window",))

        shell.grid_columnconfigure(0, weight=4)
        shell.grid_columnconfigure(1, weight=9)

        self._build_header(shell).grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 16))

        left_column = tk.Frame(shell, bg=self.shell_bg, width=360)
        left_column.grid(row=1, column=0, sticky="new", padx=(0, 14))
        left_column.grid_propagate(False)

        right_column = tk.Frame(shell, bg=self.shell_bg)
        right_column.grid(row=1, column=1, sticky="new")

        source_card, source_body = self._create_card(
            left_column,
            eyebrow="INTAKE",
            title="输入源",
            description="选择输入 Excel 和输出目录。",
        )
        source_card.pack(fill="x", anchor="n")
        self._build_source_card(source_body)

        action_card, action_body = self._create_card(
            left_column,
            eyebrow="OUTPUT",
            title="导出动作",
            description="先分析，再导出。",
        )
        action_card.pack(fill="x", anchor="n", pady=(14, 0))
        self._build_action_card(action_body)

        insight_card, insight_body = self._create_card(
            right_column,
            eyebrow="WORKSPACE STATUS",
            title="输入分析与导出结果",
            description="只保留当前文件状态、兼容范围和最近结果。",
        )
        insight_card.pack(fill="x", anchor="n", pady=(0, 14))
        self._build_insight_card(insight_body)

        template_card, template_body = self._create_card(
            right_column,
            eyebrow="QUOTR TEMPLATE STAGE",
            title="模板舞台与预览",
            description="按参考项目，把模板预览作为主视觉区域。",
        )
        template_card.pack(fill="x", anchor="n")
        self._build_template_card(template_body)

        for variable in (self.template_name, self.input_path, self.output_dir):
            variable.trace_add("write", self._refresh_visual_state)
        for variable in (self.export_pdf, self.export_html, self.export_docx, self.export_png):
            variable.trace_add("write", self._refresh_visual_state)

        self._refresh_visual_state()

    def _configure_styles(self) -> None:
        style = ttk.Style(self.root)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        style.configure(
            "Template.TCombobox",
            padding=8,
            arrowsize=16,
            fieldbackground="#FFFDFB",
            background="#FFFDFB",
            foreground=self.deep_ink,
            bordercolor=self.card_edge,
            lightcolor=self.card_edge,
            darkcolor=self.card_edge,
        )
        style.map(
            "Template.TCombobox",
            fieldbackground=[("readonly", "#FFFDFB")],
            foreground=[("readonly", self.deep_ink)],
            selectbackground=[("readonly", "#FFFDFB")],
            selectforeground=[("readonly", self.deep_ink)],
        )

    def _build_header(self, parent: tk.Misc) -> tk.Frame:
        hero = tk.Frame(
            parent,
            bg=self.hero_bg,
            highlightthickness=1,
            highlightbackground=self.hero_edge,
            padx=18,
            pady=14,
        )
        hero.grid_columnconfigure(0, weight=3)
        hero.grid_columnconfigure(1, weight=2)

        left = tk.Frame(hero, bg=self.hero_bg)
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 18))

        tk.Label(
            left,
            text="QUOTATION STUDIO",
            bg=self.hero_bg,
            fg="#E7A28D",
            font=("Segoe UI Semibold", 9),
        ).pack(anchor="w")
        tk.Label(
            left,
            text="Quotr 风格的本地报价工作台",
            bg=self.hero_bg,
            fg="#FFF9F2",
            font=("Georgia", 18, "bold"),
        ).pack(anchor="w", pady=(6, 4))
        tk.Label(
            left,
            text="左侧控制输入与导出，右侧把模板预览做成主画面。",
            bg=self.hero_bg,
            fg="#D0D8DF",
            font=("Segoe UI", 9),
            wraplength=420,
            justify="left",
        ).pack(anchor="w")

        badge_row = tk.Frame(left, bg=self.hero_bg)
        badge_row.pack(anchor="w", pady=(10, 0))
        for text, background, foreground in (
            ("Excel 输入", "#2A3540", "#F5E8D7"),
            ("模板切换", "#F0D3C7", "#281A16"),
            ("多格式导出", "#24313D", "#D8E1EA"),
        ):
            tk.Label(
                badge_row,
                text=text,
                bg=background,
                fg=foreground,
                font=("Segoe UI Semibold", 8),
                padx=8,
                pady=4,
            ).pack(side="left", padx=(0, 8))

        right = tk.Frame(hero, bg="#F6EFE8", highlightthickness=1, highlightbackground="#D7C6B7", padx=16, pady=14)
        right.grid(row=0, column=1, sticky="nsew")
        tk.Label(
            right,
            text="当前模板",
            bg="#F6EFE8",
            fg=self.muted_ink,
            font=("Segoe UI Semibold", 9),
        ).pack(anchor="w")
        self.hero_metric_label = tk.Label(
            right,
            text="Simple",
            bg="#F6EFE8",
            fg=self.deep_ink,
            font=("Georgia", 18, "bold"),
        )
        self.hero_metric_label.pack(anchor="w", pady=(6, 4))
        self.hero_caption_label = tk.Label(
            right,
            text="3 种格式已启用",
            bg="#F6EFE8",
            fg=self.muted_ink,
            font=("Segoe UI", 10),
        )
        self.hero_caption_label.pack(anchor="w")
        tk.Label(
            right,
            text="模板色彩、导出组合与主按钮强调色会同步联动",
            bg="#F6EFE8",
            fg=self.deep_ink,
            font=("Segoe UI", 8),
            wraplength=280,
            justify="left",
        ).pack(anchor="w", pady=(8, 0))
        return hero

    def _create_card(self, parent: tk.Misc, *, eyebrow: str, title: str, description: str) -> tuple[tk.Frame, tk.Frame]:
        card = tk.Frame(
            parent,
            bg=self.card_bg,
            highlightthickness=1,
            highlightbackground=self.card_edge,
            padx=20,
            pady=18,
        )
        tk.Label(card, text=eyebrow.upper(), bg=self.card_bg, fg="#A36C55", font=("Segoe UI Semibold", 9)).pack(anchor="w")
        tk.Label(card, text=title, bg=self.card_bg, fg=self.deep_ink, font=("Georgia", 18, "bold")).pack(
            anchor="w",
            pady=(6, 4),
        )
        tk.Label(
            card,
            text=description,
            bg=self.card_bg,
            fg=self.muted_ink,
            font=("Segoe UI", 9),
            wraplength=420,
            justify="left",
        ).pack(anchor="w", pady=(0, 14))
        body = tk.Frame(card, bg=self.card_bg)
        body.pack(fill="x")
        return card, body

    def _build_source_card(self, card: tk.Frame) -> None:
        self._build_path_field(card, UI_INPUT_LABEL, self.input_path, self._pick_input)
        self.path_summary_label = tk.Label(
            card,
            text="",
            bg=self.card_bg,
            fg=self.muted_ink,
            font=("Segoe UI", 9),
            justify="left",
            wraplength=420,
        )
        self.path_summary_label.pack(anchor="w", fill="x", pady=(6, 0))

        self._build_path_field(card, UI_OUTPUT_LABEL, self.output_dir, self._pick_output, top_pad=18)
        self.output_summary_label = tk.Label(
            card,
            text="",
            bg=self.card_bg,
            fg=self.muted_ink,
            font=("Segoe UI", 9),
            justify="left",
            wraplength=420,
        )
        self.output_summary_label.pack(anchor="w", fill="x", pady=(6, 0))

        intake_hint = tk.Frame(card, bg="#FFF9F3", highlightthickness=1, highlightbackground="#E6D7CA", padx=14, pady=12)
        intake_hint.pack(fill="x", pady=(16, 0))
        tk.Label(
            intake_hint,
            text="建议流程",
            bg="#FFF9F3",
            fg=self.muted_ink,
            font=("Segoe UI Semibold", 9),
        ).pack(anchor="w")
        tk.Label(
            intake_hint,
            text="输入 -> 分析 -> 导出",
            bg="#FFF9F3",
            fg=self.deep_ink,
            font=("Segoe UI", 10),
            justify="left",
            wraplength=420,
        ).pack(anchor="w", pady=(8, 0))

    def _build_path_field(
        self,
        card: tk.Frame,
        label_text: str,
        variable: tk.StringVar,
        command: object,
        *,
        top_pad: int = 0,
    ) -> None:
        tk.Label(card, text=label_text, bg=self.card_bg, fg=self.deep_ink, font=("Segoe UI Semibold", 10)).pack(
            anchor="w",
            pady=(top_pad, 0),
        )
        row_frame = tk.Frame(card, bg=self.card_bg)
        row_frame.pack(fill="x", pady=(8, 0))
        entry = tk.Entry(
            row_frame,
            textvariable=variable,
            font=("Segoe UI", 10),
            bd=0,
            highlightthickness=1,
            highlightbackground=self.card_edge,
            highlightcolor="#B33B4C",
            bg="#FFFDFB",
            fg=self.deep_ink,
            insertbackground=self.deep_ink,
        )
        entry.pack(side="left", fill="x", expand=True, padx=(0, 10), ipady=10)
        button = tk.Button(
            row_frame,
            text=UI_BROWSE,
            command=command,
            font=("Segoe UI Semibold", 10),
            bg="#F0E5DA",
            fg=self.deep_ink,
            activebackground="#E6D6C9",
            activeforeground=self.deep_ink,
            relief="flat",
            bd=0,
            padx=18,
            pady=10,
            cursor="hand2",
        )
        button.pack(side="right")

    def _build_insight_card(self, card: tk.Frame) -> None:
        top_row = tk.Frame(card, bg=self.card_bg)
        top_row.pack(fill="x")

        summary_panel = tk.Frame(top_row, bg="#FFF9F3", highlightthickness=1, highlightbackground="#E6D7CA", padx=14, pady=12)
        summary_panel.pack(side="left", fill="both", expand=True, padx=(0, 6))
        tk.Label(
            summary_panel,
            text="当前输入状态",
            bg="#FFF9F3",
            fg=self.muted_ink,
            font=("Segoe UI Semibold", 9),
        ).pack(anchor="w")
        self.analysis_summary_label = tk.Label(
            summary_panel,
            text="尚未分析输入文件。先点击右侧“分析输入”，再决定是否生成报价单。",
            bg="#FFF9F3",
            fg=self.deep_ink,
            font=("Segoe UI", 10),
            justify="left",
            wraplength=360,
        )
        self.analysis_summary_label.pack(anchor="w", pady=(8, 0))

        compatibility_panel = tk.Frame(top_row, bg="#FFF9F3", highlightthickness=1, highlightbackground="#E6D7CA", padx=14, pady=12)
        compatibility_panel.pack(side="left", fill="both", expand=True, padx=(6, 0))
        tk.Label(
            compatibility_panel,
            text="兼容范围",
            bg="#FFF9F3",
            fg=self.muted_ink,
            font=("Segoe UI Semibold", 9),
        ).pack(anchor="w")
        self.compatibility_label = tk.Label(
            compatibility_panel,
            text=(
                "- 支持固定报价布局\n"
                "- 支持英文别名布局\n"
                "- 支持中文字段布局\n"
                "- 不直接支持成品报价模板和商品导入模板"
            ),
            bg="#FFF9F3",
            fg=self.deep_ink,
            font=("Segoe UI", 9),
            justify="left",
            wraplength=240,
        )
        self.compatibility_label.pack(anchor="w", pady=(8, 0))

        recent_panel = tk.Frame(card, bg="#FFF9F3", highlightthickness=1, highlightbackground="#E6D7CA", padx=14, pady=12)
        recent_panel.pack(fill="x", pady=(12, 0))
        tk.Label(
            recent_panel,
            text="最近导出",
            bg="#FFF9F3",
            fg=self.muted_ink,
            font=("Segoe UI Semibold", 9),
        ).pack(anchor="w")
        self.recent_outputs_label = tk.Label(
            recent_panel,
            text="还没有生成结果。导出完成后会在这里显示最新文件。",
            bg="#FFF9F3",
            fg=self.deep_ink,
            font=("Segoe UI", 9),
            justify="left",
            wraplength=720,
        )
        self.recent_outputs_label.pack(anchor="w", pady=(8, 0))

    def _build_template_card(self, card: tk.Frame) -> None:
        tk.Label(card, text=UI_TEMPLATE_LABEL, bg=self.card_bg, fg=self.deep_ink, font=("Segoe UI Semibold", 10)).pack(
            anchor="w"
        )
        template_box = ttk.Combobox(
            card,
            state="readonly",
            textvariable=self.template_display,
            values=[self._template_selector_label(template) for template in list_templates()],
            style="Template.TCombobox",
            font=("Segoe UI", 10),
        )
        template_box.pack(fill="x", pady=(8, 18))
        template_box.bind("<<ComboboxSelected>>", self._on_template_selected)
        self.template_combobox = template_box

        preview = tk.Frame(card, bg="#F3ECE4", highlightthickness=1, highlightbackground="#E4D5C8", padx=20, pady=20, height=520)
        preview.pack(fill="x")
        preview.pack_propagate(False)
        self.template_preview_panel = preview
        sheet = tk.Frame(preview, bg="#FFFDFB", highlightthickness=1, highlightbackground="#DCCFC0", padx=24, pady=22)
        sheet.pack(fill="both", expand=True)
        self.template_preview_sheet = sheet

        company_row = tk.Frame(sheet, bg="#FFFDFB")
        company_row.pack(fill="x")
        self.preview_brand_label = tk.Label(
            company_row,
            text="QB",
            bg="#AD132F",
            fg="#FFF9F2",
            font=("Georgia", 18, "bold"),
            padx=12,
            pady=8,
        )
        self.preview_brand_label.pack(side="left")
        company_copy = tk.Frame(company_row, bg="#FFFDFB")
        company_copy.pack(side="right", anchor="e")
        self.preview_company_name_label = tk.Label(
            company_copy,
            text="Code Boxx",
            bg="#FFFDFB",
            fg=self.deep_ink,
            font=("Georgia", 16, "bold"),
        )
        self.preview_company_name_label.pack(anchor="e")
        self.preview_company_meta_label = tk.Label(
            company_copy,
            text="Street Address, City, State, Zip\nPhone xxx-xxx-xxx | doge@code-boxx.com",
            bg="#FFFDFB",
            fg=self.muted_ink,
            font=("Segoe UI", 9),
            justify="right",
        )
        self.preview_company_meta_label.pack(anchor="e", pady=(4, 0))

        self.preview_quote_title_label = tk.Label(
            sheet,
            text="QUOTATION",
            bg="#FFFDFB",
            fg="#AD132F",
            font=("Georgia", 28, "bold"),
        )
        self.preview_quote_title_label.pack(anchor="w", pady=(18, 12))

        info_panel = tk.Frame(sheet, bg="#F3E8E3", highlightthickness=1, highlightbackground="#E0D2C7", padx=16, pady=14)
        info_panel.pack(fill="x")
        self.preview_info_panel = info_panel
        customer_block = tk.Frame(info_panel, bg="#F3E8E3")
        customer_block.pack(side="left", fill="x", expand=True)
        self.preview_customer_title_label = tk.Label(
            customer_block,
            text="CUSTOMER",
            bg="#F3E8E3",
            fg=self.deep_ink,
            font=("Segoe UI Semibold", 9),
        )
        self.preview_customer_title_label.pack(anchor="w")
        self.preview_customer_value_label = tk.Label(
            customer_block,
            text="Customer Name\nStreet Address\nCity, State, Zip\nTel, Email",
            bg="#F3E8E3",
            fg=self.deep_ink,
            font=("Segoe UI", 9),
            justify="left",
        )
        self.preview_customer_value_label.pack(anchor="w", pady=(6, 0))
        head_block = tk.Frame(info_panel, bg="#F3E8E3")
        head_block.pack(side="right", anchor="e")
        self.preview_head_value_label = tk.Label(
            head_block,
            text="QUOTATION #  CB-123-456\nValid From  2011-11-11\nValid Till  2011-12-12",
            bg="#F3E8E3",
            fg=self.deep_ink,
            font=("Segoe UI", 9),
            justify="left",
        )
        self.preview_head_value_label.pack(anchor="e")

        table = tk.Frame(sheet, bg="#FFFDFB")
        table.pack(fill="x", pady=(18, 0))
        header_row = tk.Frame(table, bg="#FFFDFB")
        header_row.pack(fill="x")
        for label_text, width in (("Item", 28), ("Quantity", 10), ("Unit Price", 12), ("Amount", 12)):
            label = tk.Label(
                header_row,
                text=label_text,
                bg="#FFFDFB",
                fg=self.deep_ink,
                font=("Segoe UI Semibold", 10),
                anchor="w",
                width=width,
                padx=8,
                pady=8,
            )
            label.pack(side="left", fill="x", expand=label_text == "Item")
            self.preview_item_header_labels.append(label)

        sample_rows = (
            ("Rubber Hose", "5m long rubber hose", "3", "$5.50", "$16.50"),
            ("Rubber Duck", "Good bathtub companion", "8", "$4.20", "$33.60"),
            ("Rubber Stamp", "For approval use", "3", "$12.30", "$36.90"),
        )
        for item, desc, qty, price, amount in sample_rows:
            row = tk.Frame(table, bg="#FFFDFB")
            row.pack(fill="x")
            item_cell = tk.Frame(row, bg="#FFFDFB")
            item_cell.pack(side="left", fill="x", expand=True)
            item_label = tk.Label(
                item_cell,
                text=item,
                bg="#FFFDFB",
                fg=self.deep_ink,
                font=("Segoe UI", 10),
                anchor="w",
                padx=8,
                pady=4,
            )
            item_label.pack(anchor="w")
            desc_label = tk.Label(
                item_cell,
                text=desc,
                bg="#FFFDFB",
                fg=self.muted_ink,
                font=("Segoe UI", 8),
                anchor="w",
                padx=8,
            )
            desc_label.pack(anchor="w", pady=(0, 4))
            qty_label = tk.Label(row, text=qty, bg="#FFFDFB", fg=self.deep_ink, font=("Segoe UI", 10), width=10, anchor="w", padx=8)
            qty_label.pack(side="left")
            price_label = tk.Label(row, text=price, bg="#FFFDFB", fg=self.deep_ink, font=("Segoe UI", 10), width=12, anchor="w", padx=8)
            price_label.pack(side="left")
            amount_label = tk.Label(row, text=amount, bg="#FFFDFB", fg=self.deep_ink, font=("Segoe UI Semibold", 10), width=12, anchor="w", padx=8)
            amount_label.pack(side="left")
            self.preview_item_rows.append((item_label, desc_label, qty_label, price_label, amount_label))

        totals_row = tk.Frame(sheet, bg="#FFFDFB")
        totals_row.pack(fill="x", pady=(16, 0))
        spacer = tk.Frame(totals_row, bg="#FFFDFB")
        spacer.pack(side="left", fill="x", expand=True)
        totals_box = tk.Frame(totals_row, bg="#FAFAFA", highlightthickness=1, highlightbackground="#DDD0C3", padx=12, pady=10)
        totals_box.pack(side="right")
        self.preview_total_name_label = tk.Label(
            totals_box,
            text="GRAND TOTAL",
            bg="#FAFAFA",
            fg=self.deep_ink,
            font=("Segoe UI Semibold", 10),
        )
        self.preview_total_name_label.pack(side="left")
        self.preview_total_value_label = tk.Label(
            totals_box,
            text="$118.80",
            bg="#FAFAFA",
            fg=self.deep_ink,
            font=("Segoe UI Semibold", 10),
            padx=12,
        )
        self.preview_total_value_label.pack(side="left")

        self.preview_notes_label = tk.Label(
            sheet,
            text="This quotation is not an invoice and it is non-contractual.\nYour terms and conditions here.",
            bg="#EFEFEF",
            fg=self.deep_ink,
            font=("Segoe UI", 9),
            justify="left",
            padx=12,
            pady=10,
        )
        self.preview_notes_label.pack(fill="x", pady=(18, 0))

        self.preview_accept_label = tk.Label(
            sheet,
            text="Customer Acceptance   |   Signature   |   Name   |   Date",
            bg="#FFFDFB",
            fg=self.muted_ink,
            font=("Segoe UI", 9),
            justify="left",
            pady=14,
        )
        self.preview_accept_label.pack(fill="x")

    def _build_action_card(self, card: tk.Frame) -> None:
        self.status_banner = tk.Label(
            card,
            textvariable=self.status_text,
            bg="#F6EBE5",
            fg="#8E2F3B",
            font=("Segoe UI Semibold", 10),
            wraplength=360,
            justify="left",
            anchor="w",
            padx=12,
            pady=10,
        )
        self.status_banner.pack(fill="x")

        self._build_export_options(card, panel_bg="#FFF9F3", border_color="#E6D7CA", top_pad=14)

        self.analyze_button = tk.Button(
            card,
            text=UI_ANALYZE,
            command=self._analyze_input,
            font=("Segoe UI Semibold", 11),
            relief="flat",
            bd=0,
            padx=16,
            pady=11,
            cursor="hand2",
            bg="#EADCCF",
            fg=self.deep_ink,
            activebackground="#DDCCBC",
            activeforeground=self.deep_ink,
        )
        self.analyze_button.pack(fill="x", pady=(16, 10))

        self.generate_button = tk.Button(
            card,
            text=UI_GENERATE,
            command=self._generate_quote,
            font=("Segoe UI Semibold", 12),
            relief="flat",
            bd=0,
            padx=18,
            pady=14,
            cursor="hand2",
        )
        self.generate_button.pack(fill="x", pady=(0, 14))

        tk.Label(
            card,
            text=UI_VERSION_LABEL.format(version=SETTINGS.version),
            bg=self.card_bg,
            fg=self.muted_ink,
            font=("Segoe UI", 9),
        ).pack(anchor="w")
        tk.Label(
            card,
            text="同一份报价数据会复用到 Excel、PDF、HTML、DOCX、PNG 输出，界面结构参考 Quotr 的模板与导出分层。",
            bg=self.card_bg,
            fg=self.deep_ink,
            font=("Segoe UI", 10),
            wraplength=360,
            justify="left",
        ).pack(anchor="w", pady=(10, 0))

    def _build_export_options(self, parent: tk.Frame, *, panel_bg: str, border_color: str, top_pad: int = 0) -> None:
        options_card = tk.Frame(parent, bg=panel_bg, highlightthickness=1, highlightbackground=border_color, padx=16, pady=14)
        options_card.pack(fill="x", pady=(top_pad, 0))
        tk.Label(
            options_card,
            text="导出格式",
            bg=panel_bg,
            fg=self.muted_ink,
            font=("Segoe UI Semibold", 9),
        ).pack(anchor="w")
        toggles = tk.Frame(options_card, bg=panel_bg)
        toggles.pack(anchor="w", pady=(10, 8))
        self._build_checkbutton(toggles, UI_EXPORT_PDF, self.export_pdf, background=panel_bg).pack(side="left", padx=(0, 16))
        self._build_checkbutton(toggles, UI_EXPORT_HTML, self.export_html, background=panel_bg).pack(side="left", padx=(0, 16))
        self._build_checkbutton(toggles, UI_EXPORT_DOCX, self.export_docx, background=panel_bg).pack(side="left", padx=(0, 16))
        self._build_checkbutton(toggles, UI_EXPORT_PNG, self.export_png, background=panel_bg).pack(side="left")
        self.export_summary_label = tk.Label(
            options_card,
            text="",
            bg=panel_bg,
            fg=self.deep_ink,
            font=("Segoe UI", 10),
            justify="left",
            wraplength=340,
        )
        self.export_summary_label.pack(anchor="w")

    def _build_checkbutton(
        self,
        parent: tk.Misc,
        text: str,
        variable: tk.BooleanVar,
        *,
        background: str = "#FFF9F3",
    ) -> tk.Checkbutton:
        return tk.Checkbutton(
            parent,
            text=text,
            variable=variable,
            bg=background,
            fg=self.deep_ink,
            activebackground=background,
            activeforeground=self.deep_ink,
            selectcolor=background,
            font=("Segoe UI", 10),
            highlightthickness=0,
            bd=0,
        )

    def _pick_input(self) -> None:
        file_path = filedialog.askopenfilename(filetypes=[("Excel Files", "*.xlsx")])
        if file_path:
            self.input_path.set(file_path)

    def _pick_output(self) -> None:
        directory = filedialog.askdirectory()
        if directory:
            self.output_dir.set(directory)

    def _bind_mousewheel(self, _event: tk.Event[tk.Misc]) -> None:
        self.root.bind_all("<MouseWheel>", self._on_mousewheel)

    def _unbind_mousewheel(self, _event: tk.Event[tk.Misc]) -> None:
        self.root.unbind_all("<MouseWheel>")

    def _on_mousewheel(self, event: tk.Event[tk.Misc]) -> None:
        if self.scroll_canvas is not None:
            self.scroll_canvas.yview_scroll(int(-event.delta / 120), "units")

    def _on_template_selected(self, _event: tk.Event[tk.Misc]) -> None:
        selected = self.template_display.get()
        template_name = self.template_display_to_name.get(selected)
        if template_name is not None:
            self.template_name.set(template_name)

    def _analyze_input(self) -> None:
        try:
            analysis = analyze_quote_input(Path(self.input_path.get()))
            lines = [
                f"分类：{analysis.classification}",
                f"工作表：{analysis.sheet_name}",
                f"表头行：{analysis.header_row or 'n/a'}",
                f"已匹配字段：{', '.join(analysis.matched_headers) or 'none'}",
                f"缺失字段：{', '.join(analysis.missing_headers) or 'none'}",
                analysis.message,
            ]
            message = "\n".join(lines)
            self.status_text.set(message)
            if self.analysis_summary_label is not None:
                summary = (
                    f"分类：{analysis.classification}\n"
                    f"工作表：{analysis.sheet_name}\n"
                    f"表头行：{analysis.header_row or 'n/a'}\n"
                    f"已匹配字段：{', '.join(analysis.matched_headers) or 'none'}\n"
                    f"{analysis.message}"
                )
                self.analysis_summary_label.configure(text=summary)
            messagebox.showinfo(UI_ANALYZE_TITLE, message)
        except QuoteAutomationError as exc:
            self.status_text.set(str(exc))
            if self.analysis_summary_label is not None:
                self.analysis_summary_label.configure(text=f"输入分析失败：\n{exc}")
            messagebox.showerror(UI_ERROR_TITLE, str(exc))
        except Exception as exc:  # pragma: no cover
            self.status_text.set(str(exc))
            if self.analysis_summary_label is not None:
                self.analysis_summary_label.configure(text=f"输入分析失败：\n{exc}")
            messagebox.showerror(UI_UNEXPECTED_TITLE, str(exc))

    def _refresh_visual_state(self, *_args: object) -> None:
        template = self.template_meta.get(self.template_name.get(), get_template("simple"))
        copy = TEMPLATE_COPY.get(self.template_name.get(), TEMPLATE_COPY["simple"])
        accent = template.title_color
        accent_soft = self._mix_color(accent, "#FFFFFF", 0.82)
        accent_deep = self._mix_color(accent, "#000000", 0.18)
        preview_bg = self._normalize_panel_background(template.info_background)
        preview_fg = self._best_text_color(preview_bg)
        sheet_bg = "#FFFDFB"
        info_bg = preview_bg if template.name == "apple" else accent_soft
        info_fg = self._best_text_color(info_bg)
        note_bg = template.notes_background if template.name == "apple" else "#EFEFEF"
        note_fg = self._best_text_color(note_bg)
        total_bg = template.totals_background if template.name == "apple" else "#FAFAFA"
        total_fg = self._best_text_color(total_bg)

        combobox_style = ttk.Style(self.root)
        combobox_style.configure(
            "Template.TCombobox",
            bordercolor=accent_soft,
            lightcolor=accent_soft,
            darkcolor=accent_soft,
        )

        if self.template_swatch is not None:
            self.template_swatch.configure(bg=accent)
        if self.template_preview_panel is not None:
            self.template_preview_panel.configure(bg=self.shell_bg, highlightbackground=accent_soft)
        if self.template_preview_sheet is not None:
            self.template_preview_sheet.configure(bg=sheet_bg, highlightbackground=accent_soft)
        if self.preview_brand_label is not None:
            self.preview_brand_label.configure(bg=accent, fg="#FFF9F2")
        if self.preview_company_name_label is not None:
            self.preview_company_name_label.configure(bg=sheet_bg, fg=self.deep_ink)
        if self.preview_company_meta_label is not None:
            self.preview_company_meta_label.configure(bg=sheet_bg, fg=self.muted_ink)
        if self.preview_quote_title_label is not None:
            self.preview_quote_title_label.configure(bg=sheet_bg, fg=accent)
        if self.preview_info_panel is not None:
            self.preview_info_panel.configure(bg=info_bg, highlightbackground=accent_soft)
            for child in self.preview_info_panel.winfo_children():
                child.configure(bg=info_bg)
        if self.template_badge_label is not None:
            self.template_badge_label.configure(text=template.display_name.upper(), bg=sheet_bg, fg=accent_deep)
        if self.template_title_label is not None:
            self.template_title_label.configure(text=copy["headline"], bg=sheet_bg, fg=accent if template.name == "simple" else "#FFF9F2")
        if self.template_summary_label is not None:
            self.template_summary_label.configure(text=copy["summary"], bg=sheet_bg, fg=self.muted_ink)
        for chip, text in zip(self.template_chip_labels, copy["chips"], strict=True):
            chip.configure(text=text, bg=accent_soft, fg=accent_deep)
        if self.preview_customer_title_label is not None:
            self.preview_customer_title_label.configure(bg=info_bg, fg=info_fg)
        if self.preview_customer_value_label is not None:
            self.preview_customer_value_label.configure(bg=info_bg, fg=info_fg)
        if self.preview_head_value_label is not None:
            self.preview_head_value_label.configure(bg=info_bg, fg=info_fg)
        for header in self.preview_item_header_labels:
            header.configure(bg=sheet_bg, fg=self.deep_ink)
        for item_label, desc_label, qty_label, price_label, amount_label in self.preview_item_rows:
            item_label.configure(bg=sheet_bg, fg=self.deep_ink)
            desc_label.configure(bg=sheet_bg, fg=template.muted_text if template.name == "apple" else self.muted_ink)
            qty_label.configure(bg=sheet_bg, fg=self.deep_ink)
            price_label.configure(bg=sheet_bg, fg=self.deep_ink)
            amount_label.configure(bg=sheet_bg, fg=self.deep_ink)
        if self.preview_total_name_label is not None:
            self.preview_total_name_label.configure(bg=total_bg, fg=total_fg)
        if self.preview_total_value_label is not None:
            self.preview_total_value_label.configure(bg=total_bg, fg=total_fg)
        if self.preview_notes_label is not None:
            self.preview_notes_label.configure(bg=note_bg, fg=note_fg)
        if self.preview_accept_label is not None:
            self.preview_accept_label.configure(bg=sheet_bg, fg=template.muted_text if template.name == "apple" else self.muted_ink)

        enabled_labels = ["Excel"]
        if self.export_pdf.get():
            enabled_labels.append("PDF")
        if self.export_html.get():
            enabled_labels.append("HTML")
        if self.export_docx.get():
            enabled_labels.append("DOCX")
        if self.export_png.get():
            enabled_labels.append("PNG")
        output_text = f"已启用 {len(enabled_labels)} 种格式：{' / '.join(enabled_labels)}"
        if self.export_summary_label is not None:
            self.export_summary_label.configure(text=output_text)

        input_path = Path(self.input_path.get()) if self.input_path.get() else None
        input_name = input_path.name if input_path else "未选择输入文件"
        input_hint = "样例文件已预置，可直接替换为正式报价输入。" if input_path and input_path.exists() else "当前路径不存在，生成前需要修正。"
        if self.path_summary_label is not None:
            self.path_summary_label.configure(text=f"当前输入文件：{input_name}\n{input_hint}")

        output_path = Path(self.output_dir.get()) if self.output_dir.get() else None
        output_name = str(output_path) if output_path else "未设置输出目录"
        if self.output_summary_label is not None:
            self.output_summary_label.configure(text=f"当前输出目录：{output_name}")

        if self.hero_metric_label is not None:
            self.hero_metric_label.configure(text=template.display_name, fg=accent)
        if self.hero_caption_label is not None:
            self.hero_caption_label.configure(text=output_text)
        selector_label = self._template_selector_label(template)
        if self.template_display.get() != selector_label:
            self.template_display.set(selector_label)
        if self.template_combobox is not None:
            labels = list(self.template_combobox.cget("values"))
            if selector_label in labels:
                self.template_combobox.current(labels.index(selector_label))

        if self.generate_button is not None:
            self.generate_button.configure(
                bg=accent,
                fg="#FFF9F2",
                activebackground=accent_deep,
                activeforeground="#FFF9F2",
            )
        if self.analyze_button is not None:
            self.analyze_button.configure(
                highlightthickness=1,
                highlightbackground=accent_soft,
                highlightcolor=accent_soft,
            )
        if self.status_banner is not None:
            self.status_banner.configure(bg=accent_soft, fg=accent_deep)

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
            self.status_text.set("已生成文件：\n" + "\n".join(generated_paths))
            if self.recent_outputs_label is not None:
                self.recent_outputs_label.configure(text="\n".join(generated_paths))
            messagebox.showinfo(UI_SUCCESS_TITLE, "报价单生成成功。\n" + "\n".join(generated_paths))
        except QuoteAutomationError as exc:
            self.status_text.set(str(exc))
            messagebox.showerror(UI_ERROR_TITLE, str(exc))
        except Exception as exc:  # pragma: no cover
            self.status_text.set(str(exc))
            messagebox.showerror(UI_UNEXPECTED_TITLE, str(exc))

    def _normalize_panel_background(self, color: str) -> str:
        if color.lower() in {"#ffffff", "#fff"}:
            return "#F8EFE8"
        return color

    def _best_text_color(self, background: str) -> str:
        red = int(background[1:3], 16)
        green = int(background[3:5], 16)
        blue = int(background[5:7], 16)
        luminance = (red * 299 + green * 587 + blue * 114) / 1000
        return "#1F1713" if luminance > 150 else "#FFF9F2"

    def _mix_color(self, left: str, right: str, ratio: float) -> str:
        left_rgb = [int(left[index : index + 2], 16) for index in (1, 3, 5)]
        right_rgb = [int(right[index : index + 2], 16) for index in (1, 3, 5)]
        mixed = [
            round(left_value * (1 - ratio) + right_value * ratio)
            for left_value, right_value in zip(left_rgb, right_rgb, strict=True)
        ]
        return "#" + "".join(f"{value:02X}" for value in mixed)

    def _template_selector_label(self, template: object) -> str:
        quote_template = template if hasattr(template, "display_name") else get_template("simple")
        copy = TEMPLATE_COPY.get(quote_template.name, TEMPLATE_COPY["simple"])
        return f"{quote_template.display_name} / {copy['headline']}"

    def run(self) -> None:
        self.root.mainloop()


def run_ui() -> None:
    QuoteAutomationApp().run()
