from __future__ import annotations

from functools import lru_cache
from pathlib import Path

from app.exceptions import ExportError
from app.models import QuoteDocument
from app.output_utils import build_unique_output_path
from app.quote_service import format_currency
from app.template_registry import get_template

try:
    from pdfme import build_pdf
    from pdfme.fonts import PDFFont
except ImportError:  # pragma: no cover
    build_pdf = None
    PDFFont = None


PDF_CJK_FONT_FAMILY = "ExcelAutomationCJK"
PDF_CJK_FONT_CANDIDATES = (
    Path(r"C:\Windows\Fonts\Deng.ttf"),
    Path(r"C:\Windows\Fonts\msyh.ttf"),
    Path(r"C:\Windows\Fonts\simhei.ttf"),
    Path(r"C:\Windows\Fonts\simsunb.ttf"),
)
PDF_CJK_FONT_BOLD_CANDIDATES = (
    Path(r"C:\Windows\Fonts\Dengb.ttf"),
    Path(r"C:\Windows\Fonts\msyhbd.ttc"),
    Path(r"C:\Windows\Fonts\simhei.ttf"),
    Path(r"C:\Windows\Fonts\simsunb.ttf"),
)


def _hex_to_rgb(color: str) -> list[float]:
    normalized = color.lstrip("#")
    if len(normalized) != 6:
        return [0, 0, 0]
    return [round(int(normalized[index : index + 2], 16) / 255, 3) for index in (0, 2, 4)]


def _document_uses_unicode(document: QuoteDocument) -> bool:
    fragments = [
        document.company.name,
        *document.company.lines,
        *document.customer,
        *(field.value for field in document.head),
        *(field.label for field in document.head),
        *(item.item_name for item in document.items),
        *(item.description for item in document.items),
        *(note for note in document.notes),
        *(total.label for total in document.totals),
    ]
    return any(any(ord(character) > 255 for character in fragment) for fragment in fragments if fragment)


def _has_fonttools() -> bool:
    try:
        import fontTools  # noqa: F401
    except ImportError:
        return False
    return True


@lru_cache(maxsize=1)
def _resolve_pdf_unicode_font_family() -> str | None:
    if PDFFont is None or not _has_fonttools():
        return None

    regular_path = next((path for path in PDF_CJK_FONT_CANDIDATES if path.exists()), None)
    if regular_path is None:
        return None

    PDFFont.register(PDF_CJK_FONT_FAMILY, "n", str(regular_path))
    bold_path = next((path for path in PDF_CJK_FONT_BOLD_CANDIDATES if path.exists()), None)
    if bold_path is not None:
        PDFFont.register(PDF_CJK_FONT_FAMILY, "b", str(bold_path))
    return PDF_CJK_FONT_FAMILY


def _build_unicode_font_style(document: QuoteDocument) -> dict[str, object]:
    if not _document_uses_unicode(document):
        return {}

    font_family = _resolve_pdf_unicode_font_family()
    if font_family is not None:
        return {"f": font_family}

    if not _has_fonttools():
        raise ExportError(
            "当前 PDF 导出包含中文或其他 Unicode 文本，但环境缺少 fonttools，"
            "无法为 pdfme 加载本地字体。请安装 fonttools，或取消勾选“导出 PDF”。"
        )

    raise ExportError(
        "当前 PDF 导出包含中文或其他 Unicode 文本，但未找到可用的本地中文字体。"
        "请确认系统中存在 Deng、Microsoft YaHei 或 SimHei 等字体，或取消勾选“导出 PDF”。"
    )


def export_quote_to_pdf(document: QuoteDocument, output_path: Path | None = None) -> Path:
    if build_pdf is None:
        raise ExportError("PDF export requires the pdfme package. Install dependencies first.")

    if output_path is None:
        raise ExportError("PDF output path is required.")

    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path = build_unique_output_path(output_path.parent, output_path.name)
    theme = get_template(document.template_name)
    unicode_font_style = _build_unicode_font_style(document)

    info_table = [
        [
            {".b": "CUSTOMER", "style": {"c": _hex_to_rgb(theme.info_text), **unicode_font_style}},
            {".b": "DETAILS", "style": {"c": _hex_to_rgb(theme.info_text), **unicode_font_style}},
        ],
        [
            {"." : "\n".join(document.customer), "style": unicode_font_style},
            {"." : "\n".join(f"{field.label}: {field.value}" for field in document.head), "style": unicode_font_style},
        ],
    ]

    item_table = [
        [
            {".b": "Item", "style": unicode_font_style},
            {".b": "Quantity", "style": unicode_font_style},
            {".b": "Unit Price", "style": unicode_font_style},
            {".b": "Amount", "style": unicode_font_style},
        ]
    ]
    for item in document.items:
        item_table.append(
            [
                {"." : f"{item.item_name}\n{item.description}", "style": unicode_font_style},
                {"." : f"{item.quantity.normalize()} {item.unit}", "style": unicode_font_style},
                {"." : format_currency(item.unit_price), "style": unicode_font_style},
                {"." : format_currency(item.amount), "style": unicode_font_style},
            ]
        )
    for total in document.totals:
        item_table.append(
            [
                "",
                "",
                {".b": total.label, "style": unicode_font_style},
                {".b": format_currency(total.amount), "style": unicode_font_style},
            ]
        )

    content: list[object] = [
        {".": document.company.name, "style": {"b": 1, "s": 18, "c": _hex_to_rgb(theme.title_color), **unicode_font_style}},
        {".": "\n".join(document.company.lines[1:]), "style": unicode_font_style},
        {".": "QUOTATION", "style": {"b": 1, "s": 22, "c": _hex_to_rgb(theme.title_color), **unicode_font_style}},
        {"table": info_table, "widths": [1, 1], "style": {"cell_fill": _hex_to_rgb(theme.info_background), "padding": 8}},
        {"table": item_table, "widths": [2.4, 1, 1.2, 1.2], "style": {"padding": 6}},
        {".b": "Notes", "style": unicode_font_style},
        {".": "\n".join(document.notes), "style": unicode_font_style},
    ]

    if document.accept:
        content.extend(
            [
                {".b": "Customer Acceptance", "style": unicode_font_style},
                {
                    "table": [
                        [
                            {".": "Signature", "style": unicode_font_style},
                            {".": "Name", "style": unicode_font_style},
                            {".": "Date", "style": unicode_font_style},
                        ],
                        ["", "", ""],
                    ],
                    "widths": [1, 1, 1],
                    "style": {"padding": 10},
                },
            ]
        )

    pdf_document = {
        "style": {"page_size": "a4", "margin": [36, 40], "margin_bottom": 24, **unicode_font_style},
        "sections": [{"content": content}],
    }

    try:
        with output_path.open("wb") as buffer:
            build_pdf(pdf_document, buffer)
    except KeyError as exc:
        if len(str(exc).strip("'")) == 1:
            raise ExportError(
                "PDF 导出遇到当前字体不支持的字符。请安装 fonttools 并确保系统中存在可用中文字体，"
                "或取消勾选“导出 PDF”。"
            ) from exc
        raise
    return output_path
