from __future__ import annotations

from pathlib import Path

from app.exceptions import ExportError
from app.models import QuoteDocument
from app.output_utils import build_unique_output_path
from app.quote_service import format_currency
from app.template_registry import get_template

try:
    from pdfme import build_pdf
except ImportError:  # pragma: no cover
    build_pdf = None


def _hex_to_rgb(color: str) -> list[float]:
    normalized = color.lstrip("#")
    if len(normalized) != 6:
        return [0, 0, 0]
    return [round(int(normalized[index : index + 2], 16) / 255, 3) for index in (0, 2, 4)]


def export_quote_to_pdf(document: QuoteDocument, output_path: Path | None = None) -> Path:
    if build_pdf is None:
        raise ExportError("PDF export requires the pdfme package. Install dependencies first.")

    if output_path is None:
        raise ExportError("PDF output path is required.")

    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path = build_unique_output_path(output_path.parent, output_path.name)
    theme = get_template(document.template_name)

    info_table = [
        [
            {".b": "CUSTOMER", "style": {"c": _hex_to_rgb(theme.info_text)}},
            {".b": "DETAILS", "style": {"c": _hex_to_rgb(theme.info_text)}},
        ],
        [
            {"." : "\n".join(document.customer)},
            {"." : "\n".join(f"{field.label}: {field.value}" for field in document.head)},
        ],
    ]

    item_table = [
        [
            {".b": "Item"},
            {".b": "Quantity"},
            {".b": "Unit Price"},
            {".b": "Amount"},
        ]
    ]
    for item in document.items:
        item_table.append(
            [
                {"." : f"{item.item_name}\n{item.description}"},
                {"." : f"{item.quantity.normalize()} {item.unit}"},
                {"." : format_currency(item.unit_price)},
                {"." : format_currency(item.amount)},
            ]
        )
    for total in document.totals:
        item_table.append(["", "", {".b": total.label}, {".b": format_currency(total.amount)}])

    content: list[object] = [
        {".": document.company.name, "style": {"b": 1, "s": 18, "c": _hex_to_rgb(theme.title_color)}},
        {".": "\n".join(document.company.lines[1:])},
        {".": "QUOTATION", "style": {"b": 1, "s": 22, "c": _hex_to_rgb(theme.title_color)}},
        {"table": info_table, "widths": [1, 1], "style": {"cell_fill": _hex_to_rgb(theme.info_background), "padding": 8}},
        {"table": item_table, "widths": [2.4, 1, 1.2, 1.2], "style": {"padding": 6}},
        {".b": "Notes"},
        {".": "\n".join(document.notes)},
    ]

    if document.accept:
        content.extend(
            [
                {".b": "Customer Acceptance"},
                {"table": [["Signature", "Name", "Date"], ["", "", ""]], "widths": [1, 1, 1], "style": {"padding": 10}},
            ]
        )

    pdf_document = {
        "style": {"page_size": "a4", "margin": [36, 40], "margin_bottom": 24},
        "sections": [{"content": content}],
    }

    with output_path.open("wb") as buffer:
        build_pdf(pdf_document, buffer)
    return output_path
