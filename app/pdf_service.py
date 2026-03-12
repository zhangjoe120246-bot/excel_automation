from __future__ import annotations

from pathlib import Path

from app.exceptions import ExportError
from app.models import QuoteDocument
from app.output_utils import build_unique_output_path, sanitize_filename
from app.quote_service import format_currency
from app.template_registry import get_template

try:
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
    from reportlab.lib.units import mm
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.cidfonts import UnicodeCIDFont
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
except ImportError:  # pragma: no cover
    colors = None


def export_quote_to_pdf(document: QuoteDocument, output_path: Path | None = None) -> Path:
    if colors is None:
        raise ExportError("PDF export requires the reportlab package. Install dependencies first.")

    if output_path is None:
        raise ExportError("PDF output path is required.")

    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path = build_unique_output_path(output_path.parent, output_path.name)
    theme = get_template(document.template_name)

    pdfmetrics.registerFont(UnicodeCIDFont("STSong-Light"))
    styles = getSampleStyleSheet()
    styles["Title"].fontName = "STSong-Light"
    styles["Normal"].fontName = "STSong-Light"
    heading_style = ParagraphStyle(
        "QuoteHeading",
        parent=styles["Title"],
        textColor=theme.title_color,
        fontSize=24,
        leading=28,
    )

    company_lines = "<br/>".join(document.company.lines)
    customer_lines = "<br/>".join(document.customer)
    head_lines = "<br/>".join(f"<b>{field.label}:</b> {field.value}" for field in document.head)

    elements = [
        Table(
            [
                [
                    Paragraph(f"<b>{document.company.logo_text or document.company.name[:3]}</b>", heading_style),
                    Paragraph(company_lines, styles["Normal"]),
                ]
            ],
            colWidths=[28 * mm, 140 * mm],
            style=TableStyle([("ALIGN", (1, 0), (1, 0), "RIGHT")]),
        ),
        Spacer(1, 6 * mm),
        Paragraph("QUOTATION", heading_style),
        Spacer(1, 4 * mm),
    ]

    info_table = Table(
        [[Paragraph("<b>CUSTOMER</b><br/>" + customer_lines, styles["Normal"]), Paragraph(head_lines, styles["Normal"])]],
        colWidths=[90 * mm, 90 * mm],
    )
    info_table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor(theme.info_background)),
                ("TEXTCOLOR", (0, 0), (-1, -1), colors.HexColor(theme.info_text)),
                ("PADDING", (0, 0), (-1, -1), 10),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ]
        )
    )
    elements.extend([info_table, Spacer(1, 6 * mm)])

    table_data = [["Item", "Quantity", "Unit Price", "Amount"]]
    for item in document.items:
        table_data.append(
            [
                Paragraph(f"{item.item_name}<br/><font color='{theme.muted_text}'>{item.description}</font>", styles["Normal"]),
                f"{item.quantity.normalize()} {item.unit}",
                format_currency(item.unit_price),
                format_currency(item.amount),
            ]
        )
    for total in document.totals:
        table_data.append(["", "", total.label, format_currency(total.amount)])

    quote_table = Table(table_data, colWidths=[92 * mm, 28 * mm, 34 * mm, 36 * mm], repeatRows=1)
    quote_table.setStyle(
        TableStyle(
            [
                ("FONTNAME", (0, 0), (-1, -1), "STSong-Light"),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor(theme.border_color)),
                ("BACKGROUND", (0, 0), (-1, 0), colors.white),
                ("ALIGN", (1, 1), (-1, -1), "RIGHT"),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ]
        )
    )
    elements.extend([quote_table, Spacer(1, 6 * mm)])

    notes = "<br/>".join(document.notes)
    notes_box = Table([[Paragraph(notes, styles["Normal"])]], colWidths=[190 * mm])
    notes_box.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor(theme.notes_background)),
                ("PADDING", (0, 0), (-1, -1), 10),
            ]
        )
    )
    elements.extend([notes_box, Spacer(1, 6 * mm)])

    if document.accept:
        accept_table = Table(
            [["Signature", "Name", "Date"], ["", "", ""]],
            colWidths=[63 * mm, 63 * mm, 64 * mm],
        )
        accept_table.setStyle(
            TableStyle(
                [
                    ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor(theme.border_color)),
                    ("PADDING", (0, 0), (-1, -1), 10),
                    ("MINROWHEIGHT", (0, 1), (-1, 1), 26 * mm),
                ]
            )
        )
        elements.extend([Paragraph("Customer Acceptance", styles["Normal"]), Spacer(1, 2 * mm), accept_table])

    document_template = SimpleDocTemplate(str(output_path), pagesize=A4)
    document_template.build(elements)
    return output_path
