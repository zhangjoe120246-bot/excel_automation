from __future__ import annotations

from pathlib import Path

from app.exceptions import ExportError
from app.models import QuoteDocument

try:
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.units import mm
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.cidfonts import UnicodeCIDFont
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
except ImportError:  # pragma: no cover
    colors = None


def export_quote_to_pdf(document: QuoteDocument, output_path: Path) -> Path:
    if colors is None:
        raise ExportError("PDF export requires the reportlab package. Install dependencies first.")

    output_path.parent.mkdir(parents=True, exist_ok=True)
    pdfmetrics.registerFont(UnicodeCIDFont("STSong-Light"))
    styles = getSampleStyleSheet()
    styles["Title"].fontName = "STSong-Light"
    styles["Normal"].fontName = "STSong-Light"

    elements = [
        Paragraph("Quotation", styles["Title"]),
        Spacer(1, 6 * mm),
        Paragraph(f"Customer Name: {document.meta.customer_name}", styles["Normal"]),
        Paragraph(f"Contact Person: {document.meta.contact_person or '-'}", styles["Normal"]),
        Paragraph(
            f"Quote Date: {document.meta.quote_date.isoformat() if document.meta.quote_date else '-'}",
            styles["Normal"],
        ),
        Paragraph(f"Remark: {document.meta.remark or '-'}", styles["Normal"]),
        Spacer(1, 6 * mm),
    ]

    table_data = [["No.", "Product", "Specification", "Unit", "Qty", "Unit Price", "Line Total", "Remark"]]
    for index, item in enumerate(document.items, start=1):
        table_data.append(
            [
                index,
                item.product_name,
                item.specification,
                item.unit,
                f"{item.quantity:.2f}",
                f"{item.unit_price:.2f}",
                f"{item.line_total:.2f}",
                item.remark,
            ]
        )
    table_data.extend(
        [
            ["", "", "", "", "", "Subtotal", f"{document.subtotal:.2f}", ""],
            ["", "", "", "", "", "Discount", f"{document.discount:.2f}", ""],
            ["", "", "", "", "", "Total", f"{document.total:.2f}", ""],
        ]
    )

    table = Table(
        table_data,
        repeatRows=1,
        colWidths=[12 * mm, 35 * mm, 26 * mm, 14 * mm, 14 * mm, 22 * mm, 24 * mm, 28 * mm],
    )
    table.setStyle(
        TableStyle(
            [
                ("FONTNAME", (0, 0), (-1, -1), "STSong-Light"),
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F4E78")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.black),
                ("ALIGN", (0, 0), (-1, 0), "CENTER"),
                ("ALIGN", (4, 1), (6, -1), "RIGHT"),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ]
        )
    )
    elements.append(table)

    document_template = SimpleDocTemplate(str(output_path), pagesize=A4)
    document_template.build(elements)
    return output_path
