from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime, timezone
from pathlib import Path
import xml.etree.ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile

from app.models import QuoteDocument
from app.output_utils import build_output_filename, build_unique_output_path
from app.quote_service import format_currency
from app.template_registry import get_template


NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "cp": "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
    "dc": "http://purl.org/dc/elements/1.1/",
    "dcterms": "http://purl.org/dc/terms/",
    "dcmitype": "http://purl.org/dc/dcmitype/",
    "xsi": "http://www.w3.org/2001/XMLSchema-instance",
    "vt": "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes",
}

for prefix, uri in NS.items():
    ET.register_namespace(prefix, uri)


def _qname(tag: str) -> str:
    prefix, local_name = tag.split(":", 1)
    return f"{{{NS[prefix]}}}{local_name}"


@dataclass(frozen=True, slots=True)
class ParagraphSpec:
    text: str
    bold: bool = False
    color: str | None = None
    size: int | None = None
    align: str = "left"


@dataclass(frozen=True, slots=True)
class CellSpec:
    paragraphs: tuple[ParagraphSpec, ...]
    background: str | None = None
    align: str = "left"


def _xml_bytes(element: ET.Element) -> bytes:
    return ET.tostring(element, encoding="utf-8", xml_declaration=True)


def _create_paragraph(parent: ET.Element, spec: ParagraphSpec) -> None:
    paragraph = ET.SubElement(parent, _qname("w:p"))
    paragraph_properties = ET.SubElement(paragraph, _qname("w:pPr"))
    justification = ET.SubElement(paragraph_properties, _qname("w:jc"))
    justification.set(_qname("w:val"), spec.align)

    run = ET.SubElement(paragraph, _qname("w:r"))
    if spec.bold or spec.color or spec.size:
        run_properties = ET.SubElement(run, _qname("w:rPr"))
        if spec.bold:
            ET.SubElement(run_properties, _qname("w:b"))
        if spec.color:
            color = ET.SubElement(run_properties, _qname("w:color"))
            color.set(_qname("w:val"), spec.color.replace("#", ""))
        if spec.size:
            size = ET.SubElement(run_properties, _qname("w:sz"))
            size.set(_qname("w:val"), str(spec.size * 2))

    text = ET.SubElement(run, _qname("w:t"))
    if spec.text.startswith(" ") or spec.text.endswith(" "):
        text.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    text.text = spec.text or ""


def _create_table(parent: ET.Element, rows: list[list[CellSpec]], widths: list[int], border_color: str) -> None:
    table = ET.SubElement(parent, _qname("w:tbl"))
    table_properties = ET.SubElement(table, _qname("w:tblPr"))
    table_width = ET.SubElement(table_properties, _qname("w:tblW"))
    table_width.set(_qname("w:type"), "dxa")
    table_width.set(_qname("w:w"), str(sum(widths)))
    table_layout = ET.SubElement(table_properties, _qname("w:tblLayout"))
    table_layout.set(_qname("w:type"), "fixed")

    borders = ET.SubElement(table_properties, _qname("w:tblBorders"))
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        border = ET.SubElement(borders, _qname(f"w:{edge}"))
        border.set(_qname("w:val"), "single")
        border.set(_qname("w:sz"), "6")
        border.set(_qname("w:space"), "0")
        border.set(_qname("w:color"), border_color.replace("#", ""))

    table_grid = ET.SubElement(table, _qname("w:tblGrid"))
    for width in widths:
        grid_column = ET.SubElement(table_grid, _qname("w:gridCol"))
        grid_column.set(_qname("w:w"), str(width))

    for row_cells in rows:
        row = ET.SubElement(table, _qname("w:tr"))
        for width, cell_spec in zip(widths, row_cells, strict=True):
            cell = ET.SubElement(row, _qname("w:tc"))
            cell_properties = ET.SubElement(cell, _qname("w:tcPr"))
            cell_width = ET.SubElement(cell_properties, _qname("w:tcW"))
            cell_width.set(_qname("w:type"), "dxa")
            cell_width.set(_qname("w:w"), str(width))
            vertical_align = ET.SubElement(cell_properties, _qname("w:vAlign"))
            vertical_align.set(_qname("w:val"), "top")
            if cell_spec.background:
                shading = ET.SubElement(cell_properties, _qname("w:shd"))
                shading.set(_qname("w:val"), "clear")
                shading.set(_qname("w:color"), "auto")
                shading.set(_qname("w:fill"), cell_spec.background.replace("#", ""))

            for paragraph in cell_spec.paragraphs:
                _create_paragraph(
                    cell,
                    ParagraphSpec(
                        text=paragraph.text,
                        bold=paragraph.bold,
                        color=paragraph.color,
                        size=paragraph.size,
                        align=cell_spec.align,
                    ),
                )


def _build_document_xml(document: QuoteDocument) -> bytes:
    theme = get_template(document.template_name)

    root = ET.Element(_qname("w:document"))
    body = ET.SubElement(root, _qname("w:body"))

    _create_table(
        body,
        [
            [
                CellSpec(
                    paragraphs=(ParagraphSpec(document.company.logo_text or document.company.name[:3].upper(), True, "FFFFFF", 18, "center"),),
                    background=theme.title_color,
                    align="center",
                ),
                CellSpec(
                    paragraphs=tuple(
                        ParagraphSpec(line, index == 0, None, 12 if index == 0 else 10, "right")
                        for index, line in enumerate(document.company.lines)
                    ),
                    align="right",
                ),
            ]
        ],
        widths=[1800, 7200],
        border_color=theme.border_color,
    )

    _create_paragraph(body, ParagraphSpec("QUOTATION", bold=True, color=theme.title_color, size=24))

    customer_lines = [ParagraphSpec("CUSTOMER", bold=True, color=theme.info_text, size=11)] + [
        ParagraphSpec(line, color=theme.info_text, size=10) for line in document.customer
    ]
    head_lines = [
        ParagraphSpec(f"{field.label}: {field.value}", bold=index == 0, color=theme.info_text, size=10)
        for index, field in enumerate(document.head)
    ]
    _create_table(
        body,
        [
            [
                CellSpec(paragraphs=tuple(customer_lines), background=theme.info_background),
                CellSpec(paragraphs=tuple(head_lines), background=theme.info_background),
            ]
        ],
        widths=[4500, 4500],
        border_color=theme.border_color,
    )

    item_rows: list[list[CellSpec]] = [
        [
            CellSpec((ParagraphSpec("Item", bold=True),)),
            CellSpec((ParagraphSpec("Quantity", bold=True),), align="right"),
            CellSpec((ParagraphSpec("Unit Price", bold=True),), align="right"),
            CellSpec((ParagraphSpec("Amount", bold=True),), align="right"),
        ]
    ]
    for item in document.items:
        item_rows.append(
            [
                CellSpec(
                    (
                        ParagraphSpec(item.item_name, bold=True, size=11),
                        ParagraphSpec(item.description, color=theme.muted_text, size=9),
                    )
                ),
                CellSpec((ParagraphSpec(f"{item.quantity.normalize()} {item.unit}", size=10),), align="right"),
                CellSpec((ParagraphSpec(format_currency(item.unit_price), size=10),), align="right"),
                CellSpec((ParagraphSpec(format_currency(item.amount), size=10),), align="right"),
            ]
        )
    for total in document.totals:
        item_rows.append(
            [
                CellSpec((ParagraphSpec("", size=10),), background=theme.totals_background),
                CellSpec((ParagraphSpec("", size=10),), background=theme.totals_background),
                CellSpec((ParagraphSpec(total.label, bold=True, size=10),), background=theme.totals_background, align="right"),
                CellSpec(
                    (ParagraphSpec(format_currency(total.amount), bold=True, size=10),),
                    background=theme.totals_background,
                    align="right",
                ),
            ]
        )
    _create_table(body, item_rows, widths=[4200, 1500, 1650, 1650], border_color=theme.border_color)

    _create_paragraph(body, ParagraphSpec("Notes", bold=True, size=11))
    _create_table(
        body,
        [[CellSpec(tuple(ParagraphSpec(note, size=10) for note in document.notes), background=theme.notes_background)]],
        widths=[9000],
        border_color=theme.border_color,
    )

    if document.accept:
        _create_paragraph(body, ParagraphSpec("Customer Acceptance", bold=True, size=11))
        _create_table(
            body,
            [
                [
                    CellSpec((ParagraphSpec("Signature", bold=True),)),
                    CellSpec((ParagraphSpec("Name", bold=True),)),
                    CellSpec((ParagraphSpec("Date", bold=True),)),
                ],
                [
                    CellSpec((ParagraphSpec(" ", size=18),)),
                    CellSpec((ParagraphSpec(" ", size=18),)),
                    CellSpec((ParagraphSpec(" ", size=18),)),
                ],
            ],
            widths=[3000, 3000, 3000],
            border_color=theme.border_color,
        )

    section = ET.SubElement(body, _qname("w:sectPr"))
    page_size = ET.SubElement(section, _qname("w:pgSz"))
    page_size.set(_qname("w:w"), "11906")
    page_size.set(_qname("w:h"), "16838")
    page_margin = ET.SubElement(section, _qname("w:pgMar"))
    page_margin.set(_qname("w:top"), "1080")
    page_margin.set(_qname("w:right"), "900")
    page_margin.set(_qname("w:bottom"), "1080")
    page_margin.set(_qname("w:left"), "900")
    page_margin.set(_qname("w:header"), "720")
    page_margin.set(_qname("w:footer"), "720")
    page_margin.set(_qname("w:gutter"), "0")

    return _xml_bytes(root)


def _build_content_types_xml() -> bytes:
    payload = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>
"""
    return payload.encode("utf-8")


def _build_root_relationships_xml() -> bytes:
    payload = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>
"""
    return payload.encode("utf-8")


def _build_document_relationships_xml() -> bytes:
    payload = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>
"""
    return payload.encode("utf-8")


def _build_app_properties_xml() -> bytes:
    payload = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
            xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
  <Application>Excel Quote Automation Tool</Application>
</Properties>
"""
    return payload.encode("utf-8")


def _build_core_properties_xml() -> bytes:
    timestamp = datetime.now(timezone.utc).replace(microsecond=0).isoformat().replace("+00:00", "Z")
    root = ET.Element(_qname("cp:coreProperties"))
    ET.SubElement(root, _qname("dc:title")).text = "Quotation"
    ET.SubElement(root, _qname("dc:creator")).text = "Excel Quote Automation Tool"
    ET.SubElement(root, _qname("cp:lastModifiedBy")).text = "Excel Quote Automation Tool"
    created = ET.SubElement(root, _qname("dcterms:created"))
    created.set(_qname("xsi:type"), "dcterms:W3CDTF")
    created.text = timestamp
    modified = ET.SubElement(root, _qname("dcterms:modified"))
    modified.set(_qname("xsi:type"), "dcterms:W3CDTF")
    modified.text = timestamp
    return _xml_bytes(root)


def export_quote_to_docx(document: QuoteDocument, output_dir: Path) -> Path:
    output_dir.mkdir(parents=True, exist_ok=True)
    output_path = build_unique_output_path(
        output_dir,
        build_output_filename(document.customer_name, document.template_name, "docx"),
    )

    with ZipFile(output_path, "w", compression=ZIP_DEFLATED) as package:
        package.writestr("[Content_Types].xml", _build_content_types_xml())
        package.writestr("_rels/.rels", _build_root_relationships_xml())
        package.writestr("docProps/app.xml", _build_app_properties_xml())
        package.writestr("docProps/core.xml", _build_core_properties_xml())
        package.writestr("word/document.xml", _build_document_xml(document))
        package.writestr("word/_rels/document.xml.rels", _build_document_relationships_xml())

    return output_path
