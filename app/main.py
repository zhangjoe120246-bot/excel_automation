from __future__ import annotations

import argparse
from pathlib import Path
import sys

from app.config import AVAILABLE_TEMPLATES, OUTPUT_DIR, SAMPLE_DATA_DIR, SETTINGS
from app.docx_service import export_quote_to_docx
from app.excel_service import analyze_quote_input, bootstrap_assets, create_sample_assets, export_quote_to_excel, parse_quote_input
from app.exceptions import QuoteAutomationError
from app.html_service import export_quote_to_html
from app.messages import BOOTSTRAP_DONE, ERR_UNEXPECTED, SUCCESS_DOCX, SUCCESS_EXCEL, SUCCESS_HTML, SUCCESS_INPUT_ANALYSIS, SUCCESS_PDF, SUCCESS_PNG
from app.output_utils import build_output_filename
from app.pdf_service import export_quote_to_pdf
from app.png_service import export_quote_to_png
from app.ui import run_ui


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description=SETTINGS.app_name)
    parser.add_argument("--input", type=Path, help="Path to the input Excel file.")
    parser.add_argument("--output", type=Path, default=OUTPUT_DIR, help="Directory for generated files.")
    parser.add_argument("--pdf", action="store_true", help="Export a PDF beside the Excel file.")
    parser.add_argument("--html", action="store_true", help="Export an HTML quotation beside the Excel file.")
    parser.add_argument("--docx", action="store_true", help="Export a DOCX quotation beside the Excel file.")
    parser.add_argument("--png", action="store_true", help="Export a PNG quotation beside the Excel file.")
    parser.add_argument("--template", choices=AVAILABLE_TEMPLATES, default="simple", help="Quotation template to use.")
    parser.add_argument("--ui", action="store_true", help="Launch the desktop UI.")
    parser.add_argument("--bootstrap", action="store_true", help="Create the default template and sample input.")
    parser.add_argument("--analyze-input", action="store_true", help="Analyze the input workbook without generating quotation files.")
    parser.add_argument("--version", action="version", version=f"%(prog)s {SETTINGS.version}")
    return parser


def main() -> None:
    parser = build_parser()
    args = parser.parse_args()

    try:
        bootstrap_assets()

        if args.bootstrap:
            sample_path = create_sample_assets(SAMPLE_DATA_DIR / "sample_quote_input.xlsx", force=True)
            print(BOOTSTRAP_DONE.format(path=sample_path))
            return

        if args.ui or not args.input:
            run_ui()
            return

        if args.analyze_input:
            analysis = analyze_quote_input(args.input)
            print(SUCCESS_INPUT_ANALYSIS)
            print(f"Classification: {analysis.classification}")
            print(f"Sheet: {analysis.sheet_name}")
            print(f"Score: {analysis.score}")
            print(f"Header row: {analysis.header_row or 'n/a'}")
            print(f"Matched headers: {', '.join(analysis.matched_headers) or 'none'}")
            print(f"Missing headers: {', '.join(analysis.missing_headers) or 'none'}")
            print(f"Detected headers: {', '.join(analysis.detected_headers) or 'none'}")
            print(f"Metadata fields: {', '.join(analysis.populated_meta_fields) or 'none'}")
            print(analysis.message)
            return

        document = parse_quote_input(args.input, template_name=args.template)
        excel_path = export_quote_to_excel(document, args.output)
        print(SUCCESS_EXCEL.format(path=excel_path))
        if args.pdf:
            pdf_name = build_output_filename(document.customer_name, document.template_name, "pdf")
            pdf_path = export_quote_to_pdf(document, args.output / pdf_name)
            print(SUCCESS_PDF.format(path=pdf_path))
        if args.html:
            html_path = export_quote_to_html(document, args.output)
            print(SUCCESS_HTML.format(path=html_path))
        if args.docx:
            docx_path = export_quote_to_docx(document, args.output)
            print(SUCCESS_DOCX.format(path=docx_path))
        if args.png:
            png_path = export_quote_to_png(document, args.output)
            print(SUCCESS_PNG.format(path=png_path))
    except QuoteAutomationError as exc:
        print(str(exc), file=sys.stderr)
        raise SystemExit(1) from exc
    except Exception as exc:  # pragma: no cover
        print(f"{ERR_UNEXPECTED}\n{exc}", file=sys.stderr)
        raise SystemExit(1) from exc


if __name__ == "__main__":
    main()
