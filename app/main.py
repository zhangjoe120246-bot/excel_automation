from __future__ import annotations

import argparse
from pathlib import Path
import sys

from app.config import AVAILABLE_TEMPLATES, OUTPUT_DIR, SAMPLE_DATA_DIR, SETTINGS
from app.excel_service import bootstrap_assets, create_sample_assets, export_quote_to_excel, parse_quote_input
from app.exceptions import QuoteAutomationError
from app.html_service import export_quote_to_html
from app.messages import BOOTSTRAP_DONE, ERR_UNEXPECTED, SUCCESS_EXCEL, SUCCESS_HTML, SUCCESS_PDF
from app.output_utils import sanitize_filename
from app.pdf_service import export_quote_to_pdf
from app.ui import run_ui


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description=SETTINGS.app_name)
    parser.add_argument("--input", type=Path, help="Path to the input Excel file.")
    parser.add_argument("--output", type=Path, default=OUTPUT_DIR, help="Directory for generated files.")
    parser.add_argument("--pdf", action="store_true", help="Export a PDF beside the Excel file.")
    parser.add_argument("--html", action="store_true", help="Export an HTML quotation beside the Excel file.")
    parser.add_argument("--template", choices=AVAILABLE_TEMPLATES, default="simple", help="Quotation template to use.")
    parser.add_argument("--ui", action="store_true", help="Launch the desktop UI.")
    parser.add_argument("--bootstrap", action="store_true", help="Create the default template and sample input.")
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

        document = parse_quote_input(args.input, template_name=args.template)
        excel_path = export_quote_to_excel(document, args.output)
        print(SUCCESS_EXCEL.format(path=excel_path))
        if args.pdf:
            pdf_name = f"{sanitize_filename(document.customer_name)}_{document.template_name}_quotation.pdf"
            pdf_path = export_quote_to_pdf(document, args.output / pdf_name)
            print(SUCCESS_PDF.format(path=pdf_path))
        if args.html:
            html_path = export_quote_to_html(document, args.output)
            print(SUCCESS_HTML.format(path=html_path))
    except QuoteAutomationError as exc:
        print(str(exc), file=sys.stderr)
        raise SystemExit(1) from exc
    except Exception as exc:  # pragma: no cover
        print(f"{ERR_UNEXPECTED}\n{exc}", file=sys.stderr)
        raise SystemExit(1) from exc


if __name__ == "__main__":
    main()
