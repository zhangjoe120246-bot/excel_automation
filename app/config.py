from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
import sys


PROJECT_DIR = Path(__file__).resolve().parent.parent
RESOURCE_DIR = Path(getattr(sys, "_MEIPASS", PROJECT_DIR))
USER_BASE_DIR = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else PROJECT_DIR

DOCS_DIR = USER_BASE_DIR / "docs"
TEMPLATES_DIR = USER_BASE_DIR / "templates"
SAMPLE_DATA_DIR = USER_BASE_DIR / "sample_data"
OUTPUT_DIR = USER_BASE_DIR / "output"

INPUT_HEADERS = [
    "Product Name",
    "Specification",
    "Unit",
    "Quantity",
    "Unit Price",
    "Remark",
]
REQUIRED_HEADERS = [
    "Product Name",
    "Specification",
    "Quantity",
    "Unit Price",
]
METADATA_CELLS = {
    "customer_name": "B1",
    "contact_person": "B2",
    "quote_date": "B3",
    "remark": "B4",
    "discount": "B5",
}
INPUT_LABEL_CELLS = {
    "A1": "Customer Name",
    "A2": "Contact Person",
    "A3": "Quote Date",
    "A4": "Remark",
    "A5": "Discount",
}
INPUT_HEADER_ROW = 7
INPUT_DATA_START_ROW = 8

RESOURCE_TEMPLATE_PATH = RESOURCE_DIR / "templates" / "quote_template.xlsx"
QUOTE_TEMPLATE_PATH = TEMPLATES_DIR / "quote_template.xlsx"
SAMPLE_INPUT_PATH = SAMPLE_DATA_DIR / "sample_quote_input.xlsx"


@dataclass(frozen=True, slots=True)
class AppSettings:
    app_name: str = "Excel 报价单自动化工具"
    version: str = "1.0.1"
    default_quote_prefix: str = "quotation"


SETTINGS = AppSettings()
