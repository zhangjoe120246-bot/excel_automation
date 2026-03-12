from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
import sys

from app.models import CompanyProfile


PROJECT_DIR = Path(__file__).resolve().parent.parent
RESOURCE_DIR = Path(getattr(sys, "_MEIPASS", PROJECT_DIR))
USER_BASE_DIR = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else PROJECT_DIR

DOCS_DIR = USER_BASE_DIR / "docs"
TEMPLATES_DIR = USER_BASE_DIR / "templates"
SAMPLE_DATA_DIR = USER_BASE_DIR / "sample_data"
OUTPUT_DIR = USER_BASE_DIR / "output"

INPUT_HEADERS = [
    "Item",
    "Description",
    "Unit",
    "Quantity",
    "Unit Price",
]
REQUIRED_HEADERS = [
    "Item",
    "Description",
    "Quantity",
    "Unit Price",
]
METADATA_CELLS = {
    "customer_name": "B1",
    "customer_address": "B2",
    "customer_contact": "B3",
    "quote_number": "B4",
    "valid_from": "B5",
    "valid_till": "B6",
    "remark": "B7",
    "discount": "B8",
}
INPUT_LABEL_CELLS = {
    "A1": "Customer Name",
    "A2": "Customer Address",
    "A3": "Customer Contact",
    "A4": "Quotation Number",
    "A5": "Valid From",
    "A6": "Valid Till",
    "A7": "Remark",
    "A8": "Discount",
}
INPUT_HEADER_ROW = 10
INPUT_DATA_START_ROW = 11

RESOURCE_TEMPLATE_PATH = RESOURCE_DIR / "templates" / "quote_template.xlsx"
QUOTE_TEMPLATE_PATH = TEMPLATES_DIR / "quote_template.xlsx"
SAMPLE_INPUT_PATH = SAMPLE_DATA_DIR / "sample_quote_input.xlsx"

DEFAULT_COMPANY_PROFILE = CompanyProfile(
    name="Excel Automation Studio",
    address="88 Automation Road, Pudong, Shanghai",
    phone="Phone: +86 21 5555 7788",
    website="https://example.com",
    email="hello@example.com",
    logo_text="EAS",
)
DEFAULT_NOTES = [
    "This quotation is generated automatically.",
    "This quotation is not an invoice and remains non-contractual until confirmed.",
]
AVAILABLE_TEMPLATES = ("simple", "apple")
DEFAULT_TEMPLATE = "simple"


@dataclass(frozen=True, slots=True)
class AppSettings:
    app_name: str = "Excel 报价单自动化工具"
    version: str = "1.1.0"
    default_quote_prefix: str = "quotation"


SETTINGS = AppSettings()
