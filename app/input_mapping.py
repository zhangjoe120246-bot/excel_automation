from __future__ import annotations

from dataclasses import dataclass
import re
from typing import Any

from app.config import INPUT_HEADERS, REQUIRED_HEADERS
from app.validators import normalize_text


HEADER_ALIASES: dict[str, tuple[str, ...]] = {
    "Item": (
        "Item",
        "Item Name",
        "Product",
        "Product Name",
        "Goods Name",
        "Material",
        "品名",
        "产品",
        "产品名称",
        "货品名称",
        "商品名称",
    ),
    "Description": (
        "Description",
        "Specification",
        "Spec",
        "Model",
        "Product Model",
        "Goods Description",
        "规格",
        "规格型号",
        "型号",
        "描述",
        "产品描述",
    ),
    "Unit": (
        "Unit",
        "UOM",
        "Measure Unit",
        "单位",
    ),
    "Quantity": (
        "Quantity",
        "Qty",
        "Ordered Qty",
        "数量",
        "订购数量",
    ),
    "Unit Price": (
        "Unit Price",
        "Price",
        "Sales Price",
        "Price Per Unit",
        "单价",
        "销售单价",
        "销售价格",
    ),
}

METADATA_LABEL_ALIASES: dict[str, tuple[str, ...]] = {
    "customer_name": (
        "Customer Name",
        "Customer",
        "Client Name",
        "Company Name",
        "客户名称",
        "客户",
        "公司名称",
    ),
    "customer_address": (
        "Customer Address",
        "Address",
        "Bill To",
        "Ship To",
        "客户地址",
        "地址",
    ),
    "customer_contact": (
        "Customer Contact",
        "Contact",
        "Contact Person",
        "Attn",
        "客户联系人",
        "联系人",
        "联系方式",
    ),
    "quote_number": (
        "Quotation Number",
        "Quote Number",
        "Quote No",
        "Quotation No",
        "报价单号",
        "报价编号",
        "单号",
    ),
    "valid_from": (
        "Valid From",
        "Quote Date",
        "Date",
        "Start Date",
        "生效日期",
        "报价日期",
        "日期",
    ),
    "valid_till": (
        "Valid Till",
        "Valid Until",
        "Expiry Date",
        "End Date",
        "有效期至",
        "截止日期",
        "到期日期",
    ),
    "remark": (
        "Remark",
        "Remarks",
        "Note",
        "Notes",
        "备注",
        "说明",
    ),
    "discount": (
        "Discount",
        "Discount Amount",
        "优惠",
        "折扣",
        "折扣金额",
    ),
}

WORKSHEET_NAME_ALIASES = (
    "Quote Input",
    "Quotation Input",
    "Customer Quote",
    "Quotation",
    "报价",
    "报价单",
)
WORKSHEET_NAME_PENALTIES = (
    "字段说明",
    "说明",
    "Instructions",
    "Instruction",
    "Readme",
    "README",
)

HEADER_ALIAS_EXAMPLES = {
    "Item": "Item / Product Name / 品名",
    "Description": "Description / Specification / 规格型号",
    "Quantity": "Quantity / Qty / 数量",
    "Unit Price": "Unit Price / Price / 单价",
}
OUTPUT_TEMPLATE_HEADER_ALIASES = {
    "description_like": (
        "Description of Work",
        "Description",
        "Work Description",
        "Service Description",
    ),
    "quantity_like": (
        "Qty",
        "Quantity",
    ),
    "unit_price_like": (
        "Unit Price",
        "Price",
    ),
    "amount_like": (
        "Amount",
        "Line Total",
        "Total",
    ),
}
PRODUCT_IMPORT_HEADER_ALIASES = {
    "item_like": (
        "Title",
        "Product Title",
        "Product Name",
        "Name",
    ),
    "price_like": (
        "Price",
        "Unit Price",
        "Sale Price",
    ),
    "quantity_like": (
        "Quantity",
        "Qty",
        "Stock",
    ),
    "catalog_marker": (
        "Category",
        "SKU",
        "Currency",
        "Type",
        "Brand",
    ),
}


def normalize_lookup_token(value: Any) -> str:
    text = normalize_text(value).casefold()
    text = text.replace("：", ":")
    text = re.sub(r"\s+", " ", text).strip(" :-_/")
    return re.sub(r"[^0-9a-z\u4e00-\u9fff]+", "", text)


HEADER_ALIAS_INDEX = {
    normalize_lookup_token(alias): canonical
    for canonical, aliases in HEADER_ALIASES.items()
    for alias in aliases
}
METADATA_ALIAS_INDEX = {
    normalize_lookup_token(alias): canonical
    for canonical, aliases in METADATA_LABEL_ALIASES.items()
    for alias in aliases
}
WORKSHEET_NAME_INDEX = {normalize_lookup_token(alias) for alias in WORKSHEET_NAME_ALIASES}
CANONICAL_HEADER_INDEX = {normalize_lookup_token(header): header for header in INPUT_HEADERS}
OUTPUT_TEMPLATE_INDEX = {
    group_name: {normalize_lookup_token(alias) for alias in aliases}
    for group_name, aliases in OUTPUT_TEMPLATE_HEADER_ALIASES.items()
}
PRODUCT_IMPORT_INDEX = {
    group_name: {normalize_lookup_token(alias) for alias in aliases}
    for group_name, aliases in PRODUCT_IMPORT_HEADER_ALIASES.items()
}


@dataclass(frozen=True, slots=True)
class ColumnMatch:
    canonical_name: str
    source_name: str
    column_index: int
    priority: int


@dataclass(frozen=True, slots=True)
class HeaderDetection:
    row_number: int | None
    start_col: int
    header_values: list[Any]
    matches: dict[str, ColumnMatch]
    detected_headers: list[str]
    score: int

    @property
    def missing_required_headers(self) -> list[str]:
        return [header for header in REQUIRED_HEADERS if header not in self.matches]

    @property
    def is_supported(self) -> bool:
        return not self.missing_required_headers


def _match_header(value: Any) -> tuple[str | None, int]:
    raw_text = normalize_text(value)
    token = normalize_lookup_token(raw_text)
    if not token:
        return None, 0

    exact_match = CANONICAL_HEADER_INDEX.get(token)
    if exact_match:
        return exact_match, 3

    alias_match = HEADER_ALIAS_INDEX.get(token)
    if alias_match:
        return alias_match, 2

    # Support bilingual or combined labels such as "品名 / Item" and "规格描述 / Description".
    for part in re.split(r"[\\/|（）()]+", raw_text):
        part_token = normalize_lookup_token(part)
        if not part_token:
            continue
        exact_match = CANONICAL_HEADER_INDEX.get(part_token)
        if exact_match:
            return exact_match, 3
        alias_match = HEADER_ALIAS_INDEX.get(part_token)
        if alias_match:
            return alias_match, 2
    return None, 0


def resolve_header_row(row_values: list[Any]) -> dict[str, ColumnMatch]:
    matches: dict[str, ColumnMatch] = {}
    for column_index, value in enumerate(row_values, start=1):
        canonical_name, priority = _match_header(value)
        if canonical_name is None:
            continue

        source_name = normalize_text(value)
        existing = matches.get(canonical_name)
        if existing is None or priority > existing.priority:
            matches[canonical_name] = ColumnMatch(canonical_name, source_name, column_index, priority)
    return matches


def detect_header_row(matrix: list[list[Any]]) -> HeaderDetection:
    best_detection = HeaderDetection(None, 1, [], {}, [], 0)

    for row_number, row_values in enumerate(matrix, start=1):
        matches = resolve_header_row(row_values)
        detected_headers = [normalize_text(value) for value in row_values if normalize_text(value)]
        if not matches and not detected_headers:
            continue

        required_matches = sum(1 for header in REQUIRED_HEADERS if header in matches)
        optional_matches = len(matches) - required_matches
        score = required_matches * 100 + optional_matches * 10 - row_number
        start_col = min((match.column_index for match in matches.values()), default=1)

        candidate = HeaderDetection(row_number, start_col, row_values, matches, detected_headers, score)
        if candidate.score > best_detection.score:
            best_detection = candidate

    return best_detection


def resolve_metadata_labels(matrix: list[list[Any]], fallback: dict[str, Any] | None = None) -> dict[str, Any]:
    payload = dict(fallback or {})
    for field_name in METADATA_LABEL_ALIASES:
        payload.setdefault(field_name, "")

    for row_index, row_values in enumerate(matrix):
        for column_index, cell_value in enumerate(row_values):
            field_name = METADATA_ALIAS_INDEX.get(normalize_lookup_token(cell_value))
            if field_name is None:
                continue

            candidates: list[Any] = []
            if column_index + 1 < len(row_values):
                candidates.append(row_values[column_index + 1])
            if row_index + 1 < len(matrix):
                candidates.append(matrix[row_index + 1][column_index])

            for candidate in candidates:
                if normalize_text(candidate):
                    payload[field_name] = candidate
                    break
    return payload


def build_missing_header_details(missing_headers: list[str]) -> str:
    parts = [f"{header}（例如 {HEADER_ALIAS_EXAMPLES[header]}）" for header in missing_headers]
    return "，".join(parts)


def detect_sheet_name_bonus(sheet_name: str) -> int:
    token = normalize_lookup_token(sheet_name)
    if token in WORKSHEET_NAME_INDEX:
        return 15
    if any(alias_token in token for alias_token in WORKSHEET_NAME_INDEX):
        return 10
    if any(normalize_lookup_token(alias) in token for alias in WORKSHEET_NAME_PENALTIES):
        return -25
    return 0


def looks_like_output_template(header_values: list[Any]) -> bool:
    tokens = {normalize_lookup_token(value) for value in header_values if normalize_text(value)}
    if not tokens:
        return False

    has_item = any(token in CANONICAL_HEADER_INDEX and CANONICAL_HEADER_INDEX[token] == "Item" for token in tokens)
    if has_item:
        return False

    return all(
        any(token in OUTPUT_TEMPLATE_INDEX[group_name] for token in tokens)
        for group_name in ("description_like", "quantity_like", "unit_price_like", "amount_like")
    )


def looks_like_product_import_template(header_values: list[Any]) -> bool:
    tokens = {normalize_lookup_token(value) for value in header_values if normalize_text(value)}
    if not tokens:
        return False

    has_customer_meta = any(
        token in METADATA_ALIAS_INDEX and METADATA_ALIAS_INDEX[token] in {"customer_name", "quote_number"}
        for token in tokens
    )
    if has_customer_meta:
        return False

    required_groups = ("item_like", "price_like", "quantity_like")
    has_required_groups = all(any(token in PRODUCT_IMPORT_INDEX[group_name] for token in tokens) for group_name in required_groups)
    has_catalog_marker = any(token in PRODUCT_IMPORT_INDEX["catalog_marker"] for token in tokens)
    return has_required_groups and has_catalog_marker
