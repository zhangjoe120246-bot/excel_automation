from __future__ import annotations

from pathlib import Path

from app.exceptions import ExportError
from app.messages import ERR_WRITE_OUTPUT


def sanitize_filename(value: str) -> str:
    cleaned = "".join(ch for ch in value if ch.isalnum() or ch in (" ", "-", "_")).strip()
    return cleaned.replace(" ", "_") or "customer"


def build_output_filename(customer_name: str, template_name: str, extension: str) -> str:
    normalized_extension = extension.lstrip(".")
    return f"{sanitize_filename(customer_name)}_{template_name}_quotation.{normalized_extension}"


def build_unique_output_path(output_dir: Path, filename: str) -> Path:
    candidate = output_dir / filename
    if not candidate.exists():
        return candidate

    stem = candidate.stem
    suffix = candidate.suffix
    for index in range(1, 1000):
        deduplicated = output_dir / f"{stem}_{index:02d}{suffix}"
        if not deduplicated.exists():
            return deduplicated
    raise ExportError(ERR_WRITE_OUTPUT.format(path=candidate))
