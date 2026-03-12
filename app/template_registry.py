from __future__ import annotations

from dataclasses import dataclass


@dataclass(frozen=True, slots=True)
class QuoteTemplate:
    name: str
    display_name: str
    title_color: str
    info_background: str
    info_text: str
    border_color: str
    muted_text: str
    notes_background: str
    totals_background: str


TEMPLATES = {
    "simple": QuoteTemplate(
        name="simple",
        display_name="Simple",
        title_color="#AD132F",
        info_background="#FFFFFF",
        info_text="#1A1A1A",
        border_color="#CFCFCF",
        muted_text="#808080",
        notes_background="#EFEFEF",
        totals_background="#FAFAFA",
    ),
    "apple": QuoteTemplate(
        name="apple",
        display_name="Apple",
        title_color="#AD132F",
        info_background="#B92D2D",
        info_text="#FFFFFF",
        border_color="#F6A5A5",
        muted_text="#CA3F3F",
        notes_background="#FFF7F7",
        totals_background="#FFF7F7",
    ),
}


def get_template(name: str) -> QuoteTemplate:
    return TEMPLATES.get(name, TEMPLATES["simple"])


def list_templates() -> list[QuoteTemplate]:
    return [TEMPLATES[name] for name in sorted(TEMPLATES)]
