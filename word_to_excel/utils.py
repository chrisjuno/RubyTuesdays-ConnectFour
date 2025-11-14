from __future__ import annotations

import re
import unicodedata
from typing import Iterator


PLACEHOLDER_PATTERN = re.compile(r"\{\{\s*(?P<key>[A-Za-z0-9_.-]+)\s*\}\}")


def slugify(value: str) -> str:
    """Convert a label into a safe key for placeholder lookups."""

    normalized = (
        unicodedata.normalize("NFKD", value)
        .encode("ascii", "ignore")
        .decode("ascii")
        .lower()
    )
    normalized = re.sub(r"[^a-z0-9]+", "_", normalized)
    normalized = re.sub(r"_{2,}", "_", normalized).strip("_")
    return normalized or "value"


def is_heading_style(style_name: str | None) -> bool:
    if not style_name:
        return False
    lowered = style_name.lower()
    return "heading" in lowered or lowered in {"title", "subtitle"}


def strip_bullet_prefix(text: str) -> str:
    return re.sub(r"^[-*•\u2022]+\s*", "", text)


def iter_non_empty_lines(text: str) -> Iterator[str]:
    for line in text.splitlines():
        stripped = line.strip()
        if stripped:
            yield stripped
