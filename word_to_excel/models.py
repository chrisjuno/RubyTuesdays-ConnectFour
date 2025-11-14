from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Set


@dataclass
class FieldValue:
    """Represents a single labelled value discovered in the Word document."""

    key: str
    label: str
    value: str
    section: Optional[str] = None


@dataclass
class Section:
    """Heading or logical grouping in the Word document."""

    name: str
    key: str
    fields: List[FieldValue] = field(default_factory=list)


@dataclass
class ParsedDocument:
    """Structured representation of the copy extracted from Word."""

    source: Path
    raw_text: str
    global_fields: List[FieldValue] = field(default_factory=list)
    sections: List[Section] = field(default_factory=list)

    def as_mapping(self) -> Dict[str, str]:
        """Flatten the structure into a dictionary that Excel placeholders can use."""

        mapping: Dict[str, str] = {}
        for field in self.iter_fields():
            mapping[field.key] = field.value
        return mapping

    def iter_fields(self) -> Iterable[FieldValue]:
        """Yield every field, including section-scoped ones."""

        for field in self.global_fields:
            yield field
        for section in self.sections:
            for field in section.fields:
                yield field


@dataclass
class RenderReport:
    """Summary of how placeholders were resolved."""

    output_path: Path
    replaced_keys: Set[str]
    missing_placeholders: Set[str]
    total_placeholders: int
