from __future__ import annotations

import logging
import re
import shutil
import subprocess
import tempfile
from contextlib import contextmanager
from pathlib import Path
from typing import Iterator, Optional

from docx import Document

from .models import FieldValue, ParsedDocument, Section
from .utils import is_heading_style, slugify, strip_bullet_prefix

logger = logging.getLogger(__name__)


FIELD_LINE_PATTERN = re.compile(
    r"^\s*(?:[-*•\u2022]\s*)?(?P<label>[^:–—\-]+?)\s*[:–—\-]\s*(?P<value>.+)$"
)


class WordTemplateParser:
    """Parse labelled copy from a Word document template."""

    def parse(self, source_path: str | Path) -> ParsedDocument:
        source = Path(source_path).expanduser()
        if not source.exists():
            raise FileNotFoundError(f"Document not found: {source}")

        with _ensure_docx(source) as docx_path:
            document = Document(docx_path)

        paragraph_text = "\n".join(p.text for p in document.paragraphs)
        parsed = ParsedDocument(source=source, raw_text=paragraph_text)

        self._extract_from_paragraphs(document, parsed)
        self._extract_from_tables(document, parsed)

        return parsed

    def _extract_from_paragraphs(self, document: Document, parsed: ParsedDocument) -> None:
        current_section: Optional[Section] = None
        last_field: Optional[FieldValue] = None
        body_counter = 0

        for paragraph in document.paragraphs:
            text = paragraph.text.strip()
            if not text:
                continue

            style_name = paragraph.style.name if paragraph.style else ""
            if is_heading_style(style_name):
                section = Section(name=text, key=slugify(text))
                parsed.sections.append(section)
                current_section = section
                last_field = None
                logger.debug("Detected section %s", section.name)
                continue

            normalized = strip_bullet_prefix(text)
            match = FIELD_LINE_PATTERN.match(normalized)

            if match:
                label = match.group("label").strip()
                value = match.group("value").strip()
                field = self._create_field(label, value, current_section)
                self._append_field(field, current_section, parsed)
                logger.debug("Captured field %s=%s", field.key, field.value)
                last_field = field
                continue

            if last_field:
                last_field.value = f"{last_field.value}\n{normalized}"
                continue

            body_counter += 1
            auto_label = f"{current_section.name if current_section else 'body'} paragraph {body_counter}"
            field = self._create_field(auto_label, normalized, current_section)
            self._append_field(field, current_section, parsed)
            logger.debug("Generated fallback field %s=%s", field.key, field.value)
            last_field = field

    def _extract_from_tables(self, document: Document, parsed: ParsedDocument) -> None:
        if not document.tables:
            return

        for table in document.tables:
            for row in table.rows:
                cells = row.cells
                if len(cells) < 2:
                    continue
                label = cells[0].text.strip()
                value = " ".join(cell.text.strip() for cell in cells[1:])
                if not label or not value:
                    continue
                field = self._create_field(label, value, None)
                self._append_field(field, None, parsed)

    def _append_field(
        self, field: FieldValue, section: Optional[Section], parsed: ParsedDocument
    ) -> None:
        target = section.fields if section else parsed.global_fields
        existing_keys = {f.key for f in target}
        if field.key in existing_keys:
            suffix = 2
            new_key = f"{field.key}_{suffix}"
            while new_key in existing_keys:
                suffix += 1
                new_key = f"{field.key}_{suffix}"
            field.key = new_key
        target.append(field)

    def _create_field(
        self, label: str, value: str, section: Optional[Section]
    ) -> FieldValue:
        key_seed = f"{section.key}_{label}" if section else label
        return FieldValue(
            key=slugify(key_seed),
            label=label,
            value=value.strip(),
            section=section.name if section else None,
        )


@contextmanager
def _ensure_docx(source: Path) -> Iterator[Path]:
    suffix = source.suffix.lower()
    if suffix == ".docx":
        yield source
        return
    if suffix != ".doc":
        raise ValueError("Only .doc and .docx files are supported.")

    soffice_path = shutil.which("soffice")
    if not soffice_path:
        raise RuntimeError(
            "Converting .doc files requires LibreOffice (soffice) to be installed."
        )

    with tempfile.TemporaryDirectory(prefix="doc_convert_") as tmpdir:
        out_dir = Path(tmpdir)
        command = [
            soffice_path,
            "--headless",
            "--convert-to",
            "docx",
            str(source),
            "--outdir",
            str(out_dir),
        ]
        try:
            subprocess.run(command, check=True, capture_output=True)
        except subprocess.CalledProcessError as exc:
            raise RuntimeError(
                f"LibreOffice failed to convert {source.name}: {exc.stderr.decode().strip()}"
            ) from exc

        converted = out_dir / f"{source.stem}.docx"
        if not converted.exists():
            raise RuntimeError("Conversion succeeded but the .docx file was not created.")

        logger.info("Converted %s -> %s using LibreOffice", source.name, converted.name)

        yield converted
