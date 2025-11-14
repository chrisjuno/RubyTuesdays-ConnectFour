from __future__ import annotations

import logging
from pathlib import Path
from typing import Mapping, Set, Tuple

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font

from .models import ParsedDocument, RenderReport
from .utils import PLACEHOLDER_PATTERN

logger = logging.getLogger(__name__)


class ExcelTemplateRenderer:
    """Apply parsed copy data to an Excel template."""

    def __init__(self, include_flat_sheet: bool = True):
        self.include_flat_sheet = include_flat_sheet

    def render(
        self,
        parsed_doc: ParsedDocument,
        template_path: str | Path,
        output_path: str | Path,
    ) -> RenderReport:
        template = Path(template_path).expanduser()
        output = Path(output_path).expanduser()

        workbook = self._load_workbook(template)
        mapping = parsed_doc.as_mapping()
        replaced, missing, total = self._apply_placeholders(workbook, mapping)

        if self.include_flat_sheet:
            self._write_flat_sheet(workbook, parsed_doc)

        workbook.save(output)
        logger.info(
            "Rendered %s placeholders into %s (missing: %s)",
            len(replaced),
            output,
            len(missing),
        )
        return RenderReport(
            output_path=output,
            replaced_keys=replaced,
            missing_placeholders=missing,
            total_placeholders=total,
        )

    def _load_workbook(self, template: Path) -> Workbook:
        if not template.exists():
            raise FileNotFoundError(f"Excel template not found: {template}")
        return load_workbook(template)

    def _apply_placeholders(
        self, workbook: Workbook, mapping: Mapping[str, str]
    ) -> Tuple[Set[str], Set[str], int]:
        replaced: Set[str] = set()
        missing: Set[str] = set()
        total = 0

        lower_mapping = {key.lower(): value for key, value in mapping.items()}

        for worksheet in workbook.worksheets:
            for row in worksheet.iter_rows():
                for cell in row:
                    value = cell.value
                    if not isinstance(value, str):
                        continue
                    matches = list(PLACEHOLDER_PATTERN.finditer(value))
                    if not matches:
                        continue
                    total += len(matches)
                    new_value = value
                    for match in matches:
                        token = match.group(0)
                        key = match.group("key")
                        lookup_key = key if key in mapping else key.lower()
                        replacement = mapping.get(lookup_key) or lower_mapping.get(lookup_key)
                        if replacement is not None:
                            new_value = new_value.replace(token, replacement)
                            replaced.add(lookup_key)
                        else:
                            missing.add(key)
                    cell.value = new_value

        return replaced, missing, total

    def _write_flat_sheet(self, workbook: Workbook, parsed_doc: ParsedDocument) -> None:
        sheet_name = "ExtractedCopy"
        if sheet_name in workbook.sheetnames:
            del workbook[sheet_name]
        worksheet = workbook.create_sheet(title=sheet_name)
        headers = ["section", "label", "key", "value"]
        worksheet.append(headers)
        for field in parsed_doc.iter_fields():
            worksheet.append([field.section or "global", field.label, field.key, field.value])

        header_font = Font(bold=True)
        header_alignment = Alignment(horizontal="left")
        for cell in worksheet[1]:
            cell.font = header_font
            cell.alignment = header_alignment

        for col_idx in range(1, len(headers) + 1):
            column_values = [
                cell.value
                for column in worksheet.iter_cols(
                    min_col=col_idx, max_col=col_idx, min_row=1, values_only=False
                )
                for cell in column
            ]
            max_length = max((len(str(value)) for value in column_values if value is not None), default=12)
            worksheet.column_dimensions[
                worksheet.cell(row=1, column=col_idx).column_letter
            ].width = min(max(12, max_length + 2), 60)
