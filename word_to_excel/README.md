# Word → Excel Copy Transfer

This standalone Python utility parses labelled copy text from a Word template and pipes
it into an Excel workbook that contains placeholder tokens (e.g. `{{headline}}`).

## Features

- Accepts `.doc` or `.docx` files. Legacy `.doc` files are converted via LibreOffice
  (`soffice` must be installed and available on `PATH`).
- Detects template structure using headings, tables, bulleted lists, or lines that
  follow a `Label: Value` pattern. Missing labels fall back to generated keys.
- Replaces `{{placeholders}}` anywhere in the Excel template (across all sheets).
- Optionally appends a normalized `ExtractedCopy` worksheet that lists every captured
  field for auditing or downstream automation.
- Provides diagnostics such as parsed JSON dumps, missing placeholder warnings, and a
  field listing suitable for pasting back into template specs.

## Installation

The project lives alongside the Rails app in this repository. To work with the Python
tool:

```bash
cd /workspace
python -m venv .venv
source .venv/bin/activate
pip install -r word_to_excel/requirements.txt
```

If you plan to process `.doc` files, ensure LibreOffice is installed:

```bash
sudo apt-get update && sudo apt-get install -y libreoffice
```

> Processing `.docx` files does **not** require LibreOffice.

## Usage

```
python -m word_to_excel \
  --doc path/to/copy.docx \
  --template path/to/template.xlsx \
  --output path/to/output.xlsx \
  --include-flat-sheet \
  --list-fields \
  --dump-json tmp/parsed.json
```

### Arguments

- `--doc` (required): Word file that stores approved copy. `.doc` triggers automatic
  conversion via LibreOffice.
- `--template` (required): Excel workbook containing placeholder tokens. Any cell that
  includes `{{placeholder_key}}` will be replaced with the parsed value.
- `--output` (required): Destination for the populated workbook.
- `--include-flat-sheet`: Adds a normalized sheet named `ExtractedCopy`.
- `--list-fields`: Prints `[section] Label -> {{key}}` to stdout for quick reference.
- `--dump-json`: Persists the parsed structure for downstream diffing or testing.
- `--log-level`: Adjusts logging verbosity (`DEBUG`, `INFO`, etc.).

## Template authoring guidelines

1. Create placeholder tokens that map to the slugified labels extracted from the Word
   file. Example: `Headline:` in Word becomes `{{headline}}` in Excel.
2. Nested or repeated sections (e.g. “Per Channel Copy”) can leverage headings in the
   Word doc, which become prefix portions of the placeholder key. A heading called
   “Social” containing `CTA:` will render as `{{social_cta}}`.
3. Tables should store labels in the first column and values in subsequent columns.
4. When multiple fields share the same label inside one section, suffixes like `_2`,
   `_3`, etc. are appended automatically (`{{social_cta_2}}`).

## Example workflow

1. Copywriting team works in Word template that contains headings and `Label: Value`
   lines.
2. Run the CLI to produce `output.xlsx`.
3. Inspect the optional `ExtractedCopy` sheet to verify the mapping.
4. Hand off the populated Excel file to downstream teams or ingest it into another
   system.

## Dry‑run without touching Excel

If you only want to validate the parsed structure, point the CLI at your Word file and
pass `--dump-json parsed.json --list-fields`. The command will print each extracted key
and write a machine-readable artifact without needing a real Excel template yet.

## Sample fixtures

For smoke testing, this repository ships a lightweight sample Word document and matching
Excel template under `word_to_excel/tests/data/`. Run the CLI against them to see the
end-to-end flow without crafting your own assets:

```bash
python3 -m word_to_excel \
  --doc word_to_excel/tests/data/sample.docx \
  --template word_to_excel/tests/data/template.xlsx \
  --output /tmp/output.xlsx \
  --include-flat-sheet \
  --list-fields
```

Inspect `/tmp/output.xlsx` to confirm placeholder replacement.

## Limitations & future ideas

- Parsing relies on headings, tables, bullets, or `Label: Value` patterns. Documents
  that only contain body text will auto-generate keys, but the mapping may be less
  predictable.
- LibreOffice must be installed separately for `.doc` conversion; environments without
  it should convert to `.docx` ahead of time.
- Placeholder replacement currently works on raw cell strings; to populate formulas or
  rich text, additional handling would be required.
