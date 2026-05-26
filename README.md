# ERP Excel AI Transformer

Turn messy source Excel files into strict ERP upload workbooks.

This project is a runnable prototype for a common operations problem: source Excel files are not clean tables, and several business parameters may be mixed into one cell. The pipeline extracts structured fields, writes them into an ERP upload template, creates a second-pass review workbook, and records local template memory for future runs.

## What It Does

- Reads one or more source `.xlsx` files.
- Handles both clean header tables and messy free-text rows.
- Extracts target ERP fields such as material name, spec, quantity, unit, warehouse, arrival date, supplier, and notes.
- Writes extracted records into a copy of an ERP upload template.
- Generates a review workbook that marks missing or low-confidence fields.
- Stores local template memory such as template fingerprints, known headers, alias suggestions, and run history.

The current prototype uses deterministic extraction rules. The extraction stage is designed so it can later be replaced with an AI JSON extraction call while keeping the same validation, review, template writing, and memory workflow.

## Project Structure

```text
config/
  generic_erp_schema.json        Target ERP fields, aliases, defaults, validation settings
erp-excel-template-skill/
  SKILL.md                       Codex skill instructions for this workflow
examples/
  messy_source.xlsx              Synthetic messy source workbook
  erp_upload_template.xlsx       Synthetic ERP upload template
scripts/
  erp_excel_pipeline.py          Main CLI pipeline
tests/
  smoke_test.py                  Smoke test for the demo pipeline
```

Generated runtime files are ignored by git:

```text
outputs/
memory/
__pycache__/
```

## Requirements

- Python 3.10+
- openpyxl 3.x

Install dependencies:

```bash
pip install -r requirements.txt
```

## Quick Start

Run the full demo:

```bash
python scripts/erp_excel_pipeline.py demo --base .
```

This creates:

```text
examples/messy_source.xlsx
examples/erp_upload_template.xlsx
outputs/erp_upload_generated.xlsx
outputs/review_checklist.xlsx
memory/template_memory.json
```

## Process Your Own Files

```bash
python scripts/erp_excel_pipeline.py process \
  --config config/generic_erp_schema.json \
  --template examples/erp_upload_template.xlsx \
  --sources examples/messy_source.xlsx \
  --output outputs/erp_upload_generated.xlsx \
  --review outputs/review_checklist.xlsx \
  --memory memory/template_memory.json
```

On Windows PowerShell:

```powershell
python scripts\erp_excel_pipeline.py process `
  --config config\generic_erp_schema.json `
  --template examples\erp_upload_template.xlsx `
  --sources examples\messy_source.xlsx `
  --output outputs\erp_upload_generated.xlsx `
  --review outputs\review_checklist.xlsx `
  --memory memory\template_memory.json
```

## Configuration

Edit `config/generic_erp_schema.json` to match your ERP upload template.

Important sections:

- `fields`: target ERP fields and known aliases.
- `required_fields`: fields that must be present before upload.
- `defaults`: fixed values or default notes.
- `validation.min_confidence_for_auto_pass`: threshold for second-pass review.

Example field config:

```json
{
  "数量": {
    "type": "number",
    "aliases": ["数量", "采购数量", "订购数量", "qty", "Qty"]
  }
}
```

## Second-Pass Review

The generated `outputs/review_checklist.xlsx` is intentionally part of the workflow. Do not upload generated ERP files blindly. Review rows marked `待确认`, fix missing or low-confidence fields, and only then upload to ERP.

## Template Memory

`memory/template_memory.json` is a local runtime file. It stores template fingerprints, headers, alias suggestions, and recent run history. It is ignored by git because it may contain business-specific information after real use.

Memory is conservative by design:

- It can remember new templates.
- It can count repeated aliases.
- It does not silently promote risky rules into trusted rules.
- Human review remains the boundary before ERP upload.

## Tests

If `pytest` is installed:

```bash
pytest tests/smoke_test.py
```

Without `pytest`, run the smoke assertion directly:

```bash
python -c "import sys; sys.path.insert(0, '.'); from tests.smoke_test import test_demo_pipeline; test_demo_pipeline(); print('smoke assertions passed')"
```

## Data Safety

Do not commit real customer workbooks, real ERP templates, generated uploads, review reports, or memory files unless they are fully sanitized.

The example workbooks in `examples/` are synthetic and safe to publish.
