---
name: erp-excel-ai-transformer
description: Use this skill to turn messy source Excel files into ERP upload Excel files using a target ERP template, field schema, AI-ready extraction, second-pass review workbooks, and local template memory.
---

# ERP Excel AI Transformer

Use this skill when the user needs to convert one or more inconsistent Excel source files into a strict ERP upload template, especially when source cells may contain multiple business parameters in free text.

## Workflow

1. Identify the ERP template workbook and target sheet.
2. Read `config/generic_erp_schema.json` or create a project-specific schema with target fields, aliases, required fields, defaults, and validation thresholds.
3. Extract source workbook content into structured records.
   - Prefer deterministic table mapping when a usable header row exists.
   - Otherwise parse messy row/cell text into target fields.
   - If an AI API is available later, replace the extraction stage with AI JSON extraction but keep the same record schema.
4. Write structured records into a copy of the ERP template.
5. Always generate a second-pass review workbook before telling the user the result is ready.
6. Update local template memory with template fingerprints, known headers, alias suggestions, run counts, and review counts.

## Files

- `scripts/erp_excel_pipeline.py`: executable prototype.
- `config/generic_erp_schema.json`: default target schema and validation settings.
- `memory/template_memory.json`: local memory created after a run.
- `outputs/erp_upload_generated.xlsx`: generated ERP upload workbook.
- `outputs/review_checklist.xlsx`: human review workbook.

## Commands

Create demo source/template files and run the full pipeline:

```powershell
C:\Users\Administrator\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe scripts\erp_excel_pipeline.py demo --base .
```

Process real files later:

```powershell
C:\Users\Administrator\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe scripts\erp_excel_pipeline.py process --config config\generic_erp_schema.json --template examples\erp_upload_template.xlsx --sources examples\messy_source.xlsx --output outputs\erp_upload_generated.xlsx --review outputs\review_checklist.xlsx --memory memory\template_memory.json
```

## Guardrails

- Do not upload generated ERP files until the review workbook is checked.
- Treat low-confidence fields and missing required values as review blockers.
- Template memory may suggest aliases and remember fingerprints, but key validation rules should only be promoted after human review.
- Keep generated files separate from original source and template files.
