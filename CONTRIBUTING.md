# Contributing

This project is an early prototype. Contributions should keep the workflow auditable:

- Extract messy source data into structured records first.
- Write ERP workbooks from structured records only.
- Always generate a second-pass review workbook.
- Keep real business files, generated outputs, and local template memory out of git.
- Add or update smoke tests when extraction behavior changes.

Useful improvement areas:

- More robust Chinese free-text extraction.
- AI JSON extraction adapter.
- Template-specific schema examples.
- Better confidence scoring.
- Review workbook import flow for approved corrections.
