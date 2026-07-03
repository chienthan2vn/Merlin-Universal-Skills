---
name: docx-edit
description: Create, inspect, and edit Word .docx files, including generating new documents and updating existing ones while preserving formatting where practical. Use when working with DOCX files for drafting, revising, reading, or saving updated copies.
---

# DOCX Edit

## Workflow

Use `scripts/docx_tool.py` first for repetitive or content-focused work.

1. Inspect an existing document before changing it.
2. Create a new document from a JSON spec when starting from scratch.
3. Apply edits to an existing document with a JSON ops file.
4. Save to a new output path unless the user explicitly wants an in-place rewrite.

## Use The Script

- `inspect` to read structure and text from an existing `.docx`
- `create` to build a new `.docx`
- `apply` to update an existing `.docx`

Prefer the script for:

- paragraph and heading edits
- table creation and updates
- append/insert style changes
- text replacement across document content

For requests involving tracked changes, comments, headers/footers, footnotes, shapes, charts, or layout-sensitive formatting, inspect the file first and handle the special parts carefully instead of assuming the script can do everything.

## Editing Rules

- Preserve the original file as a copy unless in-place editing is explicitly requested.
- Inspect first when the document already exists.
- Prefer exact-match or clearly-scoped replacements over broad search-and-replace.
- Keep changes small and deterministic when possible.

## Resources

- `scripts/docx_tool.py`: deterministic DOCX inspect/create/apply helper
- `references/docx-ops.md`: command patterns and supported JSON structures
