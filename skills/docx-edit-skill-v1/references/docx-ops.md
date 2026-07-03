# DOCX Ops

Use `scripts/docx_tool.py` for the common DOCX workflows.

## Commands

```bash
python scripts/docx_tool.py inspect --input input.docx
python scripts/docx_tool.py create --spec spec.json --output draft.docx
python scripts/docx_tool.py apply --input draft.docx --ops ops.json --output revised.docx
```

## Create Spec

```json
{
  "core_properties": {
    "title": "Quarterly Update",
    "author": "Codex"
  },
  "blocks": [
    {"type": "heading", "level": 1, "text": "Quarterly Update"},
    {"type": "paragraph", "text": "Short summary."},
    {
      "type": "table",
      "style": "Table Grid",
      "rows": [["Metric", "Value"], ["Revenue", "$10k"]]
    }
  ]
}
```

## Apply Ops

```json
[
  {"type": "replace_text", "old": "Draft", "new": "Final"},
  {"type": "append_paragraph", "text": "Added note.", "style": "Intense Quote"},
  {"type": "insert_after", "contains": "Summary", "text": "Inserted after summary."},
  {"type": "delete_paragraphs", "exact": "Remove me"}
]
```

## Notes

- `inspect` returns paragraph and table structure as JSON.
- `replace_text` updates matching text across paragraphs and table cells.
- Paragraph style is preserved when replacing whole paragraphs, but inline run formatting may normalize on text replacement.
- For tracked changes, comments, headers/footers, footnotes, and complex layout, inspect first and handle those parts manually.
