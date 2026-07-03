#!/usr/bin/env python3
from __future__ import annotations

import argparse
import json
import re
import sys
import tempfile
from pathlib import Path
from typing import Any, Iterable

from docx import Document
from docx.document import Document as DocumentObject
from docx.oxml import OxmlElement
from docx.text.paragraph import Paragraph


def load_json_value(value: str) -> Any:
    path = Path(value)
    if path.exists():
        return json.loads(path.read_text(encoding="utf-8-sig"))
    return json.loads(value)


def iter_paragraphs(container: Any, prefix: str = "body") -> Iterable[tuple[str, Paragraph]]:
    for index, paragraph in enumerate(container.paragraphs):
        yield f"{prefix}.paragraphs[{index}]", paragraph
    for table_index, table in enumerate(container.tables):
        for row_index, row in enumerate(table.rows):
            for cell_index, cell in enumerate(row.cells):
                cell_prefix = f"{prefix}.tables[{table_index}].rows[{row_index}].cells[{cell_index}]"
                yield from iter_paragraphs(cell, cell_prefix)


def find_paragraphs(document: DocumentObject, *, exact: str | None = None, contains: str | None = None, regex: str | None = None) -> list[tuple[str, Paragraph]]:
    matches: list[tuple[str, Paragraph]] = []
    pattern = re.compile(regex) if regex else None
    for location, paragraph in iter_paragraphs(document):
        text = paragraph.text
        if exact is not None and text == exact:
            matches.append((location, paragraph))
        elif contains is not None and contains in text:
            matches.append((location, paragraph))
        elif pattern is not None and pattern.search(text):
            matches.append((location, paragraph))
    return matches


def insert_paragraph_after(paragraph: Paragraph, text: str = "", style: str | None = None) -> Paragraph:
    new_p = OxmlElement("w:p")
    paragraph._p.addnext(new_p)
    new_paragraph = Paragraph(new_p, paragraph._parent)
    if text:
        new_paragraph.add_run(text)
    if style:
        new_paragraph.style = style
    return new_paragraph


def remove_paragraph(paragraph: Paragraph) -> None:
    parent = paragraph._p.getparent()
    if parent is not None:
        parent.remove(paragraph._p)


def set_core_properties(document: DocumentObject, spec: dict[str, Any]) -> None:
    core = spec.get("core_properties") or {}
    if "title" in core:
        document.core_properties.title = core["title"]
    if "author" in core:
        document.core_properties.author = core["author"]
    if "subject" in core:
        document.core_properties.subject = core["subject"]
    if "keywords" in core:
        keywords = core["keywords"]
        document.core_properties.keywords = ", ".join(keywords) if isinstance(keywords, list) else str(keywords)


def add_block(document: DocumentObject, block: dict[str, Any]) -> None:
    block_type = block.get("type", "paragraph")
    if block_type == "heading":
        document.add_heading(block.get("text", ""), level=int(block.get("level", 1)))
        return
    if block_type == "paragraph":
        paragraph = document.add_paragraph(block.get("text", ""), style=block.get("style"))
        if block.get("alignment"):
            paragraph.alignment = block["alignment"]
        return
    if block_type == "table":
        rows = block.get("rows") or []
        if not rows:
            raise ValueError("table block requires rows")
        table = document.add_table(rows=len(rows), cols=max(len(row) for row in rows))
        if block.get("style"):
            table.style = block["style"]
        for row_index, row_data in enumerate(rows):
            for col_index, cell_value in enumerate(row_data):
                table.cell(row_index, col_index).text = "" if cell_value is None else str(cell_value)
        return
    raise ValueError(f"Unsupported block type: {block_type}")


def build_document(spec: dict[str, Any]) -> DocumentObject:
    document = Document()
    if spec.get("blocks") and len(document.paragraphs) == 1 and not document.paragraphs[0].text:
        remove_paragraph(document.paragraphs[0])
    set_core_properties(document, spec)
    for block in spec.get("blocks", []):
        add_block(document, block)
    return document


def replace_text(document: DocumentObject, old: str, new: str) -> int:
    count = 0
    for _, paragraph in iter_paragraphs(document):
        if old in paragraph.text:
            paragraph.text = paragraph.text.replace(old, new)
            count += 1
    return count


def replace_paragraphs(document: DocumentObject, op: dict[str, Any]) -> int:
    exact = op.get("exact")
    contains = op.get("contains")
    regex = op.get("regex")
    new_text = op["text"]
    matches = find_paragraphs(document, exact=exact, contains=contains, regex=regex)
    for _, paragraph in matches:
        paragraph.text = new_text
        if op.get("style"):
            paragraph.style = op["style"]
    return len(matches)


def set_paragraph_style(document: DocumentObject, op: dict[str, Any]) -> int:
    matches = find_paragraphs(
        document,
        exact=op.get("exact"),
        contains=op.get("contains"),
        regex=op.get("regex"),
    )
    for _, paragraph in matches:
        paragraph.style = op["style"]
    return len(matches)


def delete_paragraphs(document: DocumentObject, op: dict[str, Any]) -> int:
    matches = find_paragraphs(
        document,
        exact=op.get("exact"),
        contains=op.get("contains"),
        regex=op.get("regex"),
    )
    for _, paragraph in reversed(matches):
        remove_paragraph(paragraph)
    return len(matches)


def insert_after(document: DocumentObject, op: dict[str, Any]) -> int:
    matches = find_paragraphs(
        document,
        exact=op.get("exact"),
        contains=op.get("contains"),
        regex=op.get("regex"),
    )
    inserted = 0
    for _, paragraph in matches:
        insert_paragraph_after(paragraph, op.get("text", ""), op.get("style"))
        inserted += 1
    return inserted


def append_paragraph(document: DocumentObject, op: dict[str, Any]) -> None:
    paragraph = document.add_paragraph(op.get("text", ""), style=op.get("style"))
    if op.get("alignment"):
        paragraph.alignment = op["alignment"]


def append_heading(document: DocumentObject, op: dict[str, Any]) -> None:
    document.add_heading(op.get("text", ""), level=int(op.get("level", 1)))


def append_table(document: DocumentObject, op: dict[str, Any]) -> None:
    rows = op.get("rows") or []
    if not rows:
        raise ValueError("append_table requires rows")
    table = document.add_table(rows=len(rows), cols=max(len(row) for row in rows))
    if op.get("style"):
        table.style = op["style"]
    for row_index, row_data in enumerate(rows):
        for col_index, cell_value in enumerate(row_data):
            table.cell(row_index, col_index).text = "" if cell_value is None else str(cell_value)


def apply_operations(document: DocumentObject, ops: list[dict[str, Any]]) -> dict[str, int]:
    counts = {
        "replace_text": 0,
        "replace_paragraph": 0,
        "set_paragraph_style": 0,
        "delete_paragraphs": 0,
        "insert_after": 0,
        "append_paragraph": 0,
        "append_heading": 0,
        "append_table": 0,
    }
    for op in ops:
        op_type = op.get("type")
        if op_type == "replace_text":
            counts["replace_text"] += replace_text(document, op["old"], op["new"])
        elif op_type == "replace_paragraph":
            counts["replace_paragraph"] += replace_paragraphs(document, op)
        elif op_type == "set_paragraph_style":
            counts["set_paragraph_style"] += set_paragraph_style(document, op)
        elif op_type == "delete_paragraphs":
            counts["delete_paragraphs"] += delete_paragraphs(document, op)
        elif op_type == "insert_after":
            counts["insert_after"] += insert_after(document, op)
        elif op_type == "append_paragraph":
            append_paragraph(document, op)
            counts["append_paragraph"] += 1
        elif op_type == "append_heading":
            append_heading(document, op)
            counts["append_heading"] += 1
        elif op_type == "append_table":
            append_table(document, op)
            counts["append_table"] += 1
        else:
            raise ValueError(f"Unsupported op type: {op_type}")
    return counts


def inspect_document(document: DocumentObject) -> dict[str, Any]:
    paragraphs = []
    for location, paragraph in iter_paragraphs(document):
        paragraphs.append(
            {
                "location": location,
                "style": paragraph.style.name if paragraph.style else None,
                "text": paragraph.text,
            }
        )
    tables = []
    for index, table in enumerate(document.tables):
        row_count = len(table.rows)
        col_count = max((len(row.cells) for row in table.rows), default=0)
        tables.append(
            {
                "index": index,
                "rows": row_count,
                "cols": col_count,
                "style": table.style.name if table.style else None,
            }
        )
    return {
        "paragraph_count": len(paragraphs),
        "table_count": len(tables),
        "core_properties": {
            "title": document.core_properties.title,
            "author": document.core_properties.author,
            "subject": document.core_properties.subject,
        },
        "paragraphs": paragraphs,
        "tables": tables,
    }


def save_document(document: DocumentObject, output_path: Path) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile(suffix=".docx", delete=False, dir=str(output_path.parent)) as tmp:
        temp_path = Path(tmp.name)
    try:
        document.save(temp_path)
        temp_path.replace(output_path)
    finally:
        if temp_path.exists() and temp_path != output_path:
            temp_path.unlink(missing_ok=True)


def cmd_inspect(args: argparse.Namespace) -> int:
    document = Document(args.input)
    data = inspect_document(document)
    if args.limit is not None:
        data["paragraphs"] = data["paragraphs"][: args.limit]
    print(json.dumps(data, ensure_ascii=False, indent=2))
    return 0


def cmd_create(args: argparse.Namespace) -> int:
    spec = load_json_value(args.spec)
    document = build_document(spec)
    save_document(document, Path(args.output))
    return 0


def cmd_apply(args: argparse.Namespace) -> int:
    ops = load_json_value(args.ops)
    if not isinstance(ops, list):
        raise ValueError("ops must be a JSON list")
    document = Document(args.input)
    counts = apply_operations(document, ops)
    save_document(document, Path(args.output))
    print(json.dumps(counts, ensure_ascii=False, indent=2))
    return 0


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Inspect, create, and edit DOCX files.")
    subparsers = parser.add_subparsers(dest="command", required=True)

    inspect_parser = subparsers.add_parser("inspect", help="Inspect document structure and text")
    inspect_parser.add_argument("--input", required=True, help="Input .docx path")
    inspect_parser.add_argument("--limit", type=int, help="Limit listed paragraphs")
    inspect_parser.set_defaults(func=cmd_inspect)

    create_parser = subparsers.add_parser("create", help="Create a new document from JSON")
    create_parser.add_argument("--spec", required=True, help="JSON file path or JSON string")
    create_parser.add_argument("--output", required=True, help="Output .docx path")
    create_parser.set_defaults(func=cmd_create)

    apply_parser = subparsers.add_parser("apply", help="Apply JSON operations to an existing document")
    apply_parser.add_argument("--input", required=True, help="Input .docx path")
    apply_parser.add_argument("--ops", required=True, help="JSON file path or JSON string")
    apply_parser.add_argument("--output", required=True, help="Output .docx path")
    apply_parser.set_defaults(func=cmd_apply)

    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    try:
        return int(args.func(args))
    except Exception as exc:  # pragma: no cover - surfaced to the caller
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
