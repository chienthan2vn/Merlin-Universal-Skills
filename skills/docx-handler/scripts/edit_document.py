#!/usr/bin/env python3
"""
Script chỉnh sửa tài liệu Word
Hỗ trợ các tác vụ: thêm nội dung, định dạng text, chỉnh sửa bảng, v.v.
Usage: python3 edit_document.py <input_filename> <operations_json> <output_filename>
"""

import sys
import json
from docx_utils import DocxHandler
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH


def apply_edit_operation(doc, operation):
    """Áp dụng một tác vụ chỉnh sửa"""
    op_type = operation.get('type')
    
    if op_type == 'add_heading':
        doc.add_heading(operation['text'], level=operation.get('level', 1))
        print(f"✓ Thêm heading: {operation['text']}")
    
    elif op_type == 'add_paragraph':
        doc.add_paragraph(operation['text'])
        print(f"✓ Thêm paragraph: {operation['text'][:50]}...")
    
    elif op_type == 'add_page_break':
        doc.add_page_break()
        print("✓ Thêm page break")
    
    elif op_type == 'format_bold':
        DocxHandler.format_text_bold(doc, operation['text'])
        print(f"✓ In đậm text: {operation['text']}")
    
    elif op_type == 'format_italic':
        DocxHandler.format_text_italic(doc, operation['text'])
        print(f"✓ In nghiêng text: {operation['text']}")
    
    elif op_type == 'format_underline':
        DocxHandler.format_text_underline(doc, operation['text'])
        print(f"✓ Gạch chân text: {operation['text']}")
    
    elif op_type == 'add_table_row':
        table_idx = operation.get('table_index', 0)
        if table_idx < len(doc.tables):
            table = doc.tables[table_idx]
            bg_color = operation.get('bg_color', None)
            DocxHandler.add_table_row_formatted(
                table,
                operation['row_data'],
                bg_color
            )
            print(f"✓ Thêm hàng vào bảng: {operation['row_data']}")
    
    elif op_type == 'add_table':
        headers = operation.get('headers', [])
        rows = operation.get('rows', [])
        table = doc.add_table(rows=1, cols=len(headers))
        table.style = 'Light Grid Accent 1'
        
        # Header
        header_cells = table.rows[0].cells
        for i, header in enumerate(headers):
            header_cells[i].text = header
        
        # Rows
        for row_data in rows:
            row = table.add_row()
            for i, cell_text in enumerate(row_data):
                row.cells[i].text = str(cell_text)
        
        print(f"✓ Thêm bảng: {len(headers)} cột × {len(rows) + 1} hàng")
    
    elif op_type == 'add_header_footer':
        header_text = operation.get('header', None)
        footer_text = operation.get('footer', None)
        add_page_numbers = operation.get('page_numbers', False)
        
        DocxHandler.add_header_footer(
            doc,
            header_text,
            footer_text,
            add_page_numbers
        )
        print("✓ Thêm header/footer")
    
    elif op_type == 'append_section':
        title = operation.get('title', '')
        if title:
            doc.add_heading(title, level=2)
        if 'paragraphs' in operation:
            for para_text in operation['paragraphs']:
                doc.add_paragraph(para_text)
        print(f"✓ Thêm phần: {title}")
    
    return doc


def main():
    if len(sys.argv) < 4:
        print("Usage: python3 edit_document.py <input_filename> <operations_json> <output_filename>")
        sys.exit(1)
    
    input_filename = sys.argv[1]
    operations_json = sys.argv[2]
    output_filename = sys.argv[3]
    
    try:
        operations = json.loads(operations_json)
    except json.JSONDecodeError:
        print("✗ Error: operations_json không phải là JSON hợp lệ")
        sys.exit(1)
    
    try:
        # Mở tài liệu
        doc = DocxHandler.open_document(input_filename)
        print(f"✓ Mở tài liệu: {input_filename}\n")
        
        # Áp dụng các tác vụ
        if not isinstance(operations, list):
            operations = [operations]
        
        for operation in operations:
            apply_edit_operation(doc, operation)
        
        # Lưu tài liệu
        output_path = DocxHandler.save_document(doc, output_filename)
        print(f"\n✓ Lưu tài liệu: {output_path}")
        
    except FileNotFoundError as e:
        print(f"✗ Lỗi: {str(e)}")
        sys.exit(1)
    except Exception as e:
        print(f"✗ Lỗi khi chỉnh sửa: {str(e)}")
        import traceback
        traceback.print_exc()
        sys.exit(1)


if __name__ == '__main__':
    main()
