#!/usr/bin/env python3
"""
Script tạo tài liệu Word mới với các cấu trúc phổ biến
Usage: python3 create_document.py <doc_type> <title> <output_filename>
"""

import sys
import json
from docx_utils import DocxHandler
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from datetime import datetime


def create_report(title, sections_data):
    """Tạo báo cáo"""
    doc = DocxHandler.create_new_document()
    
    # Tiêu đề
    title_para = doc.add_paragraph()
    title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_run = title_para.add_run(title)
    title_run.font.size = Pt(24)
    title_run.font.bold = True
    
    doc.add_paragraph()
    
    # Mục lục
    doc.add_heading('MỤC LỤC', level=1)
    for i, section in enumerate(sections_data, 1):
        doc.add_paragraph(f"{i}. {section['title']}", style='List Number')
    
    doc.add_page_break()
    
    # Các phần
    for i, section in enumerate(sections_data, 1):
        doc.add_heading(f"{i}. {section['title']}", level=1)
        if 'paragraphs' in section:
            for para_text in section['paragraphs']:
                doc.add_paragraph(para_text)
        if 'table_data' in section:
            add_table_from_data(doc, section['table_data'])
    
    return doc


def create_letter(recipient, subject, body_paragraphs, sender_name):
    """Tạo thư"""
    doc = DocxHandler.create_new_document()
    
    # Địa chỉ người gửi
    doc.add_paragraph('Hà Nội, ' + datetime.now().strftime('%d/%m/%Y'))
    doc.add_paragraph()
    
    # Người nhận
    doc.add_paragraph(f'Kính gửi: {recipient}')
    doc.add_paragraph()
    
    # Tiêu đề
    doc.add_paragraph(f'Tiêu đề: {subject}')
    doc.add_paragraph()
    
    # Lời chào
    doc.add_paragraph('Kính gửi Quý Vị,')
    doc.add_paragraph()
    
    # Nội dung
    for para_text in body_paragraphs:
        doc.add_paragraph(para_text)
    
    doc.add_paragraph()
    
    # Lời kết
    doc.add_paragraph('Trân trọng,')
    doc.add_paragraph()
    doc.add_paragraph(sender_name)
    
    return doc


def create_memo(title, memo_info, content_points):
    """Tạo memo"""
    doc = DocxHandler.create_new_document()
    
    # Tiêu đề
    title_para = doc.add_paragraph()
    title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_run = title_para.add_run(title)
    title_run.font.size = Pt(14)
    title_run.font.bold = True
    
    doc.add_paragraph()
    
    # Thông tin memo
    memo_para = doc.add_paragraph()
    for key, value in memo_info.items():
        run = memo_para.add_run(f'{key}: ')
        run.bold = True
        memo_para.add_run(f'{value}\n')
    
    doc.add_paragraph()
    
    # Nội dung
    for point in content_points:
        p = doc.add_paragraph(style='List Bullet')
        run = p.add_run(point['label'])
        run.bold = True
        if 'value' in point:
            p.add_run(f': {point["value"]}')
    
    return doc


def create_table_from_data(doc, table_data):
    """Thêm bảng từ dữ liệu"""
    headers = table_data.get('headers', [])
    rows = table_data.get('rows', [])
    
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = 'Light Grid Accent 1'
    
    # Header
    header_cells = table.rows[0].cells
    for i, header in enumerate(headers):
        header_cells[i].text = header
    
    # Dữ liệu
    for row_data in rows:
        row = table.add_row()
        for i, cell_text in enumerate(row_data):
            row.cells[i].text = str(cell_text)
    
    return doc


def main():
    if len(sys.argv) < 4:
        print("Usage: python3 create_document.py <doc_type> <config_json> <output_filename>")
        sys.exit(1)
    
    doc_type = sys.argv[1]
    config_json = sys.argv[2]
    output_filename = sys.argv[3]
    
    try:
        config = json.loads(config_json)
    except json.JSONDecodeError:
        print("Error: config_json không phải là JSON hợp lệ")
        sys.exit(1)
    
    try:
        if doc_type == 'report':
            doc = create_report(config['title'], config['sections'])
        elif doc_type == 'letter':
            doc = create_letter(
                config['recipient'],
                config['subject'],
                config['body'],
                config['sender']
            )
        elif doc_type == 'memo':
            doc = create_memo(
                config['title'],
                config['memo_info'],
                config['content']
            )
        else:
            print(f"Error: Loại tài liệu '{doc_type}' không được hỗ trợ")
            sys.exit(1)
        
        output_path = DocxHandler.save_document(doc, output_filename)
        print(f"✓ Tạo tài liệu thành công: {output_path}")
        
    except Exception as e:
        print(f"✗ Lỗi: {str(e)}")
        sys.exit(1)


if __name__ == '__main__':
    main()
