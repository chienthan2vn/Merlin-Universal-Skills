"""
Utilities for docx-handler skill
Các hàm tiện ích chung cho thao tác với tài liệu Word
"""

from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import os
from pathlib import Path


class DocxHandler:
    """Lớp xử lý các tác vụ với tài liệu Word"""
    
    UPLOADS_DIR = '/mnt/user-data/uploads/'
    OUTPUTS_DIR = '/mnt/user-data/outputs/'
    
    @staticmethod
    def create_new_document():
        """Tạo tài liệu Word mới"""
        return Document()
    
    @staticmethod
    def open_document(filename):
        """Mở tài liệu từ thư mục uploads"""
        file_path = os.path.join(DocxHandler.UPLOADS_DIR, filename)
        if not os.path.exists(file_path):
            raise FileNotFoundError(f"Không tìm thấy file: {filename}")
        return Document(file_path)
    
    @staticmethod
    def save_document(doc, filename):
        """Lưu tài liệu vào outputs"""
        output_path = os.path.join(DocxHandler.OUTPUTS_DIR, filename)
        doc.save(output_path)
        return output_path
    
    @staticmethod
    def read_document_content(doc):
        """Đọc toàn bộ nội dung tài liệu"""
        content = {
            'paragraphs': [],
            'tables': [],
            'total_sections': len(doc.sections)
        }
        
        # Đọc paragraphs
        for i, para in enumerate(doc.paragraphs):
            if para.text.strip():
                content['paragraphs'].append({
                    'index': i,
                    'text': para.text,
                    'style': para.style.name
                })
        
        # Đọc tables
        for i, table in enumerate(doc.tables):
            table_data = {
                'index': i,
                'rows': len(table.rows),
                'cols': len(table.columns),
                'content': []
            }
            for row in table.rows:
                row_data = [cell.text for cell in row.cells]
                table_data['content'].append(row_data)
            content['tables'].append(table_data)
        
        return content
    
    @staticmethod
    def format_text_bold(doc, text_to_find):
        """Tìm và in đậm text"""
        for paragraph in doc.paragraphs:
            if text_to_find in paragraph.text:
                for run in paragraph.runs:
                    if text_to_find in run.text:
                        run.bold = True
        return doc
    
    @staticmethod
    def format_text_italic(doc, text_to_find):
        """Tìm và in nghiêng text"""
        for paragraph in doc.paragraphs:
            if text_to_find in paragraph.text:
                for run in paragraph.runs:
                    if text_to_find in run.text:
                        run.italic = True
        return doc
    
    @staticmethod
    def format_text_underline(doc, text_to_find):
        """Tìm và gạch chân text"""
        for paragraph in doc.paragraphs:
            if text_to_find in paragraph.text:
                for run in paragraph.runs:
                    if text_to_find in run.text:
                        run.underline = True
        return doc
    
    @staticmethod
    def set_table_cell_background(cell, color_hex):
        """Đặt màu nền cho ô bảng"""
        tcPr = cell._element.get_or_add_tcPr()
        shd = OxmlElement('w:shd')
        shd.set(qn('w:fill'), color_hex)
        tcPr.append(shd)
    
    @staticmethod
    def add_table_row_formatted(table, data, bg_color=None):
        """Thêm hàng vào bảng với tùy chọn định dạng"""
        row = table.add_row()
        for i, cell_text in enumerate(data):
            row.cells[i].text = str(cell_text)
            
            # Đặt màu nền nếu cần
            if bg_color:
                DocxHandler.set_table_cell_background(row.cells[i], bg_color)
                # In đậm text
                for para in row.cells[i].paragraphs:
                    for run in para.runs:
                        run.bold = True
        return row
    
    @staticmethod
    def add_header_footer(doc, header_text, footer_text=None, add_page_numbers=False):
        """Thêm header và footer"""
        section = doc.sections[0]
        
        # Header
        if header_text:
            header = section.header
            header_para = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
            header_para.text = header_text
            header_para.runs[0].font.bold = True
        
        # Footer
        if footer_text or add_page_numbers:
            footer = section.footer
            footer_para = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
            
            if add_page_numbers:
                # Thêm số trang
                from docx.oxml import parse_xml
                from docx.oxml.ns import nsdecls
                
                footer_para.text = ''
                
                # PAGE field
                fldChar1 = parse_xml(
                    r'<w:fldChar {} w:fldCharType="begin"/>'.format(nsdecls('w'))
                )
                instrText = parse_xml(
                    r'<w:instrText {} xml:space="preserve">PAGE</w:instrText>'.format(nsdecls('w'))
                )
                fldChar2 = parse_xml(
                    r'<w:fldChar {} w:fldCharType="end"/>'.format(nsdecls('w'))
                )
                
                run = footer_para.add_run()
                run._r.append(fldChar1)
                run._r.append(instrText)
                run._r.append(fldChar2)
                
                footer_para.add_run(' / ')
                
                # NUMPAGES field
                fldChar1 = parse_xml(
                    r'<w:fldChar {} w:fldCharType="begin"/>'.format(nsdecls('w'))
                )
                instrText = parse_xml(
                    r'<w:instrText {} xml:space="preserve">NUMPAGES</w:instrText>'.format(nsdecls('w'))
                )
                fldChar2 = parse_xml(
                    r'<w:fldChar {} w:fldCharType="end"/>'.format(nsdecls('w'))
                )
                
                run = footer_para.add_run()
                run._r.append(fldChar1)
                run._r.append(instrText)
                run._r.append(fldChar2)
                
                footer_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            elif footer_text:
                footer_para.text = footer_text
        
        return doc
    
    @staticmethod
    def find_table_by_text(doc, search_text):
        """Tìm bảng chứa text cụ thể"""
        for table_idx, table in enumerate(doc.tables):
            for row in table.rows:
                for cell in row.cells:
                    if search_text in cell.text:
                        return table_idx, table
        return None, None
    
    @staticmethod
    def display_content_preview(content, max_items=10):
        """Hiển thị preview nội dung"""
        preview = "="*60 + "\n"
        preview += "NỘI DUNG TÀI LIỆU (PREVIEW)\n"
        preview += "="*60 + "\n\n"
        
        preview += "PARAGRAPHS:\n"
        for para in content['paragraphs'][:max_items]:
            preview += f"  [{para['index']}] {para['text'][:80]}...\n" if len(para['text']) > 80 else f"  [{para['index']}] {para['text']}\n"
        
        if len(content['paragraphs']) > max_items:
            preview += f"  ... và {len(content['paragraphs']) - max_items} paragraphs khác\n"
        
        if content['tables']:
            preview += f"\nTABLES: {len(content['tables'])} bảng\n"
            for table in content['tables']:
                preview += f"  - Bảng {table['index']}: {table['rows']} hàng × {table['cols']} cột\n"
        
        preview += "\n" + "="*60 + "\n"
        return preview
