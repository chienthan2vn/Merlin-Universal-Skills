#!/usr/bin/env python3
"""
Script đọc và hiển thị nội dung tài liệu Word
Usage: python3 read_document.py <filename>
"""

import sys
from docx_utils import DocxHandler


def main():
    if len(sys.argv) < 2:
        print("Usage: python3 read_document.py <filename>")
        sys.exit(1)
    
    filename = sys.argv[1]
    
    try:
        doc = DocxHandler.open_document(filename)
        content = DocxHandler.read_document_content(doc)
        
        # Hiển thị preview
        preview = DocxHandler.display_content_preview(content)
        print(preview)
        
        # Output JSON format để có thể xử lý lập trình
        import json
        content_json = {
            'filename': filename,
            'paragraphs_count': len(content['paragraphs']),
            'tables_count': len(content['tables']),
            'sections': content['total_sections'],
            'preview': preview
        }
        print("\n# JSON OUTPUT FOR PROCESSING:")
        print(json.dumps(content_json, ensure_ascii=False, indent=2))
        
    except FileNotFoundError as e:
        print(f"✗ Lỗi: {str(e)}")
        sys.exit(1)
    except Exception as e:
        print(f"✗ Lỗi khi đọc file: {str(e)}")
        sys.exit(1)


if __name__ == '__main__':
    main()
