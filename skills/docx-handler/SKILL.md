---
name: docx-handler
description: Tạo, đọc, chỉnh sửa và lưu tài liệu Word (.docx). Hỗ trợ tất cả loại tài liệu chuyên nghiệp - báo cáo, thư, memo, tài liệu hành chính. Có thể thêm/xóa nội dung, định dạng text (bold, italic, underline), tạo bảng, chèn hình ảnh, tạo headers/footers, tạo mục lục. Trigger khi người dùng muốn tạo, đọc hoặc chỉnh sửa file .docx, bao gồm cả những tài liệu chuyên nghiệp phức tạp.
---

# Docx Handler - Hướng dẫn Thao tác với Tài liệu Word

Skill này hỗ trợ toàn bộ quy trình làm việc với tài liệu Word (.docx):
1. **Tạo tài liệu mới** từ đầu
2. **Đọc tài liệu có sẵn** và hiển thị nội dung
3. **Chỉnh sửa tài liệu** với đầy đủ tính năng
4. **Lưu tài liệu** để người dùng tải về

## Quy trình chính

### 1. Tạo Tài liệu Mới

Khi người dùng yêu cầu tạo tài liệu mới:

1. **Xác định loại tài liệu**: báo cáo, thư, memo, tài liệu hành chính, v.v.
2. **Thu thập thông tin cần thiết**: 
   - Tiêu đề, nội dung chính
   - Các phần cần có (mục lục, trang bìa, phần kết luận, v.v.)
   - Yêu cầu về định dạng (font, kích thước, màu sắc)
3. **Tạo tài liệu** bằng Python (thư viện `python-docx`)
4. **Lưu file** vào `/mnt/user-data/outputs/` để người dùng tải về

### 2. Đọc Tài liệu Có sẵn

Khi người dùng cung cấp tài liệu .docx:

1. **Tìm file** tại `/mnt/user-data/uploads/`
2. **Đọc nội dung** toàn bộ tài liệu (paragraphs, tables, styles, v.v.)
3. **Hiển thị** thông tin chi tiết cho người dùng
4. **Chuẩn bị** cho bước chỉnh sửa tiếp theo

### 3. Chỉnh sửa Tài liệu

Hỗ trợ các loại chỉnh sửa:

#### Chỉnh sửa Nội dung
- Thêm, xóa, hoặc thay thế text
- Thay đổi nội dung các đoạn văn cụ thể
- Chèn nội dung mới tại vị trí xác định

#### Định dạng Text
- **Bold** (in đậm), *Italic* (in nghiêng), <u>Underline</u> (gạch chân)
- Thay đổi font (Times New Roman, Calibri, Arial, v.v.)
- Thay đổi kích thước font
- Thay đổi màu chữ và nền

#### Cấu trúc Tài liệu
- Tạo headers (Heading 1, 2, 3, v.v.)
- Tạo mục lục (Table of Contents)
- Tạo headers và footers (trang và số trang)
- Thêm ngắt trang (page break)

#### Bảng (Tables)
- Tạo bảng mới với hàng/cột cụ thể
- Thêm/xóa hàng hoặc cột
- Chỉnh sửa nội dung ô
- Định dạng bảng (borders, shading, alignment)

#### Hình ảnh
- Chèn hình ảnh từ file local hoặc URL
- Thay đổi kích thước hình ảnh
- Thêm caption hoặc ghi chú

### 4. Lưu Tài liệu

Sau khi chỉnh sửa, lưu file:
- Lưu vào `/mnt/user-data/outputs/` với tên file rõ ràng
- Đảm bảo format .docx hợp lệ
- Thông báo cho người dùng nơi lưu file

## Scripts và Utilities

Skill này sử dụng các Python scripts tái sử dụng để tối ưu hóa token usage:

### Core Scripts
- **`scripts/docx_utils.py`**: Lớp `DocxHandler` với các hàm tiện ích chung
  - Tạo, mở, lưu tài liệu
  - Đọc nội dung và hiển thị preview
  - Định dạng text (bold, italic, underline)
  - Quản lý bảng (thêm hàng, định dạng, tìm kiếm)
  - Thêm header/footer

- **`scripts/create_document.py`**: Tạo tài liệu mới
  - Report (báo cáo)
  - Letter (thư)
  - Memo (thông báo)

- **`scripts/read_document.py`**: Đọc tài liệu
  - Hiển thị preview nội dung
  - Output JSON cho xử lý lập trình

- **`scripts/edit_document.py`**: Chỉnh sửa tài liệu
  - Hỗ trợ 10+ loại tác vụ chỉnh sửa
  - Xử lý JSON operations

## Cách Sử dụng Skill

### 1️⃣ Tạo báo cáo mới
Khi người dùng yêu cầu tạo báo cáo:
1. Nhắc người dùng cung cấp dữ liệu cần thiết (tiêu đề, nội dung, bảng)
2. Gọi `create_document.py` với loại 'report' và dữ liệu JSON
3. Lưu file vào `/mnt/user-data/outputs/`
4. Thông báo cho người dùng

### 2️⃣ Chỉnh sửa tài liệu có sẵn
Khi người dùng cung cấp file:
1. Gọi `read_document.py` để đọc và hiển thị preview nội dung
2. Xác nhận với người dùng về nội dung hiện tại
3. Gọi `edit_document.py` với các operations chỉnh sửa
4. Lưu file chỉnh sửa

### 3️⃣ Chỉnh sửa bảng
Khi người dùng yêu cầu chỉnh sửa bảng:
1. Gọi `edit_document.py` với operation 'add_table_row'
2. Thêm/định dạng hàng theo yêu cầu
3. Lưu file

## Các Loại Operations (Tác vụ Chỉnh sửa)

Được hỗ trợ bởi `edit_document.py`:

| Operation | Mô tả | Parameters |
|-----------|-------|-----------|
| `add_heading` | Thêm tiêu đề | `text`, `level` (1-9) |
| `add_paragraph` | Thêm đoạn văn | `text` |
| `add_page_break` | Ngắt trang | - |
| `format_bold` | In đậm text | `text` |
| `format_italic` | In nghiêng text | `text` |
| `format_underline` | Gạch chân text | `text` |
| `add_table` | Tạo bảng mới | `headers`, `rows` |
| `add_table_row` | Thêm hàng vào bảng | `table_index`, `row_data`, `bg_color` |
| `add_header_footer` | Thêm header/footer | `header`, `footer`, `page_numbers` |
| `append_section` | Thêm phần nội dung | `title`, `paragraphs` |

## Lưu ý Quan trọng

1. **Đường dẫn**: 
   - Input files: `/mnt/user-data/uploads/`
   - Output files: `/mnt/user-data/outputs/`

2. **Định dạng**: Luôn lưu .docx (Microsoft Word format)

3. **Tên file**: Rõ ràng, không ký tự đặc biệt

4. **Token Efficiency**: Scripts được tái sử dụng để giảm thiểu code duplication

## Quy trình Chung

1. ✅ Xác định yêu cầu (tạo/đọc/chỉnh sửa)
2. ✅ Nhắc người dùng cung cấp thông tin cần thiết
3. ✅ Gọi script tương ứng với tham số JSON
4. ✅ Lưu kết quả vào outputs/
5. ✅ Xác nhận hoàn thành với người dùng
