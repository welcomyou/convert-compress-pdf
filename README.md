# Document to PDF Converter Tool (Parallel Version)

Công cụ mạnh mẽ chạy trên Windows convert file doc/docx/ppt/pptx sang PDF với tốc độ cao (hỗ trợ đa luồng).

## Yêu cầu (Requirements)
1. **Windows OS**.
2. **Microsoft Word** đã được cài đặt (để convert doc/docx).
3. **Microsoft PowerPoint** đã được cài đặt (để convert ppt/pptx).
4. **Python** (đã thêm vào Path).

## Cách sử dụng

### Cách 1: Chạy file `.bat` (Khuyên dùng)
1. Double click vào file `run_tool.bat`.
2. Công cụ sẽ tự động cài thư viện cần thiết.
3. Một cửa sổ sẽ hiện lên yêu cầu bạn chọn **Thư mục Input** (chứa file doc, docx, ppt, pptx, pdf).
4. Tiếp theo chọn **Thư mục Output** (nơi lưu kết quả).
5. Công cụ sẽ tự động chạy và scan toàn bộ thư mục con.

### Cách 2: Chạy bằng dòng lệnh (Command Line)
Cài đặt thư viện:
```bash
pip install -r requirements.txt
```

Chạy script với tham số:
```bash
python convert.py "C:\Path\To\Input" "C:\Path\To\Output"
```

## Tính năng
- **Input**: Scan toàn bộ thư mục và thư mục con.
- **Output**: Tạo cấu trúc thư mục tương ứng tại nơi đích.
- **Xử lý**:
  - File `.pdf`: Copy nguyên bản.
  - File `.doc`, `.docx`: Tự động mở Word convert sang `.pdf` (chuyển text sang màu đen).
  - File `.ppt`, `.pptx`: Tự động mở PowerPoint convert sang `.pdf`.
  - Các file khác: Bỏ qua.
