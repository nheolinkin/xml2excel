# XML2Excel

Công cụ nhỏ gọn trên Windows dùng để gom dữ liệu từ các file hóa đơn điện tử (`.xml` và `.pdf` dạng văn bản) vào file Excel theo mẫu `template.xlsx`.

Dự án viết bằng Python (`tkinter`, `openpyxl`, `pdfplumber`) và đóng gói thành bản portable bằng PyInstaller.

## Có gì bên trong?
- Hỗ trợ quét thư mục (có tùy chọn quét cả thư mục con) chứa lẫn cả XML và PDF.
- Tự động bỏ qua hóa đơn trùng nhau giữa XML và PDF (ưu tiên giữ bản XML).
- Xử lý được PDF nhiều trang, tự cắt ký tự đầu của ký hiệu hóa đơn (vd: `1C26TYY` → `C26TYY`) và giữ nguyên số 0 ở đầu số hóa đơn/MST.
- Không làm hỏng định dạng gốc của `template.xlsx` và không tự ghi đè file kết quả cũ.
- Bỏ qua file lỗi/PDF scan và ghi rõ lý do ra nhật ký để không bị dừng giữa chừng.

## Cách dùng nhanh (Bản Portable)
1. Mở thư mục `XML2Excel_Portable` (hoặc giải nén file `.zip`).
2. Chạy `XML2Excel.exe`.
3. Chọn thư mục chứa hóa đơn (Input), nơi lưu file Excel (Output) rồi bấm **Bắt đầu trích xuất**.

*Lưu ý: giữ nguyên thư mục `_internal` nằm cạnh file `.exe`.*

## Chạy từ mã nguồn & Build
Cài thư viện:
```bash
pip install -r requirements.txt
python main.py

## Build lại bản portable (chạy trên Windows):
Chạy "build_portable.bat".
