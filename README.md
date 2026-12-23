# XML2Excel

Công cụ nhỏ gọn trên Windows dùng để gom dữ liệu từ các file hóa đơn điện tử (`.xml` và `.pdf` dạng văn bản) vào file Excel theo mẫu `template.xlsx`.

Dự án được viết bằng Python (`tkinter`, `openpyxl`, `pdfplumber`) và đóng gói thành phiên bản Portable bằng PyInstaller.

## Nguồn tham khảo

File `template.xlsx` sử dụng trong dự án được tham khảo theo mẫu từ dự án **Captcha_Tracuuthue** – công cụ tra cứu hóa đơn online tự động theo lô, do tác giả **Nguyen Ngoc Tu** phát triển.

- **Tên dự án:** [Captcha_Tracuuthue](https://github.com/nntu/Captcha_Tracuuthue)
- **Tác giả:** Nguyen Ngoc Tu
- **GitHub Repository:** https://github.com/nntu/Captcha_Tracuuthue

Xin ghi nhận và chân thành cảm ơn tác giả đã chia sẻ.

![Giao diện ứng dụng XML2Excel](https://github.com/nheolinkin/xml2excel/blob/main/screenshot/app.png)

## Có gì bên trong?

- Hỗ trợ quét thư mục (có tùy chọn quét cả thư mục con) chứa lẫn cả XML và PDF.
- Tự động bỏ qua hóa đơn trùng nhau giữa XML và PDF (ưu tiên giữ bản XML).
- Xử lý được PDF nhiều trang, tự cắt ký tự đầu của ký hiệu hóa đơn (vd: `1C26TYY` → `C26TYY`) và giữ nguyên số 0 ở đầu số hóa đơn/MST.
- Không làm hỏng định dạng gốc của `template.xlsx` và không tự ghi đè file kết quả cũ.
- Bỏ qua file lỗi/PDF scan và ghi rõ lý do vào nhật ký để không bị dừng giữa chừng.

## Cách dùng nhanh (Bản Portable)

1. Mở thư mục `XML2Excel_Portable` (hoặc giải nén file `.zip`).
2. Chạy `XML2Excel.exe`.
3. Chọn thư mục chứa hóa đơn (Input), nơi lưu file Excel (Output), sau đó bấm **Bắt đầu trích xuất**.

> **Lưu ý:** Giữ nguyên thư mục `_internal` nằm cạnh file `XML2Excel.exe`. Không di chuyển hoặc xóa thư mục này.

## Chạy từ mã nguồn

### 1. Cài đặt thư viện

Mở Terminal tại thư mục dự án và chạy:

```bash
pip install -r requirements.txt
```

### 2. Khởi chạy ứng dụng

```bash
python main.py
```

## Build lại bản Portable

**Yêu cầu:** Máy tính sử dụng Windows và đã cài đặt Python.

1. Mở thư mục dự án.
2. Chạy file `build_portable.bat`.
3. Chờ quá trình build hoàn tất.
4. Bản Portable sau khi đóng gói sẽ được tạo theo cấu hình trong file build.

> **Lưu ý:** Không chỉnh sửa hoặc xóa các file cấu hình build và thư mục phụ thuộc cần thiết trong quá trình đóng gói.
