========================================================================
  XML2Excel Portable 1.3.0  -  Trích xuất hóa đơn GTGT từ XML / PDF vào Excel
========================================================================

ỨNG DỤNG LÀM GÌ?
----------------
Đọc một hoặc nhiều file hóa đơn điện tử dạng .xml hoặc .pdf (PDF có lớp văn
bản), lấy các thông tin cần thiết và ghi thành từng dòng vào bản sao của
file mẫu template.xlsx (Sheet1, bắt đầu từ dòng 2). Header dòng 1, định
dạng/border/font của template và Sheet2 (bảng tra cứu loại hóa đơn) được
giữ nguyên.

Có thể trộn lẫn file XML và PDF trong cùng một thư mục Input; tất cả hóa đơn
hợp lệ được ghi chung vào một file Excel kết quả. Tùy chọn "Bỏ qua hóa đơn
trùng giữa XML và PDF" giúp không ghi trùng khi cùng một hóa đơn vừa có XML
vừa có PDF (ưu tiên giữ bản XML).

Ứng dụng chạy hoàn toàn trên máy của bạn, không gửi dữ liệu ra Internet.


1. YÊU CẦU HỆ THỐNG
-------------------
- Windows 10 / Windows 11 (64-bit).
- Không cần cài Python, Node.js hay thư viện phụ trợ nào.
- Cần Excel, LibreOffice hoặc phần mềm đọc .xlsx để mở file kết quả.
- PDF cần có lớp văn bản (PDF xuất từ phần mềm hóa đơn điện tử). PDF dạng
  ảnh scan/chụp hình không đọc được nếu không có OCR; hãy dùng file XML
  hoặc OCR trước.


2. CẤU TRÚC THƯ MỤC (BẮT BUỘC GIỮ NGUYÊN)
------------------------------------------
  XML2Excel_Portable\
    XML2Excel.exe        <-- nhấp đúp để chạy ứng dụng
    template.xlsx        <-- file mẫu mặc định (đặt cạnh .exe)
    README.txt           <-- file hướng dẫn này
    _internal\           <-- thư viện đi kèm, KHÔNG được xóa hoặc tách rời

- Sao chép / giải nén CẢ THƯ MỤC XML2Excel_Portable sang máy khác hoặc USB
  là chạy được ngay. Không sao chép lẻ riêng file XML2Excel.exe vì sẽ thiếu
  thư viện trong _internal.
- Nếu tải file zip từ Internet, Windows SmartScreen có thể hiện cảnh báo vì
  file chưa được ký số. Chọn "More info" > "Run anyway" nếu bạn tin nguồn file.


3. HƯỚNG DẪN SỬ DỤNG NHANH
--------------------------
Bước 1. Nhấp đúp XML2Excel.exe để mở ứng dụng.

Bước 2. Chọn "Thư mục Input":
        - Nhấn "Chọn thư mục..." và trỏ tới thư mục chứa các file .xml/.pdf.
        - Muốn đọc cả các thư mục con? Tích chọn "Quét cả thư mục con".
        - Ứng dụng nhận cả file .xml/.XML và .pdf/.PDF. Các file khác (txt,
          ảnh, Excel...) bị bỏ qua.
        - Tùy chọn "Bỏ qua hóa đơn trùng giữa XML và PDF (ưu tiên giữ bản XML)"
          mặc định được tích:
            + Nếu một hóa đơn có cả XML và PDF (trùng Mã số thuế NCC + Ký hiệu
              hóa đơn + Số hóa đơn), ứng dụng giữ bản XML và bỏ qua bản PDF.
            + Trường hợp trùng giữa hai bản PDF (không có XML), giữ bản PDF
              xuất hiện trước theo thứ tự tên file.
            + Mỗi lần bỏ qua do trùng đều được ghi log "[BỎ QUA]" kèm tên file.
            + Muốn ghi cả XML lẫn PDF (chấp nhận dòng trùng), bỏ tích tùy chọn
              này.

Bước 3. Kiểm tra "File Excel mẫu":
        - Mặc định là template.xlsx nằm cạnh XML2Excel.exe.
        - Muốn dùng mẫu khác? Nhấn "Chọn file..." để chọn file .xlsx khác.
        - Nhấn "Dùng mặc định" để quay lại template.xlsx cạnh ứng dụng.
        - File mẫu phải có sheet tên đúng là "Sheet1" (và nên có "Sheet2").

Bước 4. Chọn "Thư mục Output" và cách đặt tên:
        - Nhấn "Chọn thư mục..." để chọn nơi lưu file Excel kết quả.
        - Tích "Tự đặt tên file theo thời gian" (mặc định): ứng dụng tự đặt tên
          HoaDon_GTGT_YYYYMMDD_HHMMSS.xlsx. Nếu trùng giây, tên mới có thêm
          hậu tố _2, _3... và không bao giờ ghi đè file cũ.
        - Bỏ tích "Tự đặt tên..." nếu muốn tự nhập tên file. Ứng dụng tự thêm
          .xlsx nếu bạn quên. Nếu file đã tồn tại, ứng dụng sẽ hỏi xác nhận ghi đè.
        - Tùy chọn "Ghi đè trực tiếp vào file mẫu (không tạo file mới)":
          ghi kết quả thẳng vào chính file mẫu đang chọn, thay vì tạo file mới.
          Dữ liệu cũ trong Sheet1 được giữ nguyên và ghi tiếp vào dòng trống.
          Ứng dụng luôn hỏi xác nhận trước khi thực hiện. Hãy sao lưu file mẫu
          nếu bạn cần giữ lại bản gốc.

Bước 5. Nhấn "Bắt đầu trích xuất" (hoặc phím F5 / Ctrl+Enter):
        - Thanh tiến trình và khung "Nhật ký xử lý" hiển thị từng file đã đọc
          (ghi rõ [XML] hoặc [PDF]), file trùng bị bỏ qua, file lỗi và kết quả
          ghi Excel.
        - Khi xong, ứng dụng thông báo riêng: số file XML đọc được, số file PDF
          đọc được, số hóa đơn trùng bị bỏ qua và số file lỗi.
        - Nhấn "Mở thư mục Output" để mở nhanh thư mục chứa file kết quả
          (khi bật ghi đè file mẫu, nút này mở thư mục chứa file mẫu).
        - Thanh footer ở đáy cửa sổ hiển thị bản quyền và email liên hệ;
          nhấp vào email để sao chép nhanh vào bộ nhớ tạm.


4. CẤU TRÚC FILE EXCEL KẾT QUẢ (Sheet1)
----------------------------------------
Dữ liệu được ghi từ dòng 2. Dòng 1 (header) và Sheet2 giữ nguyên như template.

  Cột  Tên cột                 Nguồn XML / PDF                 Ghi chú
  ---  ----------------------  ------------------------------  --------------------------
  A    STT                     (tự tăng)                       1, 2, 3...; nối tiếp nếu
                                                                template đã có dữ liệu
  B    Ngày hóa đơn            XML: TTChung/NLap               DD/MM/YYYY
                                PDF: dòng "Ngày ... tháng ...
                                năm ..."
  C    Số hóa đơn              XML: TTChung/SHDon              Giữ nguyên chuỗi, kể cả số 0
                                PDF: "Số (No.)..."              dẫn đầu (vd: 00007194)
  D    Ký hiệu hóa đơn         XML: KHMSHDon + KHHDon          Dạng 1C26TYY -> C26TYY;
                                PDF: "Ký hiệu (Serial/Series)"  dạng đã tách mẫu số C26TLH
                                hoặc "Mẫu số: 1" + "Ký hiệu"    giữ nguyên C26TLH
  E    Mã số thuế NCC          XML: NDHDon/NBan/MST            MST người bán; PDF lấy trong
                                PDF: MST trong khối người bán   khối trước thông tin người mua
  F    Loại hóa đơn            XML: TTChung/THDon, KHMSHDon    Ánh xạ theo Sheet2:
                                PDF: tiêu đề hóa đơn            01GTKT - Hóa đơn GTGT
                                                                02GTTT - Hóa đơn bán hàng
                                                                03XKNB - PXK kiêm vận chuyển
                                                                         hàng hóa nội bộ
                                                                04HGDL - PXK gửi bán hàng đại lý
                                                                Mặc định 01GTKT.
  G    Cá nhân / ĐV bán hàng   XML: NDHDon/NBan/Ten            Tên người bán
                                PDF: "Đơn vị bán hàng (Seller)"
                                hoặc dòng công ty trên MST
  H    Tổng cộng               XML: TToan/TgTTTBSo             Ghi dạng số, định dạng
                                PDF: "Tổng tiền thanh toán..."  #,##0 (VND)

Ví dụ với 2 file mẫu của dự án (XML và PDF cho cùng kết quả):
  A=1 | B=09/12/2026 | C=00007194 | D=C26TYY | E=0202244337 |
  F=01GTKT | G=CÔNG TY TNHH TM GIA BẢO CHÂU | H=541020396
  A=2 | B=17/12/2026 | C=5806 | D=C26THC | E=0100953567 |
  F=01GTKT | G=CÔNG TY CỔ PHẦN THƯƠNG MẠI HIỆP HƯƠNG | H=595926122


5. QUY TẮC XỬ LÝ QUAN TRỌNG
---------------------------
- Ký hiệu hóa đơn (cột D):
    XML: KHMSHDon="1", KHHDon="C26TYY" -> ghép "1C26TYY" -> ghi "C26TYY"
         KHHDon đã ghi sẵn "1C26TYY"  -> ghi "C26TYY" (không ghép trùng)
         Chỉ có KHHDon="C26TYY"       -> giữ nguyên "C26TYY"
    PDF: dạng gộp "Ký hiệu: 1C26TYY" / "Ký hiệu (Serial): 1C26THC" -> bỏ
         đúng 1 ký tự đầu -> "C26TYY", "C26THC". Dạng đã tách mẫu số như
         "Mẫu số: 1" + "Ký hiệu: C26TLH" hoặc "Ký hiệu (Series): C26TLH" ->
         giữ nguyên "C26TLH". Ứng dụng đọc được cả khi bảng PDF tách nhãn và
         giá trị thành dòng/cột riêng.
- Số hóa đơn và mã số thuế được lưu dạng văn bản để Excel không làm mất số 0 đầu.
- Ngày hóa đơn được lưu dạng văn bản DD/MM/YYYY.
    XML: chấp nhận NLap dạng YYYY-MM-DD có kèm giờ (2026-12-09T15:48:07).
    PDF: đọc nhãn "Ngày ... tháng ... năm ..." (kể cả "Ngày (Date) 17 tháng
         (month) 12 năm (year) 2026"), ngày dạng DD/MM/YYYY và DD-MM-YYYY.
- Trên PDF, ứng dụng nhận cả nhãn tiếng Việt và song ngữ Việt - Anh:
    + Số hóa đơn: "Số: 00007194", "Số hóa đơn: 00000502", "Số (No.): 5806"
      hoặc "Số (Invoice No.): 00000547"; giữ nguyên số 0 dẫn đầu, không nhầm
      địa chỉ dạng "Số 127A".
    + Tổng tiền: "Tổng tiền thanh toán: 541.020.396" hoặc "Tổng cộng tiền
      thanh toán (Total payment): 595.926.122". Hỗ trợ thêm các nhãn "Tổng
      thanh toán", "Cộng tiền thanh toán", "Số tiền thanh toán", "Total
      payment", "Grand total", kể cả không dấu, tách dòng/cột, nhãn song ngữ
      bị tách dòng như "(Total" / số tiền / "payment):" hoặc có dấu "|".
      Khi có nhiều số ứng viên gần cuối hóa đơn, ứng dụng ưu tiên số cùng
      dòng/ngay sau nhãn, kế đến dòng ngay trước "Số tiền viết bằng chữ" /
      "Amount in words", rồi đối chiếu "Cộng tiền hàng + Tiền thuế GTGT -
      Chiết khấu" (chấp nhận chênh lệch làm tròn ±1–2 đồng).
    + PDF nhiều trang (2, 3, ... trang): đọc toàn bộ trang theo thứ tự, ưu
      tiên thông tin chung ở trang 1-2 và tìm Tổng cộng ngược từ trang cuối
      về trang đầu. Khi tổng nằm ở trang 3, log ghi rõ:
      "[PDF 3 trang] Lấy Tổng cộng tại trang 3". Nếu nhãn tổng bị tách hoặc
      không nhận dạng được, ứng dụng tìm vùng gần "Số tiền viết bằng chữ" /
      "Mã CQT" / "Chữ ký số" hoặc đối chiếu "Cộng tiền hàng + Tiền thuế GTGT
      - Chiết khấu". Chỉ báo lỗi khi PDF không có lớp văn bản hoặc không tìm
      thấy tổng sau khi quét mọi trang.
    + Đọc đúng định dạng tiền Việt Nam: dấu chấm phân tách hàng nghìn, dấu
      phẩy thập phân (vd: 1.234.567,89; 760.000; 541 020 396 đ; VND), hỗ trợ
      cả số âm/điều chỉnh và từ chối giá trị 0/không hợp lệ.
    + Tên người bán: ưu tiên dòng sau "Đơn vị bán hàng (Seller):"; với mẫu
      MISA không có nhãn này, lấy dòng công ty viết hoa (CÔNG TY, DOANH
      NGHIỆP, HỘ KINH DOANH, CHI NHÁNH) ngay trên dòng mã số thuế người bán.
    + Mã số thuế người bán: chỉ lấy trong phần văn bản TRƯỚC khối người mua
      ("Tên đơn vị", "Tên khách hàng", "Họ tên người mua hàng", "Đơn vị mua
      hàng", "Người mua hàng", "Company's name"), nên không nhầm MST người
      mua hay MST nhà cung cấp phần mềm in ở chân trang. Hỗ trợ MST có mã
      chi nhánh (vd. 0106939537-001) và MST có chữ số cách nhau do vỡ layout
      (vd. 0 1 0 7 8 7 4 9 3 1); đọc được quanh nhãn "Mã số thuế"/"MST"/
      "Tax code" kể cả khi giá trị nằm ở dòng kế tiếp.
    + Loại hóa đơn theo tiêu đề: GIÁ TRỊ GIA TĂNG / VAT INVOICE -> 01GTKT;
      BÁN HÀNG -> 02GTTT; XUẤT KHO KIÊM VẬN CHUYỂN -> 03XKNB; GỬI BÁN HÀNG
      ĐẠI LÝ -> 04HGDL; không nhận diện được thì mặc định 01GTKT.
- Chống trùng (khi tích "Bỏ qua hóa đơn trùng giữa XML và PDF"):
    + Khóa so trùng gồm: Mã số thuế NCC + Ký hiệu hóa đơn + Số hóa đơn
      (không phân biệt khoảng trắng/hoa thường ở MST và ký hiệu).
    + Ưu tiên bản XML; bản PDF trùng bị bỏ qua và ghi log "[BỎ QUA]".
    + Thứ tự dòng trong Excel vẫn theo thứ tự tên file/đường dẫn đã sắp xếp.
- Tổng cộng: hiểu đúng "541020396.000000", "541.020.396", "541.020.396,00",
  "541,020,396.00"... và ghi thành số 541020396 với định dạng #,##0. Nếu tổng
  có phần lẻ, giá trị lẻ vẫn được lưu trong ô nhưng hiển thị làm tròn theo
  định dạng #,##0.
- XML có namespace (mặc định hoặc tiền tố) đều đọc được.
- File không phải hóa đơn (XML không có DLHDon/TTChung/NDHDon) được ghi log
  "[BỎ QUA]" và không bị tính là lỗi.
- File lỗi được ghi log "[LỖI]" kèm tên file và lý do; ứng dụng tiếp tục xử lý
  các file còn lại. File lỗi gồm: XML hỏng/thiếu trường/sai dữ liệu, PDF hỏng,
  PDF thiếu trường bắt buộc, và PDF dạng ảnh scan/không có lớp văn bản.
- Với mỗi PDF bị lỗi, ứng dụng ghi thêm một dòng chẩn đoán ngắn
  "[Chẩn đoán PDF]" (tối đa khoảng 180 ký tự) gồm đoạn văn bản quanh vùng lỗi
  hoặc danh sách nhãn đã thử, giúp xác định nhanh nguyên nhân.
- Nếu lớp văn bản PDF bị vỡ làm thiếu ký hiệu hóa đơn hoặc số hóa đơn, ứng
  dụng có thể dự phòng lấy từ tên file (vd. mẫu ..._1C26THA_1572_...pdf hoặc
  ..._1C26TAB_...pdf) và ghi cảnh báo "[CẢNH BÁO - FALLBACK TÊN FILE]" trong
  nhật ký để người dùng kiểm tra lại.
- PDF dạng ảnh scan/không có lớp văn bản: ghi log đúng thông báo
      "File PDF dạng ảnh scan hoặc không có lớp văn bản, cần dùng XML hoặc OCR"
  và bỏ qua an toàn, không làm dừng cả lô. Ứng dụng KHÔNG tự OCR ảnh.
- Thứ tự xử lý ổn định theo tên file / đường dẫn tương đối đã sắp xếp (không
  phân biệt hoa/thường).
- Nếu không có hóa đơn hợp lệ nào, ứng dụng không tạo file kết quả (tránh tạo
  file rỗng ngoài ý muốn).
- Template đã có dữ liệu trong Sheet1: ứng dụng tìm các dòng trống đầu tiên
  sau dòng 1, không ghi đè dòng đã có dữ liệu, và tiếp tục STT sau giá trị lớn
  nhất đang có. Các dòng dữ liệu mới kế thừa định dạng của dòng dữ liệu cuối.
- Định dạng cột H luôn được đặt #,##0; các cột B, C, D, E, F lưu dạng văn bản.
- Vì lý do an toàn, file XML chứa khai báo DTD/ENTITY bị từ chối; mỗi file XML
  tối đa 64 MB, mỗi file PDF tối đa 128 MB.


6. XỬ LÝ SỰ CỐ THƯỜNG GẶP
-------------------------
1) "File PDF dạng ảnh scan hoặc không có lớp văn bản, cần dùng XML hoặc OCR":
   - PDF là ảnh chụp/scan hoặc được bảo vệ không cho trích xuất văn bản.
   - Cách xử lý: dùng file XML của hóa đơn đó, hoặc dùng phần mềm OCR để tạo
     PDF có lớp văn bản rồi chạy lại. Ứng dụng không tự OCR để giữ bản portable
     nhẹ và chạy hoàn toàn ngoại tuyến.
   - File PDF bị lỗi khác (hỏng, có mật khẩu...) cũng được ghi log "[LỖI]"
     kèm lý do; các file khác vẫn được xử lý bình thường.

2) "Không tìm thấy file Excel mẫu" / "File mẫu không có sheet 'Sheet1'":
   - Kiểm tra template.xlsx còn nằm cạnh XML2Excel.exe hay không.
   - Không đổi tên sheet "Sheet1" trong file mẫu. Có thể nhấn "Dùng mặc định"
     hoặc chọn lại file mẫu hợp lệ.

3) "Không thể ghi '...xlsx'. File có thể đang được mở trong Excel...":
   - Đóng file kết quả / file mẫu đang mở trong Excel (hoặc phần mềm khác)
     rồi nhấn "Bắt đầu trích xuất" lại.
   - Kiểm tra thư mục Output có quyền ghi (tránh thư mục chỉ đọc, ổ đĩa bị khóa).

4) "Không tìm thấy file .xml hoặc .pdf nào":
   - Kiểm tra đúng thư mục Input; bật "Quét cả thư mục con" nếu file
     nằm trong thư mục con; kiểm tra đuôi file là .xml hoặc .pdf.

5) "File kết quả đã tồn tại":
   - Đổi tên file khác, bật "Tự đặt tên file theo thời gian", hoặc đồng ý ghi đè.

6) Ứng dụng không mở / báo thiếu DLL:
   - Giải nén đầy đủ cả thư mục, không chạy trực tiếp từ trong file zip.
   - Không xóa/thay đổi thư mục _internal.
   - Hệ điều hành cần Windows 10/11 64-bit.

7) Muốn xóa dấu vết phiên làm việc:
   - Ứng dụng không ghi registry, không tạo file cấu hình. Chỉ cần xóa thư mục
     XML2Excel_Portable là sạch hoàn toàn (nhớ sao lưu file kết quả/mẫu trước).


7. GHI CHÚ KỸ THUẬT
-------------------
- Ứng dụng viết bằng Python + tkinter, đóng gói bằng PyInstaller (onedir).
- Thư viện đọc/ghi Excel: openpyxl. Đọc XML: xml.etree.ElementTree (thư viện
  chuẩn). Đọc PDF: pdfplumber + pdfminer.six (không dùng OCR).
- Bản dựng: XML2Excel 1.3.0.
========================================================================
