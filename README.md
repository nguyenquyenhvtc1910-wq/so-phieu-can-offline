# Sổ phiếu cân offline

Ứng dụng Windows đọc ảnh phiếu cân và lưu 8 thông tin vào Excel. Dùng được khi không có Internet. Bản chia sẻ khởi tạo sổ trống; không chứa dữ liệu hoặc ảnh của người tạo ứng dụng.

## Tải và mở ứng dụng

1. Trên trang GitHub này, chọn **Code → Download ZIP**.
2. Giải nén toàn bộ file ZIP vào một thư mục riêng trên máy Windows.
3. Nháy đúp **Mo-so-phieu-can.cmd** ở thư mục ngoài cùng.
4. Trang Sổ phiếu cân mở trong trình duyệt. Bấm **Thêm phiếu cân** và chọn ảnh.

**Không chạy trong cửa sổ xem nội dung ZIP.** Lần đầu mở, ứng dụng tự tạo thư mục `PhieuCan/data` và một file Excel trống. Nếu Windows quản lý của cơ quan chặn chạy tập lệnh, cần nhờ người phụ trách máy tính cho phép ứng dụng theo quy định của đơn vị.

## Máy cần có

- Windows 10/11 và Windows PowerShell 5.1 có sẵn trên Windows.
- Bộ nhận dạng chữ **English (United States)** của Windows. Nếu ứng dụng báo thiếu, thêm **Optical character recognition** trong phần tùy chọn ngôn ngữ Windows. Việc tải thành phần này lần đầu cần Internet.
- Trình duyệt để mở giao diện. Không cần tài khoản hay dịch vụ đọc ảnh bên ngoài.

## Những việc ứng dụng làm được

- Đọc ảnh JPG, PNG, WebP, BMP. Có thể chọn nhiều ảnh, kéo thả hoặc dán ảnh đã sao chép.
- Đọc ảnh gốc và một bản phóng rõ trên máy; báo kiểm tra nếu các lượt đọc không thống nhất số liệu.
- Nhập ngày theo **dd/mm/yyyy**. Số phiếu chỉ giữ chữ số, ví dụ `5413/HĐ` thành `5413`.
- Đối chiếu **trọng lượng tổng = bì + hàng**, chặn trùng số phiếu trong cùng ngày.
- Cho sửa tên hàng, nhà cung cấp, biển số, ngày và số cân trước khi lưu. Những cách sửa tên đã xác nhận được dùng để hỗ trợ lần đọc sau.
- Lọc theo ngày, tháng, mặt hàng và nhà cung cấp; xem tổng hợp và xuất Excel theo bộ lọc.
- Lưu ảnh gốc đã chọn cùng phiếu; sao lưu và khôi phục bằng ZIP.

| Cột sổ | Thông tin lấy trên phiếu |
| --- | --- |
| Ngày | Ngày vào |
| Số Phiếu | Số, chỉ lấy phần số |
| Biển số xe | Biển số xe |
| Tên Hàng | Mặt hàng |
| Nhà Cung Cấp | Bên bán |
| KL Bì | Trọng lượng bì |
| KL Hàng | Trọng lượng hàng |
| Khối Lượng TT | Trọng lượng tổng |

Đơn vị khối lượng là **kg**. Chữ viết tay, tên tiếng Việt, ảnh mờ hoặc kiểu phiếu khác có thể cần sửa thủ công. Tên mới cần kiểm tra lần đầu. Không nên coi kết quả đọc ảnh là chính xác tuyệt đối.

## Dữ liệu nằm ở đâu?

Trong thư mục `PhieuCan/data` trên máy đang chạy ứng dụng:

- `records.json`: các phiếu đã lưu.
- `So-nhap-rac.xlsx`: sổ Excel tự cập nhật sau mỗi lần lưu.
- `photos/`: ảnh phiếu.
- `backups/`: các bản dữ liệu và Excel trước mỗi thay đổi.

Đóng file Excel làm việc nếu đang mở nó bằng Excel trước khi lưu phiếu mới. Sửa thông tin bằng cách nhấn số phiếu trong ứng dụng. **Đừng xóa thư mục data.** Bấm **Sao lưu** định kỳ và cất bản ZIP ở nơi khác.

Khi chuyển máy để tiếp tục cùng bộ dữ liệu: tải ứng dụng trên máy mới, mở một lần rồi chọn **Khôi phục bản sao lưu** từ file ZIP đã tải bằng nút **Sao lưu** của máy cũ. Bản sao lưu chứa dữ liệu thật; chỉ gửi cho đúng người cần nhận.

## Chia sẻ cho nhiều người

Gửi đường dẫn kho GitHub này. Mỗi người tải, giải nén và mở ứng dụng trên máy Windows của mình. **Mỗi máy có một sổ riêng; dữ liệu không tự gộp hoặc đồng bộ.** Không dùng OneDrive để cho nhiều máy cùng ghi đồng thời vào một thư mục dữ liệu.

Bản này **chưa chạy độc lập trên điện thoại** và **không chạy bằng GitHub Pages**: phần đọc ảnh dùng Windows và phần lưu Excel cần chương trình đang chạy trên máy. Điện thoại có thể chụp ảnh rồi chuyển sang máy tính để nhập. Việc dùng trực tiếp trên điện thoại hoặc nhiều người cùng nhập một sổ qua Internet cần nâng cấp riêng.

## Kiểm tra dành cho người phát triển

- `node tests/parser.test.cjs`: kiểm tra ngày, số phiếu, các nhãn in dễ bị đọc nhầm và số cân, dùng dữ liệu giả.
- `powershell.exe -NoProfile -ExecutionPolicy Bypass -File scripts/Smoke-Test.ps1`: kiểm tra lần mở đầu, thêm/sửa/xóa, số cân, Excel, sao lưu/khôi phục trên dữ liệu giả riêng.
- `powershell.exe -NoProfile -ExecutionPolicy Bypass -File scripts/Build-Package.ps1`: tạo `dist/So-phieu-can-offline.zip` theo danh sách file cho phép; không lấy thư mục dữ liệu.

Ứng dụng chỉ lắng nghe tại `http://localhost:8765` trên chính máy chạy nó. Không mở cổng này ra Internet. Bản sao dự phòng được giữ lại và chưa tự xóa.
