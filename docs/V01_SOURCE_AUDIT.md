# V01 Source Audit – DHD Check-in Desktop V02

Ngày kiểm tra: 2026-12-19  
Nguồn: gói `web(1).zip` do người dùng cung cấp.  
Mục đích: kiểm kê và xác định chiến lược chuyển đổi sang Excel Desktop VSTO + WebView2. Đây là tài liệu phân tích, chưa phải xác nhận chuyển đổi hoặc kiểm thử.

## 1. Tổng quan gói nguồn

- 72 mục trong ZIP, gồm 69 tệp và 3 thư mục.
- `web/`: giao diện ứng dụng.
- 22 tệp JavaScript: 6 tệp lõi và 16 trang/chức năng.
- 1 tệp HTML chính: `taskpane.html`.
- 1 CSS chính: `app.css`.
- 3 mẫu Word DOCX:
  - `templates/BB_KiemPhieu_HDQT.docx`
  - `templates/BB_KiemPhieu_BKS.docx`
  - `templates/BB_KiemPhieu_BieuQuyet.docx`
- Bộ biểu tượng PNG theo các kích thước 16, 32 và 80 px.

Các trang/chức năng nhận diện được: Tổng quan, Thiết lập, Cổ đông, Ứng viên, Check-in, Tham dự, Phiếu, Kiểm phiếu, Kết quả, Tờ trình, Biểu quyết, Kiểm soát, Biên bản, Word, Chốt, Kỳ và Lưu trữ.

## 2. Phụ thuộc Office.js đã xác định

### 2.1 Excel JavaScript API

Có lời gọi `Excel.run` trong 8 tệp:
- `core.js`
- `bridge.js`
- `khoa.js`
- `luutru.js`
- `totrinh_sheet.js`
- `pages/codong.js`
- `pages/kiemsoat.js`
- `pages/setup.js`

Các nhóm thao tác nhìn thấy trong mã gồm:
- Workbook, worksheet, range, đọc/ghi values và formulas.
- Đọc thuộc tính ô, định dạng và protection.
- Tạo/xóa/đổi tên/kiểm tra worksheet; chọn và kích hoạt sheet.
- Sao chép vùng, chèn dòng, clear nội dung/định dạng.
- Theo dõi sự kiện thay đổi worksheet.
- Đồng bộ thao tác theo lô qua `context.sync()`.

Ngoài `Excel.run`, mã còn sử dụng các hằng/API như `Excel.ClearApplyTo`, `Excel.InsertShiftDirection` và `Excel.RangeCopyType`.

### 2.2 Office.js Host / Document API

Các phụ thuộc đã tìm thấy:
- `Office.onReady`: khởi tạo giao diện.
- `Office.actions.associate`: liên kết 12 callback Ribbon với điều hướng trang.
- `Office.addin.showAsTaskpane`: mở task pane từ callback Ribbon.
- `Office.context.document.settings`: lưu thiết lập theo từng workbook, bao gồm trạng thái kỳ và khóa.
- `Office.context.document.url`: lấy đường dẫn workbook.
- `Office.context.document.getFileAsync` cùng `getSliceAsync`: đọc nội dung tệp Excel để tạo bản sao.
- `Office.context.requirements.isSetSupported`: kiểm tra API set.
- `Office.context.ui.displayDialogAsync`, các Dialog event và `messageParent`: cơ chế cửa sổ lớn/cầu nối.

### 2.3 Các phần phụ thuộc Internet

- `taskpane.html` tải Office.js từ CDN Microsoft.
- `pages/word.js` tải PizZip 3.1.7 và docxtemplater 3.47.4 từ jsDelivr khi tạo DOCX.

Đối với mục tiêu chạy offline, cần đóng gói các thư viện cần thiết trong ứng dụng hoặc có cơ chế cung cấp bản local; không được để thao tác Word phụ thuộc CDN lúc chạy.

## 3. Đánh giá khả năng tái sử dụng

| Thành phần | Đánh giá | Hướng xử lý |
|---|---|---|
| HTML/CSS | Có thể tái sử dụng cao | Đưa vào WebView2 local; rà soát đường dẫn tài nguyên |
| Logic trang nghiệp vụ | Có thể tái sử dụng có điều kiện | Giữ nguyên trước; chỉ sửa điểm gọi host/API |
| Các hàm định dạng, kiểm tra, tính toán | Có thể tái sử dụng cao | Giữ trong JavaScript |
| `Excel.run` và Excel JS object model | Cần lớp tương thích | Chuyển lời gọi sang WebMessage bridge và C# Excel Interop |
| Office document settings | Cần thay adapter | Lưu cấu hình theo workbook bằng CustomDocumentProperties hoặc Custom XML; phải kiểm tra tương thích và khả năng bảo toàn dữ liệu |
| Lấy file bytes / sao lưu workbook | Cần thay adapter | Dùng cơ chế lưu/sao lưu qua Excel Interop và đường dẫn workbook; xử lý trường hợp workbook chưa lưu |
| Office Dialog / cửa sổ lớn | Không nên giữ nguyên | Dùng cửa sổ WPF/WinForms hoặc panel trong VSTO; WebView2 dùng cùng bridge |
| Ribbon callbacks | Cần thay | Tạo Ribbon bằng VSTO; gọi điều hướng JavaScript qua WebView2 |
| Tạo Word | Có thể tái sử dụng logic mẫu | Đóng gói PizZip/docxtemplater local và kiểm tra việc xuất file từ WebView2 |

## 4. Chiến lược chuyển đổi đề xuất

Không chuyển đổi từng trang sang C# và cũng không viết lại toàn bộ nghiệp vụ ngay từ đầu.

Đề xuất tạo một lớp tương thích JavaScript – C#:

1. JavaScript giữ nguyên các hàm nghiệp vụ và cách tổ chức trang.
2. Thay điểm vào `Excel.run` bằng một adapter V02 có thể tiếp nhận callback và các thao tác workbook/range.
3. Adapter gom các thao tác đọc/ghi và gửi lệnh qua WebView2 WebMessage.
4. C# nhận lệnh, thực thi bằng Excel Interop, trả kết quả về JavaScript.
5. Các API Office không thuộc Excel object model (settings, file bytes, Dialog, Ribbon) được thay bằng các service riêng có giao diện thống nhất.

Có thể tham khảo ý tưởng gom lệnh, tham chiếu đối tượng và đồng bộ theo lô trong `bridge.js`; tuy nhiên `bridge.js` hiện tại được thiết kế cho Office Dialog và taskpane, không thể dùng nguyên trạng cho VSTO.

## 5. Rủi ro và điểm cần kiểm thử

- Excel JavaScript API và Excel Interop không có mô hình đối tượng/API hoàn toàn tương đương.
- Phải kiểm kê đầy đủ các method/property đang được gọi trên worksheet, range, protection, format, events và workbook trước khi hoàn thiện adapter.
- Sự kiện `onChanged`, `trackedObjects`, các thao tác bất đồng bộ và thứ tự `context.sync()` cần được kiểm thử riêng.
- Lưu trạng thái trong workbook phải bảo toàn dữ liệu hiện hữu và hoạt động ổn định khi sao chép workbook.
- Sao lưu workbook cần xử lý workbook chưa lưu, đường dẫn mạng, quyền ghi và workbook đang mở.
- WebView2 Runtime, VSTO Runtime và .NET Framework/.NET mục tiêu phải được xác định theo phiên bản Excel/Windows thực tế.
- Tạo DOCX cần chạy được offline và giữ đúng định dạng của ba mẫu hiện có.

## 6. Kết luận giai đoạn audit

Có thể tái sử dụng phần lớn giao diện và logic nghiệp vụ JavaScript. Tuy nhiên, mã hiện tại vẫn phụ thuộc đáng kể vào Office.js, đặc biệt là Excel JavaScript API và Office document/dialog API. Do đó, V02 cần có lớp tương thích C# riêng; không thể chỉ đổi taskpane thành WebView2 rồi kỳ vọng mã chạy nguyên trạng.

**Trạng thái:** Đã kiểm kê cấu trúc và xác định nhóm phụ thuộc chính. Chưa hoàn tất kiểm kê chi tiết mọi lời gọi Excel object model; chưa viết adapter; chưa chuyển đổi hoặc kiểm thử trên Excel Desktop.
