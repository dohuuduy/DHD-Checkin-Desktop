# Báo cáo khảo sát mã nguồn V01 – DHD Check-in Desktop V02

**Nguồn khảo sát:** `web(1).zip` do người dùng cung cấp  
**Phạm vi:** đọc tĩnh toàn bộ 69 tệp trong gói ZIP; chưa sửa mã nguồn và chưa chạy thử với Excel.  
**Kết luận:** có thể tái sử dụng phần lớn giao diện và logic JavaScript, nhưng không thể chỉ thay Ribbon. Lớp tích hợp Office.js cần được thay bằng adapter C# / Excel Interop và một số API lưu trữ, hộp thoại, tệp cần thiết kế lại.

## 1. Thành phần có trong gói

- 1 trang giao diện chính: `web/taskpane.html`.
- 1 stylesheet chính: `web/app.css`.
- Các module nền: `bridge.js`, `core.js`, `khoa.js`, `luutru.js`, `totrinh_sheet.js`.
- 19 tệp JavaScript trang nghiệp vụ trong `web/pages/`.
- Các bộ biểu tượng PNG ở kích thước 16, 32, 80 px.
- 3 mẫu Word DOCX: biên bản kiểm phiếu biểu quyết, BKS và HĐQT.

Các trang nghiệp vụ được nhận diện gồm: tổng quan, thiết lập, cổ đông, ứng viên, check-in, tham dự, phiếu, kiểm phiếu, kết quả, tờ trình, biểu quyết, kiểm soát, biên bản, Word, chốt kỳ, quản lý kỳ và lưu trữ.

## 2. Phân loại khả năng tái sử dụng

| Nhóm | Đánh giá | Hướng xử lý |
|---|---|---|
| HTML/CSS và cấu trúc giao diện | Tái sử dụng cao | Giữ nguyên trước, kiểm tra đường dẫn tài nguyên và hiển thị WebView2 |
| Các trang nghiệp vụ JavaScript | Tái sử dụng có điều kiện | Giữ hàm nghiệp vụ; thay các lời gọi Excel/Office bằng adapter |
| Quy tắc tính toán, kiểm phiếu, định dạng dữ liệu | Tái sử dụng cao nếu độc lập Office | Tách dần phần thuần JavaScript để kiểm thử |
| Ribbon và vòng đời Add-in | Không tái sử dụng trực tiếp | Viết VSTO Ribbon bằng C# |
| Truy cập workbook/worksheet/range | Phải chuyển đổi | Xây dựng lớp Excel adapter bằng Excel Interop |
| Office document settings | Phải chuyển đổi | Thiết kế lưu metadata trong workbook hoặc vùng cấu hình; cần chốt định dạng |
| Dialog/taskpane bridge | Phải chuyển đổi | Thay bằng WebView2 host object / WebMessage bridge |
| Tải bản sao workbook, tạo workbook mới | Phải chuyển đổi | Dùng Excel Interop và API lưu tệp của Windows |
| Tạo Word từ DOCX | Có thể tái sử dụng một phần | Giữ docxtemplater nếu tương thích WebView2; đóng gói thư viện local, không tải CDN khi chạy offline |

## 3. Dấu vết phụ thuộc Office.js / Excel JavaScript API

Đã tìm thấy các nhóm API sau trong nguồn:

### 3.1 Excel JavaScript API
- `Excel.run` xuất hiện trong `bridge.js`, `core.js`, `khoa.js`, `luutru.js`, `pages/codong.js`, `pages/kiemsoat.js`, `pages/setup.js`, `totrinh_sheet.js`.
- Sử dụng mô hình `context.sync()`, proxy object, `load()`, worksheet/range/protection/usedRange và thao tác chèn dòng.
- Có sử dụng `Excel.InsertShiftDirection.down`, `Excel.RangeCopyType.formats`, `Excel.ClearApplyTo.contents`.
- Một số trang gọi hàm dùng chung nên kiểm kê tĩnh theo từ khóa không phản ánh hết toàn bộ đường gọi; cần rà soát call graph khi chuyển đổi.

### 3.2 Office.js
- `Office.onReady` và `Office.actions.associate` trong `core.js` để đăng ký lệnh Ribbon.
- `Office.addin.showAsTaskpane` để mở taskpane.
- `Office.context.ui.displayDialogAsync`, message handlers và `messageParent` trong `bridge.js`.
- `Office.context.document.settings` để lưu trạng thái kỳ, khóa, lưu trữ và cấu hình.
- `Office.context.document.url` để lấy đường dẫn/tên workbook.
- `Office.context.document.getFileAsync`, `getSliceAsync` để lấy bytes workbook.
- `Excel.createWorkbook` để tạo workbook mới.

### 3.3 Ý nghĩa chuyển đổi
Không thể thay đơn giản chuỗi `Excel.run` bằng một hàm C# duy nhất. Mô hình Office.js là bất đồng bộ theo batch: tạo proxy, gọi `load`, `context.sync`, đọc kết quả. Excel Interop là mô hình COM; cần adapter có quy ước gọi rõ ràng, xử lý COM thread (STA), giải phóng COM object và tránh gọi Excel từ thread nền.

## 4. Các module cần ưu tiên chuyển đổi

1. **Excel adapter:** đọc/ghi vùng, công thức, định dạng, worksheet, used range, chèn/xóa dòng, bảo vệ sheet, tạo workbook.
2. **Settings adapter:** thay Office document settings. Cần bảo đảm metadata đi theo đúng file Excel và không bị mất khi sao chép/lưu phiên bản.
3. **Workbook file adapter:** thay `getFileAsync/getSliceAsync`, xuất bản sao, tạo file kỳ mới.
4. **Ribbon adapter:** chuyển danh sách lệnh `go_*` thành callback VSTO.
5. **Window/dialog adapter:** thay Dialog API và cơ chế WIN/BR bridge hiện tại bằng WebView2.
6. **Word/template adapter:** đóng gói các thư viện JavaScript và mẫu DOCX cục bộ; kiểm tra việc tải tài nguyên, tạo Blob và lưu file trong WebView2.

## 5. Rủi ro và điểm phải kiểm chứng

- **Tương thích Excel:** cần xác định phiên bản Office, 32/64-bit và phiên bản Windows mục tiêu. VSTO yêu cầu Excel Desktop trên Windows.
- **COM/STA:** mọi thao tác Excel Interop phải chạy đúng luồng STA; không giữ COM object lâu hoặc dùng chéo luồng.
- **Khác biệt API:** bảo vệ sheet, vùng sử dụng, định dạng, chèn dòng và công thức có thể có khác biệt so với Excel JavaScript API.
- **Settings:** Office document settings hiện lưu metadata trong workbook. Không được chuyển sang chỉ lưu ở máy vì người dùng có thể di chuyển file giữa các máy.
- **Offline:** mọi JS/CSS, thư viện, icon, template phải được đóng gói local. Không để ứng dụng cần tải thư viện CDN lúc chạy.
- **Updater:** không cập nhật trực tiếp thư mục đang được Excel nạp. Cần staging, kiểm tra chữ ký/checksum, đóng Excel/add-in, chuyển phiên bản nguyên tử và rollback.
- **Bảo mật:** mật khẩu khóa sheet và dữ liệu nhạy cảm không được ghi vào log; checksum SHA-256 xác nhận toàn vẹn nhưng không tự chứng minh nguồn phát hành đáng tin cậy.
- **Mẫu Word:** cần kiểm tra font, placeholder, bảng, hình ảnh và kết quả tạo DOCX bằng Word desktop thực tế.

## 6. Đề xuất cấu trúc mã nguồn V02

```text
src/
  DHD.Checkin.VSTO/
    Ribbon/
    Excel/
    Runtime/
    Properties/
  DHD.Checkin.Web/
    Pages/
    Scripts/
    Styles/
    Assets/
    Templates/
  DHD.Checkin.Updater/
installer/
tests/
docs/
```

Đề xuất thêm các adapter theo hợp đồng rõ ràng:
- `IExcelWorkbookService`
- `IExcelWorksheetService`
- `IExcelRangeService`
- `IDocumentSettingsService`
- `IWorkbookFileService`
- `IAppUpdateService`

Tên trên là đề xuất thiết kế, chưa phải API đã triển khai.

## 7. Kế hoạch triển khai theo giai đoạn

### Giai đoạn 1 – Chốt nền tảng
- Xác định phiên bản .NET/VSTO, kiến trúc x86/x64/AnyCPU và bộ Office mục tiêu.
- Tạo solution VSTO, WebView2 và Updater.
- Nạp giao diện local vào WebView2 bằng virtual host mapping; không mở localhost.

### Giai đoạn 2 – Tạo cầu nối
- Định nghĩa message contract JavaScript ↔ C#.
- Xây dựng Excel adapter và Settings adapter.
- Chuyển các thao tác workbook/range trước khi chuyển từng trang nghiệp vụ.

### Giai đoạn 3 – Chuyển đổi nghiệp vụ
- Chuyển từng chức năng theo thứ tự: mở giao diện, thiết lập, cổ đông, check-in/tham dự, phiếu/kiểm phiếu, kết quả, tờ trình/biểu quyết, kiểm soát, biên bản/Word, chốt/lưu trữ.
- So sánh kết quả giữa V01 và V02 trên bản sao workbook thử nghiệm.

### Giai đoạn 4 – Cập nhật và cài đặt
- Thiết kế manifest phát hành có version, URL gói, SHA-256 và ghi chú.
- Tải vào staging, xác minh, backup, thay phiên bản và rollback.
- Tạo installer và kiểm thử máy sạch, máy offline, cập nhật lỗi.

## 8. Giới hạn của lần khảo sát

Đây là phân tích tĩnh trên ZIP, chưa có workbook mẫu `.xlsx`, chưa chạy các luồng nghiệp vụ trong Excel, chưa kiểm thử Office Interop/VSTO/WebView2 và chưa đối chiếu từng công thức với kết quả thực tế. Vì vậy chưa thể khẳng định V02 tương đương V01 cho đến khi có bộ workbook kiểm thử và kiểm thử hồi quy.
