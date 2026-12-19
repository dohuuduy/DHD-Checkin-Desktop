# DHD Check-in Desktop

Ứng dụng Excel Desktop dành cho Windows, phát triển độc lập với Office Add-in hiện tại.

## Mục tiêu

- Tích hợp Ribbon trực tiếp vào Excel Desktop bằng VSTO.
- Hiển thị giao diện HTML/CSS/JavaScript bằng Microsoft Edge WebView2.
- Chạy giao diện từ tài nguyên đã cài trên máy; không yêu cầu máy chủ nội bộ hoặc `localhost`.
- Hỗ trợ cập nhật phiên bản từ GitHub khi có Internet.
- Có kiểm tra tính toàn vẹn SHA-256, sao lưu phiên bản và khả năng quay lui.
- Giữ nguyên tối đa giao diện và nghiệp vụ hiện có; chỉ chuyển đổi các điểm tích hợp Office.js sang cầu nối C# khi cần.

## Kiến trúc dự kiến

| Thành phần | Trách nhiệm |
|---|---|
| DHD.Checkin.VSTO | Ribbon, vòng đời Add-in và tích hợp Excel |
| DHD.Checkin.Web | Giao diện HTML/CSS/JavaScript chạy trong WebView2 |
| DHD.Checkin.Updater | Kiểm tra phiên bản, tải gói, xác minh và cập nhật |
| Installer | Cài đặt ứng dụng và các thành phần phụ thuộc |
| Tests | Kiểm thử nghiệp vụ, tích hợp và cập nhật |

WebView2 sẽ nạp nội dung local bằng cơ chế ánh xạ tài nguyên ảo của WebView2, không mở cổng HTTP trên máy.

## Phạm vi tương thích

- Mục tiêu: Microsoft Excel Desktop trên Windows.
- Excel Online tiếp tục sử dụng Office Add-in hiện có trong repository riêng.
- VSTO không hỗ trợ Excel Online hoặc Excel cho macOS.

## Nguyên tắc phát triển

1. Không sửa hoặc xóa repository Office Add-in hiện tại.
2. Không tự ý thay đổi nghiệp vụ nếu chưa phân tích mã nguồn và xác định ảnh hưởng.
3. Không đưa khóa bí mật, token hoặc thông tin xác thực vào repository.
4. Mọi gói cập nhật phải có phiên bản, checksum và quy trình phục hồi.
5. Chỉ phát hành sau khi hoàn tất kiểm thử trên Excel Desktop thực tế.

## Trạng thái

Khởi tạo repository. Chưa có mã nguồn ứng dụng được chuyển đổi hoặc gói cài đặt phát hành.

## Phiên bản mục tiêu ban đầu

V02.0.0
