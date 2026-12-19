# V01 Source Package Inventory

- Nguồn: `web(1).zip`
- SHA-256: `b56deb2af3646a34c5169717044599aa60681a554f1b97700104de2b4174b4ab`
- Tổng cộng: 69 tệp, 3 thư mục.
- Tổng dung lượng giải nén: ước tính khoảng 400 KB.
- Danh sách dưới đây được ghi nhận từ ZIP, không phải danh sách tệp đã commit lên repository.

## Mã nguồn và giao diện

| Tệp | Kích thước (byte) |
|---|---:|
| `web/app.css` | 44,565 |
| `web/bridge.js` | 10,831 |
| `web/core.js` | 36,280 |
| `web/khoa.js` | 10,072 |
| `web/luutru.js` | 6,515 |
| `web/taskpane.html` | 2,890 |
| `web/totrinh_sheet.js` | 15,302 |

## Các trang nghiệp vụ

| Tệp | Kích thước (byte) |
|---|---:|
| `web/pages/bienban.js` | 2,837 |
| `web/pages/checkin.js` | 21,517 |
| `web/pages/chot.js` | 13,163 |
| `web/pages/codong.js` | 21,548 |
| `web/pages/home.js` | 5,801 |
| `web/pages/ketqua.js` | 3,997 |
| `web/pages/kiemphieu.js` | 20,009 |
| `web/pages/kiemsoat.js` | 10,772 |
| `web/pages/kpbq.js` | 16,665 |
| `web/pages/ky.js` | 11,764 |
| `web/pages/luutru.js` | 4,825 |
| `web/pages/phieu.js` | 2,973 |
| `web/pages/setup.js` | 15,847 |
| `web/pages/thamdu.js` | 3,414 |
| `web/pages/totrinh.js` | 17,464 |
| `web/pages/ungvien.js` | 8,960 |
| `web/pages/word.js` | 14,877 |

## Mẫu Word

| Tệp | Kích thước (byte) |
|---|---:|
| `web/templates/BB_KiemPhieu_BieuQuyet.docx` | 16,951 |
| `web/templates/BB_KiemPhieu_BKS.docx` | 17,720 |
| `web/templates/BB_KiemPhieu_HDQT.docx` | 17,740 |

## Biểu tượng PNG

Có 42 tệp PNG, theo các nhóm `chot`, `codong`, `home`, `icon`, `ketqua`, `kiemsoat`, `kpb`, `kpbq`, `kph`, `setup`, `thamdu`, `totrinh`, `vote`, `word`; mỗi nhóm có kích thước 16, 32 và 80 px.

## Ghi chú bảo toàn nguồn

- Không chỉnh sửa ZIP người dùng đã tải lên.
- Chưa đưa toàn bộ 69 tệp nguồn vào GitHub ở bước audit này.
- Khi nhập mã nguồn vào repo, cần giữ nguyên cấu trúc thư mục, kiểm tra encoding và đối chiếu SHA-256 từng tệp để tránh thiếu hoặc đổi nội dung.
- Ba mẫu DOCX và toàn bộ biểu tượng PNG là tài nguyên nhị phân; phải được đưa lên Git bằng phương thức hỗ trợ dữ liệu nhị phân, không chuyển thành tệp văn bản.
