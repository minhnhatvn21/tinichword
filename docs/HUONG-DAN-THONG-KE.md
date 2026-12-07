# Thiết lập máy chủ thống kê (miễn phí, dùng tài khoản Google của bạn)

Dữ liệu được lưu trong một Google Sheet của riêng bạn. Trang thống kê chỉ mở được khi có khóa bí mật.

## Bước 1. Tạo Google Sheet và dán mã

1. Vào https://sheets.new để tạo bảng tính mới, đặt tên ví dụ **WordFixPro Thống kê**.
2. Menu **Tiện ích mở rộng > Apps Script**.
3. Xóa nội dung tệp `Code.gs` có sẵn, dán toàn bộ nội dung `backend/Code.gs`.
4. Bấm dấu **+** cạnh "Tệp" > **HTML**, đặt tên đúng là `Dashboard` (không gõ .html), dán nội dung `backend/Dashboard.html`.
5. Bấm **Lưu** (biểu tượng đĩa).

## Bước 2. Đặt khóa bí mật xem thống kê

1. Trong Apps Script, bấm biểu tượng bánh răng **Cài đặt dự án** (Project Settings).
2. Kéo xuống **Thuộc tính tập lệnh** (Script properties) > **Thêm thuộc tính**.
3. Tên: `ADMIN_KEY`. Giá trị: một chuỗi dài khó đoán, ví dụ `wfp-` + 20 ký tự ngẫu nhiên. **Không ghi khóa này vào mã nguồn hay GitHub.**
4. Lưu.

## Bước 3. Chạy thử và cấp quyền

1. Quay lại tệp `Code.gs`, chọn hàm `setup` ở thanh trên, bấm **Chạy**.
2. Google hỏi quyền: chọn tài khoản > **Advanced/Nâng cao** > **Go to ... (unsafe)** > **Allow**. (Cảnh báo này xuất hiện với mọi script tự viết.)
3. Bảng tính sẽ có 3 sheet: `Events`, `Installs`, `Usage`.

## Bước 4. Triển khai Web App

1. Bấm **Triển khai (Deploy) > Tùy chọn triển khai mới (New deployment)**.
2. Bánh răng cạnh "Chọn loại" > **Ứng dụng web (Web app)**.
3. **Thực thi với tư cách (Execute as)**: *Tôi (Me)*. **Người có quyền truy cập (Who has access)**: *Bất kỳ ai (Anyone)*.
4. Bấm **Triển khai**, sao chép **URL ứng dụng web** (dạng `https://script.google.com/macros/s/AKfy.../exec`).

## Bước 5. Gắn URL vào tiện ích

Mở `WordFixUpdate.bas`, dán URL vào dòng:

```
Private Const WFU_STATS_URL As String = "https://script.google.com/macros/s/AKfy.../exec"
```

Rồi build lại bộ cài. (URL này không phải bí mật: chỉ dùng để gửi số liệu, không xem được dữ liệu.)

## Bước 6. Xem thống kê

Mở trình duyệt: `URL_ứng_dụng_web?key=ADMIN_KEY_của_bạn` (ví dụ `https://script.google.com/macros/s/AKfy.../exec?key=wfp-xxxx`). Lưu lại thành dấu trang. Trang hiển thị:

- Tổng số máy đã cài, số máy hoạt động 7 ngày và 30 ngày, số máy cài mới 30 ngày.
- Biểu đồ số máy hoạt động mỗi ngày.
- Chức năng được bấm nhiều nhất.
- Phiên bản đang dùng (biết bao nhiêu máy đã cập nhật).
- Đơn vị (trường) sử dụng.
- Danh sách từng máy: tên máy, đơn vị, phiên bản, lần đầu cài, lần cuối hoạt động, số ngày dùng, lượt bấm (có ô lọc).

Dữ liệu gốc xem trực tiếp trong Google Sheet, có thể tự lọc, vẽ biểu đồ thêm.

## Khi sửa mã Apps Script

Sau khi sửa `Code.gs`/`Dashboard.html`: **Triển khai > Quản lý triển khai > (biểu tượng bút) > Phiên bản: Phiên bản mới > Triển khai**. Làm vậy URL giữ nguyên, không cần build lại tiện ích.

## Dữ liệu tiện ích gửi

| Trường | Ví dụ |
|---|---|
| Mã cài đặt ngẫu nhiên | `3fa9c0...` (tạo lần đầu, lưu ở `%LOCALAPPDATA%\WordFixPro\telemetry.ini`) |
| Sự kiện | `install` (lần đầu), `daily` (mỗi ngày mở Word lần đầu) |
| Phiên bản WordFix Pro, Word, Windows | `2.3.0`, `16.0.17928`, `Windows (64-bit) NT 10.00` |
| Tên máy tính | `PC-GIAOVIEN01` |
| Đơn vị | Tên trường đã nhập ở **Thông tin đơn vị** |
| Số lần bấm từng nút | `{"WFP_AIAll":3,"WFP_ND30":1}` |

Không gửi nội dung tài liệu, tên tệp, API key Gemini. Người dùng tắt bằng nút **Thống kê ẩn danh** hoặc bỏ tích khi cài đặt. Lượt bấm được cộng dồn trên máy và gửi một lần mỗi ngày, nên số liệu trên trang thống kê có thể chậm tối đa một ngày.
