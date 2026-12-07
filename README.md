# WordFix Pro AI

Tiện ích (add-in) cho Microsoft Word dành cho giáo viên và nhà trường: sửa lỗi bảng nhảy trang, xóa khoảng trắng thừa, chuẩn hóa thể thức theo Nghị định 30/2020/NĐ-CP, soát lỗi chính tả tiếng Việt bằng Gemini AI và kho mẫu văn bản.

**Tác giả:** Phạm Bá Nhật Minh, Trường THPT Đắk Mil, Tỉnh Lâm Đồng. SĐT/Zalo: 0935983240.

## Tải về

Vào mục [Releases](https://github.com/minhnhatvn21/tinichword/releases/latest), tải tệp `WordFixPro_Setup_vX.Y.Z.exe` mới nhất và chạy. Tiện ích tự kiểm tra bản mới mỗi ngày một lần và báo khi có bản cập nhật; cũng có thể bấm **WordFix Pro > Kiểm tra cập nhật**.

## Quyền riêng tư

Nếu bật thống kê ẩn danh (hỏi khi cài đặt, đổi được bằng nút **Thống kê ẩn danh**), tiện ích gửi: mã cài đặt ngẫu nhiên, phiên bản WordFix Pro, phiên bản Word/Windows, tên máy tính, tên trường (nếu đã nhập ở Thông tin đơn vị) và số lần bấm từng nút. **Không** gửi nội dung tài liệu, tên tệp hay API key Gemini.

## Cấu trúc mã nguồn

| Tệp | Nội dung |
|---|---|
| `WordFixPro.bas`, `WordFixAI.bas`, `WordFixTemplates.bas` | Module VBA chính |
| `WordFixUpdate.bas` | Kiểm tra cập nhật (GitHub Releases) và thống kê sử dụng |
| `WFP*.vba` | Mã các UserForm (tạo khi build) |
| `Ribbon.xml`, `icons/` | Giao diện thẻ WordFix Pro |
| `Setup.ps1`, `installer/` | Dựng `.dotm` và bộ cài `.exe` |
| `backend/` | Máy chủ thống kê Google Apps Script + trang thống kê |
| `docs/` | Hướng dẫn phát hành và thống kê |

Build: chạy `installer\BuildSetup.ps1` trên máy có Word (xem `docs/PHAT-HANH.md`).
