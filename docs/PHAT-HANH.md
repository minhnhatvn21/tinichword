# Quản lý phiên bản và phát hành bản cập nhật

## 1. Đưa mã nguồn lên GitHub lần đầu

Cần cài [Git for Windows](https://git-scm.com/download/win). Mở **Git Bash** hoặc **Command Prompt** tại thư mục dự án `E:\DUAN2026\DUAN\TIENICHWORD\WordFixPro` rồi chạy:

```
git init
git add .
git commit -m "WordFix Pro 2.3.0"
git branch -M main
git remote add origin https://github.com/minhnhatvn21/tinichword.git
git push -u origin main
```

Lần đầu push, Git mở cửa sổ đăng nhập GitHub, bạn đăng nhập là xong. Tệp `.gitignore` đã loại các tệp `.exe`, `.dotm`, thư mục `installer/build/` và các bản sao lưu.

> Kho phải để **Public** thì tiện ích trên máy người dùng mới đọc được thông tin bản mới (GitHub > Settings > General > Danger Zone > Change visibility). Mã nguồn không chứa bí mật nào.

## 2. Mỗi lần phát hành bản mới

1. Tăng số phiên bản ở **một chỗ duy nhất**: dòng `Public Const WFU_VERSION As String = "2.3.1"` trong `WordFixUpdate.bas` (ví dụ thành `2.3.2`). Không sửa số phiên bản ở chỗ khác.
2. Chạy `installer\BuildSetup.ps1`. Bản build tự ghi số phiên bản này vào bộ cài (tiêu đề, Apps & Features, thuộc tính tệp), vào hộp thoại trong Word, và đặt tên tệp `WordFixPro_Setup_v2.3.2.exe`.
   Quan trọng: tag Release phải đúng bằng `v` + WFU_VERSION của tệp exe đính kèm. Nếu exe mang số cũ hơn tag, máy cài exe đó sẽ luôn bị báo "có bản mới".
3. Lưu mã lên GitHub:
   ```
   git add .
   git commit -m "Phiên bản 2.3.1: <mô tả ngắn>"
   git tag v2.3.1
   git push --follow-tags
   ```
4. Tạo bản phát hành: vào https://github.com/minhnhatvn21/tinichword/releases/new
   - **Choose a tag**: chọn `v2.3.1` (phải khớp `WFU_VERSION`, có chữ `v` phía trước).
   - **Release title**: `WordFix Pro 2.3.1`.
   - **Describe this release**: ghi "Có gì mới" bằng tiếng Việt (tiện ích hiển thị khoảng 900 ký tự đầu cho người dùng).
   - Kéo thả tệp `.exe` vào ô **Attach binaries**.
   - Bấm **Publish release**.

Trong vòng một ngày, mọi máy đang cài bản cũ sẽ được hỏi "Đã có phiên bản mới... Mở trang tải?". Người dùng chọn **Yes** để mở trang tải, **No** để bỏ qua bản đó, **Cancel** để nhắc lại hôm sau. Nút **Kiểm tra cập nhật** trên Ribbon kiểm tra ngay.

Lưu ý: bản nháp (Draft) và bản thử (Pre-release) không được thông báo. Tiện ích chỉ mở trang tải, không tự tải và chạy tệp `.exe` (tránh bị phần mềm diệt virus chặn).
