# WordFix Pro AI 2.3 - Giới thiệu tác giả & Hướng dẫn sử dụng
# Tác giả: Phạm Bá Nhật Minh - THPT Đắk Mil, Tỉnh Lâm Đồng - SĐT: 0935983240

param(
    [ValidateSet('About', 'Guide')]
    [string]$Tab = 'About'
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'GeminiCommon.ps1')

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[Windows.Forms.Application]::EnableVisualStyles()

$f = New-Object Windows.Forms.Form
$f.Text = 'WordFix Pro AI 2.3 - Giới thiệu & Hướng dẫn'
$f.ClientSize = New-Object Drawing.Size(680, 540)
$f.StartPosition = 'CenterScreen'
$f.FormBorderStyle = 'FixedDialog'
$f.MaximizeBox = $false
$f.MinimizeBox = $false
$f.AutoScaleMode = 'Dpi'
$f.BackColor = [Drawing.Color]::White
$f.Font = New-Object Drawing.Font('Segoe UI', 9.5)
Set-WordFixFormIcon $f

$footer = Add-WordFixFooter $f
$banner = Add-WordFixBanner $f 'WordFix Pro AI - Phiên bản 2.3' 'Tiện ích chuẩn hóa bố cục văn bản & soát lỗi tiếng Việt với Google Gemini' 'wordfix_logo.png' '#1D4ED8' '#7C3AED'

$bottomBar = New-Object Windows.Forms.Panel
$bottomBar.Dock = 'Bottom'
$bottomBar.Height = 50
$bottomBar.BackColor = [Drawing.Color]::White
$f.Controls.Add($bottomBar)

$btnClose = New-Object Windows.Forms.Button
$btnClose.Text = 'Đóng'
$btnClose.SetBounds(564, 8, 96, 34)
$btnClose.FlatStyle = 'Flat'
$btnClose.BackColor = [Drawing.ColorTranslator]::FromHtml('#2563EB')
$btnClose.ForeColor = [Drawing.Color]::White
$btnClose.FlatAppearance.BorderSize = 0
$btnClose.Font = New-Object Drawing.Font('Segoe UI', 9.5, [Drawing.FontStyle]::Bold)
$btnClose.Cursor = 'Hand'
$btnClose.Add_Click({ $f.Close() })
$bottomBar.Controls.Add($btnClose)
$f.CancelButton = $btnClose
$f.AcceptButton = $btnClose

$tabs = New-Object Windows.Forms.TabControl
$tabs.Dock = 'Fill'
$tabs.Padding = New-Object Drawing.Point(14, 6)
$f.Controls.Add($tabs)
$tabs.BringToFront()
$footer.SendToBack()
$banner.SendToBack()

# --- TAB 1: TÁC GIẢ ---
$tabAbout = New-Object Windows.Forms.TabPage('Thông tin tác giả')
$tabAbout.BackColor = [Drawing.Color]::White
$tabAbout.Padding = New-Object Windows.Forms.Padding(18)

$card = New-Object Windows.Forms.Panel
$card.SetBounds(20, 18, 628, 178)
$card.BackColor = [Drawing.ColorTranslator]::FromHtml('#F8FAFC')
$card.BorderStyle = 'FixedSingle'
$tabAbout.Controls.Add($card)

$authorPic = New-Object Windows.Forms.PictureBox
$authorPic.SetBounds(20, 22, 72, 72)
$authorPic.SizeMode = 'Zoom'
$abmp = Get-WordFixBitmap 'author_info.png' 72 72
if ($abmp) { $authorPic.Image = $abmp }
$card.Controls.Add($authorPic)

$lblAuthorTitle = New-Object Windows.Forms.Label
$lblAuthorTitle.Text = 'TÁC GIẢ PHÁT TRIỂN TIỆN ÍCH'
$lblAuthorTitle.SetBounds(112, 16, 480, 20)
$lblAuthorTitle.ForeColor = [Drawing.ColorTranslator]::FromHtml('#E11D48')
$lblAuthorTitle.Font = New-Object Drawing.Font('Segoe UI', 9, [Drawing.FontStyle]::Bold)
$card.Controls.Add($lblAuthorTitle)

$lblAuthorName = New-Object Windows.Forms.Label
$lblAuthorName.Text = $WordFixAuthor
$lblAuthorName.SetBounds(112, 38, 480, 30)
$lblAuthorName.ForeColor = [Drawing.ColorTranslator]::FromHtml('#0F172A')
$lblAuthorName.Font = New-Object Drawing.Font('Segoe UI', 14, [Drawing.FontStyle]::Bold)
$card.Controls.Add($lblAuthorName)

$lblUnit = New-Object Windows.Forms.Label
$lblUnit.Text = "Đơn vị công tác:  $WordFixUnit"
$lblUnit.SetBounds(112, 74, 495, 24)
$lblUnit.ForeColor = [Drawing.ColorTranslator]::FromHtml('#334155')
$lblUnit.Font = New-Object Drawing.Font('Segoe UI', 10)
$card.Controls.Add($lblUnit)

$lblPhone = New-Object Windows.Forms.Label
$lblPhone.Text = "Điện thoại / Zalo hỗ trợ:  $WordFixPhone"
$lblPhone.SetBounds(112, 100, 320, 24)
$lblPhone.ForeColor = [Drawing.ColorTranslator]::FromHtml('#1D4ED8')
$lblPhone.Font = New-Object Drawing.Font('Segoe UI', 10, [Drawing.FontStyle]::Bold)
$card.Controls.Add($lblPhone)

$btnCopyPhone = New-Object Windows.Forms.Button
$btnCopyPhone.Text = 'Sao chép SĐT'
$btnCopyPhone.SetBounds(112, 132, 130, 30)
$btnCopyPhone.FlatStyle = 'Flat'
$btnCopyPhone.BackColor = [Drawing.ColorTranslator]::FromHtml('#EFF6FF')
$btnCopyPhone.ForeColor = [Drawing.ColorTranslator]::FromHtml('#1D4ED8')
$btnCopyPhone.FlatAppearance.BorderColor = [Drawing.ColorTranslator]::FromHtml('#93C5FD')
$btnCopyPhone.Cursor = 'Hand'
$btnCopyPhone.Add_Click({
    [Windows.Forms.Clipboard]::SetText($WordFixPhone)
    $btnCopyPhone.Text = 'Đã sao chép!'
})
$card.Controls.Add($btnCopyPhone)

$featureBox = New-Object Windows.Forms.TextBox
$featureBox.SetBounds(20, 210, 628, 138)
$featureBox.Multiline = $true
$featureBox.ReadOnly = $true
$featureBox.BorderStyle = 'FixedSingle'
$featureBox.BackColor = [Drawing.Color]::White
$featureBox.ForeColor = [Drawing.ColorTranslator]::FromHtml('#334155')
$featureBox.Font = New-Object Drawing.Font('Segoe UI', 9.5)
$featureBox.Text = (@(
    'Điểm nổi bật của WordFix Pro AI 2.3:',
    '• Sửa lỗi bảng nhảy trang gây khoảng trắng lớn, hỗ trợ cả bảng trộn ô và bảng lồng nhau.',
    '• Xóa khoảng trắng thừa ở nội dung chính, đầu/chân trang, hộp văn bản; chuẩn hóa thể thức theo NĐ30.',
    '• Soát lỗi chính tả tiếng Việt bằng Gemini AI: sửa hàng loạt lỗi giống nhau, danh sách từ bỏ qua.',
    '• An toàn tuyệt đối cho tài liệu: không tự động lưu đè, bỏ qua trường động/công thức, hoàn tác 1 bước bằng Ctrl+Z.'
) -join "`r`n")
$tabAbout.Controls.Add($featureBox)

# --- TAB 2: HƯỚNG DẪN ---
$tabGuide = New-Object Windows.Forms.TabPage('Hướng dẫn sử dụng')
$tabGuide.BackColor = [Drawing.Color]::White
$tabGuide.Padding = New-Object Windows.Forms.Padding(16)

$guideBox = New-Object Windows.Forms.TextBox
$guideBox.Dock = 'Fill'
$guideBox.Multiline = $true
$guideBox.ReadOnly = $true
$guideBox.ScrollBars = 'Vertical'
$guideBox.BorderStyle = 'FixedSingle'
$guideBox.BackColor = [Drawing.ColorTranslator]::FromHtml('#F8FAFC')
$guideBox.ForeColor = [Drawing.ColorTranslator]::FromHtml('#1E293B')
$guideBox.Font = New-Object Drawing.Font('Segoe UI', 9.5)
$guideBox.Text = (@(
    '1. NHÓM SỬA BỐ CỤC & KHOẢNG TRẮNG (Hoạt động ngoại tuyến)',
    '• Sửa phân trang bảng: Khắc phục bảng bị đẩy sang trang mới để lại khoảng trống lớn phía trên. Xử lý cả bảng có trộn ô (merged cells) và bảng lồng nhau; giữ nguyên ngắt trang thủ công và tiêu đề lặp.',
    '• Sửa chuyên sâu: Đặt lại thuộc tính ngắt trang của bảng và đoạn văn thường, đồng thời giữ thông minh thuộc tính Heading (tiêu đề không bị rớt cuối trang). Có hộp thoại hỏi xóa ngắt trang thủ công hay không.',
    '• Xóa khoảng trắng thừa: Tự động gộp nhiều dấu cách liên tiếp thành 1, xóa dấu cách đầu/cuối đoạn, xóa khoảng trắng thừa trước dấu câu (, . ; : ! ?) và thu gọn dòng trống thừa. Áp dụng cả đầu trang, chân trang, hộp văn bản và chú thích.',
    '• Chuẩn hóa NĐ30: Đặt khổ A4, lề trên/dưới 2 cm, trái 3 cm, phải 1,5 cm; phông Times New Roman cỡ 13 hoặc 14; đoạn nội dung căn đều, thụt đầu dòng 1,27 cm, cách đoạn sau 6 pt, giãn dòng 1,15. Không đổi tiêu đề, bảng, danh sách, ký hiệu và công thức.',
    '',
    '2. NHÓM GEMINI AI TIẾNG VIỆT (Cần Internet & API Key cá nhân)',
    '• Bước 1 - Cấu hình Gemini: Nhấn "Lấy API key" tại Google AI Studio, dán key vào ô nhập, chọn mô hình (mặc định gemini-2.5-flash hoặc bấm "Tải danh sách model") rồi nhấn "Thử kết nối" -> "Lưu cấu hình".',
    '• Bước 2 - Soát lỗi vùng chọn / Soát lỗi toàn bài:',
    '  - Bôi đen một đoạn rồi bấm "Soát lỗi vùng chọn", hoặc bấm "Soát lỗi toàn bài" để kiểm tra toàn bộ văn bản chính (kể cả nội dung trong bảng).',
    '  - Trong khi chạy sẽ hiện thanh tiến độ và nút Dừng lại an toàn.',
    '  - Sau khi xong, bảng duyệt lỗi hiện ra: bạn xem ngữ cảnh, tick chọn các lỗi cần sửa (có thể nhấp đúp để tự sửa lại đề xuất) rồi bấm "Áp dụng".',
    '  - Sửa hàng loạt: các chỗ có cùng một lỗi trong bài được gom vào một dòng (cột "Số chỗ"); tick dòng đó là sửa tất cả cùng lúc.',
    '  - Bỏ qua từ: chọn một dòng rồi bấm "Bỏ qua từ này..." để luôn coi từ đó là đúng (tên riêng, từ địa phương, thuật ngữ). Bấm "Danh sách bỏ qua..." để thêm/xóa từ.',
    '',
    '3. AN TOÀN & PHÍM TẮT',
    '• Tiện ích KHÔNG tự động lưu tài liệu. Hãy kiểm tra lại bố cục/nội dung rồi nhấn Ctrl+S để lưu.',
    '• Nhấn Ctrl+Z để hoàn tác toàn bộ thao tác vừa thực hiện trong một bước.',
    '• Không chạy khi tài liệu đang bật Track Changes hoặc đang khóa bảo vệ (Protected / Read-only).',
    '• Mọi góp ý hoặc cần hỗ trợ cài đặt, vui lòng liên hệ: Phạm Bá Nhật Minh - SĐT/Zalo: 0935983240.'
) -join "`r`n")
$tabGuide.Controls.Add($guideBox)

$tabs.TabPages.Add($tabAbout)
$tabs.TabPages.Add($tabGuide)
$tabs.SelectedTab = if ($Tab -eq 'Guide') { $tabGuide } else { $tabAbout }

[void]$f.ShowDialog()
$f.Dispose()
