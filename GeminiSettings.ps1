# WordFix Pro AI 2.3 - Cấu hình Google Gemini AI
# Tác giả: Phạm Bá Nhật Minh - THPT Đắk Mil, Tỉnh Lâm Đồng - SĐT: 0935983240

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'GeminiCommon.ps1')

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[Windows.Forms.Application]::EnableVisualStyles()

$f = New-Object Windows.Forms.Form
$f.Text = 'WordFix Pro AI 2.3 - Cấu hình Gemini'
$f.ClientSize = New-Object Drawing.Size(640, 505)
$f.StartPosition = 'CenterScreen'
$f.FormBorderStyle = 'FixedDialog'
$f.MaximizeBox = $false
$f.MinimizeBox = $false
$f.AutoScaleMode = 'Dpi'
$f.BackColor = [Drawing.Color]::White
$f.Font = New-Object Drawing.Font('Segoe UI', 9.5)
Set-WordFixFormIcon $f

$null = Add-WordFixFooter $f
$null = Add-WordFixBanner $f 'Cấu hình Google Gemini AI' 'Kết nối API Key cá nhân để soát lỗi chính tả và ngữ cảnh tiếng Việt' 'gemini_config.png' '#B45309' '#D97706'

$body = New-Object Windows.Forms.Panel
$body.Dock = 'Fill'
$body.Padding = New-Object Windows.Forms.Padding(22, 16, 22, 12)
$body.BackColor = [Drawing.Color]::White
$f.Controls.Add($body)
$body.BringToFront()

function Add-Lbl([string]$text, [int]$x, [int]$y, [int]$w, [int]$h, [bool]$bold = $false, $color = $null) {
    $c = New-Object Windows.Forms.Label
    $c.Text = $text
    $c.UseMnemonic = $false
    $c.SetBounds($x, $y, $w, $h)
    if ($bold) { $c.Font = New-Object Drawing.Font('Segoe UI', 9.5, [Drawing.FontStyle]::Bold) }
    if ($color) { $c.ForeColor = $color }
    $body.Controls.Add($c)
    return $c
}

function Add-Btn([string]$text, [int]$x, [int]$y, [int]$w, [int]$h = 36, [string]$bgHex = '', [string]$fgHex = '') {
    $b = New-Object Windows.Forms.Button
    $b.Text = $text
    $b.SetBounds($x, $y, $w, $h)
    $b.FlatStyle = 'Flat'
    $b.Cursor = 'Hand'
    if ($bgHex) {
        $b.BackColor = [Drawing.ColorTranslator]::FromHtml($bgHex)
        $b.ForeColor = if ($fgHex) { [Drawing.ColorTranslator]::FromHtml($fgHex) } else { [Drawing.Color]::White }
        $b.FlatAppearance.BorderSize = 0
        $b.Font = New-Object Drawing.Font('Segoe UI', 9.5, [Drawing.FontStyle]::Bold)
    } else {
        $b.BackColor = [Drawing.ColorTranslator]::FromHtml('#F8FAFC')
        $b.ForeColor = [Drawing.ColorTranslator]::FromHtml('#1E293B')
        $b.FlatAppearance.BorderColor = [Drawing.ColorTranslator]::FromHtml('#CBD5E1')
    }
    $body.Controls.Add($b)
    return $b
}

$null = Add-Lbl '1. Google Gemini API Key (được mã hóa DPAPI theo tài khoản Windows):' 22 14 596 22 $true ([Drawing.ColorTranslator]::FromHtml('#0F172A'))
$keyBox = New-Object Windows.Forms.TextBox
$keyBox.SetBounds(22, 40, 504, 28)
$keyBox.UseSystemPasswordChar = $true
$body.Controls.Add($keyBox)

$toggleKeyBtn = Add-Btn 'Hiện' 534 38 84 30
$toggleKeyBtn.Add_Click({
    $keyBox.UseSystemPasswordChar = -not $keyBox.UseSystemPasswordChar
    $toggleKeyBtn.Text = if ($keyBox.UseSystemPasswordChar) { 'Hiện' } else { 'Ẩn' }
})

$null = Add-Lbl '2. Mô hình Gemini sử dụng (chọn sẵn hoặc tải danh sách khả dụng từ API):' 22 82 596 22 $true ([Drawing.ColorTranslator]::FromHtml('#0F172A'))
$modelBox = New-Object Windows.Forms.ComboBox
$modelBox.SetBounds(22, 108, 434, 28)
$modelBox.DropDownStyle = 'DropDown'
foreach ($m in $SuggestedGeminiModels) { [void]$modelBox.Items.Add($m) }
$modelBox.Text = $DefaultGeminiModel
$body.Controls.Add($modelBox)

$loadModelsBtn = Add-Btn 'Tải danh sách model' 464 106 154 30 '#EFF6FF' '#1D4ED8'
$loadModelsBtn.FlatAppearance.BorderSize = 1
$loadModelsBtn.FlatAppearance.BorderColor = [Drawing.ColorTranslator]::FromHtml('#93C5FD')

$notePanel = New-Object Windows.Forms.Panel
$notePanel.SetBounds(22, 148, 596, 82)
$notePanel.BackColor = [Drawing.ColorTranslator]::FromHtml('#FFFBEB')
$notePanel.BorderStyle = 'FixedSingle'
$body.Controls.Add($notePanel)

$noteLbl = New-Object Windows.Forms.Label
$noteLbl.UseMnemonic = $false
$noteLbl.Text = "Lưu ý bảo mật & riêng tư:`r`n• Không chia sẻ API key hoặc thư mục cấu hình %LOCALAPPDATA%\WordFixPro.`r`n• Khi soát lỗi, đoạn văn bản sẽ gửi qua Internet tới Google Gemini (tránh dữ liệu mật trên gói miễn phí)."
$noteLbl.SetBounds(10, 7, 574, 68)
$noteLbl.ForeColor = [Drawing.ColorTranslator]::FromHtml('#92400E')
$noteLbl.Font = New-Object Drawing.Font('Segoe UI', 8.8)
$notePanel.Controls.Add($noteLbl)

$null = Add-Lbl 'Trạng thái kết nối:' 22 242 200 20 $true ([Drawing.ColorTranslator]::FromHtml('#334155'))
$statusBox = New-Object Windows.Forms.TextBox
$statusBox.SetBounds(22, 266, 596, 68)
$statusBox.Multiline = $true
$statusBox.ReadOnly = $true
$statusBox.ScrollBars = 'Vertical'
$statusBox.BackColor = [Drawing.ColorTranslator]::FromHtml('#F8FAFC')
$statusBox.ForeColor = [Drawing.ColorTranslator]::FromHtml('#1E3A8A')
$statusBox.BorderStyle = 'FixedSingle'
$body.Controls.Add($statusBox)

function Set-Status([string]$msg, [string]$kind = 'info') {
    $statusBox.Text = $msg
    $statusBox.ForeColor = switch ($kind) {
        'ok'    { [Drawing.ColorTranslator]::FromHtml('#15803D') }
        'err'   { [Drawing.ColorTranslator]::FromHtml('#B91C1C') }
        default { [Drawing.ColorTranslator]::FromHtml('#1E3A8A') }
    }
}

try {
    $saved = Read-GeminiConfig
    if (-not $modelBox.Items.Contains($saved.model)) { [void]$modelBox.Items.Insert(0, $saved.model) }
    $modelBox.Text = $saved.model
    Set-Status 'Đã có API key lưu an toàn trên máy. Để trống ô API Key nếu bạn chỉ muốn đổi mô hình hoặc thử kết nối.' 'info'
} catch {
    Set-Status 'Chưa cấu hình API key. Nhấn "Lấy API key" để tạo khóa miễn phí tại Google AI Studio rồi dán vào ô trên.' 'info'
}

function Get-CurrentInputKey {
    if ($keyBox.Text.Trim().Length -gt 0) { return $keyBox.Text.Trim() }
    return (Get-GeminiKey (Read-GeminiConfig))
}

$openBtn  = Add-Btn 'Lấy API key' 22 348 114 36
$testBtn  = Add-Btn 'Thử kết nối' 144 348 122 36 '#0284C7'
$saveBtn  = Add-Btn 'Lưu cấu hình' 274 348 134 36 '#16A34A'
$clearBtn = Add-Btn 'Xóa key' 416 348 100 36 '#DC2626'
$closeBtn = Add-Btn 'Đóng' 524 348 94 36

$f.CancelButton = $closeBtn
$openBtn.Add_Click({ Start-Process 'https://aistudio.google.com/apikey' })
$closeBtn.Add_Click({ $f.Close() })

$loadModelsBtn.Add_Click({
    try {
        $f.UseWaitCursor = $true; $loadModelsBtn.Enabled = $false; $f.Refresh()
        $k = Get-CurrentInputKey
        $models = @(Get-GeminiModels $k)
        if ($models.Count -eq 0) { throw 'Không tìm thấy model Gemini hỗ trợ generateContent cho key này.' }
        $current = $modelBox.Text.Trim()
        $modelBox.Items.Clear()
        foreach ($m in $models) { [void]$modelBox.Items.Add($m) }
        if ($current -and $modelBox.Items.Contains($current)) {
            $modelBox.Text = $current
        } elseif ($modelBox.Items.Contains($DefaultGeminiModel)) {
            $modelBox.Text = $DefaultGeminiModel
        } else {
            $modelBox.SelectedIndex = 0
        }
        Set-Status "Đã tải thành công $($models.Count) mô hình Gemini khả dụng cho API key của bạn." 'ok'
    } catch {
        Set-Status $_.Exception.Message 'err'
    } finally {
        $loadModelsBtn.Enabled = $true; $f.UseWaitCursor = $false
    }
})

$clearBtn.Add_Click({
    if ([Windows.Forms.MessageBox]::Show('Bạn có chắc muốn xóa API key đã lưu trên máy này?', 'WordFix Pro AI', 'YesNo', 'Question') -eq 'Yes') {
        Remove-Item -LiteralPath $GeminiConfig -Force -ErrorAction SilentlyContinue
        $keyBox.Clear()
        Set-Status 'Đã xóa API key khỏi máy (key trên Google AI Studio không bị ảnh hưởng).' 'info'
    }
})

$testBtn.Add_Click({
    try {
        $f.UseWaitCursor = $true; $testBtn.Enabled = $false; $f.Refresh()
        Set-Status 'Đang gửi yêu cầu kiểm tra kết nối tới Google Gemini...' 'info'
        $f.Refresh()
        $k = Get-CurrentInputKey
        $m = $modelBox.Text.Trim()
        $payload = @{
            contents = @(@{ role = 'user'; parts = @(@{ text = 'Return JSON with ok set to true. This is a connection test.' }) })
            generationConfig = @{
                responseMimeType = 'application/json'
                responseJsonSchema = @{
                    type = 'object'
                    properties = @{ ok = @{ type = 'boolean' } }
                    required = @('ok')
                }
                maxOutputTokens = 2048
            }
        }
        $r = Invoke-Gemini $m $k $payload 0
        $parsed = (Get-GeminiText $r) | ConvertFrom-Json
        if ($parsed.ok -ne $true) { throw 'Phản hồi kiểm tra từ Gemini không đúng định dạng.' }
        Set-Status "Kết nối thành công với mô hình [$m]! Hãy nhấn 'Lưu cấu hình' để sử dụng." 'ok'
    } catch {
        Set-Status $_.Exception.Message 'err'
    } finally {
        $testBtn.Enabled = $true; $f.UseWaitCursor = $false
    }
})

$saveBtn.Add_Click({
    try {
        $m = $modelBox.Text.Trim()
        $k = Get-CurrentInputKey
        Save-GeminiConfig $m $k
        $keyBox.Clear()
        Set-Status "Đã lưu cấu hình thành công (Model: $m)." 'ok'
        [void][Windows.Forms.MessageBox]::Show("Đã lưu cấu hình Gemini thành công!`r`nMô hình đang chọn: $m", 'WordFix Pro AI', 'OK', 'Information')
        $f.Close()
    } catch {
        Set-Status $_.Exception.Message 'err'
    }
})

[void]$f.ShowDialog()
$f.Dispose()
