# WordFix Pro AI 2.3 - Gỡ cài đặt
# Tác giả: Phạm Bá Nhật Minh - THPT Đắk Mil, Tỉnh Lâm Đồng - SĐT: 0935983240

$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = [Text.Encoding]::UTF8 } catch { }

$root = Join-Path $env:LOCALAPPDATA 'WordFixPro'
$manifest = Join-Path $root 'install-path.txt'

try {
    if (Get-Process WINWORD -ErrorAction SilentlyContinue) {
        throw 'Vui lòng lưu tài liệu và đóng tất cả cửa sổ Word trước khi gỡ cài đặt.'
    }
    if (!(Test-Path -LiteralPath $manifest)) {
        Write-Host 'Không tìm thấy bản cài đặt WordFix Pro đã ghi nhận.' -ForegroundColor Yellow
        exit 0
    }
    $dest = (Get-Content -LiteralPath $manifest -Raw).Trim()
    if ([IO.Path]::GetFileName($dest) -ne 'WordFixPro.dotm') {
        throw 'Đường dẫn cài đặt không hợp lệ; không có tệp nào bị xóa.'
    }
    if (Test-Path -LiteralPath $dest) { Remove-Item -LiteralPath $dest -Force }
    Remove-Item -LiteralPath $manifest -Force

    $helpers = @(
        'SpellCheck.ps1', 'GeminiCommon.ps1', 'GeminiSettings.ps1', 'ReviewDialog.ps1', 'AboutDialog.ps1',
        'gemini.json', 'HUONG-DAN.txt', 'setup-error.log',
        'SpellCheck.ps1.previous', 'GeminiCommon.ps1.previous', 'GeminiSettings.ps1.previous',
        'ReviewDialog.ps1.previous', 'AboutDialog.ps1.previous'
    )
    foreach ($file in $helpers) {
        $helper = Join-Path $root $file
        if (Test-Path -LiteralPath $helper) { Remove-Item -LiteralPath $helper -Force }
    }
    $iconsDir = Join-Path $root 'icons'
    if (Test-Path -LiteralPath $iconsDir) { Remove-Item -LiteralPath $iconsDir -Recurse -Force }

    Write-Host 'Đã gỡ cài đặt WordFix Pro AI 2.3 thành công. Tài liệu và các bản sao lưu DOTM của bạn vẫn được giữ nguyên.' -ForegroundColor Green
    exit 0
} catch {
    Write-Host $_.Exception.Message -ForegroundColor Red
    exit 1
}
