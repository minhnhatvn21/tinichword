# WordFix Pro AI 2.3 - Đóng gói thành file Setup EXE độc lập
# Tác giả: Phạm Bá Nhật Minh - THPT Đắk Mil, Tỉnh Lâm Đồng - SĐT: 0935983240

$ErrorActionPreference = 'Stop'
$installerDir = $PSScriptRoot
$projectDir = Split-Path -Parent $installerDir
# ===== PHIEN BAN: nguon duy nhat la WFU_VERSION trong WordFixUpdate.bas =====
# Ban build tu dong ghi so phien ban nay vao bo cai (.exe), tieu de, Windows Apps va hop thoai trong Word.
$updBas = Join-Path $projectDir 'WordFixUpdate.bas'
$verMatch = [regex]::Match([IO.File]::ReadAllText($updBas), 'WFU_VERSION As String = "(\d+\.\d+\.\d+)"')
if (!$verMatch.Success) { throw "Không đọc được WFU_VERSION trong WordFixUpdate.bas (dạng \"2.3.1\")." }
$appVer = $verMatch.Groups[1].Value
"Phiên bản build: $appVer"

function Set-VersionText([string]$path, [string]$encodingName) {
    if (!(Test-Path -LiteralPath $path -PathType Leaf)) { return }
    $text = [IO.File]::ReadAllText($path)
    $new = [regex]::Replace($text, 'WordFix Pro AI \d+\.\d+(\.\d+)?', "WordFix Pro AI $appVer")
    $new = [regex]::Replace($new, 'public const string AppVersion = "[^"]*";', "public const string AppVersion = ""$appVer"";")
    $new = [regex]::Replace($new, 'Assembly(File)?Version\("[^"]*"\)', { param($m) 'Assembly' + $m.Groups[1].Value + 'Version("' + $appVer + '.0")' })
    if ($new -ne $text) {
        if ($encodingName -eq 'ascii') { $enc = [Text.Encoding]::ASCII } else { $enc = [Text.UTF8Encoding]::new($true) }
        [IO.File]::WriteAllText($path, $new, $enc)
    }
}
Set-VersionText (Join-Path $installerDir 'SetupWizard.cs') 'utf8bom'
Set-VersionText (Join-Path $projectDir 'Setup.ps1') 'utf8bom'
Set-VersionText (Join-Path $projectDir 'WordFixPro.bas') 'ascii'

$outExe = Join-Path $projectDir "WordFixPro_Setup_v$appVer.exe"

$csc = Join-Path ([Runtime.InteropServices.RuntimeEnvironment]::GetRuntimeDirectory()) 'csc.exe'
if (!(Test-Path -LiteralPath $csc -PathType Leaf)) {
    $csc = 'C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe'
}
if (!(Test-Path -LiteralPath $csc -PathType Leaf)) {
    throw "Không tìm thấy trình biên dịch .NET C# (csc.exe)."
}

# Đảm bảo mã nguồn C# có UTF-8 BOM để giữ chuẩn Unicode tiếng Việt
$csPath = Join-Path $installerDir 'SetupWizard.cs'
$csText = [IO.File]::ReadAllText($csPath, [Text.Encoding]::UTF8)
[IO.File]::WriteAllText($csPath, $csText, [Text.UTF8Encoding]::new($true))

$manifestPath = Join-Path $installerDir 'app.manifest'

# Bước 1: Dựng sẵn WordFixPro.dotm trên máy tác giả (cần Word + bật tạm "Trust access to the VBA project object model"
# trên MÁY NÀY). Nhờ vậy người dùng cuối cài đặt không phải bật quyền đó nữa.
$buildDir = Join-Path $installerDir 'build'
$prebuiltDotm = Join-Path $buildDir 'WordFixPro.dotm'
if (Test-Path -LiteralPath $prebuiltDotm) { Remove-Item -LiteralPath $prebuiltDotm -Force }
"Đang dựng WordFixPro.dotm bằng Microsoft Word..."
$psExe = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
& $psExe -NoProfile -STA -ExecutionPolicy Bypass -File (Join-Path $projectDir 'Setup.ps1') -BuildOnly -OutFile $prebuiltDotm
if ($LASTEXITCODE -ne 0 -or !(Test-Path -LiteralPath $prebuiltDotm -PathType Leaf)) {
    throw "Không dựng được WordFixPro.dotm (xem %LOCALAPPDATA%\WordFixPro\setup-error.log). Hãy đóng hết Word và bật tạm Trust access to VBA trên máy build."
}
$iconPath = Join-Path (Join-Path $projectDir 'icons') 'wordfix.ico'

$rootPayloads = @(
    'WordFixPro.bas', 'WordFixAI.bas', 'Ribbon.xml', 'WFPProgressForm.vba', 'WFPSettingsForm.vba', 'WFPReviewForm.vba', 'WFPTemplateForm.vba', 'WFPUnitForm.vba', 'WordFixTemplates.bas', 'WordFixUpdate.bas', 'mau-van-ban.txt',
    'GeminiCommon.ps1', 'GeminiSettings.ps1', 'SpellCheck.ps1',
    'ReviewDialog.ps1', 'AboutDialog.ps1',
    'Setup.ps1', 'Uninstall.ps1', 'HUONG-DAN.txt'
)
$iconPayloads = @(
    'table_fix.png', 'deep_fix.png', 'clean_space.png',
    'ai_selection.png', 'ai_document.png', 'gemini_config.png',
    'help_guide.png', 'author_info.png', 'nd30_format.png', 'templates.png', 'unit_info.png', 'wordfix_logo.png', 'wordfix.ico'
)

$argsList = New-Object 'System.Collections.Generic.List[string]'
$argsList.Add('/nologo')
$argsList.Add('/target:winexe')
$argsList.Add('/platform:anycpu')
$argsList.Add('/optimize+')
$argsList.Add('/utf8output')
$argsList.Add("/out:$outExe")
$argsList.Add("/win32icon:$iconPath")
$argsList.Add("/win32manifest:$manifestPath")
$argsList.Add('/reference:System.dll')
$argsList.Add('/reference:System.Drawing.dll')
$argsList.Add('/reference:System.Windows.Forms.dll')

foreach ($f in $rootPayloads) {
    $full = Join-Path $projectDir $f
    if (!(Test-Path -LiteralPath $full -PathType Leaf)) { throw "Thiếu tệp đóng gói: $full" }
    $argsList.Add("/resource:$full,$f")
}
$argsList.Add("/resource:$prebuiltDotm,WordFixPro.dotm")
foreach ($ic in $iconPayloads) {
    $full = Join-Path (Join-Path $projectDir 'icons') $ic
    if (!(Test-Path -LiteralPath $full -PathType Leaf)) { throw "Thiếu biểu tượng đóng gói: $full" }
    $argsList.Add("/resource:$full,icons.$ic")
}

$argsList.Add($csPath)

$rsp = Join-Path $installerDir 'build.rsp'
$rspLines = $argsList | ForEach-Object {
    if ($_ -match '\s') { '"' + $_ + '"' } else { $_ }
}
[IO.File]::WriteAllLines($rsp, [string[]]$rspLines, [Text.UTF8Encoding]::new($true))

try {
    $out = & $csc "@$rsp" 2>&1
    if ($LASTEXITCODE -ne 0) {
        throw ("Lỗi biên dịch csc.exe (exit $LASTEXITCODE):`r`n" + ($out -join "`r`n"))
    }
} finally {
    if (Test-Path -LiteralPath $rsp) { Remove-Item -LiteralPath $rsp -Force }
}

$fi = Get-Item -LiteralPath $outExe
"Đóng gói thành công: $($fi.FullName) ($($fi.Length) bytes)"
""
"Khi phát hành: tạo GitHub Release với tag v$appVer và đính kèm tệp $($fi.Name)."
"Lần build sau nhớ tăng WFU_VERSION trong WordFixUpdate.bas trước (VD $appVer -> phiên bản kế tiếp)."
