# WordFix Pro AI - Trình cài đặt (Windows PowerShell 5.1)
# Tác giả: Phạm Bá Nhật Minh - THPT Đắk Mil, Tỉnh Lâm Đồng - SĐT: 0935983240
#
# Cách dùng:
#   Setup.ps1                         Cài đặt cho người dùng. Nếu có sẵn WordFixPro.dotm dựng trước cạnh script
#                                     thì KHÔNG cần bật "Trust access to the VBA project object model".
#   Setup.ps1 -BuildOnly -OutFile X   (Dành cho tác giả) Dựng WordFixPro.dotm hoàn chỉnh ra tệp X để đóng gói.

param(
    [switch]$BuildOnly,
    [string]$OutFile,
    [switch]$CloseWord      # Tự đóng Microsoft Word nếu đang chạy (người dùng đã đồng ý trong trình cài đặt)
)

function Get-ComMember($obj, [string]$member) {
    if ($null -eq $obj) { throw "Đối tượng COM bị rỗng trước khi đọc $member." }
    try {
        $value = $obj.$member
        if ($null -ne $value) { return ,$value }
    } catch { }
    $value = $obj.GetType().InvokeMember($member, [Reflection.BindingFlags]::GetProperty, $null, $obj, $null)
    if ($null -eq $value) { throw "Thuộc tính COM $member trả về rỗng." }
    return ,$value
}

function Import-VbaModule($components, [string]$path) {
    if (!(Test-Path -LiteralPath $path -PathType Leaf)) { throw "Thiếu tệp module VBA: $path" }
    $value = $components.GetType().InvokeMember('Import', [Reflection.BindingFlags]::InvokeMethod, $null, $components, [object[]]@($path))
    if ($null -eq $value) { throw "Không thể nạp module VBA: $path" }
    return ,$value
}

function Add-VbaForm($components, [string]$formName, [string]$path) {
    if (!(Test-Path -LiteralPath $path -PathType Leaf)) { throw "Thiếu tệp giao diện VBA: $path" }
    $code = [IO.File]::ReadAllText($path)
    $flags = [Reflection.BindingFlags]
    $comp = $components.GetType().InvokeMember('Add', $flags::InvokeMethod, $null, $components, [object[]]@(3))
    if ($null -eq $comp) { throw "Không tạo được UserForm $formName" }
    [void]$comp.GetType().InvokeMember('Name', $flags::SetProperty, $null, $comp, [object[]]@($formName))
    $cm = $comp.GetType().InvokeMember('CodeModule', $flags::GetProperty, $null, $comp, $null)
    $n = [int]$cm.GetType().InvokeMember('CountOfLines', $flags::GetProperty, $null, $cm, $null)
    if ($n -gt 0) { [void]$cm.GetType().InvokeMember('DeleteLines', $flags::InvokeMethod, $null, $cm, [object[]]@(1, $n)) }
    [void]$cm.GetType().InvokeMember('AddFromString', $flags::InvokeMethod, $null, $cm, [object[]]@($code))
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($cm)
    return ,$comp
}

function Set-DocProperty($document, [string]$propName, [string]$val) {
    try {
        $props = $document.BuiltInDocumentProperties
        $item = $props.GetType().InvokeMember('Item', [Reflection.BindingFlags]::GetProperty, $null, $props, [object[]]@($propName))
        $item.GetType().InvokeMember('Value', [Reflection.BindingFlags]::SetProperty, $null, $item, [object[]]@($val))
    } catch { }
}

function Add-ZipBytes($zip, [string]$path, [byte[]]$bytes) {
    $entry = $zip.GetEntry($path)
    if ($entry) { $entry.Delete() }
    $entry = $zip.CreateEntry($path)
    $s = $entry.Open()
    try { $s.Write($bytes, 0, $bytes.Length) } finally { $s.Dispose() }
}

function Add-ZipText($zip, [string]$path, [string]$text) {
    Add-ZipBytes $zip $path ([Text.UTF8Encoding]::new($false).GetBytes($text))
}

function Read-ZipText($zip, [string]$path) {
    $entry = $zip.GetEntry($path)
    if (!$entry) { throw "Thiếu thành phần trong gói DOTM: $path" }
    $reader = [IO.StreamReader]::new($entry.Open())
    try { return $reader.ReadToEnd() } finally { $reader.Dispose() }
}

# Đóng tài liệu / thoát Word qua COM không lưu. Tùy máy, PowerShell 5.1 có thể gắn kiểu Interop (PIA)
# khiến Close(0)/Quit(0) đòi tham số [ref]; vì vậy thử lần lượt nhiều cách gọi.
function Invoke-ComMethodSafe($obj, [string]$method) {
    $errs = @()
    try { [void]$obj.GetType().InvokeMember($method, [Reflection.BindingFlags]::InvokeMethod, $null, $obj, [object[]]@(0)); return } catch { $errs += $_.Exception.Message }
    try { $v = 0; [void]$obj.$method([ref]$v); return } catch { $errs += $_.Exception.Message }
    try { [void]$obj.$method(); return } catch { $errs += $_.Exception.Message }
    throw ("Không gọi được $method qua COM: " + ($errs -join ' | '))
}

function Close-WordDocSafe($document) {
    try { $document.Saved = $true } catch { }
    Invoke-ComMethodSafe $document 'Close'
}

function Quit-WordSafe($app) {
    try { $app.NormalTemplate.Saved = $true } catch { }
    Invoke-ComMethodSafe $app 'Quit'
}

function Get-WordStartupPath($word) {
    $p = $null
    if ($word) {
        try { $p = [string]$word.Options.DefaultFilePath(8) } catch {
            try { $p = [string]$word.Options.get_DefaultFilePath(8) } catch { }
        }
    }
    if ([string]::IsNullOrWhiteSpace($p)) {
        foreach ($ver in @('16.0', '15.0', '14.0')) {
            try {
                $v = (Get-ItemProperty -LiteralPath "HKCU:\Software\Microsoft\Office\$ver\Word\Options" -Name 'STARTUP-PATH' -ErrorAction Stop).'STARTUP-PATH'
                if (-not [string]::IsNullOrWhiteSpace($v)) { $p = [Environment]::ExpandEnvironmentVariables($v); break }
            } catch { }
        }
    }
    if ([string]::IsNullOrWhiteSpace($p)) { $p = Join-Path $env:APPDATA 'Microsoft\Word\STARTUP' }
    return $p.TrimEnd('\')
}

function Build-WordFixDotm([string]$targetFile) {
    $script:stage = 'Khởi động Microsoft Word COM'
    Write-Host "-> $script:stage..."
    try { $script:word = New-Object -ComObject Word.Application } catch {
        throw 'Cần có Microsoft Word bản desktop trên Windows (Microsoft 365 / Word 2024 / 2021 / 2019 / 2016).'
    }
    $script:word.Visible = $false
    $script:word.DisplayAlerts = 0
    $script:startup = Get-WordStartupPath $script:word

    $script:stage = 'Tạo tệp mẫu Word tạm thời'
    $script:doc = $script:word.Documents.Add()
    $doc = $script:doc
    Set-DocProperty $doc 'Title' $AppTitle
    Set-DocProperty $doc 'Subject' 'Tiện ích sửa phân trang, dọn khoảng trắng & soát lỗi tiếng Việt Gemini AI'
    Set-DocProperty $doc 'Author' 'Phạm Bá Nhật Minh'
    Set-DocProperty $doc 'Company' 'THPT Đắk Mil, Tỉnh Lâm Đồng'
    Set-DocProperty $doc 'Comments' 'Tác giả: Phạm Bá Nhật Minh | THPT Đắk Mil, Tỉnh Lâm Đồng | SĐT: 0935983240'

    $script:stage = 'Truy cập VBProject của tài liệu'
    Write-Host "-> $script:stage..."
    try {
        $project = Get-ComMember $doc 'VBProject'
    } catch {
        throw ('Không truy cập được VBProject. Hãy vào Word > File > Options > Trust Center > Trust Center Settings > Macro Settings > tạm bật "Trust access to the VBA project object model", sau đó chạy lại. Chi tiết COM: ' + $_.Exception.Message)
    }

    $script:stage = 'Truy cập VBComponents'
    $components = Get-ComMember $project 'VBComponents'

    $script:stage = 'Nạp module WordFixPro.bas'
    Write-Host "-> $script:stage..."
    $component = Import-VbaModule $components (Join-Path $PSScriptRoot 'WordFixPro.bas')

    $script:stage = 'Nạp module WordFixAI.bas'
    Write-Host "-> $script:stage..."
    $aiComponent = Import-VbaModule $components (Join-Path $PSScriptRoot 'WordFixAI.bas')

    $script:stage = 'Nạp module WordFixTemplates.bas'
    Write-Host "-> $script:stage..."
    $tplComponent = Import-VbaModule $components (Join-Path $PSScriptRoot 'WordFixTemplates.bas')

    $script:stage = 'Nạp module WordFixUpdate.bas'
    Write-Host "-> $script:stage..."
    $updComponent = Import-VbaModule $components (Join-Path $PSScriptRoot 'WordFixUpdate.bas')

    $formObjs = @()
    foreach ($formName in @('WFPProgressForm', 'WFPSettingsForm', 'WFPReviewForm', 'WFPTemplateForm', 'WFPUnitForm')) {
        $script:stage = "Tạo giao diện $formName"
        Write-Host "-> $script:stage..."
        $formObjs += Add-VbaForm $components $formName (Join-Path $PSScriptRoot ($formName + '.vba'))
    }

    $script:stage = 'Lưu tệp WordFixPro.dotm'
    Write-Host "-> $script:stage..."
    $doc.SaveAs2($targetFile, 15)
    foreach ($obj in (@($formObjs) + @($updComponent, $tplComponent, $aiComponent, $component, $components, $project))) {
        if ($obj -and [Runtime.InteropServices.Marshal]::IsComObject($obj)) {
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($obj)
        }
    }

    $script:stage = 'Đóng Word COM tạm thời'
    Close-WordDocSafe $doc; [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($doc); $script:doc = $null
    Quit-WordSafe $script:word; [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($script:word); $script:word = $null
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()

    $tempFile = $targetFile
    $script:stage = 'Nhúng giao diện Ribbon & biểu tượng vào DOTM'
    Write-Host "-> $stage..."
    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem

    $iconMap = [ordered]@{
        'imgTableFix'     = 'table_fix.png'
        'imgDeepFix'      = 'deep_fix.png'
        'imgCleanSpace'   = 'clean_space.png'
        'imgAISelection'  = 'ai_selection.png'
        'imgAIDocument'   = 'ai_document.png'
        'imgGeminiConfig' = 'gemini_config.png'
        'imgHelpGuide'    = 'help_guide.png'
        'imgAuthorInfo'   = 'author_info.png'
    'imgND30'         = 'nd30_format.png'
    'imgTemplates'    = 'templates.png'
    'imgUnitInfo'     = 'unit_info.png'
    }

    $zip = [IO.Compression.ZipFile]::Open($tempFile, [IO.Compression.ZipArchiveMode]::Update)
    try {
        if (!$zip.GetEntry('word/vbaProject.bin')) { throw 'Word chưa lưu được dự án VBA vào tệp DOTM.' }

        [xml]$rels = Read-ZipText $zip '_rels/.rels'
        $relsNs = 'http://schemas.openxmlformats.org/package/2006/relationships'
        $existingRel = $rels.DocumentElement.ChildNodes | Where-Object { $_.GetAttribute('Id') -eq 'rIdWordFixProRibbon' }
        if (-not $existingRel) {
            $rel = $rels.CreateElement('Relationship', $relsNs)
            $rel.SetAttribute('Id', 'rIdWordFixProRibbon')
            $rel.SetAttribute('Type', 'http://schemas.microsoft.com/office/2006/relationships/ui/extensibility')
            $rel.SetAttribute('Target', 'customUI/customUI.xml')
            [void]$rels.DocumentElement.AppendChild($rel)
            Add-ZipText $zip '_rels/.rels' $rels.OuterXml
        }

        Add-ZipText $zip 'customUI/customUI.xml' ([IO.File]::ReadAllText((Join-Path $PSScriptRoot 'Ribbon.xml'), [Text.Encoding]::UTF8))

        # Tạo customUI/_rels/customUI.xml.rels và nhúng các file PNG biểu tượng
        $uiRelsDoc = New-Object System.Xml.XmlDocument
        $decl = $uiRelsDoc.CreateXmlDeclaration('1.0', 'UTF-8', $null)
        [void]$uiRelsDoc.AppendChild($decl)
        $uiRelsRoot = $uiRelsDoc.CreateElement('Relationships', $relsNs)
        [void]$uiRelsDoc.AppendChild($uiRelsRoot)

        $iconsSrcDir = Join-Path $PSScriptRoot 'icons'
        foreach ($imgId in $iconMap.Keys) {
            $fileName = $iconMap[$imgId]
            $imgFile = Join-Path $iconsSrcDir $fileName
            if (!(Test-Path -LiteralPath $imgFile -PathType Leaf)) { throw "Thiếu biểu tượng Ribbon: $imgFile" }
            Add-ZipBytes $zip ("customUI/images/$fileName") ([IO.File]::ReadAllBytes($imgFile))
            $imgRel = $uiRelsDoc.CreateElement('Relationship', $relsNs)
            $imgRel.SetAttribute('Id', $imgId)
            $imgRel.SetAttribute('Type', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image')
            $imgRel.SetAttribute('Target', "images/$fileName")
            [void]$uiRelsRoot.AppendChild($imgRel)
        }
        Add-ZipText $zip 'customUI/_rels/customUI.xml.rels' $uiRelsDoc.OuterXml

        [xml]$ct = Read-ZipText $zip '[Content_Types].xml'
        $ctNs = 'http://schemas.openxmlformats.org/package/2006/content-types'
        $hasPng = $ct.DocumentElement.ChildNodes | Where-Object { $_.LocalName -eq 'Default' -and $_.GetAttribute('Extension') -ieq 'png' }
        if (-not $hasPng) {
            $defPng = $ct.CreateElement('Default', $ctNs)
            $defPng.SetAttribute('Extension', 'png')
            $defPng.SetAttribute('ContentType', 'image/png')
            [void]$ct.DocumentElement.AppendChild($defPng)
        }
        $hasUiCt = $ct.DocumentElement.ChildNodes | Where-Object { $_.LocalName -eq 'Override' -and $_.GetAttribute('PartName') -eq '/customUI/customUI.xml' }
        if (-not $hasUiCt) {
            $part = $ct.CreateElement('Override', $ctNs)
            $part.SetAttribute('PartName', '/customUI/customUI.xml')
            $part.SetAttribute('ContentType', 'application/xml')
            [void]$ct.DocumentElement.AppendChild($part)
        }
        Add-ZipText $zip '[Content_Types].xml' $ct.OuterXml
    } finally {
        $zip.Dispose()
    }
}

# Đóng Word: gửi lệnh đóng cửa sổ trước (Word tự hỏi lưu tài liệu), hết thời gian chờ mới buộc tắt.
# Tiến trình Word chạy ngầm không có cửa sổ (thường do COM bị treo) thì tắt ngay.
function Close-WordProcesses([int]$TimeoutSec = 60) {
    $procs = @(Get-Process WINWORD -ErrorAction SilentlyContinue)
    if ($procs.Count -eq 0) { return }
    Write-Host "-> Đang đóng Microsoft Word ($($procs.Count) tiến trình). Nếu Word hỏi lưu tài liệu, hãy chọn Save hoặc Don't Save..."
    $deadline = (Get-Date).AddSeconds($TimeoutSec)
    do {
        foreach ($p in @(Get-Process WINWORD -ErrorAction SilentlyContinue)) {
            try {
                if ($p.MainWindowHandle -eq [IntPtr]::Zero) {
                    Stop-Process -Id $p.Id -Force -ErrorAction SilentlyContinue
                } else {
                    [void]$p.CloseMainWindow()
                }
            } catch { }
        }
        Start-Sleep -Seconds 2
    } while ((Get-Date) -lt $deadline -and @(Get-Process WINWORD -ErrorAction SilentlyContinue).Count -gt 0)

    $left = @(Get-Process WINWORD -ErrorAction SilentlyContinue)
    if ($left.Count -gt 0) {
        Write-Host '-> Word không phản hồi, đang buộc tắt tiến trình WINWORD...'
        $left | Stop-Process -Force -ErrorAction SilentlyContinue
        Start-Sleep -Seconds 2
    }
    if (@(Get-Process WINWORD -ErrorAction SilentlyContinue).Count -gt 0) {
        throw 'Không thể đóng Microsoft Word. Hãy đóng Word thủ công (hoặc tắt WINWORD trong Task Manager) rồi chạy lại.'
    }
}

function Test-DotmPackage([string]$file) {
    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $z = [IO.Compression.ZipFile]::OpenRead($file)
    try {
        foreach ($part in @('word/vbaProject.bin', 'customUI/customUI.xml')) {
            if (-not $z.GetEntry($part)) { throw "Tệp WordFixPro.dotm dựng sẵn bị thiếu thành phần $part. Hãy chạy lại installer\BuildSetup.ps1." }
        }
    } finally { $z.Dispose() }
}

$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = [Text.Encoding]::UTF8 } catch { }

$AppTitle = 'WordFix Pro AI 2.3'
$root = Join-Path $env:LOCALAPPDATA 'WordFixPro'
$manifest = Join-Path $root 'install-path.txt'
$name = 'WordFixPro.dotm'
$work = Join-Path ([IO.Path]::GetTempPath()) ('WordFixPro-' + [Guid]::NewGuid().ToString('N'))
$word = $null; $doc = $null; $startup = $null; $exitCode = 0
$stage = 'Khởi tạo'

try {
    if ($BuildOnly) {
        if ([string]::IsNullOrWhiteSpace($OutFile)) { throw 'Thiếu tham số -OutFile cho chế độ -BuildOnly.' }
        Close-WordProcesses 60
        New-Item -ItemType Directory -Path $work -Force | Out-Null
        $tmp = Join-Path $work $name
        Build-WordFixDotm $tmp
        Test-DotmPackage $tmp
        $outDir = Split-Path -Parent ([IO.Path]::GetFullPath($OutFile))
        New-Item -ItemType Directory -Path $outDir -Force | Out-Null
        Copy-Item -LiteralPath $tmp -Destination $OutFile -Force
        Write-Host "Đã dựng: $OutFile"
        exit 0
    }

    Write-Host '================================================================' -ForegroundColor Cyan
    Write-Host "  $AppTitle - Trình cài đặt tiện ích Microsoft Word" -ForegroundColor Cyan
    Write-Host '  Tác giả: Phạm Bá Nhật Minh | THPT Đắk Mil, Tỉnh Lâm Đồng' -ForegroundColor Gray
    Write-Host '  SĐT / Zalo hỗ trợ: 0935983240' -ForegroundColor Gray
    Write-Host '================================================================' -ForegroundColor Cyan
    Write-Host ''

    if (Get-Process WINWORD -ErrorAction SilentlyContinue) {
        $stage = 'Đóng Microsoft Word'
        $doClose = [bool]$CloseWord
        if (-not $doClose -and -not [Console]::IsOutputRedirected -and -not [Console]::IsInputRedirected) {
            $ans = Read-Host 'Microsoft Word đang mở. Tự động đóng Word để cài đặt? (Word sẽ hỏi lưu tài liệu chưa lưu) [Y/N]'
            $doClose = ($ans -match '^\s*[YyCc]')
        }
        if (-not $doClose) { throw 'Vui lòng lưu tài liệu và đóng TẤT CẢ cửa sổ Microsoft Word rồi chạy lại Setup.cmd.' }
        Close-WordProcesses 60
    }

    New-Item -ItemType Directory -Path $work, $root -Force | Out-Null
    $oldLog = Join-Path $root 'setup-error.log'
    if (Test-Path -LiteralPath $oldLog) { Remove-Item -LiteralPath $oldLog -Force -ErrorAction SilentlyContinue }
    $tempFile = Join-Path $work $name

    $prebuilt = Join-Path $PSScriptRoot $name
    if (Test-Path -LiteralPath $prebuilt -PathType Leaf) {
        $stage = 'Kiểm tra gói WordFixPro.dotm dựng sẵn'
        Write-Host "-> $stage (không cần bật Trust access to VBA)..."
        Test-DotmPackage $prebuilt
        Copy-Item -LiteralPath $prebuilt -Destination $tempFile -Force
        $stage = 'Xác định thư mục Startup của Word'
        Write-Host "-> $stage..."
        $startup = Get-WordStartupPath $null
    } else {
        Build-WordFixDotm $tempFile
    }
    if ([string]::IsNullOrWhiteSpace($startup)) { throw 'Không xác định được thư mục Startup của Word.' }

    for ($i = 0; $i -lt 10 -and (Get-Process WINWORD -ErrorAction SilentlyContinue); $i++) { Start-Sleep -Milliseconds 500 }
    if (Get-Process WINWORD -ErrorAction SilentlyContinue) { throw 'Tiến trình Word vẫn đang chạy. Hãy đóng hẳn rồi chạy lại.' }

    $stage = 'Cài đặt template và các tệp trợ giúp'
    Write-Host "-> $stage..."
    New-Item -ItemType Directory -Path $startup -Force | Out-Null
    $dest = Join-Path $startup $name
    $old = $null
    if (Test-Path -LiteralPath $manifest) { $old = (Get-Content -LiteralPath $manifest -Raw).Trim() }
    if (Test-Path -LiteralPath $dest) {
        Copy-Item -LiteralPath $dest -Destination (Join-Path $root ('backup-' + (Get-Date -Format 'yyyyMMdd-HHmmss') + '.dotm')) -Force
    }

    foreach ($file in @('SpellCheck.ps1', 'GeminiCommon.ps1', 'GeminiSettings.ps1', 'ReviewDialog.ps1', 'AboutDialog.ps1', 'HUONG-DAN.txt', 'mau-van-ban.txt')) {
        $target = Join-Path $root $file
        if (Test-Path -LiteralPath $target) { Copy-Item -LiteralPath $target -Destination ($target + '.previous') -Force }
        Copy-Item -LiteralPath (Join-Path $PSScriptRoot $file) -Destination $target -Force
    }

    $destIconsDir = Join-Path $root 'icons'
    New-Item -ItemType Directory -Path $destIconsDir -Force | Out-Null
    Copy-Item -Path (Join-Path (Join-Path $PSScriptRoot 'icons') '*') -Destination $destIconsDir -Force

    Copy-Item -LiteralPath $tempFile -Destination $dest -Force
    if ($old -and $old -ne $dest -and [IO.Path]::GetFileName($old) -eq $name -and (Test-Path -LiteralPath $old)) {
        Move-Item -LiteralPath $old -Destination (Join-Path $root ('old-location-' + [Guid]::NewGuid().ToString('N') + '.dotm'))
    }
    [IO.File]::WriteAllText($manifest, $dest, [Text.UTF8Encoding]::new($false))

    Write-Host ''
    Write-Host 'CÀI ĐẶT THÀNH CÔNG WORDFIX PRO AI 2.3!' -ForegroundColor Green
    Write-Host "Đã cài đặt: $dest" -ForegroundColor Green
    Write-Host 'Mở Word và chọn tab "WordFix Pro" trên thanh Ribbon.' -ForegroundColor Yellow
    Write-Host 'Khuyến nghị: Vào Trust Center tắt lại quyền "Trust access to the VBA project object model" nếu bạn vừa bật tạm.' -ForegroundColor Yellow
} catch {
    $exitCode = 1
    $detail = "FAILED STAGE: $stage`r`n$($_.Exception.GetType().FullName): $($_.Exception.Message)`r`n$($_.ScriptStackTrace)"
    Write-Host ''
    Write-Host $detail -ForegroundColor Red
    try {
        New-Item -ItemType Directory -Path $root -Force | Out-Null
        $log = Join-Path $root 'setup-error.log'
        [IO.File]::WriteAllText($log, $detail, [Text.UTF8Encoding]::new($true))
        Write-Host "Đã lưu nhật ký lỗi tại: $log" -ForegroundColor Yellow
    } catch { }
} finally {
    if ($doc) { try { Close-WordDocSafe $doc } catch {} }
    if ($word) { try { Quit-WordSafe $word } catch {} }
    if (Test-Path -LiteralPath $work) { Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue }
}
exit $exitCode
