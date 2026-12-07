# WordFix Pro AI 2.3 - Thư viện dùng chung (Windows PowerShell 5.1)
# Tác giả: Phạm Bá Nhật Minh - THPT Đắk Mil, Tỉnh Lâm Đồng - SĐT: 0935983240

$WordFixVersion    = '2.3.0'
$WordFixAppName    = 'WordFix Pro AI 2.3'
$WordFixAuthor     = 'Phạm Bá Nhật Minh'
$WordFixUnit       = 'Trường THPT Đắk Mil, Tỉnh Lâm Đồng'
$WordFixPhone      = '0935983240'
$WordFixFooterText = 'WordFix Pro AI 2.3  •  Tác giả: Phạm Bá Nhật Minh  •  THPT Đắk Mil, Lâm Đồng  •  SĐT: 0935983240'

$GeminiRoot            = Join-Path $env:LOCALAPPDATA 'WordFixPro'
$GeminiConfig          = Join-Path $GeminiRoot 'gemini.json'
$WordFixIgnoreFile     = Join-Path $GeminiRoot 'ignore-words.txt'
$DefaultGeminiModel    = 'gemini-2.5-flash'
$SuggestedGeminiModels = @(
    'gemini-2.5-flash',
    'gemini-2.5-pro',
    'gemini-2.5-flash-lite'
)

function Get-WordFixAssetPath([string]$FileName) {
    $candidates = @(
        (Join-Path (Join-Path $PSScriptRoot 'icons') $FileName),
        (Join-Path (Join-Path $GeminiRoot 'icons') $FileName)
    )
    foreach ($p in $candidates) {
        if (Test-Path -LiteralPath $p -PathType Leaf) { return $p }
    }
    return $null
}

function Set-WordFixFormIcon($Form) {
    try {
        $icoPath = Get-WordFixAssetPath 'wordfix.ico'
        if ($icoPath) {
            $Form.Icon = New-Object System.Drawing.Icon($icoPath)
        }
    } catch { }
}

function Get-WordFixBitmap([string]$FileName, [int]$Width = 0, [int]$Height = 0) {
    try {
        $p = Get-WordFixAssetPath $FileName
        if (!$p) { return $null }
        $bytes = [IO.File]::ReadAllBytes($p)
        $ms = New-Object IO.MemoryStream(, $bytes)
        $orig = [System.Drawing.Image]::FromStream($ms)
        if ($Width -gt 0 -and $Height -gt 0) {
            $resized = New-Object System.Drawing.Bitmap($orig, $Width, $Height)
            $orig.Dispose(); $ms.Dispose()
            return $resized
        }
        $copy = New-Object System.Drawing.Bitmap($orig)
        $orig.Dispose(); $ms.Dispose()
        return $copy
    } catch {
        return $null
    }
}

function Add-WordFixBanner($Form, [string]$Title, [string]$Subtitle, [string]$IconFile = 'wordfix_logo.png', [string]$ColorHex1 = '#1D4ED8', [string]$ColorHex2 = '#6D28D9') {
    $banner = New-Object System.Windows.Forms.Panel
    $banner.Dock = 'Top'
    $banner.Height = 76
    $banner.Tag = @{ C1 = $ColorHex1; C2 = $ColorHex2 }
    $banner.Add_Paint({
        param($sender, $e)
        $g = $e.Graphics
        $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
        $rect = $sender.ClientRectangle
        if ($rect.Width -gt 0 -and $rect.Height -gt 0) {
            $c1 = [System.Drawing.ColorTranslator]::FromHtml($sender.Tag.C1)
            $c2 = [System.Drawing.ColorTranslator]::FromHtml($sender.Tag.C2)
            $br = New-Object System.Drawing.Drawing2D.LinearGradientBrush($rect, $c1, $c2, 15)
            $g.FillRectangle($br, $rect)
            $br.Dispose()
        }
    })

    $pic = New-Object System.Windows.Forms.PictureBox
    $pic.SetBounds(16, 14, 48, 48)
    $pic.SizeMode = 'Zoom'
    $pic.BackColor = [System.Drawing.Color]::Transparent
    $bmp = Get-WordFixBitmap $IconFile 48 48
    if ($bmp) { $pic.Image = $bmp }
    $banner.Controls.Add($pic)

    $lblTitle = New-Object System.Windows.Forms.Label
    $lblTitle.Text = $Title
    $lblTitle.UseMnemonic = $false
    $lblTitle.ForeColor = [System.Drawing.Color]::White
    $lblTitle.BackColor = [System.Drawing.Color]::Transparent
    $lblTitle.Font = New-Object System.Drawing.Font('Segoe UI', 13, [System.Drawing.FontStyle]::Bold)
    $lblTitle.AutoSize = $true
    $lblTitle.Location = New-Object System.Drawing.Point(76, 14)
    $banner.Controls.Add($lblTitle)

    $lblSub = New-Object System.Windows.Forms.Label
    $lblSub.Text = $Subtitle
    $lblSub.UseMnemonic = $false
    $lblSub.ForeColor = [System.Drawing.Color]::FromArgb(224, 242, 254)
    $lblSub.BackColor = [System.Drawing.Color]::Transparent
    $lblSub.Font = New-Object System.Drawing.Font('Segoe UI', 9.2)
    $lblSub.AutoSize = $true
    $lblSub.Location = New-Object System.Drawing.Point(77, 42)
    $banner.Controls.Add($lblSub)

    $Form.Controls.Add($banner)
    $banner.SendToBack()
    return $banner
}

function Add-WordFixFooter($Form) {
    $footer = New-Object System.Windows.Forms.Panel
    $footer.Dock = 'Bottom'
    $footer.Height = 30
    $footer.BackColor = [System.Drawing.ColorTranslator]::FromHtml('#F1F5F9')

    $line = New-Object System.Windows.Forms.Panel
    $line.Dock = 'Top'
    $line.Height = 1
    $line.BackColor = [System.Drawing.ColorTranslator]::FromHtml('#CBD5E1')
    $footer.Controls.Add($line)

    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Text = $WordFixFooterText
    $lbl.UseMnemonic = $false
    $lbl.Dock = 'Fill'
    $lbl.TextAlign = 'MiddleCenter'
    $lbl.ForeColor = [System.Drawing.ColorTranslator]::FromHtml('#475569')
    $lbl.Font = New-Object System.Drawing.Font('Segoe UI', 8.5)
    $footer.Controls.Add($lbl)
    $lbl.BringToFront()

    $Form.Controls.Add($footer)
    $footer.SendToBack()
    return $footer
}

function Read-GeminiConfig {
    if (!(Test-Path -LiteralPath $GeminiConfig)) { throw 'Chưa cấu hình API key Gemini. Vào WordFix Pro > Cấu hình Gemini để thiết lập.' }
    $cfg = Get-Content -LiteralPath $GeminiConfig -Raw -Encoding UTF8 | ConvertFrom-Json
    if ([string]::IsNullOrWhiteSpace($cfg.key) -or [string]::IsNullOrWhiteSpace($cfg.model)) { throw 'Tệp cấu hình Gemini chưa đầy đủ. Vui lòng lưu lại cấu hình.' }
    return $cfg
}

function Get-GeminiKey($cfg) {
    $secure = ConvertTo-SecureString $cfg.key
    $ptr = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($secure)
    try { return [Runtime.InteropServices.Marshal]::PtrToStringBSTR($ptr) } finally { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($ptr) }
}

function Save-GeminiConfig([string]$Model, [string]$PlainKey) {
    if ($Model -notmatch '^gemini-[A-Za-z0-9][A-Za-z0-9.-]{0,100}$') { throw 'Tên mô hình Gemini không hợp lệ (ví dụ: gemini-2.5-flash).' }
    if ([string]::IsNullOrWhiteSpace($PlainKey) -or $PlainKey -match '\s') { throw 'API key không hợp lệ (không được trống hoặc chứa khoảng trắng).' }
    $encrypted = ConvertFrom-SecureString (ConvertTo-SecureString $PlainKey -AsPlainText -Force)
    New-Item -ItemType Directory -Path $GeminiRoot -Force | Out-Null
    $json = @{ model = $Model; key = $encrypted } | ConvertTo-Json -Compress
    [IO.File]::WriteAllText($GeminiConfig, $json, [Text.UTF8Encoding]::new($true))
}

function Read-HttpErrorDetail($Response) {
    try {
        $stream = $Response.GetResponseStream()
        if ($null -eq $stream) { return '' }
        $reader = New-Object IO.StreamReader($stream, [Text.Encoding]::UTF8)
        try {
            $raw = $reader.ReadToEnd()
            if ([string]::IsNullOrWhiteSpace($raw)) { return '' }
            try {
                $obj = $raw | ConvertFrom-Json
                if ($obj.error -and $obj.error.message) { return [string]$obj.error.message }
            } catch { }
            return $raw.Substring(0, [Math]::Min(220, $raw.Length))
        } finally { $reader.Dispose() }
    } catch { return '' }
}

function Format-GeminiHttpError([int]$Code, [string]$Detail) {
    $hint = switch ($Code) {
        400 { 'Yêu cầu, tên model hoặc API key không hợp lệ.' }
        401 { 'API key không có quyền truy cập (Unauthorized).' }
        403 { 'API key bị từ chối quyền, khu vực hoặc dự án chưa bật Gemini API.' }
        404 { 'Model không tồn tại hoặc chưa mở cho key này. Hãy chọn/tải model khác.' }
        429 { 'Vượt quá hạn mức (Quota / Rate limit). Chờ một lát hoặc kiểm tra AI Studio.' }
        500 { 'Lỗi máy chủ Google Gemini. Vui lòng thử lại sau.' }
        503 { 'Model tạm thời quá tải. Vui lòng thử lại sau ít phút.' }
        default { 'Kiểm tra lại cấu hình Gemini API.' }
    }
    if ([string]::IsNullOrWhiteSpace($Detail)) { return "Lỗi Gemini HTTP ${Code}: $hint" }
    return "Lỗi Gemini HTTP ${Code}: $hint`r`nChi tiết từ Google: $Detail"
}

function Invoke-Gemini([string]$Model, [string]$Key, $Body, [int]$MaxRetries = 1) {
    if ($Model -notmatch '^gemini-[A-Za-z0-9][A-Za-z0-9.-]{0,100}$') { throw 'Tên mô hình Gemini không hợp lệ.' }
    if ([string]::IsNullOrWhiteSpace($Key) -or $Key -match '\s') { throw 'API key không hợp lệ.' }
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    $uri = 'https://generativelanguage.googleapis.com/v1beta/models/' + $Model + ':generateContent'
    $bytes = [Text.Encoding]::UTF8.GetBytes(($Body | ConvertTo-Json -Depth 20 -Compress))

    for ($attempt = 0; $attempt -le $MaxRetries; $attempt++) {
        $r = [Net.HttpWebRequest]::Create($uri)
        $r.Method = 'POST'; $r.AllowAutoRedirect = $false
        $r.Timeout = 120000; $r.ReadWriteTimeout = 120000
        $r.ContentType = 'application/json; charset=utf-8'
        $r.Headers.Add('x-goog-api-key', $Key)
        $r.ContentLength = $bytes.Length
        try {
            $stream = $r.GetRequestStream()
            try { $stream.Write($bytes, 0, $bytes.Length) } finally { $stream.Dispose() }
            $resp = $r.GetResponse()
            try {
                $reader = [IO.StreamReader]::new($resp.GetResponseStream(), [Text.Encoding]::UTF8)
                try { return ($reader.ReadToEnd() | ConvertFrom-Json) } finally { $reader.Dispose() }
            } finally { $resp.Dispose() }
        } catch [Net.WebException] {
            $resp = $_.Exception.Response
            if ($resp) {
                $code = [int]$resp.StatusCode
                $retryAfter = 0
                try { [void][int]::TryParse([string]$resp.Headers['Retry-After'], [ref]$retryAfter) } catch { }
                $detail = Read-HttpErrorDetail $resp
                $resp.Dispose()
                if (($code -eq 429 -or $code -eq 500 -or $code -eq 503) -and $attempt -lt $MaxRetries) {
                    $wait = [Math]::Max(3 * [Math]::Pow(2, $attempt), $retryAfter)
                    Start-Sleep -Seconds ([int][Math]::Min(30, $wait))
                    continue
                }
                throw (Format-GeminiHttpError $code $detail)
            }
            if ($attempt -lt $MaxRetries) {
                Start-Sleep -Seconds 2
                continue
            }
            throw 'Không thể kết nối tới máy chủ Gemini. Kiểm tra Internet, tường lửa hoặc timeout.'
        }
    }
}

function Get-GeminiModels([string]$Key) {
    if ([string]::IsNullOrWhiteSpace($Key) -or $Key -match '\s') { throw 'Vui lòng nhập API key hợp lệ trước khi tải danh sách model.' }
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    $uri = 'https://generativelanguage.googleapis.com/v1beta/models?pageSize=100'
    $r = [Net.HttpWebRequest]::Create($uri)
    $r.Method = 'GET'; $r.AllowAutoRedirect = $false; $r.Timeout = 30000
    $r.Headers.Add('x-goog-api-key', $Key)
    try {
        $resp = $r.GetResponse()
        try {
            $reader = [IO.StreamReader]::new($resp.GetResponseStream(), [Text.Encoding]::UTF8)
            try { $data = $reader.ReadToEnd() | ConvertFrom-Json } finally { $reader.Dispose() }
        } finally { $resp.Dispose() }
    } catch [Net.WebException] {
        $resp = $_.Exception.Response
        if ($resp) {
            $code = [int]$resp.StatusCode
            $detail = Read-HttpErrorDetail $resp
            $resp.Dispose()
            throw (Format-GeminiHttpError $code $detail)
        }
        throw 'Không thể tải danh sách model từ Google Gemini.'
    }
    $list = New-Object 'System.Collections.Generic.List[string]'
    foreach ($m in @($data.models)) {
        if ($m -and ($m.supportedGenerationMethods -contains 'generateContent')) {
            if ([string]$m.name -match '^models/(gemini-[A-Za-z0-9][A-Za-z0-9.-]*)$') {
                $short = $Matches[1]
                if ($short -notmatch '(embedding|aqa|imagen|veo|tts|audio|live|robotics)') {
                    if (-not $list.Contains($short)) { $list.Add($short) }
                }
            }
        }
    }
    return ($list | Sort-Object -Descending)
}

function Get-GeminiText($Reply) {
    $c = @($Reply.candidates | Where-Object { $null -ne $_ })
    if ($c.Count -eq 0) {
        $block = ''
        if ($Reply.promptFeedback -and $Reply.promptFeedback.blockReason) { $block = " (Lý do: $($Reply.promptFeedback.blockReason))" }
        throw "Gemini không trả về kết quả$block."
    }
    if ($c[0].finishReason -eq 'MAX_TOKENS') { throw 'MAX_TOKENS' }
    if ($c[0].finishReason -ne 'STOP') { throw ('Phản hồi Gemini chưa hoàn tất: ' + $c[0].finishReason) }
    $s = (@($c[0].content.parts | Where-Object { -not $_.thought -and $_.text -is [string] } | ForEach-Object { $_.text }) -join '')
    if ([string]::IsNullOrWhiteSpace($s)) { throw 'Gemini trả về nội dung rỗng.' }
    return $s
}

# ---------------- Danh sách từ bỏ qua & tiện ích so khớp từ ----------------

function Get-WordFixIgnoreList {
    $list = New-Object 'System.Collections.Generic.List[string]'
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    if (Test-Path -LiteralPath $WordFixIgnoreFile -PathType Leaf) {
        foreach ($l in [IO.File]::ReadAllLines($WordFixIgnoreFile, [Text.Encoding]::UTF8)) {
            $w = ($l -replace '[\x00-\x1F\x7F]+', ' ').Trim()
            if ($w.Length -gt 0 -and $w.Length -le 100 -and -not $w.StartsWith('#') -and $seen.Add($w)) { $list.Add($w) }
        }
    }
    return ,$list
}

function Save-WordFixIgnoreList([string[]]$Words) {
    New-Item -ItemType Directory -Path $GeminiRoot -Force | Out-Null
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    $clean = New-Object 'System.Collections.Generic.List[string]'
    foreach ($x in @($Words)) {
        $w = ([string]$x -replace '[\x00-\x1F\x7F]+', ' ').Trim()
        if ($w.Length -gt 0 -and $w.Length -le 100 -and $seen.Add($w)) { $clean.Add($w) }
    }
    $clean.Sort([StringComparer]::CurrentCultureIgnoreCase)
    [IO.File]::WriteAllLines($WordFixIgnoreFile, [string[]]$clean.ToArray(), [Text.UTF8Encoding]::new($true))
}

function Add-WordFixIgnoreWord([string]$Word) {
    $list = Get-WordFixIgnoreList
    $list.Add($Word)
    Save-WordFixIgnoreList $list.ToArray()
}

function Test-WordFixWordChar([char]$c) {
    if ([char]::IsLetterOrDigit($c)) { return $true }
    $cat = [Globalization.CharUnicodeInfo]::GetUnicodeCategory($c)
    return ($cat -eq [Globalization.UnicodeCategory]::NonSpacingMark -or $cat -eq [Globalization.UnicodeCategory]::SpacingCombiningMark)
}

# Chuỗi con tại vị trí idx có đứng độc lập (không dính vào chữ cái/số phía trước, phía sau) hay không
function Test-WordFixWholeWordAt([string]$Text, [int]$Idx, [int]$Len) {
    if ($Len -le 0) { return $false }
    if ((Test-WordFixWordChar $Text[$Idx]) -and $Idx -gt 0 -and (Test-WordFixWordChar $Text[$Idx - 1])) { return $false }
    $e = $Idx + $Len
    if ((Test-WordFixWordChar $Text[$e - 1]) -and $e -lt $Text.Length -and (Test-WordFixWordChar $Text[$e])) { return $false }
    return $true
}

# Đề xuất có đụng tới một từ trong danh sách bỏ qua hay không (từ đó có trong bản gốc nhưng bị đổi trong bản sửa)
function Test-WordFixIgnored([string]$Original, [string]$Replacement, $IgnoreList) {
    foreach ($w in $IgnoreList) {
        $i = $Original.IndexOf($w, [StringComparison]::OrdinalIgnoreCase)
        while ($i -ge 0) {
            if (Test-WordFixWholeWordAt $Original $i $w.Length) {
                if ($Replacement.IndexOf($w, [StringComparison]::Ordinal) -lt 0) { return $true }
            }
            $i = $Original.IndexOf($w, $i + 1, [StringComparison]::OrdinalIgnoreCase)
        }
    }
    return $false
}

function Build-WordFixSnippet([string]$FullText, [int]$Idx, [int]$Len) {
    $pad = 28
    $s = [Math]::Max(0, $Idx - $pad)
    $e = [Math]::Min($FullText.Length, $Idx + $Len + $pad)
    $prefix = if ($s -gt 0) { '...' } else { '' }
    $suffix = if ($e -lt $FullText.Length) { '...' } else { '' }
    $left = $FullText.Substring($s, $Idx - $s)
    $mid = $FullText.Substring($Idx, $Len)
    $right = $FullText.Substring($Idx + $Len, $e - ($Idx + $Len))
    return ("$prefix$left【$mid】$right$suffix" -replace '[\x00-\x1F\x7F]+', ' ').Trim()
}
