# WordFix Pro AI 2.3 - Bảng duyệt lỗi chính tả Gemini AI
# Tác giả: Phạm Bá Nhật Minh - THPT Đắk Mil, Tỉnh Lâm Đồng - SĐT: 0935983240

param(
    [Parameter(Mandatory = $true)][string]$InputFile,
    [Parameter(Mandatory = $true)][string]$ApprovedOutput,
    [string]$StatusText = ''
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'GeminiCommon.ps1')
$enc = [Text.Encoding]::Unicode

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[Windows.Forms.Application]::EnableVisualStyles()

$lines = if (Test-Path -LiteralPath $InputFile) { [IO.File]::ReadAllLines($InputFile, $enc) } else { @() }
$items = New-Object 'System.Collections.Generic.List[object]'
foreach ($line in $lines) {
    if ([string]::IsNullOrWhiteSpace($line)) { continue }
    $parts = $line -split "`t", 6
    if ($parts.Length -ge 5) {
        $items.Add(@{
            start       = [int]$parts[0]
            end         = [int]$parts[1]
            original    = $parts[2]
            replacement = $parts[3]
            reason      = $parts[4]
            context     = if ($parts.Length -ge 6) { $parts[5] } else { '' }
        })
    }
}

# Gom các chỗ có cùng lỗi (cùng chuỗi gốc + cùng đề xuất) thành 1 dòng để sửa hàng loạt
$groups = New-Object 'System.Collections.Generic.List[object]'
$groupIndex = New-Object 'System.Collections.Generic.Dictionary[string,object]' ([StringComparer]::Ordinal)
foreach ($it in $items) {
    $key = $it.original + [char]31 + $it.replacement
    if (-not $groupIndex.ContainsKey($key)) {
        $g = @{ original = $it.original; replacement = $it.replacement; reason = $it.reason; context = $it.context; items = (New-Object 'System.Collections.Generic.List[object]') }
        $groupIndex[$key] = $g
        $groups.Add($g)
    }
    $groupIndex[$key].items.Add($it)
}

if ($items.Count -eq 0) {
    [IO.File]::WriteAllLines($ApprovedOutput, [string[]]@(), $enc)
    exit 0
}

$f = New-Object Windows.Forms.Form
$f.Text = 'WordFix Pro AI 2.3 - Duyệt đề xuất sửa lỗi'
$f.ClientSize = New-Object Drawing.Size(960, 600)
$f.MinimumSize = New-Object Drawing.Size(780, 460)
$f.StartPosition = 'CenterScreen'
$f.AutoScaleMode = 'Dpi'
$f.BackColor = [Drawing.Color]::White
$f.Font = New-Object Drawing.Font('Segoe UI', 9.5)
Set-WordFixFormIcon $f

$footer = Add-WordFixFooter $f
$sub = "Tìm thấy $($items.Count) chỗ cần sửa ($($groups.Count) lỗi khác nhau)"
if (-not [string]::IsNullOrWhiteSpace($StatusText)) { $sub = "$sub  •  $StatusText" }
$banner = Add-WordFixBanner $f 'Bảng duyệt đề xuất sửa lỗi Gemini AI' $sub 'ai_selection.png' '#4F46E5' '#7C3AED'

# Bottom action bar
$bottom = New-Object Windows.Forms.Panel
$bottom.Dock = 'Bottom'
$bottom.Height = 56
$bottom.BackColor = [Drawing.ColorTranslator]::FromHtml('#F8FAFC')
$f.Controls.Add($bottom)

$lblBottomHint = New-Object Windows.Forms.Label
$lblBottomHint.Text = 'Mỗi dòng sửa đồng loạt mọi chỗ cùng lỗi (cột "Số chỗ"). Nhấp đúp cột "Đề xuất sửa" để tự chỉnh chữ. Hoàn tác bằng Ctrl+Z.'
$lblBottomHint.UseMnemonic = $false
$lblBottomHint.SetBounds(16, 10, 540, 36)
$lblBottomHint.Anchor = 'Top, Left, Right'
$lblBottomHint.TextAlign = 'MiddleLeft'
$lblBottomHint.ForeColor = [Drawing.ColorTranslator]::FromHtml('#475569')
$lblBottomHint.Font = New-Object Drawing.Font('Segoe UI', 8.8)
$bottom.Controls.Add($lblBottomHint)

$btnApply = New-Object Windows.Forms.Button
$btnApply.Text = "Áp dụng ($($items.Count) mục đã chọn)"
$btnApply.SetBounds(568, 10, 220, 36)
$btnApply.Anchor = 'Top, Right'
$btnApply.FlatStyle = 'Flat'
$btnApply.BackColor = [Drawing.ColorTranslator]::FromHtml('#16A34A')
$btnApply.ForeColor = [Drawing.Color]::White
$btnApply.FlatAppearance.BorderSize = 0
$btnApply.Font = New-Object Drawing.Font('Segoe UI', 9.5, [Drawing.FontStyle]::Bold)
$btnApply.Cursor = 'Hand'
$bottom.Controls.Add($btnApply)

$btnCancel = New-Object Windows.Forms.Button
$btnCancel.Text = 'Hủy (Không sửa)'
$btnCancel.SetBounds(796, 10, 148, 36)
$btnCancel.Anchor = 'Top, Right'
$btnCancel.FlatStyle = 'Flat'
$btnCancel.BackColor = [Drawing.Color]::White
$btnCancel.ForeColor = [Drawing.ColorTranslator]::FromHtml('#334155')
$btnCancel.FlatAppearance.BorderColor = [Drawing.ColorTranslator]::FromHtml('#CBD5E1')
$btnCancel.Cursor = 'Hand'
$bottom.Controls.Add($btnCancel)

# Top toolbar
$toolbar = New-Object Windows.Forms.Panel
$toolbar.Dock = 'Top'
$toolbar.Height = 46
$toolbar.BackColor = [Drawing.Color]::White
$f.Controls.Add($toolbar)

$btnSelectAll = New-Object Windows.Forms.Button
$btnSelectAll.Text = 'Chọn tất cả'
$btnSelectAll.SetBounds(16, 8, 110, 30)
$btnSelectAll.FlatStyle = 'Flat'
$btnSelectAll.BackColor = [Drawing.ColorTranslator]::FromHtml('#EFF6FF')
$btnSelectAll.ForeColor = [Drawing.ColorTranslator]::FromHtml('#1D4ED8')
$btnSelectAll.FlatAppearance.BorderColor = [Drawing.ColorTranslator]::FromHtml('#93C5FD')
$btnSelectAll.Cursor = 'Hand'
$toolbar.Controls.Add($btnSelectAll)

$btnDeselectAll = New-Object Windows.Forms.Button
$btnDeselectAll.Text = 'Bỏ chọn tất cả'
$btnDeselectAll.SetBounds(134, 8, 120, 30)
$btnDeselectAll.FlatStyle = 'Flat'
$btnDeselectAll.BackColor = [Drawing.ColorTranslator]::FromHtml('#F8FAFC')
$btnDeselectAll.ForeColor = [Drawing.ColorTranslator]::FromHtml('#334155')
$btnDeselectAll.FlatAppearance.BorderColor = [Drawing.ColorTranslator]::FromHtml('#CBD5E1')
$btnDeselectAll.Cursor = 'Hand'
$toolbar.Controls.Add($btnDeselectAll)

$btnIgnore = New-Object Windows.Forms.Button
$btnIgnore.Text = 'Bỏ qua từ này...'
$btnIgnore.SetBounds(262, 8, 140, 30)
$btnIgnore.FlatStyle = 'Flat'
$btnIgnore.BackColor = [Drawing.ColorTranslator]::FromHtml('#FFFBEB')
$btnIgnore.ForeColor = [Drawing.ColorTranslator]::FromHtml('#B45309')
$btnIgnore.FlatAppearance.BorderColor = [Drawing.ColorTranslator]::FromHtml('#FCD34D')
$btnIgnore.Cursor = 'Hand'
$toolbar.Controls.Add($btnIgnore)

$btnIgnoreList = New-Object Windows.Forms.Button
$btnIgnoreList.Text = 'Danh sách bỏ qua...'
$btnIgnoreList.SetBounds(410, 8, 150, 30)
$btnIgnoreList.FlatStyle = 'Flat'
$btnIgnoreList.BackColor = [Drawing.ColorTranslator]::FromHtml('#F8FAFC')
$btnIgnoreList.ForeColor = [Drawing.ColorTranslator]::FromHtml('#334155')
$btnIgnoreList.FlatAppearance.BorderColor = [Drawing.ColorTranslator]::FromHtml('#CBD5E1')
$btnIgnoreList.Cursor = 'Hand'
$toolbar.Controls.Add($btnIgnoreList)

$lblCount = New-Object Windows.Forms.Label
$lblCount.Text = "Đang chọn: $($items.Count) / $($items.Count) chỗ"
$lblCount.SetBounds(574, 12, 370, 22)
$lblCount.Anchor = 'Top, Left, Right'
$lblCount.TextAlign = 'MiddleRight'
$lblCount.ForeColor = [Drawing.ColorTranslator]::FromHtml('#0F172A')
$lblCount.Font = New-Object Drawing.Font('Segoe UI', 9.5, [Drawing.FontStyle]::Bold)
$toolbar.Controls.Add($lblCount)

# DataGridView
$gridWrap = New-Object Windows.Forms.Panel
$gridWrap.Dock = 'Fill'
$gridWrap.Padding = New-Object Windows.Forms.Padding(16, 0, 16, 8)
$f.Controls.Add($gridWrap)
$gridWrap.BringToFront()
$footer.SendToBack()
$banner.SendToBack()

$grid = New-Object Windows.Forms.DataGridView
$grid.Dock = 'Fill'
$grid.BackgroundColor = [Drawing.Color]::White
$grid.BorderStyle = 'FixedSingle'
$grid.GridColor = [Drawing.ColorTranslator]::FromHtml('#E2E8F0')
$grid.AllowUserToAddRows = $false
$grid.AllowUserToDeleteRows = $false
$grid.AllowUserToResizeRows = $false
$grid.RowHeadersVisible = $false
$grid.SelectionMode = 'FullRowSelect'
$grid.MultiSelect = $false
$grid.AutoSizeRowsMode = 'AllCells'
$grid.ColumnHeadersHeight = 36
$grid.EnableHeadersVisualStyles = $false
$grid.ColumnHeadersDefaultCellStyle.BackColor = [Drawing.ColorTranslator]::FromHtml('#EFF6FF')
$grid.ColumnHeadersDefaultCellStyle.ForeColor = [Drawing.ColorTranslator]::FromHtml('#1E3A8A')
$grid.ColumnHeadersDefaultCellStyle.Font = New-Object Drawing.Font('Segoe UI', 9.5, [Drawing.FontStyle]::Bold)
$grid.DefaultCellStyle.WrapMode = 'True'
$grid.DefaultCellStyle.Padding = New-Object Windows.Forms.Padding(4)
$grid.AlternatingRowsDefaultCellStyle.BackColor = [Drawing.ColorTranslator]::FromHtml('#F8FAFC')

$colChk = New-Object Windows.Forms.DataGridViewCheckBoxColumn
$colChk.HeaderText = 'Sửa'
$colChk.Width = 48
$colChk.Resizable = 'False'
$null = $grid.Columns.Add($colChk)

$colIdx = New-Object Windows.Forms.DataGridViewTextBoxColumn
$colIdx.HeaderText = '#'
$colIdx.Width = 40
$colIdx.ReadOnly = $true
$colIdx.DefaultCellStyle.Alignment = 'MiddleCenter'
$null = $grid.Columns.Add($colIdx)

$colOrig = New-Object Windows.Forms.DataGridViewTextBoxColumn
$colOrig.HeaderText = 'Từ gốc (trong bài)'
$colOrig.Width = 165
$colOrig.ReadOnly = $true
$colOrig.DefaultCellStyle.ForeColor = [Drawing.ColorTranslator]::FromHtml('#B91C1C')
$colOrig.DefaultCellStyle.Font = New-Object Drawing.Font('Segoe UI', 9.5, [Drawing.FontStyle]::Bold)
$null = $grid.Columns.Add($colOrig)

$colRep = New-Object Windows.Forms.DataGridViewTextBoxColumn
$colRep.HeaderText = 'Đề xuất sửa (sửa được)'
$colRep.Width = 175
$colRep.ReadOnly = $false
$colRep.DefaultCellStyle.ForeColor = [Drawing.ColorTranslator]::FromHtml('#15803D')
$colRep.DefaultCellStyle.Font = New-Object Drawing.Font('Segoe UI', 9.5, [Drawing.FontStyle]::Bold)
$null = $grid.Columns.Add($colRep)

$colCnt = New-Object Windows.Forms.DataGridViewTextBoxColumn
$colCnt.HeaderText = 'Số chỗ'
$colCnt.Width = 60
$colCnt.ReadOnly = $true
$colCnt.DefaultCellStyle.Alignment = 'MiddleCenter'
$colCnt.DefaultCellStyle.Font = New-Object Drawing.Font('Segoe UI', 9.5, [Drawing.FontStyle]::Bold)
$null = $grid.Columns.Add($colCnt)

$colReason = New-Object Windows.Forms.DataGridViewTextBoxColumn
$colReason.HeaderText = 'Lý do'
$colReason.Width = 195
$colReason.ReadOnly = $true
$null = $grid.Columns.Add($colReason)

$colCtx = New-Object Windows.Forms.DataGridViewTextBoxColumn
$colCtx.HeaderText = 'Ngữ cảnh đoạn văn'
$colCtx.AutoSizeMode = 'Fill'
$colCtx.ReadOnly = $true
$colCtx.DefaultCellStyle.ForeColor = [Drawing.ColorTranslator]::FromHtml('#475569')
$null = $grid.Columns.Add($colCtx)

for ($i = 0; $i -lt $groups.Count; $i++) {
    $g = $groups[$i]
    $ctx = $g.context
    if ($g.items.Count -gt 1) { $ctx = "$ctx  (+$($g.items.Count - 1) chỗ khác giống hệt)" }
    $rowIdx = $grid.Rows.Add($true, ($i + 1), $g.original, $g.replacement, $g.items.Count, $g.reason, $ctx)
    $grid.Rows[$rowIdx].Tag = $g
}

$gridWrap.Controls.Add($grid)

function Update-SelectionCounter {
    $checked = 0; $total = 0
    foreach ($r in $grid.Rows) {
        $n = $r.Tag.items.Count
        $total += $n
        if ($r.Cells[0].Value -eq $true) { $checked += $n }
    }
    $lblCount.Text = "Đang chọn: $checked / $total chỗ"
    $btnApply.Text = "Áp dụng ($checked chỗ đã chọn)"
    $btnApply.Enabled = ($checked -gt 0)
}

function Show-WordFixTextPrompt([string]$Title, [string]$Prompt, [string]$Value, [bool]$Multiline = $false) {
    $d = New-Object Windows.Forms.Form
    $d.Text = $Title
    $d.StartPosition = 'CenterParent'
    $d.FormBorderStyle = 'FixedDialog'
    $d.MaximizeBox = $false; $d.MinimizeBox = $false
    $d.AutoScaleMode = 'Dpi'
    $d.Font = New-Object Drawing.Font('Segoe UI', 9.5)
    $d.BackColor = [Drawing.Color]::White
    $h = if ($Multiline) { 300 } else { 26 }
    $d.ClientSize = New-Object Drawing.Size(460, (110 + $h))
    $lbl = New-Object Windows.Forms.Label
    $lbl.Text = $Prompt; $lbl.UseMnemonic = $false
    $lbl.SetBounds(14, 10, 432, 44)
    $d.Controls.Add($lbl)
    $tb = New-Object Windows.Forms.TextBox
    $tb.Multiline = $Multiline
    if ($Multiline) { $tb.ScrollBars = 'Vertical'; $tb.AcceptsReturn = $true }
    $tb.SetBounds(14, 58, 432, $h)
    $tb.Text = $Value
    $d.Controls.Add($tb)
    $ok = New-Object Windows.Forms.Button
    $ok.Text = 'Lưu'; $ok.DialogResult = 'OK'
    $ok.SetBounds(262, (70 + $h), 88, 30)
    $d.Controls.Add($ok); $d.AcceptButton = if ($Multiline) { $null } else { $ok }
    $no = New-Object Windows.Forms.Button
    $no.Text = 'Hủy'; $no.DialogResult = 'Cancel'
    $no.SetBounds(358, (70 + $h), 88, 30)
    $d.Controls.Add($no); $d.CancelButton = $no
    Set-WordFixFormIcon $d
    $res = $d.ShowDialog($f)
    $text = $tb.Text
    $d.Dispose()
    if ($res -ne 'OK') { return $null }
    return $text
}

$btnIgnore.Add_Click({
    $row = $grid.CurrentRow
    if ($null -eq $row) {
        [void][Windows.Forms.MessageBox]::Show($f, 'Hãy bấm chọn một dòng lỗi trước.', 'WordFix Pro AI', 'OK', 'Information')
        return
    }
    $word = Show-WordFixTextPrompt 'Bỏ qua từ này' 'Từ/cụm từ sẽ luôn được coi là đúng ở mọi lần soát lỗi sau (có thể rút gọn chỉ còn từ cần bỏ qua):' ([string]$row.Tag.original)
    if ($null -eq $word) { return }
    $word = ($word -replace '[\x00-\x1F\x7F]+', ' ').Trim()
    if ($word.Length -eq 0) { return }
    try { Add-WordFixIgnoreWord $word } catch {
        [void][Windows.Forms.MessageBox]::Show($f, ('Không lưu được danh sách bỏ qua: ' + $_.Exception.Message), 'WordFix Pro AI', 'OK', 'Warning')
        return
    }
    # Bỏ chọn mọi dòng đụng tới từ vừa bỏ qua
    foreach ($r in $grid.Rows) {
        if (Test-WordFixIgnored ([string]$r.Tag.original) ([string]$r.Cells[3].Value) @($word)) {
            $r.Cells[0].Value = $false
            $r.DefaultCellStyle.ForeColor = [Drawing.ColorTranslator]::FromHtml('#94A3B8')
        }
    }
    Update-SelectionCounter
})

$btnIgnoreList.Add_Click({
    $cur = (Get-WordFixIgnoreList) -join "`r`n"
    $txt = Show-WordFixTextPrompt 'Danh sách từ bỏ qua' 'Mỗi dòng một từ/cụm từ luôn được coi là đúng (tên riêng, thuật ngữ, từ địa phương...):' $cur $true
    if ($null -eq $txt) { return }
    try { Save-WordFixIgnoreList ($txt -split "`r?`n") } catch {
        [void][Windows.Forms.MessageBox]::Show($f, ('Không lưu được danh sách bỏ qua: ' + $_.Exception.Message), 'WordFix Pro AI', 'OK', 'Warning')
    }
})

$grid.Add_CurrentCellDirtyStateChanged({
    if ($grid.IsCurrentCellDirty -and $grid.CurrentCell.ColumnIndex -eq 0) {
        $grid.CommitEdit([Windows.Forms.DataGridViewDataErrorContexts]::Commit)
    }
})
$grid.Add_CellValueChanged({
    param($s, $e)
    if ($e.ColumnIndex -eq 0) { Update-SelectionCounter }
})

$btnSelectAll.Add_Click({
    foreach ($r in $grid.Rows) { $r.Cells[0].Value = $true }
    Update-SelectionCounter
})
$btnDeselectAll.Add_Click({
    foreach ($r in $grid.Rows) { $r.Cells[0].Value = $false }
    Update-SelectionCounter
})

$script:approved = $false
$f.CancelButton = $btnCancel
$btnCancel.Add_Click({
    $script:approved = $false
    $f.Close()
})
$btnApply.Add_Click({
    $grid.EndEdit() | Out-Null
    $script:approved = $true
    $f.Close()
})

[void]$f.ShowDialog()

if (-not $script:approved) {
    $f.Dispose()
    [IO.File]::WriteAllLines($ApprovedOutput, [string[]]@(), $enc)
    exit 2
}

$selected = New-Object 'System.Collections.Generic.List[object]'
foreach ($r in $grid.Rows) {
    if ($r.Cells[0].Value -eq $true) {
        $g = $r.Tag
        $rep = ([string]$r.Cells[3].Value -replace '[\x00-\x1F\x7F]+', '')
        if ($rep -cne $g.original) {
            foreach ($tag in $g.items) {
                $selected.Add(@{
                    start       = $tag.start
                    end         = $tag.end
                    original    = $tag.original
                    replacement = $rep
                    reason      = $tag.reason
                })
            }
        }
    }
}
$f.Dispose()

# Xuất giảm dần theo start để WordFixAI thay từ cuối tài liệu lên đầu, không lệch offset!
$outRows = @($selected | Sort-Object -Property @{ Expression = { $_.start }; Descending = $true } | ForEach-Object {
    "$($_.start)`t$($_.end)`t$($_.original)`t$($_.replacement)`t$($_.reason)"
})
[IO.File]::WriteAllLines($ApprovedOutput, [string[]]$outRows, $enc)
exit 0
