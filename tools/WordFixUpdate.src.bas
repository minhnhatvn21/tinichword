Attribute VB_Name = "WordFixUpdateModule"
Option Explicit

' WordFix Pro - Kiem tra ban cap nhat (GitHub Releases) va thong ke su dung an danh (Google Apps Script).
' Chay HOAN TOAN trong Word bang WinHttp bat dong bo: khong goi PowerShell/WScript/Shell, khong treo Word.
' KHONG gui noi dung tai lieu, KHONG gui API key Gemini. Nguoi dung tat duoc bang nut "Thong ke an danh".
' Phu thuoc: WFPU, WFP_MsgW, WFP_DataDir, WFP_ReadText, WFP_WriteText (WordFixAIModule).

' ====== CAU HINH (sua khi phat hanh) ======
Public Const WFU_VERSION As String = "2.3.1"
Private Const WFU_GITHUB_REPO As String = "minhnhatvn21/tinichword"
' Dan URL Web App cua Google Apps Script vao day (dang https://script.google.com/macros/s/XXXX/exec).
' De trong = khong gui thong ke.
Private Const WFU_STATS_URL As String = "https://script.google.com/macros/s/AKfycbw73NxEvCIWGrZsB_ALqtuRHgEsFCHNQP5RG4ts6oDTL4wUi_zu-FEgssbH3wpk15uB_A/exec"

Private mBusy As Boolean        ' dang gui/kiem tra (tranh chay chong)
Private mStarted As Boolean     ' da len lich kiem tra khi khoi dong
Private mCounts As Object       ' Scripting.Dictionary: id nut -> so lan bam

' ===================================================================== RIBBON

' Moi nut Ribbon goi WFU_OnAction; tag cua nut chua ten thu tuc goc (VD WordFixProModule.WFP_RibbonSafe).
Public Sub WFU_OnAction(ByVal control As Office.IRibbonControl)
    Dim target As String
    target = control.Tag
    WFU_Track control.ID
    If Len(target) = 0 Then Exit Sub
    On Error GoTo RunFail
    Application.Run target, control
    Exit Sub
RunFail:
    WFP_MsgW «Không chạy được chức năng: » & target & vbCrLf & Err.Description, vbExclamation
End Sub

' Ribbon nap xong: du phong neu AutoExec khong chay.
Public Sub WFU_RibbonLoad(ByVal ribbon As Office.IRibbonUI)
    WFU_Log "RibbonLoad"
    WFU_ScheduleStartup
End Sub

Public Sub WFU_RibbonCheckUpdate(ByVal control As Office.IRibbonControl)
    WFU_Track control.ID
    If WFU_StatsEnabled() Then WFU_SendStats "manual"
    WFU_CheckUpdate True
End Sub

Public Sub WFU_RibbonPrivacy(ByVal control As Office.IRibbonControl)
    Dim ans As VbMsgBoxResult, msg As String, lastRes As String
    msg = «WordFix Pro gửi thống kê ẩn danh để tác giả biết số máy đang dùng, phiên bản và chức năng nào được dùng nhiều.» & vbCrLf & vbCrLf & _
        «Dữ liệu gửi: mã cài đặt ngẫu nhiên, phiên bản WordFix Pro, phiên bản Word/Windows, tên máy tính, tên trường (nếu đã nhập ở Thông tin đơn vị), số lần bấm từng nút.» & vbCrLf & _
        «KHÔNG gửi: nội dung tài liệu, tên tệp, API key Gemini, mật khẩu.» & vbCrLf & vbCrLf
    lastRes = WFU_IniGet("stats_result")
    If Len(lastRes) = 0 Then lastRes = «chưa gửi lần nào»
    If Len(WFU_STATS_URL) = 0 Then
        WFP_MsgW msg & «Bản cài này chưa cấu hình máy chủ thống kê nên không gửi dữ liệu.», vbInformation
    ElseIf WFU_StatsEnabled() Then
        msg = msg & «Trạng thái: ĐANG BẬT.» & vbCrLf & «Lần gửi gần nhất: » & lastRes & vbCrLf & vbCrLf & _
            «Yes = Gửi thử ngay     No = TẮT thống kê     Cancel = Đóng»
        ans = WFP_MsgW(msg, vbYesNoCancel + vbQuestion + vbDefaultButton3)
        If ans = vbYes Then
            WFU_SendStats "manual"
            WFP_MsgW «Kết quả gửi: » & WFU_IniGet("stats_result"), vbInformation
        ElseIf ans = vbNo Then
            WFU_SetStats False
        End If
    Else
        msg = msg & «Trạng thái: ĐANG TẮT.» & vbCrLf & «Bạn có muốn BẬT gửi thống kê để ủng hộ tác giả?»
        ans = WFP_MsgW(msg, vbYesNo + vbQuestion)
        If ans = vbYes Then WFU_SetStats True
    End If
End Sub

' ===================================================================== KHOI DONG

' Word tu chay AutoExec cua template trong thu muc STARTUP. Hoan vai giay de Word mo xong.
Public Sub AutoExec()
    WFU_Log "AutoExec"
    WFU_ScheduleStartup
End Sub

Private Sub WFU_ScheduleStartup()
    If mStarted Then Exit Sub
    mStarted = True
    On Error GoTo NoTimer
    Application.OnTime Now + TimeSerial(0, 0, 10), "WFU_StartupJob"
    Exit Sub
NoTimer:
    WFU_Log "OnTime loi: " & Err.Description
End Sub

Public Sub WFU_StartupJob()
    Dim today As String
    On Error GoTo Fail
    WFU_Log "StartupJob"
    WFU_FirstRunNotice
    today = Format$(Date, "yyyy-mm-dd")
    ' Thong ke: moi ngay 1 lan, chi danh dau khi gui THANH CONG (lan dau = "install").
    If WFU_StatsEnabled() And WFU_IniGet("last_stats") <> today Then
        WFU_SendStats IIf(Len(WFU_IniGet("first_sent")) = 0, "install", "daily")
    End If
    ' Cap nhat: moi ngay 1 lan.
    If WFU_IniGet("last_check") <> today Then
        WFU_IniSet "last_check", today
        WFU_CheckUpdate False
    End If
    Exit Sub
Fail:
    WFU_Log "StartupJob loi: " & Err.Description
End Sub

' ===================================================================== THONG KE

Public Sub WFU_Track(ByVal buttonId As String)
    On Error Resume Next
    If Not WFU_StatsEnabled() Then Exit Sub
    WFU_LoadCounts
    If mCounts.Exists(buttonId) Then
        mCounts(buttonId) = mCounts(buttonId) + 1
    Else
        mCounts.Add buttonId, 1
    End If
    WFU_SaveCounts
End Sub

Private Function WFU_StatsEnabled() As Boolean
    If Len(WFU_STATS_URL) = 0 Then Exit Function
    WFU_StatsEnabled = (WFU_IniGet("stats") <> "0")
End Function

Private Sub WFU_SetStats(ByVal enable As Boolean)
    WFU_IniSet "stats", IIf(enable, "1", "0")
    If enable Then
        WFP_MsgW «Đã BẬT thống kê ẩn danh. Cảm ơn bạn!», vbInformation
    Else
        WFP_MsgW «Đã TẮT thống kê. WordFix Pro sẽ không gửi dữ liệu sử dụng nữa (vẫn kiểm tra bản cập nhật).», vbInformation
    End If
End Sub

' Lan dau chay ma bo cai khong ghi lua chon (VD cai bang ban cu): hoi 1 lan.
Private Sub WFU_FirstRunNotice()
    Dim ans As VbMsgBoxResult
    If Len(WFU_STATS_URL) = 0 Then Exit Sub
    If Len(WFU_IniGet("stats")) > 0 Then Exit Sub
    ans = WFP_MsgW(«WordFix Pro muốn gửi thống kê ẩn danh (mã cài đặt ngẫu nhiên, phiên bản, tên máy, tên trường, số lần bấm từng nút) để tác giả cải tiến tiện ích.» & vbCrLf & _
        «Không gửi nội dung tài liệu hay API key. Có thể đổi lại bằng nút "Thống kê ẩn danh" trên thẻ WordFix Pro.» & vbCrLf & vbCrLf & _
        «Đồng ý gửi thống kê?», vbYesNo + vbQuestion)
    WFU_IniSet "stats", IIf(ans = vbYes, "1", "0")
End Sub

' Gui thong ke; ket qua ghi vao telemetry.ini (stats_result) va stats.log.
Private Function WFU_SendStats(ByVal ev As String) As Boolean
    Dim body As String, usage As String, st As Long, txt As String, errMsg As String
    If Not WFU_StatsEnabled() Then Exit Function
    usage = WFU_CountsJson()
    body = "{""id"":" & WFU_J(WFU_InstallId()) & _
        ",""ev"":" & WFU_J(ev) & _
        ",""ver"":" & WFU_J(WFU_VERSION) & _
        ",""word"":" & WFU_J(Application.Version & "." & Application.Build) & _
        ",""os"":" & WFU_J(WFU_OsName()) & _
        ",""pc"":" & WFU_J(Environ$("COMPUTERNAME")) & _
        ",""org"":" & WFU_J(WFU_OrgName()) & _
        ",""usage"":" & usage & "}"
    txt = WFU_Http("POST", WFU_STATS_URL, body, st, errMsg)
    If st >= 200 And st < 400 And Len(errMsg) = 0 Then
        WFU_ClearSent usage
        WFU_IniSet "first_sent", Format$(Now, "yyyy-mm-dd hh:nn")
        WFU_IniSet "last_stats", Format$(Date, "yyyy-mm-dd")
        WFU_IniSet "stats_result", Format$(Now, "dd/mm/yyyy hh:nn") & « - thành công (» & ev & ")"
        WFU_SendStats = True
    Else
        If Len(errMsg) = 0 Then errMsg = "HTTP " & st & " " & Left$(txt, 120)
        WFU_IniSet "stats_result", Format$(Now, "dd/mm/yyyy hh:nn") & « - LỖI: » & errMsg
    End If
    WFU_Log "stats " & ev & ": HTTP " & st & " " & errMsg
End Function

' Goi HTTP bat dong bo, cho toi da 20 giay nhung van xu ly giao dien (DoEvents) de Word khong bi treo.
Private Function WFU_Http(ByVal method As String, ByVal url As String, ByVal body As String, ByRef st As Long, ByRef errMsg As String) As String
    Dim req As Object, t0 As Date
    st = 0
    errMsg = ""
    If mBusy Then
        errMsg = "busy"
        Exit Function
    End If
    mBusy = True
    On Error GoTo Fail
    Set req = CreateObject("WinHttp.WinHttpRequest.5.1")
    req.SetTimeouts 5000, 5000, 10000, 15000
    req.Option(6) = True    ' WinHttpRequestOption_EnableRedirects (Apps Script tra 302)
    req.Open method, url, True
    req.SetRequestHeader "User-Agent", "WordFixPro/" & WFU_VERSION
    If method = "POST" Then
        req.SetRequestHeader "Content-Type", "text/plain; charset=utf-8"
        req.Send body
    Else
        req.SetRequestHeader "Accept", "application/vnd.github+json"
        req.Send
    End If
    t0 = Now
    Do
        If req.WaitForResponse(0.2) Then Exit Do
        DoEvents
        If DateDiff("s", t0, Now) > 20 Then
            req.Abort
            errMsg = «hết thời gian chờ»
            GoTo Done
        End If
    Loop
    st = req.Status
    WFU_Http = req.ResponseText
Done:
    mBusy = False
    Exit Function
Fail:
    errMsg = Err.Description
    If Len(errMsg) = 0 Then errMsg = «không kết nối được»
    mBusy = False
End Function

Private Function WFU_InstallId() As String
    Dim s As String, i As Long
    s = WFU_IniGet("id")
    If Len(s) >= 16 Then
        WFU_InstallId = s
        Exit Function
    End If
    Randomize
    For i = 1 To 24
        s = s & Mid$("0123456789abcdef", Int(Rnd * 16) + 1, 1)
    Next i
    WFU_IniSet "id", s
    WFU_InstallId = s
End Function

Private Function WFU_OsName() As String
    On Error Resume Next
    WFU_OsName = Application.System.OperatingSystem & " " & Application.System.Version
End Function

Private Function WFU_OrgName() As String
    Dim lines As Variant, i As Long, l As String
    On Error Resume Next
    lines = Split(Replace$(WFP_ReadText(WFP_DataDir() & "\donvi.txt"), vbCr, ""), vbLf)
    For i = LBound(lines) To UBound(lines)
        l = CStr(lines(i))
        If UCase$(Left$(l, 7)) = "TRUONG=" Then
            WFU_OrgName = Left$(Trim$(Mid$(l, 8)), 120)
            Exit Function
        End If
    Next i
End Function

Private Sub WFU_LoadCounts()
    Dim lines As Variant, i As Long, l As String, p As Long
    If Not mCounts Is Nothing Then Exit Sub
    Set mCounts = CreateObject("Scripting.Dictionary")
    lines = Split(Replace$(WFP_ReadText(WFP_DataDir() & "\usage-pending.txt"), vbCr, ""), vbLf)
    For i = LBound(lines) To UBound(lines)
        l = CStr(lines(i))
        p = InStr(l, "=")
        If p > 1 Then
            If IsNumeric(Mid$(l, p + 1)) Then mCounts(Left$(l, p - 1)) = CLng(Mid$(l, p + 1))
        End If
    Next i
End Sub

Private Sub WFU_SaveCounts()
    Dim k As Variant, s As String
    For Each k In mCounts.Keys
        If mCounts(k) > 0 Then s = s & k & "=" & mCounts(k) & vbCrLf
    Next k
    WFP_WriteText WFP_DataDir() & "\usage-pending.txt", s
End Sub

Private Function WFU_CountsJson() As String
    Dim k As Variant, s As String
    WFU_LoadCounts
    For Each k In mCounts.Keys
        If mCounts(k) > 0 Then
            If Len(s) > 0 Then s = s & ","
            s = s & WFU_J(CStr(k)) & ":" & CLng(mCounts(k))
        End If
    Next k
    WFU_CountsJson = "{" & s & "}"
End Function

' Tru di so lan da gui thanh cong (giu lai so lan bam phat sinh trong luc gui).
Private Sub WFU_ClearSent(ByVal usage As String)
    Dim parts As Variant, i As Long, kv As String, p As Long, k As String, n As Long
    WFU_LoadCounts
    usage = Mid$(usage, 2, Len(usage) - 2)
    If Len(usage) = 0 Then Exit Sub
    parts = Split(usage, ",")
    For i = LBound(parts) To UBound(parts)
        kv = CStr(parts(i))
        p = InStrRev(kv, ":")
        If p > 2 Then
            k = Mid$(kv, 2, p - 3)
            n = CLng(Mid$(kv, p + 1))
            If mCounts.Exists(k) Then mCounts(k) = mCounts(k) - n
        End If
    Next i
    WFU_SaveCounts
End Sub

' ===================================================================== CAP NHAT

Public Sub WFU_CheckUpdate(ByVal manual As Boolean)
    Dim st As Long, txt As String, errMsg As String
    If manual Then Application.StatusBar = «WordFix Pro: đang kiểm tra bản cập nhật...»
    txt = WFU_Http("GET", "https://api.github.com/repos/" & WFU_GITHUB_REPO & "/releases/latest", "", st, errMsg)
    If manual Then Application.StatusBar = ""
    WFU_Log "update: HTTP " & st & " " & errMsg
    If Len(errMsg) > 0 Then
        If manual Then WFP_MsgW «Không kết nối được máy chủ cập nhật (GitHub). Kiểm tra Internet rồi thử lại.» & vbCrLf & errMsg, vbExclamation
        Exit Sub
    End If
    WFU_HandleRelease st, txt, manual
End Sub

Private Sub WFU_HandleRelease(ByVal st As Long, ByVal txt As String, ByVal manual As Boolean)
    Dim tag As String, url As String, notes As String, ans As VbMsgBoxResult
    If manual Then Application.StatusBar = ""
    If st = 404 Then
        If manual Then WFP_MsgW «Chưa có bản phát hành nào trên máy chủ. Bạn đang dùng phiên bản » & WFU_VERSION & ".", vbInformation
        Exit Sub
    End If
    If st <> 200 Then
        If manual Then WFP_MsgW «Máy chủ cập nhật trả lỗi HTTP » & st & «. Vui lòng thử lại sau.», vbExclamation
        Exit Sub
    End If
    tag = WFU_JsonStr(txt, "tag_name")
    url = WFU_JsonStr(txt, "html_url")
    notes = WFU_JsonStr(txt, "body")
    If Len(notes) > 900 Then notes = Left$(notes, 900) & "..."
    If Len(url) = 0 Then url = "https://github.com/" & WFU_GITHUB_REPO & "/releases/latest"
    If WFU_CompareVer(tag, WFU_VERSION) <= 0 Then
        If manual Then WFP_MsgW «Bạn đang dùng phiên bản mới nhất (» & WFU_VERSION & ").", vbInformation
        Exit Sub
    End If
    If Not manual And WFU_IniGet("skip_ver") = tag Then Exit Sub
    ans = WFP_MsgW(«Đã có phiên bản mới WordFix Pro » & tag & «  (bạn đang dùng » & WFU_VERSION & ")." & vbCrLf & vbCrLf & _
        IIf(Len(notes) > 0, «Có gì mới:» & vbCrLf & notes & vbCrLf & vbCrLf, "") & _
        «Mở trang tải bản cài đặt mới? (Chọn No để bỏ qua bản này, Cancel để nhắc lại sau)», vbYesNoCancel + vbInformation)
    If ans = vbYes Then
        WFU_Track "update_open"
        On Error Resume Next
        ThisDocument.FollowHyperlink Address:=url, NewWindow:=True
        If Err.Number <> 0 Then WFP_MsgW «Hãy mở trình duyệt và vào địa chỉ:» & vbCrLf & url, vbInformation
    ElseIf ans = vbNo Then
        WFU_IniSet "skip_ver", tag
    End If
End Sub

' So sanh "v2.3.1" voi "2.3.0": >0 neu a moi hon b.
Private Function WFU_CompareVer(ByVal a As String, ByVal b As String) As Long
    Dim pa As Variant, pb As Variant, i As Long, x As Long, y As Long
    a = Replace$(LCase$(Trim$(a)), "v", "")
    b = Replace$(LCase$(Trim$(b)), "v", "")
    pa = Split(a & ".0.0.0", ".")
    pb = Split(b & ".0.0.0", ".")
    For i = 0 To 3
        x = Val(pa(i))
        y = Val(pb(i))
        If x <> y Then
            WFU_CompareVer = IIf(x > y, 1, -1)
            Exit Function
        End If
    Next i
End Function

' ===================================================================== TIEN ICH

' Lay gia tri chuoi cap dau tien cua khoa (du cho JSON don gian cua GitHub).
Private Function WFU_JsonStr(ByVal s As String, ByVal key As String) As String
    Dim p As Long, i As Long, ch As String, out As String
    p = InStr(s, """" & key & """")
    If p = 0 Then Exit Function
    p = InStr(p + Len(key) + 2, s, ":")
    If p = 0 Then Exit Function
    p = p + 1
    Do While p <= Len(s) And (Mid$(s, p, 1) = " " Or Mid$(s, p, 1) = vbTab)
        p = p + 1
    Loop
    If Mid$(s, p, 1) <> """" Then Exit Function
    i = p + 1
    Do While i <= Len(s)
        ch = Mid$(s, i, 1)
        If ch = """" Then Exit Do
        If ch = "\" Then
            i = i + 1
            ch = Mid$(s, i, 1)
            Select Case ch
                Case "n"
                    out = out & vbCrLf
                Case "r", "t"
                    out = out & " "
                Case "u"
                    out = out & ChrW$(CLng("&H0000" & Mid$(s, i + 1, 4)))
                    i = i + 4
                Case Else
                    out = out & ch
            End Select
        Else
            out = out & ch
        End If
        i = i + 1
    Loop
    WFU_JsonStr = Replace$(out, vbCrLf & vbCrLf & vbCrLf, vbCrLf & vbCrLf)
End Function

' Chuoi JSON thuan ASCII (ky tu co dau -> \uXXXX) de gui an toan.
Private Function WFU_J(ByVal s As String) As String
    Dim i As Long, c As Long, ch As String, out As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        c = AscW(ch) And &HFFFF&
        If ch = """" Or ch = "\" Then
            out = out & "\" & ch
        ElseIf c < 32 Or c > 126 Then
            out = out & "\u" & Right$("000" & Hex$(c), 4)
        Else
            out = out & ch
        End If
    Next i
    WFU_J = """" & out & """"
End Function

Private Function WFU_IniPath() As String
    WFU_IniPath = WFP_DataDir() & "\telemetry.ini"
End Function

Public Function WFU_IniGet(ByVal k As String) As String
    Dim lines As Variant, i As Long, l As String
    lines = Split(Replace$(WFP_ReadText(WFU_IniPath()), vbCr, ""), vbLf)
    For i = LBound(lines) To UBound(lines)
        l = CStr(lines(i))
        If LCase$(Left$(l, Len(k) + 1)) = LCase$(k) & "=" Then
            WFU_IniGet = Trim$(Mid$(l, Len(k) + 2))
            Exit Function
        End If
    Next i
End Function

Public Sub WFU_IniSet(ByVal k As String, ByVal v As String)
    Dim lines As Variant, i As Long, l As String, out As String, found As Boolean
    lines = Split(Replace$(WFP_ReadText(WFU_IniPath()), vbCr, ""), vbLf)
    For i = LBound(lines) To UBound(lines)
        l = CStr(lines(i))
        If LCase$(Left$(l, Len(k) + 1)) = LCase$(k) & "=" Then
            out = out & k & "=" & v & vbCrLf
            found = True
        ElseIf Len(Trim$(l)) > 0 Then
            out = out & l & vbCrLf
        End If
    Next i
    If Not found Then out = out & k & "=" & v & vbCrLf
    WFP_WriteText WFU_IniPath(), out
End Sub

' Ghi nhat ky chan doan vao %LOCALAPPDATA%\WordFixPro\stats.log (khong chua du lieu ca nhan).
Private Sub WFU_Log(ByVal msg As String)
    Dim f As Integer, path As String
    On Error Resume Next
    path = WFP_DataDir() & "\stats.log"
    If Len(Dir$(path)) > 0 Then
        If FileLen(path) > 65536 Then Kill path
    End If
    f = FreeFile
    Open path For Append As #f
    Print #f, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " v" & WFU_VERSION & " " & msg
    Close #f
End Sub
