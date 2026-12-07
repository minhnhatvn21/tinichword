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
    WFP_MsgW WFPU("Kh\u00F4ng ch\u1EA1y \u0111\u01B0\u1EE3c ch\u1EE9c n\u0103ng: ") & target & vbCrLf & Err.Description, vbExclamation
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
    msg = WFPU("WordFix Pro g\u1EEDi th\u1ED1ng k\u00EA \u1EA9n danh \u0111\u1EC3 t\u00E1c gi\u1EA3 bi\u1EBFt s\u1ED1 m\u00E1y \u0111ang d\u00F9ng, phi\u00EAn b\u1EA3n v\u00E0 ch\u1EE9c n\u0103ng n\u00E0o \u0111\u01B0\u1EE3c d\u00F9ng nhi\u1EC1u.") & vbCrLf & vbCrLf & _
        WFPU("D\u1EEF li\u1EC7u g\u1EEDi: m\u00E3 c\u00E0i \u0111\u1EB7t ng\u1EABu nhi\u00EAn, phi\u00EAn b\u1EA3n WordFix Pro, phi\u00EAn b\u1EA3n Word/Windows, t\u00EAn m\u00E1y t\u00EDnh, t\u00EAn tr\u01B0\u1EDDng (n\u1EBFu \u0111\u00E3 nh\u1EADp \u1EDF Th\u00F4ng tin \u0111\u01A1n v\u1ECB), s\u1ED1 l\u1EA7n b\u1EA5m t\u1EEBng n\u00FAt.") & vbCrLf & _
        WFPU("KH\u00D4NG g\u1EEDi: n\u1ED9i dung t\u00E0i li\u1EC7u, t\u00EAn t\u1EC7p, API key Gemini, m\u1EADt kh\u1EA9u.") & vbCrLf & vbCrLf
    lastRes = WFU_IniGet("stats_result")
    If Len(lastRes) = 0 Then lastRes = WFPU("ch\u01B0a g\u1EEDi l\u1EA7n n\u00E0o")
    If Len(WFU_STATS_URL) = 0 Then
        WFP_MsgW msg & WFPU("B\u1EA3n c\u00E0i n\u00E0y ch\u01B0a c\u1EA5u h\u00ECnh m\u00E1y ch\u1EE7 th\u1ED1ng k\u00EA n\u00EAn kh\u00F4ng g\u1EEDi d\u1EEF li\u1EC7u."), vbInformation
    ElseIf WFU_StatsEnabled() Then
        msg = msg & WFPU("Tr\u1EA1ng th\u00E1i: \u0110ANG B\u1EACT.") & vbCrLf & WFPU("L\u1EA7n g\u1EEDi g\u1EA7n nh\u1EA5t: ") & lastRes & vbCrLf & vbCrLf & _
            WFPU("Yes = G\u1EEDi th\u1EED ngay     No = T\u1EAET th\u1ED1ng k\u00EA     Cancel = \u0110\u00F3ng")
        ans = WFP_MsgW(msg, vbYesNoCancel + vbQuestion + vbDefaultButton3)
        If ans = vbYes Then
            WFU_SendStats "manual"
            WFP_MsgW WFPU("K\u1EBFt qu\u1EA3 g\u1EEDi: ") & WFU_IniGet("stats_result"), vbInformation
        ElseIf ans = vbNo Then
            WFU_SetStats False
        End If
    Else
        msg = msg & WFPU("Tr\u1EA1ng th\u00E1i: \u0110ANG T\u1EAET.") & vbCrLf & WFPU("B\u1EA1n c\u00F3 mu\u1ED1n B\u1EACT g\u1EEDi th\u1ED1ng k\u00EA \u0111\u1EC3 \u1EE7ng h\u1ED9 t\u00E1c gi\u1EA3?")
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
        WFP_MsgW WFPU("\u0110\u00E3 B\u1EACT th\u1ED1ng k\u00EA \u1EA9n danh. C\u1EA3m \u01A1n b\u1EA1n!"), vbInformation
    Else
        WFP_MsgW WFPU("\u0110\u00E3 T\u1EAET th\u1ED1ng k\u00EA. WordFix Pro s\u1EBD kh\u00F4ng g\u1EEDi d\u1EEF li\u1EC7u s\u1EED d\u1EE5ng n\u1EEFa (v\u1EABn ki\u1EC3m tra b\u1EA3n c\u1EADp nh\u1EADt)."), vbInformation
    End If
End Sub

' Lan dau chay ma bo cai khong ghi lua chon (VD cai bang ban cu): hoi 1 lan.
Private Sub WFU_FirstRunNotice()
    Dim ans As VbMsgBoxResult
    If Len(WFU_STATS_URL) = 0 Then Exit Sub
    If Len(WFU_IniGet("stats")) > 0 Then Exit Sub
    ans = WFP_MsgW(WFPU("WordFix Pro mu\u1ED1n g\u1EEDi th\u1ED1ng k\u00EA \u1EA9n danh (m\u00E3 c\u00E0i \u0111\u1EB7t ng\u1EABu nhi\u00EAn, phi\u00EAn b\u1EA3n, t\u00EAn m\u00E1y, t\u00EAn tr\u01B0\u1EDDng, s\u1ED1 l\u1EA7n b\u1EA5m t\u1EEBng n\u00FAt) \u0111\u1EC3 t\u00E1c gi\u1EA3 c\u1EA3i ti\u1EBFn ti\u1EC7n \u00EDch.") & vbCrLf & _
        WFPU("Kh\u00F4ng g\u1EEDi n\u1ED9i dung t\u00E0i li\u1EC7u hay API key. C\u00F3 th\u1EC3 \u0111\u1ED5i l\u1EA1i b\u1EB1ng n\u00FAt ""Th\u1ED1ng k\u00EA \u1EA9n danh"" tr\u00EAn th\u1EBB WordFix Pro.") & vbCrLf & vbCrLf & _
        WFPU("\u0110\u1ED3ng \u00FD g\u1EEDi th\u1ED1ng k\u00EA?"), vbYesNo + vbQuestion)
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
        WFU_IniSet "stats_result", Format$(Now, "dd/mm/yyyy hh:nn") & WFPU(" - th\u00E0nh c\u00F4ng (") & ev & ")"
        WFU_SendStats = True
    Else
        If Len(errMsg) = 0 Then errMsg = "HTTP " & st & " " & Left$(txt, 120)
        WFU_IniSet "stats_result", Format$(Now, "dd/mm/yyyy hh:nn") & WFPU(" - L\u1ED6I: ") & errMsg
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
            errMsg = WFPU("h\u1EBFt th\u1EDDi gian ch\u1EDD")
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
    If Len(errMsg) = 0 Then errMsg = WFPU("kh\u00F4ng k\u1EBFt n\u1ED1i \u0111\u01B0\u1EE3c")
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
    If manual Then Application.StatusBar = WFPU("WordFix Pro: \u0111ang ki\u1EC3m tra b\u1EA3n c\u1EADp nh\u1EADt...")
    txt = WFU_Http("GET", "https://api.github.com/repos/" & WFU_GITHUB_REPO & "/releases/latest", "", st, errMsg)
    If manual Then Application.StatusBar = ""
    WFU_Log "update: HTTP " & st & " " & errMsg
    If Len(errMsg) > 0 Then
        If manual Then WFP_MsgW WFPU("Kh\u00F4ng k\u1EBFt n\u1ED1i \u0111\u01B0\u1EE3c m\u00E1y ch\u1EE7 c\u1EADp nh\u1EADt (GitHub). Ki\u1EC3m tra Internet r\u1ED3i th\u1EED l\u1EA1i.") & vbCrLf & errMsg, vbExclamation
        Exit Sub
    End If
    WFU_HandleRelease st, txt, manual
End Sub

Private Sub WFU_HandleRelease(ByVal st As Long, ByVal txt As String, ByVal manual As Boolean)
    Dim tag As String, url As String, notes As String, ans As VbMsgBoxResult
    If manual Then Application.StatusBar = ""
    If st = 404 Then
        If manual Then WFP_MsgW WFPU("Ch\u01B0a c\u00F3 b\u1EA3n ph\u00E1t h\u00E0nh n\u00E0o tr\u00EAn m\u00E1y ch\u1EE7. B\u1EA1n \u0111ang d\u00F9ng phi\u00EAn b\u1EA3n ") & WFU_VERSION & ".", vbInformation
        Exit Sub
    End If
    If st <> 200 Then
        If manual Then WFP_MsgW WFPU("M\u00E1y ch\u1EE7 c\u1EADp nh\u1EADt tr\u1EA3 l\u1ED7i HTTP ") & st & WFPU(". Vui l\u00F2ng th\u1EED l\u1EA1i sau."), vbExclamation
        Exit Sub
    End If
    tag = WFU_JsonStr(txt, "tag_name")
    url = WFU_JsonStr(txt, "html_url")
    notes = WFU_JsonStr(txt, "body")
    If Len(notes) > 900 Then notes = Left$(notes, 900) & "..."
    If Len(url) = 0 Then url = "https://github.com/" & WFU_GITHUB_REPO & "/releases/latest"
    If WFU_CompareVer(tag, WFU_VERSION) <= 0 Then
        If manual Then WFP_MsgW WFPU("B\u1EA1n \u0111ang d\u00F9ng phi\u00EAn b\u1EA3n m\u1EDBi nh\u1EA5t (") & WFU_VERSION & ").", vbInformation
        Exit Sub
    End If
    If Not manual And WFU_IniGet("skip_ver") = tag Then Exit Sub
    ans = WFP_MsgW(WFPU("\u0110\u00E3 c\u00F3 phi\u00EAn b\u1EA3n m\u1EDBi WordFix Pro ") & tag & WFPU("  (b\u1EA1n \u0111ang d\u00F9ng ") & WFU_VERSION & ")." & vbCrLf & vbCrLf & _
        IIf(Len(notes) > 0, WFPU("C\u00F3 g\u00EC m\u1EDBi:") & vbCrLf & notes & vbCrLf & vbCrLf, "") & _
        WFPU("M\u1EDF trang t\u1EA3i b\u1EA3n c\u00E0i \u0111\u1EB7t m\u1EDBi? (Ch\u1ECDn No \u0111\u1EC3 b\u1ECF qua b\u1EA3n n\u00E0y, Cancel \u0111\u1EC3 nh\u1EAFc l\u1EA1i sau)"), vbYesNoCancel + vbInformation)
    If ans = vbYes Then
        WFU_Track "update_open"
        On Error Resume Next
        ThisDocument.FollowHyperlink Address:=url, NewWindow:=True
        If Err.Number <> 0 Then WFP_MsgW WFPU("H\u00E3y m\u1EDF tr\u00ECnh duy\u1EC7t v\u00E0 v\u00E0o \u0111\u1ECBa ch\u1EC9:") & vbCrLf & url, vbInformation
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
