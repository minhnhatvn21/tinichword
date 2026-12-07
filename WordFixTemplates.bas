Attribute VB_Name = "WordFixTemplatesModule"
Option Explicit

' WordFix Pro 2.3 - Kho mau van ban cho giao vien, nha truong (chay hoan toan trong Word, khong goi tien trinh ngoai)
' Mau trinh bay theo the thuc Nghi dinh 30/2020/ND-CP; tu dien thong tin don vi tu cau hinh.

Private Const K_BODY As Long = 0
Private Const K_HEAD As Long = 1
Private Const K_CENTER As Long = 2
Private Const K_SIGN1 As Long = 3
Private Const K_RIGHT As Long = 4
Private Const K_HEADING As Long = 5
Private Const K_SIGN2 As Long = 6
Private Const K_SIGN3 As Long = 7
Private Const K_CELL As Long = 8

Public TP_N As Long
Public TP_Name() As String
Public TP_Group() As String
Public TP_IsUser() As Boolean
Private TP_Body() As String
Private TP_Idx() As String
Private TP_File() As String
Private TP_Keys() As String

Private mCfg As Object
Private mMapSrc As String
Private mMapDst As String

' ===================================================================== RIBBON

Public Sub WFP_RibbonTemplates(ByVal control As Office.IRibbonControl)
    WordFix_Templates
End Sub

Public Sub WFP_RibbonUnitInfo(ByVal control As Office.IRibbonControl)
    WordFix_UnitInfo
End Sub

Public Sub WordFix_Templates()
    On Error GoTo Failed
    Dim frm As Object
    Set frm = VBA.UserForms.Add("WFPTemplateForm")
    frm.Show
    Exit Sub
Failed:
    WFP_MsgW WFPU("Kh\u00F4ng m\u1EDF \u0111\u01B0\u1EE3c kho m\u1EABu v\u0103n b\u1EA3n: ") & Err.Description, vbExclamation
End Sub

Public Sub WordFix_UnitInfo()
    On Error GoTo Failed
    Dim frm As Object
    Set frm = VBA.UserForms.Add("WFPUnitForm")
    frm.Show
    Exit Sub
Failed:
    WFP_MsgW WFPU("Kh\u00F4ng m\u1EDF \u0111\u01B0\u1EE3c c\u1EEDa s\u1ED5 th\u00F4ng tin \u0111\u01A1n v\u1ECB: ") & Err.Description, vbExclamation
End Sub

' ===================================================================== CAU HINH THONG TIN DON VI

Public Function TP_CfgKeys() As Variant
    TP_CfgKeys = Array("COQUAN", "TRUONG", "TRUONG_VT", "DIADANH", "HIEUTRUONG", "HOTEN", "CHUCVU", "TO", "MON", "LOP", "SDT", "EMAIL")
End Function

Public Function TP_CfgLabel(ByVal k As String) As String
    Select Case k
        Case "COQUAN": TP_CfgLabel = WFPU("C\u01A1 quan ch\u1EE7 qu\u1EA3n (VD: S\u1EDE GD&\u0110T L\u00C2M \u0110\u1ED2NG)")
        Case "TRUONG": TP_CfgLabel = WFPU("T\u00EAn tr\u01B0\u1EDDng/\u0111\u01A1n v\u1ECB (VD: TR\u01AF\u1EDCNG THPT \u0110\u1EAEK MIL)")
        Case "TRUONG_VT": TP_CfgLabel = WFPU("Vi\u1EBFt t\u1EAFt trong s\u1ED1 k\u00FD hi\u1EC7u (VD: THPT\u0110M)")
        Case "DIADANH": TP_CfgLabel = WFPU("\u0110\u1ECBa danh ghi ng\u00E0y th\u00E1ng (VD: \u0110\u1EAFk Mil)")
        Case "HIEUTRUONG": TP_CfgLabel = WFPU("H\u1ECD v\u00E0 t\u00EAn Hi\u1EC7u tr\u01B0\u1EDFng")
        Case "HOTEN": TP_CfgLabel = WFPU("H\u1ECD v\u00E0 t\u00EAn c\u1EE7a b\u1EA1n")
        Case "CHUCVU": TP_CfgLabel = WFPU("Ch\u1EE9c v\u1EE5 (VD: Gi\u00E1o vi\u00EAn, T\u1ED5 tr\u01B0\u1EDFng)")
        Case "TO": TP_CfgLabel = WFPU("T\u1ED5 chuy\u00EAn m\u00F4n (VD: To\u00E1n - Tin)")
        Case "MON": TP_CfgLabel = WFPU("M\u00F4n gi\u1EA3ng d\u1EA1y")
        Case "LOP": TP_CfgLabel = WFPU("L\u1EDBp ch\u1EE7 nhi\u1EC7m")
        Case "SDT": TP_CfgLabel = WFPU("S\u1ED1 \u0111i\u1EC7n tho\u1EA1i")
        Case "EMAIL": TP_CfgLabel = WFPU("Email")
    End Select
End Function

Private Function TP_CfgPath() As String
    TP_CfgPath = WFP_DataDir() & "\donvi.txt"
End Function

Private Sub TP_CfgLoad()
    Dim lines As Variant, i As Long, l As String, p As Long
    Set mCfg = CreateObject("Scripting.Dictionary")
    mCfg.CompareMode = 1
    lines = Split(Replace$(WFP_ReadText(TP_CfgPath()), vbCr, ""), vbLf)
    For i = LBound(lines) To UBound(lines)
        l = CStr(lines(i))
        p = InStr(l, "=")
        If p > 1 Then
            If mCfg.Exists(Trim$(Left$(l, p - 1))) Then mCfg.Remove Trim$(Left$(l, p - 1))
            mCfg.Add Trim$(Left$(l, p - 1)), Trim$(Mid$(l, p + 1))
        End If
    Next i
End Sub

Public Function TP_CfgGet(ByVal k As String) As String
    If mCfg Is Nothing Then TP_CfgLoad
    If mCfg.Exists(k) Then TP_CfgGet = mCfg(k)
End Function

Public Sub TP_CfgSet(ByVal k As String, ByVal v As String)
    If mCfg Is Nothing Then TP_CfgLoad
    v = Trim$(Replace$(Replace$(Replace$(v, vbCr, " "), vbLf, " "), vbTab, " "))
    If mCfg.Exists(k) Then mCfg.Remove k
    mCfg.Add k, v
End Sub

Public Function TP_CfgSave() As Boolean
    Dim keys As Variant, i As Long, out As String
    If mCfg Is Nothing Then TP_CfgLoad
    keys = TP_CfgKeys()
    For i = LBound(keys) To UBound(keys)
        out = out & keys(i) & "=" & TP_CfgGet(CStr(keys(i))) & vbCrLf
    Next i
    TP_CfgSave = WFP_WriteText(TP_CfgPath(), out)
End Function

Private Function TP_Two(ByVal n As Long) As String
    TP_Two = Right$("0" & CStr(n), 2)
End Function

Public Function TP_DatePhrase() As String
    Dim d As Long, m As Long, ds As String, ms As String
    d = Day(Date)
    m = Month(Date)
    If d < 10 Then ds = TP_Two(d) Else ds = CStr(d)
    If m < 3 Then ms = TP_Two(m) Else ms = CStr(m)
    TP_DatePhrase = WFPU("ng\u00E0y ") & ds & WFPU(" th\u00E1ng ") & ms & WFPU(" n\u0103m ") & Year(Date)
End Function

Private Function TP_SchoolYear() As String
    Dim y As Long
    y = Year(Date)
    If Month(Date) >= 8 Then TP_SchoolYear = y & "-" & (y + 1) Else TP_SchoolYear = (y - 1) & "-" & y
End Function

' Thay truong giu cho bang thong tin don vi; blankEmpty = True: de trong khi chua cau hinh
Public Function TP_Fill(ByVal s As String, Optional ByVal blankEmpty As Boolean = False) As String
    Dim keys As Variant, i As Long, v As String
    If InStr(s, "{") = 0 Then
        TP_Fill = s
        Exit Function
    End If
    keys = TP_CfgKeys()
    For i = LBound(keys) To UBound(keys)
        If InStr(s, "{" & keys(i) & "}") > 0 Then
            v = TP_CfgGet(CStr(keys(i)))
            If Len(v) = 0 And Not blankEmpty Then v = ChrW$(&H2026) & ChrW$(&H2026) & ChrW$(&H2026) & ChrW$(&H2026)
            s = Replace$(s, "{" & keys(i) & "}", v)
        End If
    Next i
    s = Replace$(s, "{NGAY}", TP_DatePhrase())
    s = Replace$(s, "{NAMHOC}", TP_SchoolYear())
    s = Replace$(s, "{NAM}", CStr(Year(Date)))
    TP_Fill = s
End Function

' ===================================================================== DOC KHO MAU & TIM KIEM

Private Sub TP_InitMap()
    If Len(mMapSrc) > 0 Then Exit Sub
    mMapSrc = WFPU("\u00E0\u00E1\u1EA3\u00E3\u1EA1\u0103\u1EB1\u1EAF\u1EB3\u1EB5\u1EB7\u00E2\u1EA7\u1EA5\u1EA9\u1EAB\u1EAD\u00E8\u00E9\u1EBB\u1EBD\u1EB9\u00EA\u1EC1\u1EBF\u1EC3\u1EC5\u1EC7\u00EC\u00ED\u1EC9\u0129\u1ECB\u00F2\u00F3\u1ECF\u00F5\u1ECD\u00F4\u1ED3\u1ED1\u1ED5\u1ED7\u1ED9\u01A1\u1EDD\u1EDB\u1EDF\u1EE1\u1EE3\u00F9\u00FA\u1EE7\u0169\u1EE5\u01B0\u1EEB\u1EE9\u1EED\u1EEF\u1EF1\u1EF3\u00FD\u1EF7\u1EF9\u1EF5\u0111") & WFPU("\u00C0\u00C1\u1EA2\u00C3\u1EA0\u0102\u1EB0\u1EAE\u1EB2\u1EB4\u1EB6\u00C2\u1EA6\u1EA4\u1EA8\u1EAA\u1EAC\u00C8\u00C9\u1EBA\u1EBC\u1EB8\u00CA\u1EC0\u1EBE\u1EC2\u1EC4\u1EC6\u00CC\u00CD\u1EC8\u0128\u1ECA\u00D2\u00D3\u1ECE\u00D5\u1ECC\u00D4\u1ED2\u1ED0\u1ED4\u1ED6\u1ED8\u01A0\u1EDC\u1EDA\u1EDE\u1EE0\u1EE2\u00D9\u00DA\u1EE6\u0168\u1EE4\u01AF\u1EEA\u1EE8\u1EEC\u1EEE\u1EF0\u1EF2\u00DD\u1EF6\u1EF8\u1EF4\u0110")
    mMapDst = "aaaaaaaaaaaaaaaaaeeeeeeeeeeeiiiiiooooooooooooooooouuuuuuuuuuuyyyyyd"
    mMapDst = mMapDst & UCase$(mMapDst)
End Sub

' Chuyen ve chu thuong khong dau de tim kiem
Public Function TP_Norm(ByVal s As String) As String
    Dim k As Long
    TP_InitMap
    For k = 1 To Len(mMapSrc)
        If InStr(1, s, Mid$(mMapSrc, k, 1), vbBinaryCompare) > 0 Then s = Replace$(s, Mid$(mMapSrc, k, 1), Mid$(mMapDst, k, 1))
    Next k
    TP_Norm = LCase$(s)
End Function

Private Sub TP_Add(ByVal nm As String, ByVal grp As String, ByVal keys As String, ByVal body As String, ByVal isUser As Boolean, ByVal fileName As String)
    If TP_N > UBound(TP_Name) Then
        ReDim Preserve TP_Name(0 To TP_N * 2)
        ReDim Preserve TP_Group(0 To TP_N * 2)
        ReDim Preserve TP_IsUser(0 To TP_N * 2)
        ReDim Preserve TP_Body(0 To TP_N * 2)
        ReDim Preserve TP_Idx(0 To TP_N * 2)
        ReDim Preserve TP_File(0 To TP_N * 2)
        ReDim Preserve TP_Keys(0 To TP_N * 2)
    End If
    TP_Name(TP_N) = nm
    TP_Group(TP_N) = grp
    TP_Keys(TP_N) = keys
    TP_Body(TP_N) = body
    TP_IsUser(TP_N) = isUser
    TP_File(TP_N) = fileName
    TP_Idx(TP_N) = " " & TP_Norm(nm & " " & grp & " " & keys) & " "
    TP_N = TP_N + 1
End Sub

Public Function TP_UserGroup() As String
    TP_UserGroup = WFPU("M\u1EABu c\u1EE7a t\u00F4i")
End Function

Private Function TP_UserDir() As String
    TP_UserDir = WFP_DataDir() & "\mau-cua-toi"
End Function

Private Function TP_UserIndexPath() As String
    TP_UserIndexPath = TP_UserDir() & "\danh-sach.txt"
End Function

' Nap toan bo mau: kho co san + mau cua toi. Tra ve thong bao loi (rong neu thanh cong)
Public Function TP_LoadAll() As String
    Dim txt As String, lines As Variant, i As Long, l As String, parts As Variant
    Dim nm As String, grp As String, keys As String, body As String, inTpl As Boolean
    TP_N = 0
    ReDim TP_Name(0 To 127)
    ReDim TP_Group(0 To 127)
    ReDim TP_IsUser(0 To 127)
    ReDim TP_Body(0 To 127)
    ReDim TP_Idx(0 To 127)
    ReDim TP_File(0 To 127)
    ReDim TP_Keys(0 To 127)
    txt = WFP_ReadText(WFP_DataDir() & "\mau-van-ban.txt")
    If Len(txt) = 0 Then TP_LoadAll = WFPU("Kh\u00F4ng t\u00ECm th\u1EA5y t\u1EC7p m\u1EABu: ") & WFP_DataDir() & WFPU("\mau-van-ban.txt. H\u00E3y c\u00E0i l\u1EA1i WordFix Pro.")
    lines = Split(Replace$(txt, vbCr, ""), vbLf)
    For i = LBound(lines) To UBound(lines)
        l = CStr(lines(i))
        If Left$(l, 2) = "@@" Then
            If inTpl Then TP_Add nm, grp, keys, body, False, ""
            parts = Split(Mid$(l, 3) & "||", "|")
            nm = Trim$(parts(0))
            grp = Trim$(parts(1))
            keys = Trim$(parts(2))
            body = ""
            inTpl = True
        ElseIf inTpl And Left$(l, 2) <> "# " And Len(Trim$(l)) > 0 Then
            If Len(body) > 0 Then body = body & vbLf
            body = body & l
        End If
    Next i
    If inTpl Then TP_Add nm, grp, keys, body, False, ""
    ' Mau cua toi
    txt = WFP_ReadText(TP_UserIndexPath())
    lines = Split(Replace$(txt, vbCr, ""), vbLf)
    For i = LBound(lines) To UBound(lines)
        l = CStr(lines(i))
        parts = Split(l & "|", "|")
        If Len(Trim$(parts(0))) > 0 And Len(Trim$(parts(1))) > 0 Then
            TP_Add Trim$(parts(0)), TP_UserGroup(), "", "", True, Trim$(parts(1))
        End If
    Next i
End Function

Public Function TP_Groups() As Collection
    Dim col As New Collection, d As Object, i As Long
    Set d = CreateObject("Scripting.Dictionary")
    For i = 0 To TP_N - 1
        If Not d.Exists(TP_Group(i)) Then
            d.Add TP_Group(i), True
            col.Add TP_Group(i)
        End If
    Next i
    Set TP_Groups = col
End Function

' Tim mau: moi tu khoa (khong dau) deu phai xuat hien; ten mau khop duoc xep truoc
Public Function TP_Search(ByVal q As String, ByVal grp As String) As Collection
    Dim col As New Collection, terms As Variant, i As Long, j As Long, ok As Boolean, pass As Long, nmNorm As String, nameHit As Boolean
    q = Trim$(TP_Norm(q))
    Do While InStr(q, "  ") > 0
        q = Replace$(q, "  ", " ")
    Loop
    If Len(q) > 0 Then terms = Split(q, " ")
    For pass = 1 To 2
        For i = 0 To TP_N - 1
            If Len(grp) = 0 Or TP_Group(i) = grp Then
                ok = True
                nameHit = True
                If Len(q) > 0 Then
                    nmNorm = TP_Norm(TP_Name(i))
                    For j = LBound(terms) To UBound(terms)
                        If InStr(1, TP_Idx(i), terms(j), vbBinaryCompare) = 0 Then ok = False
                        If InStr(1, nmNorm, terms(j), vbBinaryCompare) = 0 Then nameHit = False
                    Next j
                End If
                If ok Then
                    If (pass = 1 And nameHit) Or (pass = 2 And Not nameHit) Then col.Add i
                End If
            End If
        Next i
    Next pass
    Set TP_Search = col
End Function

' ===================================================================== XEM TRUOC

Private Function TP_SplitArg(ByVal l As String) As String
    Dim p As Long
    p = InStr(l, ":")
    If p > 0 Then TP_SplitArg = Trim$(Mid$(l, p + 1))
End Function

Private Function TP_Tag(ByVal l As String) As String
    Dim p As Long
    If Left$(l, 1) <> "#" Then Exit Function
    p = InStr(l, ":")
    If p = 0 Then TP_Tag = Trim$(l) Else TP_Tag = Trim$(Left$(l, p - 1))
End Function

Private Function TP_SignName(ByVal spec As String, ByRef nm As String) As String
    Dim p As Long
    p = InStr(spec, "=")
    nm = ""
    If p > 0 Then
        nm = TP_Fill(Mid$(spec, p + 1), True)
        spec = Left$(spec, p - 1)
    ElseIf InStr(spec, WFPU("HI\u1EC6U TR\u01AF\u1EDENG")) > 0 Then
        nm = TP_CfgGet("HIEUTRUONG")
    End If
    TP_SignName = TP_Fill(spec, True)
End Function

Public Function TP_Preview(ByVal i As Long) As String
    Dim lines As Variant, k As Long, l As String, tg As String, a As String, out As String, parts As Variant, j As Long, nm As String
    If i < 0 Or i >= TP_N Then Exit Function
    If TP_IsUser(i) Then
        TP_Preview = WFPU("M\u1EAAU C\u1EE6A T\u00D4I: ") & TP_Name(i) & vbCrLf & vbCrLf & WFPU("M\u1EABu \u0111\u01B0\u1EE3c l\u01B0u d\u01B0\u1EDBi d\u1EA1ng t\u1EC7p Word v\u00E0 s\u1EBD \u0111\u01B0\u1EE3c ch\u00E8n nguy\u00EAn \u0111\u1ECBnh d\u1EA1ng (b\u1EA3ng, h\u00ECnh \u1EA3nh, ph\u00F4ng ch\u1EEF...).") & vbCrLf & vbCrLf & WFPU("C\u00E1c tr\u01B0\u1EDDng {TRUONG}, {HOTEN}, {NGAY}... trong m\u1EABu s\u1EBD t\u1EF1 thay b\u1EB1ng th\u00F4ng tin \u0111\u01A1n v\u1ECB.")
        Exit Function
    End If
    lines = Split(TP_Body(i), vbLf)
    For k = LBound(lines) To UBound(lines)
        l = CStr(lines(k))
        tg = TP_Tag(l)
        a = TP_Fill(TP_SplitArg(l))
        Select Case tg
            Case "#QH"
                out = out & WFPU("          C\u1ED8NG H\u00D2A X\u00C3 H\u1ED8I CH\u1EE6 NGH\u0128A VI\u1EC6T NAM") & vbCrLf & WFPU("                \u0110\u1ED9c l\u1EADp - T\u1EF1 do - H\u1EA1nh ph\u00FAc") & vbCrLf
            Case "#HD", "#HD2"
                parts = Split(a & "|", "|")
                If tg = "#HD" Then
                    out = out & TP_Fill("{COQUAN}") & WFPU("     C\u1ED8NG H\u00D2A X\u00C3 H\u1ED8I CH\u1EE6 NGH\u0128A VI\u1EC6T NAM") & vbCrLf & TP_Fill("{TRUONG}") & WFPU("     \u0110\u1ED9c l\u1EADp - T\u1EF1 do - H\u1EA1nh ph\u00FAc") & vbCrLf
                    out = out & parts(0) & "     " & TP_Fill("{DIADANH}, {NGAY}") & vbCrLf
                    If Len(parts(1)) > 0 Then out = out & parts(1) & vbCrLf
                Else
                    out = out & TP_Fill("{TRUONG}") & WFPU("     C\u1ED8NG H\u00D2A X\u00C3 H\u1ED8I CH\u1EE6 NGH\u0128A VI\u1EC6T NAM") & vbCrLf & parts(0) & WFPU("     \u0110\u1ED9c l\u1EADp - T\u1EF1 do - H\u1EA1nh ph\u00FAc") & vbCrLf
                    out = out & parts(1) & "     " & TP_Fill("{DIADANH}, {NGAY}") & vbCrLf
                End If
            Case "#T", "#S", "#C", "#K"
                out = out & "          " & a & vbCrLf
            Case "#R"
                out = out & "                              " & a & vbCrLf
            Case "#TB"
                out = out & "  | " & Replace$(a, "|", " | ") & " |" & vbCrLf
            Case "#KY"
                parts = Split(a & "|", "|")
                out = out & vbCrLf & "                              " & TP_SignName(CStr(parts(0)), nm) & vbCrLf
                If Len(nm) > 0 Then out = out & "                              " & nm & vbCrLf
                If Len(parts(1)) > 0 Then out = out & Replace$(parts(1), ";", vbCrLf) & vbCrLf
            Case "#KYD", "#KY2", "#KY3"
                parts = Split(a, "|")
                out = out & vbCrLf
                For j = LBound(parts) To UBound(parts)
                    out = out & "     " & TP_SignName(CStr(parts(j)), nm)
                    If Len(nm) > 0 Then out = out & " (" & nm & ")"
                Next j
                out = out & vbCrLf
            Case ""
                out = out & l & vbCrLf
            Case Else
                out = out & a & vbCrLf
        End Select
        If tg = "" Then
            ' dong noi dung: thay truong giu cho
            out = Left$(out, Len(out) - Len(l) - 2) & TP_Fill(l) & vbCrLf
        End If
    Next k
    TP_Preview = out
End Function

' ===================================================================== DUNG VAN BAN TRONG WORD

Private Sub TP_FmtPara(ByVal r As Range, ByVal kind As Long)
    On Error Resume Next
    r.Style = r.Document.Styles(wdStyleNormal)
    With r.ParagraphFormat
        .LeftIndent = 0
        .RightIndent = 0
        .FirstLineIndent = 0
        .SpaceBefore = 0
        .SpaceAfter = 0
        .LineSpacingRule = wdLineSpaceSingle
        .KeepWithNext = False
        .TabStops.ClearAll
        Select Case kind
            Case K_BODY
                .Alignment = wdAlignParagraphJustify
                .FirstLineIndent = CentimetersToPoints(1.27)
                .SpaceAfter = 6
                .LineSpacingRule = wdLineSpaceMultiple
                .LineSpacing = LinesToPoints(1.15)
            Case K_HEADING
                .Alignment = wdAlignParagraphJustify
                .SpaceBefore = 6
                .SpaceAfter = 3
                .KeepWithNext = True
            Case K_CENTER
                .Alignment = wdAlignParagraphCenter
                .SpaceAfter = 3
            Case K_RIGHT
                .Alignment = wdAlignParagraphRight
                .SpaceBefore = 6
                .SpaceAfter = 3
            Case K_HEAD
                .Alignment = wdAlignParagraphLeft
                .TabStops.Add CentimetersToPoints(3.6), wdAlignTabCenter
                .TabStops.Add CentimetersToPoints(11.8), wdAlignTabCenter
            Case K_SIGN1
                .Alignment = wdAlignParagraphLeft
                .TabStops.Add CentimetersToPoints(12), wdAlignTabCenter
            Case K_SIGN2
                .Alignment = wdAlignParagraphLeft
                .TabStops.Add CentimetersToPoints(4), wdAlignTabCenter
                .TabStops.Add CentimetersToPoints(12.25), wdAlignTabCenter
            Case K_SIGN3
                .Alignment = wdAlignParagraphLeft
                .TabStops.Add CentimetersToPoints(2.75), wdAlignTabCenter
                .TabStops.Add CentimetersToPoints(8.25), wdAlignTabCenter
                .TabStops.Add CentimetersToPoints(13.75), wdAlignTabCenter
            Case Else
                .Alignment = wdAlignParagraphLeft
        End Select
    End With
End Sub

' Dinh dang 1 doan: b dam, i nghieng, u gach chan, c in hoa, so = co chu
Private Sub TP_FmtSeg(ByVal rg As Range, ByVal f As String)
    Dim sz As Long, k As Long, digits As String
    If rg.End <= rg.Start Then Exit Sub
    For k = 1 To Len(f)
        If InStr("0123456789", Mid$(f, k, 1)) > 0 Then digits = digits & Mid$(f, k, 1)
    Next k
    sz = Val(digits)
    If sz > 0 Then rg.Font.Size = sz
    If InStr(f, "b") > 0 Then rg.Font.Bold = True
    If InStr(f, "i") > 0 Then rg.Font.Italic = True
    If InStr(f, "u") > 0 Then rg.Font.Underline = wdUnderlineSingle
    If InStr(f, "c") > 0 Then rg.Font.AllCaps = True
End Sub

' Chen 1 dong gom nhieu phan cach nhau bang Tab (dung cho tieu de 2 cot, chu ky)
Private Function TP_Line(ByVal doc As Document, ByRef pos As Long, ByVal kind As Long, ByVal lead As Boolean, ByVal parts As Variant, ByVal fmts As Variant) As Range
    Dim t As String, i As Long, n As Long, offs() As Long, lens() As Long, r As Range, s As String
    n = UBound(parts) - LBound(parts) + 1
    ReDim offs(0 To n - 1)
    ReDim lens(0 To n - 1)
    For i = 0 To n - 1
        If i > 0 Or lead Then t = t & vbTab
        s = CStr(parts(LBound(parts) + i))
        offs(i) = Len(t)
        lens(i) = Len(s)
        t = t & s
    Next i
    Set r = doc.Range(pos, pos)
    r.InsertAfter t & vbCr
    TP_FmtPara r, kind
    With r.Font
        .Name = "Times New Roman"
        .Size = 13
        .Bold = False
        .Italic = False
        .Underline = wdUnderlineNone
        .AllCaps = False
    End With
    For i = 0 To n - 1
        If lens(i) > 0 Then TP_FmtSeg doc.Range(r.Start + offs(i), r.Start + offs(i) + lens(i)), CStr(fmts(LBound(fmts) + i))
    Next i
    pos = r.End
    Set TP_Line = r
End Function

Private Function TP_Para(ByVal doc As Document, ByRef pos As Long, ByVal text As String, ByVal kind As Long, ByVal fmt As String) As Range
    Set TP_Para = TP_Line(doc, pos, kind, False, Array(text), Array(fmt))
End Function

Private Sub TP_FlushTable(ByVal doc As Document, ByRef pos As Long, ByVal rows As Collection)
    Dim tStart As Long, nc As Long, row As Variant, cells As Variant, k As Long, padded() As String, fm() As String, t As Table
    If rows.Count = 0 Then Exit Sub
    For Each row In rows
        cells = Split(CStr(row), "|")
        If UBound(cells) + 1 > nc Then nc = UBound(cells) + 1
    Next row
    tStart = pos
    For Each row In rows
        cells = Split(CStr(row), "|")
        ReDim padded(0 To nc - 1)
        ReDim fm(0 To nc - 1)
        For k = 0 To nc - 1
            If k <= UBound(cells) Then padded(k) = Trim$(CStr(cells(k)))
            fm(k) = "12"
        Next k
        TP_Line doc, pos, K_CELL, False, padded, fm
    Next row
    If nc < 2 Then Exit Sub
    Set t = doc.Range(tStart, pos).ConvertToTable(wdSeparateByTabs, , nc)
    On Error Resume Next
    t.Borders.Enable = True
    t.Range.Font.Size = 12
    t.Range.ParagraphFormat.SpaceBefore = 2
    t.Range.ParagraphFormat.SpaceAfter = 2
    t.Rows(1).Range.Font.Bold = True
    t.Rows(1).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
    t.Rows(1).HeadingFormat = True
    t.AutoFitBehavior wdAutoFitContent
    t.AutoFitBehavior wdAutoFitWindow
    t.Rows.AllowBreakAcrossPages = True
    On Error GoTo 0
    pos = t.Range.End
    Do While rows.Count > 0
        rows.Remove 1
    Loop
End Sub

' Khoi chu ky. mode: 1 = KY (co Noi nhan), 0 = KYD (1 cot), 2 = KY2, 3 = KY3
Private Sub TP_Sign(ByVal doc As Document, ByRef pos As Long, ByVal arg As String, ByVal mode As Long)
    Dim cols As Variant, n As Long, j As Long, k As Long, titles() As String, names() As String, nm As String
    Dim leftItems As Variant, nl As Long, rows As Long, parts() As String, fm() As String, r As Range, sz As String, p As Long
    Dim cell As String, f As String
    If mode = 1 Then
        p = InStr(arg, "|")
        If p > 0 Then
            leftItems = Split(TP_Fill(Mid$(arg, p + 1)), ";")
            nl = UBound(leftItems) + 1
            arg = Left$(arg, p - 1)
        End If
        cols = Array(arg)
    Else
        cols = Split(arg, "|")
    End If
    n = UBound(cols) - LBound(cols) + 1
    ReDim titles(0 To n - 1)
    ReDim names(0 To n - 1)
    For j = 0 To n - 1
        titles(j) = TP_SignName(CStr(cols(LBound(cols) + j)), nm)
        names(j) = nm
    Next j
    If mode = 3 Then sz = "11" Else sz = "13"
    rows = 5
    If nl > rows Then rows = nl
    For k = 0 To rows - 1
        If mode = 1 Then
            ReDim parts(0 To 1)
            ReDim fm(0 To 1)
            If k < nl Then
                parts(0) = Trim$(CStr(leftItems(k)))
                If k = 0 Then fm(0) = "bi12" Else fm(0) = "11"
            End If
        Else
            ReDim parts(0 To n - 1)
            ReDim fm(0 To n - 1)
        End If
        For j = 0 To n - 1
            cell = ""
            f = sz
            Select Case k
                Case 0
                    cell = titles(j)
                    f = "b" & sz
                Case 1
                    If mode <> 1 Then
                        cell = WFPU("(K\u00FD, ghi r\u00F5 h\u1ECD t\u00EAn)")
                        f = "i" & sz
                    End If
                Case 4
                    cell = names(j)
                    f = "b" & sz
            End Select
            If mode = 1 Then
                parts(1) = cell
                fm(1) = f
            Else
                parts(j) = cell
                fm(j) = f
            End If
        Next j
        Select Case mode
            Case 1
                Set r = TP_Line(doc, pos, K_SIGN1, False, parts, fm)
            Case 0
                Set r = TP_Line(doc, pos, K_SIGN1, True, parts, fm)
            Case 2
                Set r = TP_Line(doc, pos, K_SIGN2, True, parts, fm)
            Case Else
                Set r = TP_Line(doc, pos, K_SIGN3, True, parts, fm)
        End Select
        If k = 0 Then r.ParagraphFormat.SpaceBefore = 12
    Next k
End Sub

' Kiem tra/chuan bi vi tri chen. Tra ve False neu khong chen duoc
Private Function TP_Target(ByVal newDoc As Boolean, ByRef doc As Document, ByRef pos As Long) As Boolean
    Dim sel As Range
    If newDoc Then
        Set doc = Documents.Add
        With doc.PageSetup
            .PaperSize = wdPaperA4
            .TopMargin = CentimetersToPoints(2)
            .BottomMargin = CentimetersToPoints(2)
            .LeftMargin = CentimetersToPoints(3)
            .RightMargin = CentimetersToPoints(1.5)
        End With
        With doc.Styles(wdStyleNormal).Font
            .Name = "Times New Roman"
            .Size = 13
        End With
        pos = 0
        TP_Target = True
        Exit Function
    End If
    If Documents.Count = 0 Then
        WFP_MsgW WFPU("Vui l\u00F2ng m\u1EDF m\u1ED9t t\u00E0i li\u1EC7u Word tr\u01B0\u1EDBc, ho\u1EB7c ch\u1ECDn 'T\u1EA1o v\u0103n b\u1EA3n m\u1EDBi'."), vbExclamation
        Exit Function
    End If
    Set doc = ActiveDocument
    If doc.ReadOnly Or doc.ProtectionType <> wdNoProtection Then
        WFP_MsgW WFPU("T\u00E0i li\u1EC7u \u0111ang \u1EDF ch\u1EBF \u0111\u1ED9 ch\u1EC9 \u0111\u1ECDc ho\u1EB7c b\u1ECB kh\u00F3a. H\u00E3y ch\u1ECDn 'T\u1EA1o v\u0103n b\u1EA3n m\u1EDBi'."), vbExclamation
        Exit Function
    End If
    Set sel = Selection.Range
    If sel.StoryType <> wdMainTextStory Or sel.Information(wdWithInTable) Then
        WFP_MsgW WFPU("H\u00E3y \u0111\u1EB7t con tr\u1ECF \u1EDF n\u1ED9i dung ch\u00EDnh, ngo\u00E0i b\u1EA3ng, r\u1ED3i ch\u00E8n l\u1EA1i."), vbExclamation
        Exit Function
    End If
    pos = sel.Start
    If sel.Start <> sel.Paragraphs(1).Range.Start Then
        doc.Range(pos, pos).InsertAfter vbCr
        pos = pos + 1
    End If
    TP_Target = True
End Function

' Tao van ban tu mau i: newDoc = True tao tai lieu moi, False chen tai con tro
Public Function TP_Render(ByVal i As Long, ByVal newDoc As Boolean) As Boolean
    Dim doc As Document, pos As Long, lines As Variant, k As Long, l As String, tg As String, a As String, parts As Variant
    Dim msg As String
    Dim rows As New Collection, startPos As Long, oldScreen As Boolean, undoOpen As Boolean, r As Range, coq As String, truong As String
    If i < 0 Or i >= TP_N Then Exit Function
    If TP_IsUser(i) Then
        TP_Render = TP_RenderUser(i, newDoc)
        Exit Function
    End If
    If Not TP_Target(newDoc, doc, pos) Then Exit Function
    oldScreen = Application.ScreenUpdating
    On Error GoTo Failed
    Application.ScreenUpdating = False
    Application.UndoRecord.StartCustomRecord WFPU("WordFix - Ch\u00E8n m\u1EABu v\u0103n b\u1EA3n")
    undoOpen = True
    startPos = pos
    coq = TP_Fill("{COQUAN}", True)
    truong = TP_Fill("{TRUONG}")
    lines = Split(TP_Body(i), vbLf)
    For k = LBound(lines) To UBound(lines)
        l = CStr(lines(k))
        tg = TP_Tag(l)
        a = TP_SplitArg(l)
        If tg <> "#TB" And rows.Count > 0 Then TP_FlushTable doc, pos, rows
        Select Case tg
            Case "#TB"
                rows.Add TP_Fill(a)
            Case "#QH"
                TP_Para doc, pos, WFPU("C\u1ED8NG H\u00D2A X\u00C3 H\u1ED8I CH\u1EE6 NGH\u0128A VI\u1EC6T NAM"), K_CENTER, "b13"
                Set r = TP_Para(doc, pos, WFPU("\u0110\u1ED9c l\u1EADp - T\u1EF1 do - H\u1EA1nh ph\u00FAc"), K_CENTER, "bu14")
                r.ParagraphFormat.SpaceAfter = 12
            Case "#HD", "#HD2"
                parts = Split(TP_Fill(a) & "|", "|")
                If tg = "#HD" Then
                    TP_Line doc, pos, K_HEAD, True, Array(coq, WFPU("C\u1ED8NG H\u00D2A X\u00C3 H\u1ED8I CH\u1EE6 NGH\u0128A VI\u1EC6T NAM")), Array("c12", "b12")
                    TP_Line doc, pos, K_HEAD, True, Array(truong, WFPU("\u0110\u1ED9c l\u1EADp - T\u1EF1 do - H\u1EA1nh ph\u00FAc")), Array("bc12", "bu13")
                    Set r = TP_Line(doc, pos, K_HEAD, True, Array(Trim$(parts(0)), TP_Fill("{DIADANH}, {NGAY}")), Array("13", "i13"))
                    r.ParagraphFormat.SpaceBefore = 6
                    If Len(Trim$(parts(1))) > 0 Then TP_Line doc, pos, K_HEAD, True, Array(Trim$(parts(1)), ""), Array("12", "")
                Else
                    TP_Line doc, pos, K_HEAD, True, Array(truong, WFPU("C\u1ED8NG H\u00D2A X\u00C3 H\u1ED8I CH\u1EE6 NGH\u0128A VI\u1EC6T NAM")), Array("c12", "b12")
                    TP_Line doc, pos, K_HEAD, True, Array(Trim$(parts(0)), WFPU("\u0110\u1ED9c l\u1EADp - T\u1EF1 do - H\u1EA1nh ph\u00FAc")), Array("bc12", "bu13")
                    Set r = TP_Line(doc, pos, K_HEAD, True, Array(Trim$(parts(1)), TP_Fill("{DIADANH}, {NGAY}")), Array("13", "i13"))
                    r.ParagraphFormat.SpaceBefore = 6
                End If
            Case "#T"
                Set r = TP_Para(doc, pos, TP_Fill(a), K_CENTER, "b14")
                r.ParagraphFormat.SpaceBefore = 12
            Case "#S"
                Set r = TP_Para(doc, pos, TP_Fill(a), K_CENTER, "b13")
                r.ParagraphFormat.SpaceAfter = 6
            Case "#C"
                TP_Para doc, pos, TP_Fill(a), K_CENTER, "13"
            Case "#K"
                Set r = TP_Para(doc, pos, TP_Fill(a), K_CENTER, "13")
                r.ParagraphFormat.SpaceBefore = 6
                r.ParagraphFormat.SpaceAfter = 6
            Case "#R"
                TP_Para doc, pos, TP_Fill(a), K_RIGHT, "i13"
            Case "#H"
                TP_Para doc, pos, TP_Fill(a), K_HEADING, "b13"
            Case "#B"
                TP_Para doc, pos, TP_Fill(a), K_BODY, "b13"
            Case "#KY"
                TP_Sign doc, pos, a, 1
            Case "#KYD"
                TP_Sign doc, pos, a, 0
            Case "#KY2"
                TP_Sign doc, pos, a, 2
            Case "#KY3"
                TP_Sign doc, pos, a, 3
            Case ""
                TP_Para doc, pos, TP_Fill(l), K_BODY, "13"
        End Select
    Next k
    If rows.Count > 0 Then TP_FlushTable doc, pos, rows
    Application.UndoRecord.EndCustomRecord
    undoOpen = False
    Application.ScreenUpdating = oldScreen
    doc.Range(startPos, startPos).Select
    doc.ActiveWindow.ScrollIntoView doc.Range(startPos, startPos), True
    TP_Render = True
    Exit Function
Failed:
    msg = Err.Number & " - " & Err.Description
    On Error Resume Next
    If undoOpen Then Application.UndoRecord.EndCustomRecord
    Application.ScreenUpdating = oldScreen
    WFP_MsgW WFPU("L\u1ED7i khi t\u1EA1o v\u0103n b\u1EA3n t\u1EEB m\u1EABu: ") & msg & vbCrLf & WFPU("Nh\u1EA5n Ctrl+Z \u0111\u1EC3 ho\u00E0n t\u00E1c ph\u1EA7n \u0111\u00E3 ch\u00E8n."), vbExclamation
End Function

' ===================================================================== MAU CUA TOI (tep Word do nguoi dung luu)

Private Sub TP_FillRange(ByVal rg As Range)
    Dim keys As Variant, i As Long, v As String, f As Range
    keys = Array("COQUAN", "TRUONG", "TRUONG_VT", "DIADANH", "HIEUTRUONG", "HOTEN", "CHUCVU", "TO", "MON", "LOP", "SDT", "EMAIL", "NGAY", "NAMHOC", "NAM")
    On Error Resume Next
    For i = LBound(keys) To UBound(keys)
        v = TP_Fill("{" & keys(i) & "}")
        Set f = rg.Duplicate
        With f.Find
            .ClearFormatting
            .Replacement.ClearFormatting
            .Text = "{" & keys(i) & "}"
            .Replacement.Text = v
            .Forward = True
            .Wrap = wdFindStop
            .MatchCase = True
            .MatchWildcards = False
            .Execute , , , , , , , , , , wdReplaceAll
        End With
    Next i
End Sub

Private Function TP_RenderUser(ByVal i As Long, ByVal newDoc As Boolean) As Boolean
    Dim doc As Document, pos As Long, endBefore As Long, path As String, rg As Range, msg As String
    path = TP_UserDir() & "\" & TP_File(i)
    If Not TP_Target(newDoc, doc, pos) Then Exit Function
    On Error GoTo Failed
    Application.UndoRecord.StartCustomRecord WFPU("WordFix - Ch\u00E8n m\u1EABu c\u1EE7a t\u00F4i")
    endBefore = doc.Content.End
    doc.Range(pos, pos).InsertFile path, "", False
    Set rg = doc.Range(pos, pos + (doc.Content.End - endBefore))
    TP_FillRange rg
    Application.UndoRecord.EndCustomRecord
    doc.Range(pos, pos).Select
    TP_RenderUser = True
    Exit Function
Failed:
    msg = Err.Description
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    WFP_MsgW WFPU("Kh\u00F4ng ch\u00E8n \u0111\u01B0\u1EE3c m\u1EABu c\u1EE7a t\u00F4i: ") & msg & vbCrLf & path, vbExclamation
End Function

' Luu vung chon hien tai thanh mau rieng. Tra ve thong bao loi (rong neu thanh cong)
Public Function TP_SaveSelection(ByVal nm As String) As String
    Dim nd As Document, fileName As String, idx As String, src As Range
    nm = Trim$(Replace$(Replace$(Replace$(nm, "|", "-"), vbCr, " "), vbLf, " "))
    If Len(nm) = 0 Then
        TP_SaveSelection = WFPU("H\u00E3y nh\u1EADp t\u00EAn cho m\u1EABu.")
        Exit Function
    End If
    If Documents.Count = 0 Then
        TP_SaveSelection = WFPU("Ch\u01B0a m\u1EDF t\u00E0i li\u1EC7u n\u00E0o.")
        Exit Function
    End If
    Set src = Selection.Range
    If src.End - src.Start < 2 Then
        TP_SaveSelection = WFPU("H\u00E3y b\u00F4i \u0111en n\u1ED9i dung c\u1EA7n l\u01B0u th\u00E0nh m\u1EABu trong t\u00E0i li\u1EC7u tr\u01B0\u1EDBc (c\u00F3 th\u1EC3 d\u00F9ng {TRUONG}, {HOTEN}, {NGAY}... l\u00E0m ch\u1ED7 t\u1EF1 \u0111i\u1EC1n).")
        Exit Function
    End If
    On Error GoTo Failed
    MkDir TP_UserDir()
Cont:
    On Error GoTo Failed
    fileName = "mau_" & Format$(Now, "yyyymmdd_hhnnss") & ".docx"
    Set nd = Documents.Add(, , , False)
    nd.Range.FormattedText = src.FormattedText
    nd.SaveAs2 TP_UserDir() & "\" & fileName, wdFormatXMLDocument, , , False
    nd.Close wdDoNotSaveChanges
    Set nd = Nothing
    idx = WFP_ReadText(TP_UserIndexPath())
    If Len(idx) > 0 And Right$(idx, 1) <> vbLf Then idx = idx & vbCrLf
    idx = idx & nm & "|" & fileName & vbCrLf
    If Not WFP_WriteText(TP_UserIndexPath(), idx) Then
        TP_SaveSelection = WFPU("Kh\u00F4ng ghi \u0111\u01B0\u1EE3c danh s\u00E1ch m\u1EABu c\u1EE7a t\u00F4i.")
        Exit Function
    End If
    Exit Function
Failed:
    If Err.Number = 75 And fileName = "" Then
        Resume Cont
    End If
    TP_SaveSelection = WFPU("Kh\u00F4ng l\u01B0u \u0111\u01B0\u1EE3c m\u1EABu: ") & Err.Description
    On Error Resume Next
    If Not nd Is Nothing Then nd.Close wdDoNotSaveChanges
End Function

Public Function TP_DeleteUser(ByVal i As Long) As Boolean
    Dim txt As String, lines As Variant, k As Long, out As String, l As String
    If i < 0 Or i >= TP_N Then Exit Function
    If Not TP_IsUser(i) Then Exit Function
    txt = WFP_ReadText(TP_UserIndexPath())
    lines = Split(Replace$(txt, vbCr, ""), vbLf)
    For k = LBound(lines) To UBound(lines)
        l = CStr(lines(k))
        If Len(Trim$(l)) > 0 Then
            If InStr(l, "|" & TP_File(i)) = 0 Then out = out & l & vbCrLf
        End If
    Next k
    If Not WFP_WriteText(TP_UserIndexPath(), out) Then Exit Function
    On Error Resume Next
    Kill TP_UserDir() & "\" & TP_File(i)
    TP_DeleteUser = True
End Function
