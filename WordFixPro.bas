Attribute VB_Name = "WordFixProModule"
Option Explicit

Private Const WFP_APP As String = "WordFix Pro AI 2.3"

#If VBA7 Then
Private Declare PtrSafe Function WFP_MessageBoxW Lib "user32" Alias "MessageBoxW" (ByVal hWnd As LongPtr, ByVal lpText As LongPtr, ByVal lpCaption As LongPtr, ByVal uType As Long) As Long
Private Declare PtrSafe Function WFP_GetActiveWindow Lib "user32" Alias "GetActiveWindow" () As LongPtr
#Else
Private Declare Function WFP_MessageBoxW Lib "user32" Alias "MessageBoxW" (ByVal hWnd As Long, ByVal lpText As Long, ByVal lpCaption As Long, ByVal uType As Long) As Long
Private Declare Function WFP_GetActiveWindow Lib "user32" Alias "GetActiveWindow" () As Long
#End If

' WordFix Pro AI 2.3
' Tac gia: Pham Ba Nhat Minh - THPT Dak Mil, Tinh Lam Dong - SDT: 0935983240

Public Sub WFP_RibbonSafe(ByVal control As Office.IRibbonControl)
    WFP_Fix False
End Sub

Public Sub WFP_RibbonDeep(ByVal control As Office.IRibbonControl)
    WFP_Fix True
End Sub

Public Sub WFP_RibbonCleanSpaces(ByVal control As Office.IRibbonControl)
    WFP_CleanSpaces
End Sub

Public Sub WFP_RibbonND30(ByVal control As Office.IRibbonControl)
    WFP_FormatND30
End Sub

Public Sub WordFix_FormatND30()
    WFP_FormatND30
End Sub

Public Sub WFP_RibbonInfo(ByVal control As Office.IRibbonControl)
    WFP_ShowAbout "Guide"
End Sub

Public Sub WFP_RibbonAuthor(ByVal control As Office.IRibbonControl)
    WFP_ShowAbout "About"
End Sub

Public Sub WordFix_Standard()
    WFP_Fix False
End Sub

Public Sub WordFix_Deep()
    WFP_Fix True
End Sub

Public Sub WordFix_CleanSpaces()
    WFP_CleanSpaces
End Sub

Public Sub WordFix_About()
    WFP_ShowAbout "About"
End Sub

Private Function WFP_U(ByVal s As String) As String
    Dim i As Long, n As Long, ch As String, hexCode As String, out As String
    n = Len(s)
    i = 1
    Do While i <= n
        ch = Mid$(s, i, 1)
        If ch = "\" And i + 5 <= n Then
            If Mid$(s, i + 1, 1) = "u" Then
                hexCode = Mid$(s, i + 2, 4)
                out = out & ChrW$(CLng("&H" & hexCode))
                i = i + 6
            Else
                out = out & ch
                i = i + 1
            End If
        Else
            out = out & ch
            i = i + 1
        End If
    Loop
    WFP_U = out
End Function

Private Function WFP_Quote(ByVal s As String) As String
    WFP_Quote = Chr$(34) & s & Chr$(34)
End Function

Private Sub WFP_ShowAbout(ByVal tabName As String)
    ' Khong khoi chay PowerShell/tien trinh ngoai: Huong dan mo ngay trong Word (chi doc), Tac gia dung hop thoai.
    Dim guide As String
    If tabName = "Guide" Then
        On Error Resume Next
        guide = WFP_DataDir() & "\HUONG-DAN.txt"
        Err.Clear
        Documents.Open FileName:=guide, ConfirmConversions:=False, ReadOnly:=True, AddToRecentFiles:=False, Format:=wdOpenFormatEncodedText, Encoding:=65001, Visible:=True
        If Err.Number = 0 Then Exit Sub
        Err.Clear
        On Error GoTo 0
    End If
Fallback:
    WFP_Msg WFP_APP & vbCrLf & _
        WFP_U("T\u00E1c gi\u1EA3: Ph\u1EA1m B\u00E1 Nh\u1EADt Minh") & vbCrLf & _
        WFP_U("\u0110\u01A1n v\u1ECB: Tr\u01B0\u1EDDng THPT \u0110\u1EAFk Mil, T\u1EC9nh L\u00E2m \u0110\u1ED3ng") & vbCrLf & _
        WFP_U("S\u0110T / Zalo h\u1ED7 tr\u1EE3: 0935983240") & vbCrLf & vbCrLf & _
        WFP_U("\u2022 S\u1EEDa ph\u00E2n trang b\u1EA3ng: Kh\u1EAFc ph\u1EE5c b\u1EA3ng nh\u1EA3y trang \u0111\u1EC3 tr\u1ED1ng, gi\u1EEF ng\u1EAFt trang th\u1EE7 c\u00F4ng v\u00E0 ti\u00EAu \u0111\u1EC1 l\u1EB7p.") & vbCrLf & _
        WFP_U("\u2022 S\u1EEDa chuy\u00EAn s\u00E2u: \u0110\u1EB7t l\u1EA1i ph\u00E2n trang \u0111o\u1EA1n th\u01B0\u1EDDng (gi\u1EEF Heading) v\u00E0 b\u1EA3ng.") & vbCrLf & _
        WFP_U("\u2022 X\u00F3a kho\u1EA3ng tr\u1EAFng th\u1EEBa: G\u1ED9p d\u1EA5u c\u00E1ch k\u00E9p, x\u00F3a kho\u1EA3ng tr\u1EAFng tr\u01B0\u1EDBc d\u1EA5u c\u00E2u.") & vbCrLf & _
        WFP_U("\u2022 Chu\u1EA9n h\u00F3a N\u011030: Kh\u1ED5 A4, l\u1EC1, ph\u00F4ng ch\u1EEF, c\u0103n \u0111o\u1EA1n theo Ngh\u1ECB \u0111\u1ECBnh 30/2020/N\u0110-CP.") & vbCrLf & _
        WFP_U("\u2022 So\u00E1t l\u1ED7i Gemini AI: Gom l\u1ED7i gi\u1ED1ng nhau \u0111\u1EC3 s\u1EEDa h\u00E0ng lo\u1EA1t, c\u00F3 danh s\u00E1ch t\u1EEB lu\u00F4n b\u1ECF qua.") & vbCrLf & _
        WFP_U("\u2022 Kh\u00F4ng t\u1EF1 l\u01B0u t\u00E0i li\u1EC7u. Nh\u1EA5n Ctrl+Z \u0111\u1EC3 ho\u00E0n t\u00E1c."), vbInformation, WFP_APP
End Sub

Private Function WFP_CheckEditableDoc(ByRef doc As Document) As Boolean
    If Application.Documents.Count = 0 Then
        WFP_Msg WFP_U("Vui l\u00F2ng m\u1EDF m\u1ED9t t\u00E0i li\u1EC7u Word tr\u01B0\u1EDBc."), vbExclamation, WFP_APP
        Exit Function
    End If
    Set doc = ActiveDocument
    If doc.ReadOnly Or doc.ProtectionType <> wdNoProtection Then
        WFP_Msg WFP_U("T\u00E0i li\u1EC7u \u0111ang \u1EDF ch\u1EBF \u0111\u1ED9 ch\u1EC9 \u0111\u1ECDc ho\u1EB7c \u0111\u01B0\u1EE3c kh\u00F3a b\u1EA3o v\u1EC7. Vui l\u00F2ng l\u01B0u sang b\u1EA3n sao \u0111\u1EC3 ch\u1EC9nh s\u1EEDa."), vbExclamation, WFP_APP
        Exit Function
    End If
    If doc.TrackRevisions Then
        WFP_Msg WFP_U("T\u00E0i li\u1EC7u \u0111ang b\u1EADt Track Changes. Vui l\u00F2ng t\u1EAFt Track Changes tr\u01B0\u1EDBc khi s\u1EEDa."), vbExclamation, WFP_APP
        Exit Function
    End If
    WFP_CheckEditableDoc = True
End Function

Private Sub WFP_Fix(ByVal deep As Boolean)
    Dim doc As Document, tbl As Table, sty As Style, rng As Range
    Dim beforePages As Long, afterPages As Long, tableCount As Long
    Dim warnings As Long, undoOpen As Boolean, oldScreen As Boolean
    Dim removeBreaks As VbMsgBoxResult, fatal As String, stage As String
    Dim msg As String, i As Long
    Dim keepHeading(1 To 6) As Boolean

    If Not WFP_CheckEditableDoc(doc) Then Exit Sub

    If deep Then
        removeBreaks = WFP_Msg(WFP_U("S\u1EECA CHUY\u00CAN S\u00C2U B\u1ED0 C\u1EE4C") & vbCrLf & _
            WFP_U("\u2022 \u0110\u1EB7t l\u1EA1i thu\u1ED9c t\u00EDnh ph\u00E2n trang \u0111o\u1EA1n v\u0103n th\u01B0\u1EDDng v\u00E0 b\u1EA3ng (gi\u1EEF nguy\u00EAn Heading \u0111\u1EC1 m\u1EE5c).") & vbCrLf & _
            WFP_U("\u2022 T\u1EAFt l\u1EB7p ti\u00EAu \u0111\u1EC1 b\u1EA3ng \u0111ang g\u00E2y k\u1EB9t trang.") & vbCrLf & vbCrLf & _
            WFP_U("B\u1EA1n c\u00F3 mu\u1ED1n X\u00D3A LU\u00D4N t\u1EA5t c\u1EA3 d\u1EA5u ng\u1EAFt trang th\u1EE7 c\u00F4ng kh\u00F4ng?") & vbCrLf & _
            WFP_U("Yes = X\u00F3a ng\u1EAFt trang; No = Gi\u1EEF ng\u1EAFt trang; Cancel = H\u1EE7y b\u1ECF."), _
            vbYesNoCancel + vbQuestion + vbDefaultButton2, WFP_APP)
        If removeBreaks = vbCancel Then Exit Sub
    Else
        If WFP_Msg(WFP_U("S\u1EECA PH\u00C2N TRANG B\u1EA2NG (CHU\u1EA8N)") & vbCrLf & _
            WFP_U("X\u1EED l\u00FD to\u00E0n b\u1ED9 b\u1EA3ng (g\u1ED3m b\u1EA3ng tr\u1ED9n \u00F4 v\u00E0 b\u1EA3ng l\u1ED3ng nhau) \u0111\u1EC3 h\u1EBFt kho\u1EA3ng tr\u1ED1ng l\u1EDBn.") & vbCrLf & _
            WFP_U("Gi\u1EEF nguy\u00EAn d\u1EA5u ng\u1EAFt trang th\u1EE7 c\u00F4ng v\u00E0 h\u00E0ng ti\u00EAu \u0111\u1EC1 l\u1EB7p. Kh\u00F4ng t\u1EF1 l\u01B0u t\u00E0i li\u1EC7u.") & vbCrLf & vbCrLf & _
            WFP_U("Ti\u1EBFp t\u1EE5c th\u1EF1c hi\u1EC7n?"), vbOKCancel + vbQuestion, WFP_APP) <> vbOK Then Exit Sub
    End If

    oldScreen = Application.ScreenUpdating
    On Error GoTo FatalError
    Application.StatusBar = WFP_U("WordFix Pro: \u0110ang ph\u00E2n t\u00EDch s\u1ED1 trang ban \u0111\u1EA7u...")
    stage = WFP_U("\u0110\u1EBFm trang ban \u0111\u1EA7u")
    doc.Repaginate
    beforePages = doc.ComputeStatistics(wdStatisticPages)

    stage = WFP_U("Kh\u1EDFi t\u1EA1o ho\u00E0n t\u00E1c")
    Application.UndoRecord.StartCustomRecord WFP_U("WordFix Pro - S\u1EEDa ph\u00E2n trang")
    undoOpen = True
    Application.ScreenUpdating = False

    stage = WFP_U("X\u1EED l\u00FD ng\u1EAFt trang th\u1EE7 c\u00F4ng")
    If deep And removeBreaks = vbYes Then
        Set rng = doc.Content
        With rng.Find
            .ClearFormatting
            .Replacement.ClearFormatting
            .Text = "^m"
            .Replacement.Text = ""
            .Forward = True
            .Wrap = wdFindStop
            .Format = False
            .MatchCase = False
            .MatchWholeWord = False
            .MatchWildcards = False
            .MatchSoundsLike = False
            .MatchAllWordForms = False
            .Execute Replace:=wdReplaceAll
        End With
    End If

    stage = WFP_U("\u0110\u1EB7t l\u1EA1i ph\u00E2n trang \u0111o\u1EA1n v\u0103n")
    If deep Then
        Application.StatusBar = WFP_U("WordFix Pro: \u0110ang t\u1ED1i \u01B0u ph\u00E2n trang \u0111o\u1EA1n v\u0103n...")
        For i = 1 To 6
            On Error Resume Next
            keepHeading(i) = False
            Set sty = doc.Styles(-1 - i)
            If Err.Number = 0 And Not sty Is Nothing Then
                If sty.InUse Then keepHeading(i) = sty.ParagraphFormat.KeepWithNext
            End If
            Err.Clear
            On Error GoTo FatalError
        Next i

        WFP_ResetParagraphs doc.Content, True, warnings

        For i = 1 To 6
            If keepHeading(i) Then
                On Error Resume Next
                Set sty = doc.Styles(-1 - i)
                Set rng = doc.Content
                With rng.Find
                    .ClearFormatting
                    .Replacement.ClearFormatting
                    .Text = ""
                    .Replacement.Text = ""
                    .Style = sty
                    .Replacement.ParagraphFormat.KeepWithNext = True
                    .Forward = True
                    .Wrap = wdFindStop
                    .Format = True
                    .MatchCase = False
                    .MatchWholeWord = False
                    .MatchWildcards = False
                    .MatchSoundsLike = False
                    .MatchAllWordForms = False
                    .Execute Replace:=wdReplaceAll
                End With
                Err.Clear
                On Error GoTo FatalError
            End If
        Next i
    End If

    stage = WFP_U("S\u1EEDa ki\u1EC3u b\u1EA3ng (Table Styles)")
    For Each sty In doc.Styles
        If sty.Type = wdStyleTypeTable Then
            If sty.InUse Then WFP_RepairStyle sty, warnings
        End If
    Next sty

    stage = WFP_U("X\u1EED l\u00FD c\u00E1c b\u1EA3ng")
    Application.StatusBar = WFP_U("WordFix Pro: \u0110ang s\u1EEDa ph\u00E2n trang c\u00E1c b\u1EA3ng...")
    For Each tbl In doc.Tables
        WFP_RepairTableRecursive tbl, deep, tableCount, warnings
    Next tbl

    stage = WFP_U("T\u00EDnh l\u1EA1i s\u1ED1 trang")
    doc.Repaginate
    afterPages = doc.ComputeStatistics(wdStatisticPages)
    GoTo Cleanup

FatalError:
    fatal = stage & ": " & Err.Number & " - " & Err.Description
Cleanup:
    On Error Resume Next
    If undoOpen Then Application.UndoRecord.EndCustomRecord
    Application.ScreenUpdating = oldScreen
    Application.ScreenRefresh
    Application.StatusBar = ""
    On Error GoTo 0
    If Len(fatal) > 0 Then
        WFP_Msg WFP_U("Qu\u00E1 tr\u00ECnh s\u1EEDa d\u1EEBng t\u1EA1i b\u01B0\u1EDBc: ") & fatal & vbCrLf & _
            WFP_U("Nh\u1EA5n Ctrl+Z n\u1EBFu c\u1EA7n ho\u00E0n t\u00E1c."), vbExclamation, WFP_APP
    Else
        msg = WFP_U("Ho\u00E0n t\u1EA5t s\u1EEDa ph\u00E2n trang!") & vbCrLf & _
            WFP_U("\u2022 S\u1ED1 b\u1EA3ng \u0111\u00E3 x\u1EED l\u00FD: ") & tableCount & vbCrLf & _
            WFP_U("\u2022 S\u1ED1 trang: ") & beforePages & " -> " & afterPages & vbCrLf & _
            WFP_U("\u2022 Thao t\u00E1c b\u1ECF qua do \u0111\u1EB7c th\u00F9 b\u1EA3ng: ") & warnings & vbCrLf & vbCrLf & _
            WFP_U("Vui l\u00F2ng ki\u1EC3m tra l\u1EA1i b\u1ED1 c\u1EE5c. Nh\u1EA5n Ctrl+S \u0111\u1EC3 l\u01B0u ho\u1EB7c Ctrl+Z \u0111\u1EC3 ho\u00E0n t\u00E1c.")
        If warnings > 0 Then
            WFP_Msg msg, vbExclamation, WFP_APP
        Else
            WFP_Msg msg, vbInformation, WFP_APP
        End If
    End If
End Sub

Private Sub WFP_ResetParagraphs(ByVal rng As Range, ByVal deep As Boolean, ByRef warnings As Long)
    On Error Resume Next
    Err.Clear
    rng.ParagraphFormat.KeepWithNext = False
    If Err.Number <> 0 Then warnings = warnings + 1
    Err.Clear
    rng.ParagraphFormat.KeepTogether = False
    If Err.Number <> 0 Then warnings = warnings + 1
    Err.Clear
    rng.ParagraphFormat.PageBreakBefore = False
    If Err.Number <> 0 Then warnings = warnings + 1
    If deep Then
        Err.Clear
        rng.ParagraphFormat.WidowControl = False
        If Err.Number <> 0 Then warnings = warnings + 1
    End If
    Err.Clear
    On Error GoTo 0
End Sub

Private Sub WFP_RepairStyle(ByVal sty As Style, ByRef warnings As Long)
    On Error Resume Next
    Err.Clear
    sty.Table.AllowPageBreaks = True
    If Err.Number <> 0 Then warnings = warnings + 1
    Err.Clear
    sty.Table.AllowBreakAcrossPage = True
    If Err.Number <> 0 Then warnings = warnings + 1
    Err.Clear
    On Error GoTo 0
End Sub

Private Sub WFP_RepairTableRecursive(ByVal tbl As Table, ByVal deep As Boolean, ByRef tableCount As Long, ByRef warnings As Long)
    Dim subTbl As Table
    tableCount = tableCount + 1
    WFP_RepairTable tbl, deep, warnings
    On Error Resume Next
    For Each subTbl In tbl.Tables
        WFP_RepairTableRecursive subTbl, deep, tableCount, warnings
    Next subTbl
    On Error GoTo 0
End Sub

Private Sub WFP_RepairTable(ByVal tbl As Table, ByVal deep As Boolean, ByRef warnings As Long)
    Dim p As Range, cel As Cell, rowsOk As Boolean
    On Error Resume Next
    Err.Clear
    tbl.Rows.WrapAroundText = False
    If Err.Number <> 0 Then warnings = warnings + 1

    Err.Clear
    tbl.Rows.AllowBreakAcrossPages = True
    rowsOk = (Err.Number = 0)

    Err.Clear
    tbl.Rows.HeightRule = wdRowHeightAuto
    If Err.Number <> 0 Then rowsOk = False

    If deep Then
        Err.Clear
        tbl.Rows.HeadingFormat = False
    End If

    If Not rowsOk Then
        ' Fallback an toan cho bang co o tron doc (merged cells)
        For Each cel In tbl.Range.Cells
            Err.Clear
            cel.HeightRule = wdRowHeightAuto
            Err.Clear
            cel.Row.AllowBreakAcrossPages = True
            If deep Then
                Err.Clear
                cel.Row.HeadingFormat = False
            End If
        Next cel
    End If

    Err.Clear
    Set p = tbl.Range
    If Err.Number <> 0 Then
        warnings = warnings + 1
    Else
        WFP_ResetParagraphs p, deep, warnings
    End If
    Err.Clear
    On Error GoTo 0
End Sub

Private Sub WFP_CleanSpaces()
    Dim doc As Document, ans As VbMsgBoxResult
    Dim beforeLen As Long, afterLen As Long, diffChars As Long
    Dim undoOpen As Boolean, oldScreen As Boolean, fatal As String
    Dim marks As Variant, m As Variant

    If Not WFP_CheckEditableDoc(doc) Then Exit Sub

    ans = WFP_Msg(WFP_U("X\u00D3A KHO\u1EA2NG TR\u1EAENG TH\u1EEAA & CHU\u1EA8N H\u00D3A D\u1EA4U C\u00C2U") & vbCrLf & _
        WFP_U("\u2022 G\u1ED9p nhi\u1EC1u d\u1EA5u c\u00E1ch li\u00EAn ti\u1EBFp th\u00E0nh 1 d\u1EA5u c\u00E1ch") & vbCrLf & _
        WFP_U("\u2022 X\u00F3a kho\u1EA3ng tr\u1EAFng th\u1EEBa \u0111\u1EA7u/cu\u1ED1i \u0111o\u1EA1n v\u00E0 tr\u01B0\u1EDBc d\u1EA5u c\u00E2u (, . ; : ! ? ) ])") & vbCrLf & _
        WFP_U("\u2022 X\u00F3a kho\u1EA3ng tr\u1EAFng th\u1EEBa ngay sau d\u1EA5u m\u1EDF ngo\u1EB7c ( [") & vbCrLf & _
        WFP_U("\u2022 \u00C1p d\u1EE5ng cho c\u1EA3 n\u1ED9i dung ch\u00EDnh, \u0111\u1EA7u trang, ch\u00E2n trang, h\u1ED9p v\u0103n b\u1EA3n v\u00E0 ch\u00FA th\u00EDch cu\u1ED1i trang") & vbCrLf & vbCrLf & _
        WFP_U("B\u1EA1n c\u00F3 mu\u1ED1n thu g\u1ECDn lu\u00F4n nhi\u1EC1u d\u00F2ng tr\u1ED1ng li\u00EAn ti\u1EBFp th\u00E0nh 1 d\u00F2ng tr\u1ED1ng kh\u00F4ng?") & vbCrLf & _
        WFP_U("Yes = C\u1EA3 d\u00F2ng tr\u1ED1ng; No = Ch\u1EC9 d\u1EA5u c\u00E1ch & d\u1EA5u c\u00E2u; Cancel = H\u1EE7y."), _
        vbYesNoCancel + vbQuestion, WFP_APP)
    If ans = vbCancel Then Exit Sub

    oldScreen = Application.ScreenUpdating
    On Error GoTo CleanFailed
    beforeLen = WFP_StoriesLen(doc)
    Application.StatusBar = WFP_U("WordFix Pro: \u0110ang d\u1ECDn kho\u1EA3ng tr\u1EAFng th\u1EEBa...")
    Application.UndoRecord.StartCustomRecord WFP_U("WordFix Pro - X\u00F3a kho\u1EA3ng tr\u1EAFng th\u1EEBa")
    undoOpen = True
    Application.ScreenUpdating = False

    ' 1. Gop nhieu dau cach lien tiep
    WFP_ReplaceStories doc, "  ", " ", 20
    ' 2. Xoa dau cach truoc dau ngat dong/doan
    WFP_ReplaceStories doc, " ^p", "^p", 10
    WFP_ReplaceStories doc, " ^l", "^l", 10
    ' 3. Xoa dau cach du o dau doan
    WFP_ReplaceStories doc, "^p ", "^p", 10
    WFP_ReplaceStories doc, "^l ", "^l", 10
    Do While doc.Content.End > 1
        If doc.Range(0, 1).Text = " " Then
            doc.Range(0, 1).Text = ""
        Else
            Exit Do
        End If
    Loop
    ' 4. Xoa khoang trang thua truoc/sau dau cau
    marks = Array(",", ".", ";", ":", "!", "?", ")", "]")
    For Each m In marks
        WFP_ReplaceStories doc, " " & CStr(m), CStr(m), 5
    Next m
    WFP_ReplaceStories doc, "( ", "(", 5
    WFP_ReplaceStories doc, "[ ", "[", 5
    ' Gop lai mot lan nua neu phat sinh dau cach kep
    WFP_ReplaceStories doc, "  ", " ", 10

    ' 5. Thu gon nhieu dong trong lien tiep
    If ans = vbYes Then
        WFP_ReplaceStories doc, "^p^p^p", "^p^p", 20
    End If

    afterLen = WFP_StoriesLen(doc)
    diffChars = beforeLen - afterLen
    If diffChars < 0 Then diffChars = 0
    GoTo CleanExit

CleanFailed:
    fatal = Err.Number & " - " & Err.Description
CleanExit:
    On Error Resume Next
    If undoOpen Then Application.UndoRecord.EndCustomRecord
    Application.ScreenUpdating = oldScreen
    Application.ScreenRefresh
    Application.StatusBar = ""
    On Error GoTo 0
    If Len(fatal) > 0 Then
        WFP_Msg WFP_U("L\u1ED7i khi x\u00F3a kho\u1EA3ng tr\u1EAFng: ") & fatal & vbCrLf & WFP_U("Nh\u1EA5n Ctrl+Z \u0111\u1EC3 ho\u00E0n t\u00E1c."), vbExclamation, WFP_APP
    Else
        WFP_Msg WFP_U("\u0110\u00E3 chu\u1EA9n h\u00F3a kho\u1EA3ng tr\u1EAFng ho\u00E0n t\u1EA5t!") & vbCrLf & _
            WFP_U("\u2022 S\u1ED1 k\u00FD t\u1EF1 th\u1EEBa \u0111\u00E3 lo\u1EA1i b\u1ECF: ") & diffChars & vbCrLf & vbCrLf & _
            WFP_U("Kh\u00F4ng t\u1EF1 l\u01B0u t\u00E0i li\u1EC7u. Nh\u1EA5n Ctrl+S \u0111\u1EC3 l\u01B0u ho\u1EB7c Ctrl+Z \u0111\u1EC3 ho\u00E0n t\u00E1c."), vbInformation, WFP_APP
    End If
End Sub

Private Function WFP_IsCleanStory(ByVal storyType As Long) As Boolean
    Select Case storyType
        Case wdMainTextStory, wdFootnotesStory, wdEndnotesStory, wdTextFrameStory, _
             wdEvenPagesHeaderStory, wdPrimaryHeaderStory, wdEvenPagesFooterStory, _
             wdPrimaryFooterStory, wdFirstPageHeaderStory, wdFirstPageFooterStory
            WFP_IsCleanStory = True
    End Select
End Function

Private Function WFP_StoriesLen(ByVal doc As Document) As Long
    Dim story As Range, total As Long
    On Error Resume Next
    For Each story In doc.StoryRanges
        Do While Not story Is Nothing
            If WFP_IsCleanStory(story.StoryType) Then total = total + (story.End - story.Start)
            Set story = story.NextStoryRange
        Loop
    Next story
    On Error GoTo 0
    WFP_StoriesLen = total
End Function

' Thay the tren moi "story": noi dung chinh, dau/chan trang, hop van ban, chu thich
Private Sub WFP_ReplaceStories(ByVal doc As Document, ByVal findTxt As String, ByVal repTxt As String, ByVal maxPasses As Long)
    Dim story As Range
    For Each story In doc.StoryRanges
        Do While Not story Is Nothing
            If WFP_IsCleanStory(story.StoryType) Then WFP_ReplaceLoopRange story, findTxt, repTxt, maxPasses
            Set story = story.NextStoryRange
        Loop
    Next story
End Sub

Private Sub WFP_ReplaceLoopRange(ByVal story As Range, ByVal findTxt As String, ByVal repTxt As String, ByVal maxPasses As Long)
    Dim rng As Range, pass As Long, changed As Boolean
    For pass = 1 To maxPasses
        Set rng = story.Duplicate
        With rng.Find
            .ClearFormatting
            .Replacement.ClearFormatting
            .Text = findTxt
            .Replacement.Text = repTxt
            .Forward = True
            .Wrap = wdFindStop
            .Format = False
            .MatchCase = False
            .MatchWholeWord = False
            .MatchWildcards = False
            .MatchSoundsLike = False
            .MatchAllWordForms = False
            changed = .Execute(Replace:=wdReplaceAll)
        End With
        If Not changed Then Exit For
    Next pass
End Sub

' ===================== CHUAN HOA THE THUC VAN BAN THEO NGHI DINH 30/2020/ND-CP =====================
Private Sub WFP_FormatND30()
    Dim doc As Document, ans As VbMsgBoxResult, fontSize As Single
    Dim sec As Section, p As Paragraph, normalSty As Style
    Dim undoOpen As Boolean, oldScreen As Boolean, fatal As String, stage As String
    Dim nPara As Long, nBody As Long, nSec As Long, nTotal As Long

    If Not WFP_CheckEditableDoc(doc) Then Exit Sub

    ans = WFP_Msg(WFP_U("CHU\u1EA8N H\u00D3A TH\u1EC2 TH\u1EE8C THEO NGH\u1ECA \u0110\u1ECANH 30/2020/N\u0110-CP") & vbCrLf & _
        WFP_U("\u2022 Kh\u1ED5 gi\u1EA5y A4, l\u1EC1 tr\u00EAn/d\u01B0\u1EDBi 2 cm, l\u1EC1 tr\u00E1i 3 cm, l\u1EC1 ph\u1EA3i 1,5 cm") & vbCrLf & _
        WFP_U("\u2022 Ph\u00F4ng Times New Roman cho ki\u1EC3u Normal v\u00E0 \u0111o\u1EA1n n\u1ED9i dung (gi\u1EEF \u0111\u1EADm/nghi\u00EAng, k\u00FD hi\u1EC7u, c\u00F4ng th\u1EE9c)") & vbCrLf & _
        WFP_U("\u2022 \u0110o\u1EA1n v\u0103n th\u01B0\u1EDDng (ngo\u00E0i b\u1EA3ng): c\u0103n \u0111\u1EC1u 2 l\u1EC1, th\u1EE5t \u0111\u1EA7u d\u00F2ng 1,27 cm, c\u00E1ch \u0111o\u1EA1n sau 6 pt, gi\u00E3n d\u00F2ng 1,15") & vbCrLf & _
        WFP_U("\u2022 Kh\u00F4ng \u0111\u1ED5i ti\u00EAu \u0111\u1EC1, \u0111o\u1EA1n c\u0103n gi\u1EEFa/c\u0103n ph\u1EA3i, danh s\u00E1ch v\u00E0 n\u1ED9i dung trong b\u1EA3ng") & vbCrLf & vbCrLf & _
        WFP_U("Ch\u1ECDn c\u1EE1 ch\u1EEF n\u1ED9i dung: Yes = 14 pt; No = 13 pt; Cancel = H\u1EE7y."), _
        vbYesNoCancel + vbQuestion, WFP_APP)
    If ans = vbCancel Then Exit Sub
    If ans = vbYes Then fontSize = 14 Else fontSize = 13

    oldScreen = Application.ScreenUpdating
    On Error GoTo NDFailed
    stage = WFP_U("Kh\u1EDFi t\u1EA1o ho\u00E0n t\u00E1c")
    Application.UndoRecord.StartCustomRecord WFP_U("WordFix Pro - Chu\u1EA9n h\u00F3a N\u011030")
    undoOpen = True
    Application.ScreenUpdating = False

    stage = WFP_U("\u0110\u1ECBnh d\u1EA1ng trang")
    Application.StatusBar = WFP_U("WordFix Pro: \u0110ang \u0111\u1ECBnh d\u1EA1ng kh\u1ED5 gi\u1EA5y v\u00E0 l\u1EC1...")
    For Each sec In doc.Sections
        With sec.PageSetup
            If .Orientation = wdOrientPortrait Then
                .PageWidth = CentimetersToPoints(21)
                .PageHeight = CentimetersToPoints(29.7)
            Else
                .PageWidth = CentimetersToPoints(29.7)
                .PageHeight = CentimetersToPoints(21)
            End If
            .TopMargin = CentimetersToPoints(2)
            .BottomMargin = CentimetersToPoints(2)
            .LeftMargin = CentimetersToPoints(3)
            .RightMargin = CentimetersToPoints(1.5)
        End With
        nSec = nSec + 1
    Next sec

    stage = WFP_U("Ph\u00F4ng ch\u1EEF")
    Set normalSty = doc.Styles(wdStyleNormal)
    normalSty.Font.Name = "Times New Roman"
    normalSty.Font.Size = fontSize

    stage = WFP_U("\u0110\u1ECBnh d\u1EA1ng \u0111o\u1EA1n v\u0103n")
    nTotal = doc.Paragraphs.Count
    For Each p In doc.Paragraphs
        nPara = nPara + 1
        If nPara Mod 200 = 0 Then
            Application.StatusBar = WFP_U("WordFix Pro: \u0110ang chu\u1EA9n h\u00F3a \u0111o\u1EA1n v\u0103n ") & nPara & "/" & nTotal & "..."
            DoEvents
        End If
        If WFP_IsBodyParagraph(p) Then
            With p.Range.ParagraphFormat
                .Alignment = wdAlignParagraphJustify
                .FirstLineIndent = CentimetersToPoints(1.27)
                .SpaceBefore = 0
                .SpaceAfter = 6
                .LineSpacingRule = wdLineSpaceMultiple
                .LineSpacing = LinesToPoints(1.15)
            End With
            p.Range.Font.Size = fontSize
            WFP_SetTextFont p.Range, "Times New Roman"
            nBody = nBody + 1
        End If
    Next p
    GoTo NDExit

NDFailed:
    fatal = stage & ": " & Err.Number & " - " & Err.Description
NDExit:
    On Error Resume Next
    If undoOpen Then Application.UndoRecord.EndCustomRecord
    Application.ScreenUpdating = oldScreen
    Application.ScreenRefresh
    Application.StatusBar = ""
    On Error GoTo 0
    If Len(fatal) > 0 Then
        WFP_Msg WFP_U("Chu\u1EA9n h\u00F3a d\u1EEBng t\u1EA1i b\u01B0\u1EDBc: ") & fatal & vbCrLf & WFP_U("Nh\u1EA5n Ctrl+Z n\u1EBFu c\u1EA7n ho\u00E0n t\u00E1c."), vbExclamation, WFP_APP
    Else
        WFP_Msg WFP_U("\u0110\u00E3 chu\u1EA9n h\u00F3a th\u1EC3 th\u1EE9c v\u0103n b\u1EA3n!") & vbCrLf & _
            WFP_U("\u2022 S\u1ED1 section \u0111\u00E3 \u0111\u1EB7t kh\u1ED5 gi\u1EA5y & l\u1EC1: ") & nSec & vbCrLf & _
            WFP_U("\u2022 S\u1ED1 \u0111o\u1EA1n n\u1ED9i dung \u0111\u00E3 \u0111\u1ECBnh d\u1EA1ng: ") & nBody & " / " & nTotal & vbCrLf & _
            WFP_U("\u2022 C\u1EE1 ch\u1EEF n\u1ED9i dung: ") & fontSize & " pt" & vbCrLf & vbCrLf & _
            WFP_U("L\u01B0u \u00FD: Qu\u1ED1c hi\u1EC7u, t\u00EAn c\u01A1 quan, s\u1ED1 k\u00FD hi\u1EC7u... c\u1EA7n c\u0103n ch\u1EC9nh theo m\u1EABu ri\u00EAng. Nh\u1EA5n Ctrl+Z \u0111\u1EC3 ho\u00E0n t\u00E1c."), vbInformation, WFP_APP
    End If
End Sub

' Doan "noi dung" = khong nam trong bang, khong phai tieu de/danh sach, dang can trai hoac can deu va co chu
Private Function WFP_IsBodyParagraph(ByVal p As Paragraph) As Boolean
    Dim r As Range, lvl As Long
    On Error GoTo NotBody
    Set r = p.Range
    If r.Information(wdWithInTable) Then Exit Function
    If Len(Trim$(Replace$(Replace$(r.Text, vbCr, ""), Chr$(12), ""))) = 0 Then Exit Function
    If r.ListFormat.ListType <> wdListNoNumbering Then Exit Function
    lvl = p.OutlineLevel
    If lvl <> wdOutlineLevelBodyText Then Exit Function
    If p.Alignment <> wdAlignParagraphLeft And p.Alignment <> wdAlignParagraphJustify Then Exit Function
    If r.InlineShapes.Count > 0 Then Exit Function
    WFP_IsBodyParagraph = True
NotBody:
End Function

Private Function WFP_IsSymbolFont(ByVal fontName As String) As Boolean
    Dim f As String
    f = LCase$(fontName)
    WFP_IsSymbolFont = (f = "symbol" Or Left$(f, 9) = "wingdings" Or f = "webdings" Or f = "cambria math" Or f = "mt extra")
End Function

' Doi phong chu nhung giu nguyen ky hieu (Symbol, Wingdings...) va cong thuc toan
Private Sub WFP_SetTextFont(ByVal r As Range, ByVal fontName As String)
    Dim w As Range
    On Error Resume Next
    If r.OMaths.Count > 0 Then Exit Sub
    If Len(r.Font.Name) > 0 Then
        If Not WFP_IsSymbolFont(r.Font.Name) Then r.Font.Name = fontName
    Else
        For Each w In r.Words
            If Len(w.Font.Name) > 0 Then
                If Not WFP_IsSymbolFont(w.Font.Name) Then w.Font.Name = fontName
            End If
        Next w
    End If
    On Error GoTo 0
End Sub

' Hop thoai Unicode (MessageBoxW) de hien thi dung tieng Viet co dau; MsgBox cua VBA chi ho tro ANSI
Private Function WFP_Msg(ByVal prompt As String, Optional ByVal buttons As Long = 0, Optional ByVal title As String = "") As VbMsgBoxResult
    If Len(title) = 0 Then title = WFP_APP
    On Error GoTo Fallback
    WFP_Msg = WFP_MessageBoxW(WFP_GetActiveWindow(), StrPtr(prompt), StrPtr(title), buttons Or &H10000)
    Exit Function
Fallback:
    WFP_Msg = MsgBox(prompt, buttons, title)
End Function
