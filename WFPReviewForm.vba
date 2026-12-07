Option Explicit

' WordFix Pro AI 2.3 - Bang duyet loi chinh ta (cua so noi, khong chan Word)
' Moi loi: so thu tu, trang, dong, doan; loi duoc to vang tren trang; bam vao dong de nhay toi dung cho.

Private lblTitle As MSForms.Label
Private lblSub As MSForms.Label
Private WithEvents lstItems As MSForms.ListBox
Private lblLoc As MSForms.Label
Private lblCtx As MSForms.Label
Private lblReason As MSForms.Label
Private txtRep As MSForms.TextBox
Private WithEvents btnFix As MSForms.CommandButton
Private WithEvents btnIgnore As MSForms.CommandButton
Private WithEvents btnFixSame As MSForms.CommandButton
Private WithEvents btnIgnoreSame As MSForms.CommandButton
Private txtWord As MSForms.TextBox
Private WithEvents btnAlways As MSForms.CommandButton
Private WithEvents btnPrev As MSForms.CommandButton
Private WithEvents btnNext As MSForms.CommandButton
Private WithEvents btnFixAll As MSForms.CommandButton
Private WithEvents btnClose As MSForms.CommandButton
Private lblInfo As MSForms.Label
Private mLoading As Boolean
Private mReady As Boolean
Private mCur As Long
Private mClosed As Boolean
Private mPlaced As Boolean
Private mLaidOut As Boolean
Private mFormL As Single, mFormT As Single, mFormH As Single

Private Function NewCtl(ByVal progId As String, ByVal nm As String, ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single, Optional ByVal cap As String = "") As Object
    Dim c As Object
    Set c = Me.Controls.Add(progId, nm, True)
    c.Left = l
    c.Top = t
    c.Width = w
    c.Height = h
    On Error Resume Next
    c.Font.Name = "Segoe UI"
    c.Font.Size = 9
    If Len(cap) > 0 Then c.Caption = cap
    Set NewCtl = c
End Function

Private Sub UserForm_Initialize()
    Dim lb As MSForms.Label, i As Long
    On Error GoTo EH
    mLoading = True
    mCur = -1
    Me.Caption = "WordFix Pro AI 2.3 - Duyet loi chinh ta"
    Me.Width = 402
    Me.Height = 622

    Set lblTitle = NewCtl("Forms.Label.1", "lblTitle", 6, 6, 384, 20, WFPU("So\u00E1t l\u1ED7i ch\u00EDnh t\u1EA3 - Gemini AI"))
    lblTitle.Font.Size = 12
    lblTitle.Font.Bold = True
    lblTitle.ForeColor = RGB(0, 84, 166)
    Set lblSub = NewCtl("Forms.Label.1", "lblSub", 6, 26, 384, 42, "")
    lblSub.WordWrap = True
    lblSub.ForeColor = RGB(80, 80, 80)

    Set lb = NewCtl("Forms.Label.1", "h0", 9, 72, 20, 14, "#")
    Set lb = NewCtl("Forms.Label.1", "h1", 29, 72, 32, 14, WFPU("Trang"))
    Set lb = NewCtl("Forms.Label.1", "h2", 61, 72, 30, 14, WFPU("D\u00F2ng"))
    Set lb = NewCtl("Forms.Label.1", "h3", 91, 72, 104, 14, WFPU("L\u1ED7i"))
    Set lb = NewCtl("Forms.Label.1", "h4", 195, 72, 104, 14, WFPU("S\u1EEDa th\u00E0nh"))
    Set lb = NewCtl("Forms.Label.1", "h5", 299, 72, 80, 14, WFPU("Tr\u1EA1ng th\u00E1i"))
    For i = 0 To 5
        Me.Controls("h" & i).Font.Bold = True
    Next i

    Set lstItems = NewCtl("Forms.ListBox.1", "lstItems", 6, 87, 384, 204)
    lstItems.ColumnCount = 6
    lstItems.ColumnWidths = "20 pt;32 pt;30 pt;104 pt;104 pt;72 pt"
    lstItems.IntegralHeight = False

    Set lblLoc = NewCtl("Forms.Label.1", "lblLoc", 6, 297, 384, 16, "")
    lblLoc.Font.Bold = True
    lblLoc.ForeColor = RGB(0, 84, 166)
    Set lblCtx = NewCtl("Forms.Label.1", "lblCtx", 6, 314, 384, 50, "")
    lblCtx.WordWrap = True
    lblCtx.BackColor = RGB(255, 250, 225)
    lblCtx.BorderStyle = 1
    lblCtx.BorderColor = RGB(220, 210, 160)
    Set lblReason = NewCtl("Forms.Label.1", "lblReason", 6, 367, 384, 28, "")
    lblReason.WordWrap = True
    lblReason.ForeColor = RGB(96, 96, 96)

    Set lb = NewCtl("Forms.Label.1", "lblRepCap", 6, 401, 56, 14, WFPU("S\u1EEDa th\u00E0nh:"))
    Set txtRep = NewCtl("Forms.TextBox.1", "txtRep", 62, 398, 328, 20)
    Set btnFix = NewCtl("Forms.CommandButton.1", "btnFix", 6, 424, 188, 26, WFPU("S\u1EEDa"))
    btnFix.Font.Bold = True
    Set btnIgnore = NewCtl("Forms.CommandButton.1", "btnIgnore", 200, 424, 190, 26, WFPU("B\u1ECF qua"))
    Set btnFixSame = NewCtl("Forms.CommandButton.1", "btnFixSame", 6, 454, 188, 24, WFPU("S\u1EEDa t\u1EA5t c\u1EA3 ch\u1ED7 gi\u1ED1ng v\u1EADy"))
    Set btnIgnoreSame = NewCtl("Forms.CommandButton.1", "btnIgnoreSame", 200, 454, 190, 24, WFPU("B\u1ECF qua t\u1EA5t c\u1EA3 ch\u1ED7 gi\u1ED1ng v\u1EADy"))

    Set txtWord = NewCtl("Forms.TextBox.1", "txtWord", 6, 484, 118, 20)
    Set btnAlways = NewCtl("Forms.CommandButton.1", "btnAlways", 128, 482, 92, 24, WFPU("Lu\u00F4n b\u1ECF qua t\u1EEB"))
    Set btnPrev = NewCtl("Forms.CommandButton.1", "btnPrev", 226, 482, 80, 24, WFPU("\u2039 L\u1ED7i tr\u01B0\u1EDBc"))
    Set btnNext = NewCtl("Forms.CommandButton.1", "btnNext", 310, 482, 80, 24, WFPU("L\u1ED7i ti\u1EBFp \u203A"))

    Set btnFixAll = NewCtl("Forms.CommandButton.1", "btnFixAll", 6, 514, 188, 28, WFPU("S\u1EEDa t\u1EA5t c\u1EA3 l\u1ED7i c\u00F2n l\u1EA1i"))
    btnFixAll.Font.Bold = True
    Set btnClose = NewCtl("Forms.CommandButton.1", "btnClose", 200, 514, 190, 28, WFPU("\u0110\u00F3ng v\u00E0 g\u1EE1 \u0111\u00E1nh d\u1EA5u"))

    Set lblInfo = NewCtl("Forms.Label.1", "lblInfo", 6, 548, 384, 44, WFPU("Ch\u1ED7 l\u1ED7i \u0111\u01B0\u1EE3c t\u00F4 v\u00E0ng tr\u00EAn trang. B\u1EA5m v\u00E0o m\u1ED9t d\u00F2ng \u0111\u1EC3 Word chuy\u1EC3n t\u1EDBi \u0111\u00FAng v\u1ECB tr\u00ED \u0111\u00F3."))
    lblInfo.WordWrap = True
    lblInfo.ForeColor = RGB(96, 96, 96)

    For i = 0 To RV_N - 1
        lstItems.AddItem CStr(i + 1)
        SetRow i
    Next i

    On Error Resume Next
    Me.StartUpPosition = 0
    PlaceForm
    On Error GoTo EH

    mLoading = False
    mReady = True
    UpdateSummary
    i = NextPending(-1, 1)
    If i < 0 And RV_N > 0 Then i = 0
    If i >= 0 Then GotoRow i, True
    Exit Sub
EH:
    mLoading = False
    FormErr WFPU("kh\u1EDFi t\u1EA1o")
End Sub

Private Sub PlaceForm()
    On Error Resume Next
    If Not mLaidOut Then
        mLaidOut = True
        WFP_RV_LayoutBegin Me.Width, mFormL, mFormT, mFormH
    End If
    If mFormL >= 0 Then
        Me.Left = mFormL
        Me.Top = mFormT
        If mFormH > 300 And mFormH < Me.Height Then Me.Height = mFormH
    Else
        Me.Left = Application.Left + Application.Width - Me.Width - 10
        Me.Top = Application.Top + 100
        If Me.Left < 0 Then Me.Left = 10
        If Me.Top < 0 Then Me.Top = 10
    End If
End Sub

Private Sub UserForm_Activate()
    If mPlaced Then Exit Sub
    mPlaced = True
    PlaceForm
End Sub

Private Function NumText(ByVal v As Long) As String
    If v > 0 Then NumText = CStr(v) Else NumText = "-"
End Function

Private Function StateText(ByVal st As Long) As String
    Select Case st
        Case 0: StateText = WFPU("Ch\u01B0a x\u1EED l\u00FD")
        Case 1: StateText = WFPU("\u0110\u00E3 s\u1EEDa")
        Case 2: StateText = WFPU("\u0110\u00E3 b\u1ECF qua")
        Case Else: StateText = WFPU("V\u0103n b\u1EA3n \u0111\u00E3 \u0111\u1ED5i")
    End Select
End Function

Private Sub SetRow(ByVal i As Long)
    lstItems.List(i, 1) = NumText(RV_Page(i))
    lstItems.List(i, 2) = NumText(RV_Line(i))
    lstItems.List(i, 3) = RV_Orig(i)
    lstItems.List(i, 4) = RV_Rep(i)
    lstItems.List(i, 5) = StateText(RV_State(i))
End Sub

Private Sub RefreshRows()
    Dim i As Long
    For i = 0 To RV_N - 1
        SetRow i
    Next i
    UpdateSummary
End Sub

Private Sub UpdateSummary()
    Dim i As Long, nP As Long, nF As Long, nI As Long, pages As Object
    Set pages = CreateObject("Scripting.Dictionary")
    For i = 0 To RV_N - 1
        Select Case RV_State(i)
            Case 0: nP = nP + 1
            Case 1: nF = nF + 1
            Case Else: nI = nI + 1
        End Select
        If RV_Page(i) > 0 Then
            If Not pages.Exists(RV_Page(i)) Then pages.Add RV_Page(i), True
        End If
    Next i
    lblSub.Caption = WFPU("T\u00ECm th\u1EA5y ") & RV_N & WFPU(" l\u1ED7i tr\u00EAn ") & pages.Count & WFPU(" trang  \u2022  Ch\u01B0a x\u1EED l\u00FD: ") & nP & WFPU("  \u2022  \u0110\u00E3 s\u1EEDa: ") & nF & WFPU("  \u2022  B\u1ECF qua: ") & nI & vbCrLf & WFPU("M\u00F4 h\u00ECnh: ") & RV_Model & WFPU("  \u2022  ") & RV_StatusText
    btnFixAll.Caption = WFPU("S\u1EEDa t\u1EA5t c\u1EA3 l\u1ED7i c\u00F2n l\u1EA1i (") & nP & ")"
    btnFixAll.Enabled = (nP > 0)
End Sub

Private Function CountSame(ByVal i As Long) As Long
    Dim j As Long
    For j = 0 To RV_N - 1
        If RV_State(j) = 0 Then
            If StrComp(RV_Orig(j), RV_Orig(i), vbBinaryCompare) = 0 Then CountSame = CountSame + 1
        End If
    Next j
End Function

Private Function ShortText(ByVal t As String) As String
    If Len(t) > 12 Then ShortText = Left$(t, 11) & ChrW$(&H2026) Else ShortText = t
End Function

Private Sub ShowDetail(ByVal i As Long)
    Dim pending As Boolean, nSame As Long
    If i < 0 Or i >= RV_N Then Exit Sub
    mCur = i
    pending = (RV_State(i) = 0)
    lblLoc.Caption = WFPU("L\u1ED7i ") & (i + 1) & "/" & RV_N & WFPU(":  Trang ") & NumText(RV_Page(i)) & WFPU("  \u2022  D\u00F2ng ") & NumText(RV_Line(i)) & WFPU("  \u2022  \u0110o\u1EA1n ") & NumText(RV_Para(i)) & WFPU("   (") & StateText(RV_State(i)) & ")"
    lblCtx.Caption = RV_Ctx(i)
    lblReason.Caption = WFPU("L\u00FD do: ") & RV_Reason(i)
    txtRep.Text = RV_Rep(i)
    txtWord.Text = RV_Orig(i)
    nSame = CountSame(i)
    btnFix.Enabled = pending
    btnIgnore.Enabled = pending
    txtRep.Enabled = pending
    btnFixSame.Caption = WFPU("S\u1EEDa t\u1EA5t c\u1EA3 '") & ShortText(RV_Orig(i)) & WFPU("' (") & nSame & ")"
    btnIgnoreSame.Caption = WFPU("B\u1ECF qua t\u1EA5t c\u1EA3 '") & ShortText(RV_Orig(i)) & WFPU("' (") & nSame & ")"
    btnFixSame.Enabled = pending And nSame > 1
    btnIgnoreSame.Enabled = pending And nSame > 1
End Sub

Private Sub GotoRow(ByVal i As Long, ByVal moveDoc As Boolean)
    If i < 0 Or i >= RV_N Then Exit Sub
    mLoading = True
    lstItems.ListIndex = i
    mLoading = False
    ShowDetail i
    If moveDoc Then
        If Not WFP_RV_Goto(i) Then DocGone
    End If
End Sub

' Tim loi chua xu ly ke tiep theo huong dir (1 = xuong, -1 = len), quay vong
Private Function NextPending(ByVal fromIdx As Long, ByVal dir As Long) As Long
    Dim k As Long, j As Long
    NextPending = -1
    If RV_N = 0 Then Exit Function
    j = fromIdx
    For k = 1 To RV_N
        j = j + dir
        If j >= RV_N Then j = 0
        If j < 0 Then j = RV_N - 1
        If RV_State(j) = 0 Then
            NextPending = j
            Exit Function
        End If
    Next k
End Function

Private Sub AfterAction(ByVal msg As String)
    Dim nx As Long
    RefreshRows
    lblInfo.Caption = msg
    lblInfo.ForeColor = RGB(0, 110, 0)
    nx = NextPending(mCur, 1)
    If nx >= 0 Then
        GotoRow nx, True
    Else
        ShowDetail mCur
        lblInfo.Caption = msg & WFPU("  \u0110\u00E3 x\u1EED l\u00FD h\u1EBFt c\u00E1c l\u1ED7i. B\u1EA5m '\u0110\u00F3ng v\u00E0 g\u1EE1 \u0111\u00E1nh d\u1EA5u' \u0111\u1EC3 k\u1EBFt th\u00FAc; nh\u1EA5n Ctrl+S \u0111\u1EC3 l\u01B0u t\u00E0i li\u1EC7u.")
    End If
End Sub

Private Function CheckDoc() As Boolean
    If WFP_RV_DocOk() Then
        CheckDoc = True
    Else
        DocGone
    End If
End Function

Private Sub DocGone()
    WFP_MsgW WFPU("T\u00E0i li\u1EC7u \u0111ang so\u00E1t l\u1ED7i \u0111\u00E3 b\u1ECB \u0111\u00F3ng. B\u1EA3ng duy\u1EC7t l\u1ED7i s\u1EBD \u0111\u00F3ng l\u1EA1i."), vbExclamation
    mReady = False
    Unload Me
End Sub

Private Function HasCtl(ByVal s As String) As Boolean
    Dim i As Long, c As Long
    For i = 1 To Len(s)
        c = AscW(Mid$(s, i, 1)) And &HFFFF&
        If c < 32 Or c = 127 Then
            HasCtl = True
            Exit Function
        End If
    Next i
End Function

Private Function RepOk(ByRef s As String) As Boolean
    s = txtRep.Text
    If HasCtl(s) Or Len(s) > 180 Then
        WFP_MsgW WFPU("N\u1ED9i dung s\u1EEDa kh\u00F4ng \u0111\u01B0\u1EE3c ch\u1EE9a xu\u1ED1ng d\u00F2ng/tab v\u00E0 t\u1ED1i \u0111a 180 k\u00FD t\u1EF1."), vbExclamation
        Exit Function
    End If
    RepOk = True
End Function

Private Sub lstItems_Click()
    If Not mReady Or mLoading Then Exit Sub
    On Error GoTo EH
    If lstItems.ListIndex < 0 Then Exit Sub
    ShowDetail lstItems.ListIndex
    If Not WFP_RV_Goto(lstItems.ListIndex) Then DocGone
    Exit Sub
EH:
    FormErr WFPU("ch\u1ECDn l\u1ED7i")
End Sub

Private Sub lstItems_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    If Not mReady Then Exit Sub
    On Error Resume Next
    If lstItems.ListIndex >= 0 Then WFP_RV_Goto lstItems.ListIndex
End Sub

Private Sub btnFix_Click()
    Dim s As String, n As Long
    If Not mReady Then Exit Sub
    On Error GoTo EH
    If mCur < 0 Or Not CheckDoc() Then Exit Sub
    If Not RepOk(s) Then Exit Sub
    n = WFP_RV_Fix(mCur, s, 0)
    If n > 0 Then
        AfterAction WFPU("\u0110\u00E3 s\u1EEDa '") & RV_Orig(mCur) & WFPU("' th\u00E0nh '") & s & WFPU("'.")
    Else
        AfterAction WFPU("Kh\u00F4ng s\u1EEDa \u0111\u01B0\u1EE3c: \u0111o\u1EA1n v\u0103n b\u1EA3n t\u1EA1i v\u1ECB tr\u00ED n\u00E0y \u0111\u00E3 b\u1ECB thay \u0111\u1ED5i.")
    End If
    Exit Sub
EH:
    FormErr WFPU("s\u1EEDa l\u1ED7i")
End Sub

Private Sub btnFixSame_Click()
    Dim s As String, n As Long
    If Not mReady Then Exit Sub
    On Error GoTo EH
    If mCur < 0 Or Not CheckDoc() Then Exit Sub
    If Not RepOk(s) Then Exit Sub
    n = WFP_RV_Fix(mCur, s, 1)
    AfterAction WFPU("\u0110\u00E3 s\u1EEDa h\u00E0ng lo\u1EA1t ") & n & WFPU(" ch\u1ED7 '") & RV_Orig(mCur) & WFPU("'.")
    Exit Sub
EH:
    FormErr WFPU("s\u1EEDa h\u00E0ng lo\u1EA1t")
End Sub

Private Sub btnIgnore_Click()
    If Not mReady Then Exit Sub
    On Error GoTo EH
    If mCur < 0 Or Not CheckDoc() Then Exit Sub
    WFP_RV_Ignore mCur, 0
    AfterAction WFPU("\u0110\u00E3 b\u1ECF qua 1 ch\u1ED7.")
    Exit Sub
EH:
    FormErr WFPU("b\u1ECF qua")
End Sub

Private Sub btnIgnoreSame_Click()
    Dim n As Long
    If Not mReady Then Exit Sub
    On Error GoTo EH
    If mCur < 0 Or Not CheckDoc() Then Exit Sub
    n = WFP_RV_Ignore(mCur, 1)
    AfterAction WFPU("\u0110\u00E3 b\u1ECF qua ") & n & WFPU(" ch\u1ED7 '") & RV_Orig(mCur) & WFPU("'.")
    Exit Sub
EH:
    FormErr WFPU("b\u1ECF qua h\u00E0ng lo\u1EA1t")
End Sub

Private Sub btnAlways_Click()
    Dim w As String, n As Long
    If Not mReady Then Exit Sub
    On Error GoTo EH
    If mCur < 0 Or Not CheckDoc() Then Exit Sub
    w = Trim$(txtWord.Text)
    If Len(w) = 0 Then Exit Sub
    If HasCtl(w) Or Len(w) > 100 Then
        WFP_MsgW WFPU("T\u1EEB b\u1ECF qua kh\u00F4ng \u0111\u01B0\u1EE3c ch\u1EE9a xu\u1ED1ng d\u00F2ng/tab v\u00E0 t\u1ED1i \u0111a 100 k\u00FD t\u1EF1."), vbExclamation
        Exit Sub
    End If
    n = WFP_RV_AlwaysIgnore(w, mCur)
    If n < 0 Then
        WFP_MsgW WFPU("Kh\u00F4ng ghi \u0111\u01B0\u1EE3c danh s\u00E1ch t\u1EEB b\u1ECF qua."), vbExclamation
        Exit Sub
    End If
    AfterAction WFPU("\u0110\u00E3 th\u00EAm '") & w & WFPU("' v\u00E0o danh s\u00E1ch lu\u00F4n b\u1ECF qua (l\u1EA7n sau AI s\u1EBD kh\u00F4ng b\u00E1o) v\u00E0 b\u1ECF qua ") & n & WFPU(" ch\u1ED7.")
    Exit Sub
EH:
    FormErr WFPU("lu\u00F4n b\u1ECF qua")
End Sub

Private Sub btnPrev_Click()
    Dim j As Long
    If Not mReady Then Exit Sub
    On Error GoTo EH
    j = NextPending(mCur, -1)
    If j < 0 Then j = mCur - 1
    If j < 0 Then j = RV_N - 1
    GotoRow j, True
    Exit Sub
EH:
    FormErr WFPU("l\u1ED7i tr\u01B0\u1EDBc")
End Sub

Private Sub btnNext_Click()
    Dim j As Long
    If Not mReady Then Exit Sub
    On Error GoTo EH
    j = NextPending(mCur, 1)
    If j < 0 Then j = mCur + 1
    If j >= RV_N Then j = 0
    GotoRow j, True
    Exit Sub
EH:
    FormErr WFPU("l\u1ED7i ti\u1EBFp theo")
End Sub

Private Sub btnFixAll_Click()
    Dim n As Long, nP As Long, i As Long
    If Not mReady Then Exit Sub
    On Error GoTo EH
    If Not CheckDoc() Then Exit Sub
    For i = 0 To RV_N - 1
        If RV_State(i) = 0 Then nP = nP + 1
    Next i
    If nP = 0 Then Exit Sub
    If WFP_MsgW(WFPU("S\u1EEDa t\u1EA5t c\u1EA3 ") & nP & WFPU(" l\u1ED7i c\u00F2n l\u1EA1i theo \u0111\u1EC1 xu\u1EA5t trong b\u1EA3ng?") & vbCrLf & WFPU("C\u00F3 th\u1EC3 ho\u00E0n t\u00E1c b\u1EB1ng Ctrl+Z."), vbOKCancel + vbQuestion) <> vbOK Then Exit Sub
    n = WFP_RV_Fix(mCur, "", 2)
    AfterAction WFPU("\u0110\u00E3 s\u1EEDa ") & n & WFPU(" l\u1ED7i.")
    Exit Sub
EH:
    FormErr WFPU("s\u1EEDa t\u1EA5t c\u1EA3")
End Sub

Private Sub btnClose_Click()
    On Error Resume Next
    Unload Me
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    Dim fixedN As Long
    On Error Resume Next
    If mClosed Then Exit Sub
    mClosed = True
    mReady = False
    fixedN = RV_FixedCount
    WFP_RV_Close
    If fixedN > 0 Then Application.StatusBar = WFPU("WordFix Pro AI: \u0111\u00E3 s\u1EEDa ") & fixedN & WFPU(" l\u1ED7i. Nh\u1EA5n Ctrl+S \u0111\u1EC3 l\u01B0u t\u00E0i li\u1EC7u.")
End Sub

Private Sub FormErr(ByVal where As String)
    Dim n As Long, d As String
    n = Err.Number
    d = Err.Description
    Err.Clear
    mLoading = False
    On Error Resume Next
    WFP_MsgW WFPU("L\u1ED7i trong b\u1EA3ng duy\u1EC7t (") & where & WFPU("): ") & n & " - " & d, vbExclamation
End Sub
