Option Explicit

' WordFix Pro 2.3 - Kho mau van ban: tim kiem (khong dau), xem truoc, tao van ban moi / chen vao tai lieu

Private lblTitle As MSForms.Label
Private txtSearch As MSForms.TextBox
Private cboGroup As MSForms.ComboBox
Private lblCount As MSForms.Label
Private lstT As MSForms.ListBox
Private txtPreview As MSForms.TextBox
Private txtSaveName As MSForms.TextBox
Private WithEvents txtSearchEv As MSForms.TextBox
Private WithEvents cboGroupEv As MSForms.ComboBox
Private WithEvents lstTEv As MSForms.ListBox
Private WithEvents btnNew As MSForms.CommandButton
Private WithEvents btnInsert As MSForms.CommandButton
Private WithEvents btnUnit As MSForms.CommandButton
Private WithEvents btnClose As MSForms.CommandButton
Private WithEvents btnSave As MSForms.CommandButton
Private WithEvents btnDelete As MSForms.CommandButton
Private mShown() As Long
Private mShownN As Long
Private mReady As Boolean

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
    Dim lb As MSForms.Label, g As Variant, msg As String
    On Error GoTo EH
    Me.Caption = "WordFix Pro 2.3 - Mau van ban"
    Me.Width = 694
    Me.Height = 512

    Set lblTitle = NewCtl("Forms.Label.1", "lblTitle", 8, 6, 670, 20, WFPU("Kho m\u1EABu v\u0103n b\u1EA3n cho gi\u00E1o vi\u00EAn, ban gi\u00E1m hi\u1EC7u v\u00E0 nh\u00E0 tr\u01B0\u1EDDng (th\u1EC3 th\u1EE9c N\u011030)"))
    lblTitle.Font.Size = 12
    lblTitle.Font.Bold = True
    lblTitle.ForeColor = RGB(0, 84, 166)

    Set lb = NewCtl("Forms.Label.1", "lblSearch", 8, 30, 300, 14, WFPU("T\u00ECm m\u1EABu (g\u00F5 c\u00F3 d\u1EA5u ho\u1EB7c kh\u00F4ng d\u1EA5u, VD: ""nghi phep"", ""bi\u00EAn b\u1EA3n h\u1ECDp""):"))
    Set txtSearch = NewCtl("Forms.TextBox.1", "txtSearch", 8, 46, 300, 20)
    Set txtSearchEv = txtSearch
    Set cboGroup = NewCtl("Forms.ComboBox.1", "cboGroup", 314, 46, 200, 20)
    cboGroup.Style = 2
    Set cboGroupEv = cboGroup
    Set lblCount = NewCtl("Forms.Label.1", "lblCount", 520, 49, 160, 16, "")
    lblCount.ForeColor = RGB(96, 96, 96)

    Set lstT = NewCtl("Forms.ListBox.1", "lstT", 8, 72, 336, 330)
    lstT.ColumnCount = 2
    lstT.ColumnWidths = "226 pt;100 pt"
    lstT.IntegralHeight = False
    Set lstTEv = lstT

    Set lb = NewCtl("Forms.Label.1", "lblPrev", 350, 72, 330, 14, WFPU("Xem tr\u01B0\u1EDBc (\u0111\u00E3 \u0111i\u1EC1n th\u00F4ng tin \u0111\u01A1n v\u1ECB):"))
    lb.Font.Bold = True
    Set txtPreview = NewCtl("Forms.TextBox.1", "txtPreview", 350, 88, 330, 314)
    txtPreview.MultiLine = True
    txtPreview.WordWrap = True
    txtPreview.ScrollBars = 2
    txtPreview.Locked = True
    txtPreview.BackColor = RGB(250, 250, 245)
    txtPreview.Font.Name = "Times New Roman"
    txtPreview.Font.Size = 10

    Set btnNew = NewCtl("Forms.CommandButton.1", "btnNew", 8, 410, 164, 28, WFPU("T\u1EA1o v\u0103n b\u1EA3n m\u1EDBi"))
    btnNew.Font.Bold = True
    Set btnInsert = NewCtl("Forms.CommandButton.1", "btnInsert", 178, 410, 166, 28, WFPU("Ch\u00E8n v\u00E0o v\u1ECB tr\u00ED con tr\u1ECF"))
    Set btnUnit = NewCtl("Forms.CommandButton.1", "btnUnit", 350, 410, 164, 28, WFPU("Th\u00F4ng tin \u0111\u01A1n v\u1ECB..."))
    Set btnClose = NewCtl("Forms.CommandButton.1", "btnClose", 520, 410, 160, 28, WFPU("\u0110\u00F3ng"))
    btnClose.Cancel = True

    Set lb = NewCtl("Forms.Label.1", "lblSave", 8, 452, 190, 14, WFPU("L\u01B0u v\u00F9ng \u0111ang b\u00F4i \u0111en th\u00E0nh m\u1EABu ri\u00EAng:"))
    Set txtSaveName = NewCtl("Forms.TextBox.1", "txtSaveName", 198, 448, 186, 20)
    Set btnSave = NewCtl("Forms.CommandButton.1", "btnSave", 390, 446, 124, 24, WFPU("L\u01B0u m\u1EABu c\u1EE7a t\u00F4i"))
    Set btnDelete = NewCtl("Forms.CommandButton.1", "btnDelete", 520, 446, 160, 24, WFPU("X\u00F3a m\u1EABu c\u1EE7a t\u00F4i \u0111ang ch\u1ECDn"))

    msg = TP_LoadAll()
    FillGroups
    mReady = True
    Refill
    If Len(msg) > 0 Then txtPreview.Text = msg
    Exit Sub
EH:
    FormErr WFPU("kh\u1EDFi t\u1EA1o")
End Sub

Private Sub FillGroups()
    Dim g As Variant, hasUser As Boolean
    cboGroup.Clear
    cboGroup.AddItem WFPU("T\u1EA5t c\u1EA3 c\u00E1c nh\u00F3m")
    For Each g In TP_Groups()
        cboGroup.AddItem CStr(g)
        If CStr(g) = TP_UserGroup() Then hasUser = True
    Next g
    If Not hasUser Then cboGroup.AddItem TP_UserGroup()
    cboGroup.ListIndex = 0
End Sub

Private Function CurGroup() As String
    If cboGroup.ListIndex > 0 Then CurGroup = cboGroup.List(cboGroup.ListIndex)
End Function

Private Sub Refill()
    Dim col As Collection, v As Variant, r As Long
    If Not mReady Then Exit Sub
    Set col = TP_Search(txtSearch.Text, CurGroup())
    lstT.Clear
    mShownN = 0
    If col.Count > 0 Then ReDim mShown(0 To col.Count - 1)
    For Each v In col
        lstT.AddItem TP_Name(v)
        lstT.List(mShownN, 1) = TP_Group(v)
        mShown(mShownN) = v
        mShownN = mShownN + 1
    Next v
    lblCount.Caption = WFPU("Hi\u1EC3n th\u1ECB ") & mShownN & "/" & TP_N & WFPU(" m\u1EABu")
    If mShownN > 0 Then
        lstT.ListIndex = 0
        ShowPreview
    Else
        txtPreview.Text = WFPU("Kh\u00F4ng t\u00ECm th\u1EA5y m\u1EABu ph\u00F9 h\u1EE3p. H\u00E3y th\u1EED t\u1EEB kh\u00F3a kh\u00E1c ho\u1EB7c ch\u1ECDn 'T\u1EA5t c\u1EA3 c\u00E1c nh\u00F3m'.")
    End If
End Sub

Private Function CurIdx() As Long
    CurIdx = -1
    If lstT.ListIndex >= 0 And lstT.ListIndex < mShownN Then CurIdx = mShown(lstT.ListIndex)
End Function

Private Sub ShowPreview()
    Dim i As Long
    i = CurIdx()
    If i < 0 Then Exit Sub
    txtPreview.Text = TP_Preview(i)
    txtPreview.SelStart = 0
    btnDelete.Enabled = TP_IsUser(i)
End Sub

Private Sub txtSearchEv_Change()
    On Error GoTo EH
    Refill
    Exit Sub
EH:
    FormErr WFPU("t\u00ECm ki\u1EBFm")
End Sub

Private Sub cboGroupEv_Change()
    On Error GoTo EH
    Refill
    Exit Sub
EH:
    FormErr WFPU("ch\u1ECDn nh\u00F3m")
End Sub

Private Sub lstTEv_Click()
    On Error GoTo EH
    ShowPreview
    Exit Sub
EH:
    FormErr WFPU("xem tr\u01B0\u1EDBc")
End Sub

Private Sub lstTEv_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    DoRender True
End Sub

Private Sub DoRender(ByVal newDoc As Boolean)
    Dim i As Long
    On Error GoTo EH
    i = CurIdx()
    If i < 0 Then
        WFP_MsgW WFPU("H\u00E3y ch\u1ECDn m\u1ED9t m\u1EABu trong danh s\u00E1ch."), vbExclamation
        Exit Sub
    End If
    Me.Hide
    TP_Render i, newDoc
    Unload Me
    Exit Sub
EH:
    FormErr WFPU("t\u1EA1o v\u0103n b\u1EA3n")
    On Error Resume Next
    Unload Me
End Sub

Private Sub btnNew_Click()
    DoRender True
End Sub

Private Sub btnInsert_Click()
    DoRender False
End Sub

Private Sub btnUnit_Click()
    On Error GoTo EH
    VBA.UserForms.Add("WFPUnitForm").Show
    ShowPreview
    Exit Sub
EH:
    FormErr WFPU("th\u00F4ng tin \u0111\u01A1n v\u1ECB")
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub

Private Sub btnSave_Click()
    Dim msg As String
    On Error GoTo EH
    msg = TP_SaveSelection(txtSaveName.Text)
    If Len(msg) > 0 Then
        WFP_MsgW msg, vbExclamation
        Exit Sub
    End If
    txtSaveName.Text = ""
    TP_LoadAll
    mReady = False
    FillGroups
    cboGroup.Text = TP_UserGroup()
    mReady = True
    Refill
    WFP_MsgW WFPU("\u0110\u00E3 l\u01B0u v\u00E0o nh\u00F3m 'M\u1EABu c\u1EE7a t\u00F4i'. C\u00F3 th\u1EC3 d\u00F9ng {TRUONG}, {HOTEN}, {NGAY}... trong m\u1EABu \u0111\u1EC3 t\u1EF1 \u0111i\u1EC1n th\u00F4ng tin."), vbInformation
    Exit Sub
EH:
    FormErr WFPU("l\u01B0u m\u1EABu")
End Sub

Private Sub btnDelete_Click()
    Dim i As Long
    On Error GoTo EH
    i = CurIdx()
    If i < 0 Then Exit Sub
    If Not TP_IsUser(i) Then Exit Sub
    If WFP_MsgW(WFPU("X\u00F3a m\u1EABu '") & TP_Name(i) & WFPU("' kh\u1ECFi M\u1EABu c\u1EE7a t\u00F4i?"), vbYesNo + vbQuestion) <> vbYes Then Exit Sub
    TP_DeleteUser i
    TP_LoadAll
    Refill
    Exit Sub
EH:
    FormErr WFPU("x\u00F3a m\u1EABu")
End Sub

Private Sub FormErr(ByVal where As String)
    Dim n As Long, d As String
    n = Err.Number
    d = Err.Description
    Err.Clear
    On Error Resume Next
    WFP_MsgW WFPU("L\u1ED7i kho m\u1EABu v\u0103n b\u1EA3n (") & where & WFPU("): ") & n & " - " & d, vbExclamation
End Sub
