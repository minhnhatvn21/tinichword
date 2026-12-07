Option Explicit

' WordFix Pro AI 2.3 - Cau hinh Gemini (API key ma hoa DPAPI, model, danh sach tu bo qua)

Private lblTitle As MSForms.Label
Private txtKey As MSForms.TextBox
Private WithEvents chkShow As MSForms.CheckBox
Private WithEvents btnGetKey As MSForms.CommandButton
Private cboModel As MSForms.ComboBox
Private WithEvents btnModels As MSForms.CommandButton
Private WithEvents btnTest As MSForms.CommandButton
Private txtIgn As MSForms.TextBox
Private lblStatus As MSForms.Label
Private WithEvents btnSave As MSForms.CommandButton
Private WithEvents btnClose As MSForms.CommandButton
Private mBusy As Boolean

Private Const KEY_URL As String = "https://aistudio.google.com/apikey"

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
    Dim lb As MSForms.Label, model As String, key As String, errMsg As String
    On Error GoTo EH
    Me.Caption = "WordFix Pro AI 2.3 - Gemini"
    Me.Width = 530
    Me.Height = 440

    Set lblTitle = NewCtl("Forms.Label.1", "lblTitle", 12, 8, 500, 20, WFPU("C\u1EA5u h\u00ECnh Google Gemini AI"))
    lblTitle.Font.Size = 12
    lblTitle.Font.Bold = True
    lblTitle.ForeColor = RGB(0, 84, 166)

    Set lb = NewCtl("Forms.Label.1", "lblKeyCap", 12, 36, 330, 14, WFPU("API key Gemini (mi\u1EC5n ph\u00ED t\u1EA1i Google AI Studio):"))
    Set txtKey = NewCtl("Forms.TextBox.1", "txtKey", 12, 52, 330, 20)
    txtKey.PasswordChar = "*"
    Set chkShow = NewCtl("Forms.CheckBox.1", "chkShow", 350, 54, 70, 18, WFPU("Hi\u1EC7n key"))
    Set btnGetKey = NewCtl("Forms.CommandButton.1", "btnGetKey", 424, 50, 88, 24, WFPU("L\u1EA5y API key..."))

    Set lb = NewCtl("Forms.Label.1", "lblModelCap", 12, 82, 300, 14, WFPU("M\u00F4 h\u00ECnh (model):"))
    Set cboModel = NewCtl("Forms.ComboBox.1", "cboModel", 12, 98, 230, 20)
    cboModel.Style = 0
    cboModel.AddItem "gemini-2.5-flash"
    cboModel.AddItem "gemini-2.5-pro"
    cboModel.AddItem "gemini-2.5-flash-lite"
    Set btnModels = NewCtl("Forms.CommandButton.1", "btnModels", 250, 96, 130, 24, WFPU("T\u1EA3i danh s\u00E1ch model"))
    Set btnTest = NewCtl("Forms.CommandButton.1", "btnTest", 388, 96, 124, 24, WFPU("Th\u1EED k\u1EBFt n\u1ED1i"))

    Set lb = NewCtl("Forms.Label.1", "lblIgnCap", 12, 130, 500, 28, WFPU("T\u1EEB/c\u1EE5m t\u1EEB lu\u00F4n b\u1ECF qua, m\u1ED7i d\u00F2ng m\u1ED9t m\u1EE5c (t\u00EAn ri\u00EAng, thu\u1EADt ng\u1EEF, t\u1EEB \u0111\u1ECBa ph\u01B0\u01A1ng...). AI s\u1EBD kh\u00F4ng b\u00E1o l\u1ED7i v\u00E0 kh\u00F4ng s\u1EEDa c\u00E1c t\u1EEB n\u00E0y."))
    lb.WordWrap = True
    Set txtIgn = NewCtl("Forms.TextBox.1", "txtIgn", 12, 160, 500, 150)
    txtIgn.MultiLine = True
    txtIgn.EnterKeyBehavior = True
    txtIgn.ScrollBars = 2
    txtIgn.WordWrap = False

    Set lblStatus = NewCtl("Forms.Label.1", "lblStatus", 12, 316, 500, 42, "")
    lblStatus.WordWrap = True

    Set lb = NewCtl("Forms.Label.1", "lblNote", 12, 364, 280, 36, WFPU("API key \u0111\u01B0\u1EE3c m\u00E3 h\u00F3a theo t\u00E0i kho\u1EA3n Windows hi\u1EC7n t\u1EA1i v\u00E0 ch\u1EC9 l\u01B0u tr\u00EAn m\u00E1y n\u00E0y."))
    lb.WordWrap = True
    lb.ForeColor = RGB(96, 96, 96)
    Set btnSave = NewCtl("Forms.CommandButton.1", "btnSave", 300, 366, 116, 28, WFPU("L\u01B0u c\u1EA5u h\u00ECnh"))
    Set btnClose = NewCtl("Forms.CommandButton.1", "btnClose", 422, 366, 90, 28, WFPU("\u0110\u00F3ng"))
    btnClose.Cancel = True

    If WFP_LoadConfig(model, key, errMsg) Then
        txtKey.Text = key
        SetStatus WFPU("\u0110\u00E3 c\u00F3 c\u1EA5u h\u00ECnh. C\u00F3 th\u1EC3 b\u1EA5m Th\u1EED k\u1EBFt n\u1ED1i \u0111\u1EC3 ki\u1EC3m tra."), False
    Else
        SetStatus errMsg, Len(model) > 0
    End If
    If Len(model) = 0 Then model = WFP_DEFAULT_MODEL
    cboModel.Text = model
    txtIgn.Text = Replace$(Replace$(WFP_IgnoreText(), vbCrLf, vbLf), vbLf, vbCrLf)
    Exit Sub
EH:
    FormErr WFPU("kh\u1EDFi t\u1EA1o")
End Sub

Private Sub SetStatus(ByVal msg As String, ByVal isError As Boolean)
    lblStatus.Caption = msg
    If isError Then
        lblStatus.ForeColor = RGB(192, 0, 0)
    Else
        lblStatus.ForeColor = RGB(0, 110, 0)
    End If
    Me.Repaint
End Sub

Private Sub SetBusy(ByVal busy As Boolean)
    mBusy = busy
    btnModels.Enabled = Not busy
    btnTest.Enabled = Not busy
    btnSave.Enabled = Not busy
    btnClose.Enabled = Not busy
    btnGetKey.Enabled = Not busy
    Me.Repaint
    DoEvents
End Sub

Private Function CurKey() As String
    CurKey = Trim$(Replace$(Replace$(txtKey.Text, vbCr, ""), vbLf, ""))
End Function

Private Function CurModel() As String
    CurModel = LCase$(Trim$(cboModel.Text))
    If Left$(CurModel, 7) = "models/" Then CurModel = Mid$(CurModel, 8)
End Function

Private Sub chkShow_Click()
    On Error GoTo EH
    If chkShow.Value Then
        txtKey.PasswordChar = ""
    Else
        txtKey.PasswordChar = "*"
    End If
    Exit Sub
EH:
    FormErr WFPU("hi\u1EC7n key")
End Sub

Private Sub btnGetKey_Click()
    On Error GoTo Failed
    ThisDocument.FollowHyperlink Address:=KEY_URL, NewWindow:=True
    SetStatus WFPU("\u0110\u00E3 m\u1EDF trang Google AI Studio. \u0110\u0103ng nh\u1EADp, b\u1EA5m Create API key r\u1ED3i d\u00E1n key v\u00E0o \u00F4 tr\u00EAn."), False
    Exit Sub
Failed:
    SetStatus WFPU("Kh\u00F4ng m\u1EDF \u0111\u01B0\u1EE3c tr\u00ECnh duy\u1EC7t. H\u00E3y t\u1EF1 m\u1EDF \u0111\u1ECBa ch\u1EC9: ") & KEY_URL, True
End Sub

Private Sub btnTest_Click()
    Dim ok As Boolean, msg As String
    On Error GoTo EH
    If Not WFP_IsValidKey(CurKey()) Then
        SetStatus WFPU("API key kh\u00F4ng h\u1EE3p l\u1EC7 (kh\u00F4ng \u0111\u01B0\u1EE3c tr\u1ED1ng, ch\u1EE9a kho\u1EA3ng tr\u1EAFng ho\u1EB7c k\u00FD t\u1EF1 l\u1EA1)."), True
        Exit Sub
    End If
    If Not WFP_IsValidModel(CurModel()) Then
        SetStatus WFPU("T\u00EAn m\u00F4 h\u00ECnh kh\u00F4ng h\u1EE3p l\u1EC7 (v\u00ED d\u1EE5: gemini-2.5-flash)."), True
        Exit Sub
    End If
    SetStatus WFPU("\u0110ang th\u1EED k\u1EBFt n\u1ED1i t\u1EDBi Gemini..."), False
    SetBusy True
    ok = WFP_TestConnection(CurModel(), CurKey(), msg)
    SetBusy False
    SetStatus msg, Not ok
    Exit Sub
EH:
    FormErr WFPU("th\u1EED k\u1EBFt n\u1ED1i")
End Sub

Private Sub btnModels_Click()
    Dim lst As String, errMsg As String, items As Variant, i As Long, cur As String, found As Boolean
    On Error GoTo EH
    If Not WFP_IsValidKey(CurKey()) Then
        SetStatus WFPU("Nh\u1EADp API key h\u1EE3p l\u1EC7 tr\u01B0\u1EDBc khi t\u1EA3i danh s\u00E1ch model."), True
        Exit Sub
    End If
    SetStatus WFPU("\u0110ang t\u1EA3i danh s\u00E1ch model..."), False
    SetBusy True
    lst = WFP_ListModels(CurKey(), errMsg)
    SetBusy False
    If Len(lst) = 0 Then
        SetStatus errMsg, True
        Exit Sub
    End If
    cur = CurModel()
    items = Split(lst, vbLf)
    cboModel.Clear
    For i = LBound(items) To UBound(items)
        cboModel.AddItem CStr(items(i))
        If CStr(items(i)) = cur Then found = True
    Next i
    If found Then
        cboModel.Text = cur
    Else
        cboModel.ListIndex = 0
        For i = LBound(items) To UBound(items)
            If CStr(items(i)) = WFP_DEFAULT_MODEL Then cboModel.ListIndex = i
        Next i
    End If
    SetStatus WFPU("\u0110\u00E3 t\u1EA3i ") & (UBound(items) - LBound(items) + 1) & WFPU(" model kh\u1EA3 d\u1EE5ng cho key n\u00E0y."), False
    Exit Sub
EH:
    FormErr WFPU("t\u1EA3i danh s\u00E1ch model")
End Sub

Private Sub btnSave_Click()
    Dim errMsg As String
    On Error GoTo EH
    If Not WFP_SaveConfig(CurModel(), CurKey(), errMsg) Then
        SetStatus errMsg, True
        Exit Sub
    End If
    If Not WFP_SaveIgnoreText(txtIgn.Text) Then
        SetStatus WFPU("\u0110\u00E3 l\u01B0u API key nh\u01B0ng kh\u00F4ng ghi \u0111\u01B0\u1EE3c danh s\u00E1ch t\u1EEB b\u1ECF qua."), True
        Exit Sub
    End If
    WFP_SettingsSaved = True
    Unload Me
    Exit Sub
EH:
    FormErr WFPU("l\u01B0u c\u1EA5u h\u00ECnh")
End Sub

Private Sub btnClose_Click()
    If Not mBusy Then Unload Me
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If mBusy Then
        Cancel = True
        WFP_AICancel = True
    End If
End Sub

Private Sub FormErr(ByVal where As String)
    Dim n As Long, d As String
    n = Err.Number
    d = Err.Description
    Err.Clear
    On Error Resume Next
    If mBusy Then SetBusy False
    WFP_MsgW WFPU("L\u1ED7i c\u1EEDa s\u1ED5 C\u1EA5u h\u00ECnh Gemini (") & where & WFPU("): l\u1ED7i ") & n & " - " & d, vbExclamation
End Sub
