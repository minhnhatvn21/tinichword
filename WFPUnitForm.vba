Option Explicit

' WordFix Pro 2.3 - Cau hinh thong tin don vi de tu dien vao mau van ban

Private WithEvents btnSave As MSForms.CommandButton
Private WithEvents btnClose As MSForms.CommandButton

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
    Dim keys As Variant, k As Long, y As Single, lb As MSForms.Label, tb As MSForms.TextBox
    On Error GoTo EH
    Me.Caption = "WordFix Pro 2.3 - Thong tin don vi"
    Me.Width = 520
    Me.Height = 470
    Set lb = NewCtl("Forms.Label.1", "lblTitle", 10, 8, 490, 20, WFPU("Th\u00F4ng tin \u0111\u01A1n v\u1ECB v\u00E0 c\u00E1 nh\u00E2n"))
    lb.Font.Size = 12
    lb.Font.Bold = True
    lb.ForeColor = RGB(0, 84, 166)
    Set lb = NewCtl("Forms.Label.1", "lblNote", 10, 28, 490, 28, WFPU("C\u00E1c th\u00F4ng tin n\u00E0y \u0111\u01B0\u1EE3c t\u1EF1 \u0111\u1ED9ng \u0111i\u1EC1n v\u00E0o m\u1EABu v\u0103n b\u1EA3n (t\u00EAn tr\u01B0\u1EDDng, h\u1ECD t\u00EAn, t\u1ED5, m\u00F4n, l\u1EDBp...). \u00D4 \u0111\u1EC3 tr\u1ED1ng s\u1EBD hi\u1EC7n d\u1EA5u ch\u1EA5m \u0111\u1EC3 \u0111i\u1EC1n tay."))
    lb.WordWrap = True
    lb.ForeColor = RGB(96, 96, 96)
    keys = TP_CfgKeys()
    y = 62
    For k = LBound(keys) To UBound(keys)
        Set lb = NewCtl("Forms.Label.1", "lbl_" & keys(k), 10, y + 3, 250, 14, TP_CfgLabel(CStr(keys(k))))
        Set tb = NewCtl("Forms.TextBox.1", "txt_" & keys(k), 262, y, 240, 20)
        tb.Text = TP_CfgGet(CStr(keys(k)))
        y = y + 26
    Next k
    Set btnSave = NewCtl("Forms.CommandButton.1", "btnSave", 262, y + 8, 116, 28, WFPU("L\u01B0u th\u00F4ng tin"))
    btnSave.Font.Bold = True
    Set btnClose = NewCtl("Forms.CommandButton.1", "btnClose", 386, y + 8, 116, 28, WFPU("\u0110\u00F3ng"))
    btnClose.Cancel = True
    Exit Sub
EH:
    FormErr WFPU("kh\u1EDFi t\u1EA1o")
End Sub

Private Sub btnSave_Click()
    Dim keys As Variant, k As Long
    On Error GoTo EH
    keys = TP_CfgKeys()
    For k = LBound(keys) To UBound(keys)
        TP_CfgSet CStr(keys(k)), Me.Controls("txt_" & keys(k)).Text
    Next k
    If TP_CfgSave() Then
        Unload Me
    Else
        WFP_MsgW WFPU("Kh\u00F4ng ghi \u0111\u01B0\u1EE3c t\u1EC7p th\u00F4ng tin \u0111\u01A1n v\u1ECB."), vbExclamation
    End If
    Exit Sub
EH:
    FormErr WFPU("l\u01B0u th\u00F4ng tin")
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub

Private Sub FormErr(ByVal where As String)
    Dim n As Long, d As String
    n = Err.Number
    d = Err.Description
    Err.Clear
    On Error Resume Next
    WFP_MsgW WFPU("L\u1ED7i c\u1EEDa s\u1ED5 th\u00F4ng tin \u0111\u01A1n v\u1ECB (") & where & WFPU("): ") & n & " - " & d, vbExclamation
End Sub
