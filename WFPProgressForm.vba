Option Explicit

' WordFix Pro AI 2.3 - Cua so tien do soat loi (tao dieu khien luc chay, khong can thiet ke)

Private lblTitle As MSForms.Label
Private lblStatus As MSForms.Label
Private lblBarBack As MSForms.Label
Private lblBarFill As MSForms.Label
Private lblHint As MSForms.Label
Private WithEvents btnCancel As MSForms.CommandButton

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
    On Error GoTo EH
    Me.Caption = "WordFix Pro AI 2.3"
    Me.Width = 430
    Me.Height = 165
    Set lblTitle = NewCtl("Forms.Label.1", "lblTitle", 12, 10, 400, 18, WFPU("Gemini AI \u0111ang so\u00E1t l\u1ED7i ch\u00EDnh t\u1EA3..."))
    lblTitle.Font.Size = 11
    lblTitle.Font.Bold = True
    lblTitle.ForeColor = RGB(0, 84, 166)
    Set lblStatus = NewCtl("Forms.Label.1", "lblStatus", 12, 32, 400, 30, WFPU("\u0110ang chu\u1EA9n b\u1ECB..."))
    lblStatus.WordWrap = True
    Set lblBarBack = NewCtl("Forms.Label.1", "lblBarBack", 12, 66, 396, 14)
    lblBarBack.BackColor = RGB(225, 225, 225)
    lblBarBack.BackStyle = 1
    Set lblBarFill = NewCtl("Forms.Label.1", "lblBarFill", 12, 66, 1, 14)
    lblBarFill.BackColor = RGB(0, 120, 215)
    lblBarFill.BackStyle = 1
    lblBarFill.Visible = False
    Set lblHint = NewCtl("Forms.Label.1", "lblHint", 12, 90, 280, 30, WFPU("Kh\u00F4ng g\u00F5 s\u1EEDa v\u0103n b\u1EA3n trong l\u00FAc AI \u0111ang ki\u1EC3m tra \u0111\u1EC3 v\u1ECB tr\u00ED l\u1ED7i lu\u00F4n ch\u00EDnh x\u00E1c."))
    lblHint.WordWrap = True
    lblHint.ForeColor = RGB(96, 96, 96)
    Set btnCancel = NewCtl("Forms.CommandButton.1", "btnCancel", 308, 90, 100, 26, WFPU("D\u1EEBng l\u1EA1i"))
    Exit Sub
EH:
    FormErr WFPU("kh\u1EDFi t\u1EA1o")
End Sub

Public Sub SetStatus(ByVal text As String, ByVal done As Long, ByVal total As Long)
    Dim w As Single
    On Error Resume Next
    If Not WFP_AICancel Then lblStatus.Caption = text
    If total > 0 Then
        w = 396 * done / total
        If w < 1 Then
            lblBarFill.Visible = False
        Else
            lblBarFill.Width = w
            lblBarFill.Visible = True
        End If
    End If
    Me.Repaint
    DoEvents
End Sub

Private Sub btnCancel_Click()
    RequestStop
End Sub

Private Sub RequestStop()
    On Error GoTo EH
    WFP_AICancel = True
    btnCancel.Enabled = False
    btnCancel.Caption = WFPU("\u0110ang d\u1EEBng...")
    lblStatus.Caption = WFPU("\u0110ang d\u1EEBng, gi\u1EEF l\u1EA1i c\u00E1c l\u1ED7i \u0111\u00E3 t\u00ECm th\u1EA5y...")
    Me.Repaint
    Exit Sub
EH:
    FormErr WFPU("d\u1EEBng l\u1EA1i")
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = 0 Then
        Cancel = True
        RequestStop
    End If
End Sub

Private Sub FormErr(ByVal where As String)
    Dim n As Long, d As String
    n = Err.Number
    d = Err.Description
    Err.Clear
    On Error Resume Next
    WFP_MsgW WFPU("L\u1ED7i c\u1EEDa s\u1ED5 ti\u1EBFn \u0111\u1ED9 (") & where & WFPU("): l\u1ED7i ") & n & " - " & d, vbExclamation
End Sub
