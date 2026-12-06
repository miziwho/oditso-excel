VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmWtList 
   Caption         =   "Make List"
   ClientHeight    =   3040
   ClientLeft      =   110
   ClientTop       =   450
   ClientWidth     =   4580
   OleObjectBlob   =   "frmWtList.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmWtList"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'============================================================
'  Make List window (Ctrl+Alt+L)
'  every control is created in code (the form file holds an empty window)
'============================================================
Private WithEvents optQS As MSForms.OptionButton
Private WithEvents optQD As MSForms.OptionButton
Private WithEvents optQN As MSForms.OptionButton
Private WithEvents optS1 As MSForms.OptionButton
Private WithEvents optS2 As MSForms.OptionButton
Private WithEvents optS3 As MSForms.OptionButton
Private WithEvents optS4 As MSForms.OptionButton
Private WithEvents chkParen As MSForms.CheckBox
Private WithEvents chkDedup As MSForms.CheckBox
Private WithEvents btnCopy As MSForms.CommandButton
Private WithEvents btnClose As MSForms.CommandButton
Private txtPrev As MSForms.TextBox
Private lblCount As MSForms.Label
Private mLoading As Boolean

Private Function AddOpt(ByVal nm As String, ByVal cap As String, ByVal grp As String, _
                        ByVal x As Single, ByVal y As Single, ByVal w As Single) As MSForms.OptionButton
    Dim c As MSForms.OptionButton
    Set c = Me.Controls.Add("Forms.OptionButton.1", nm)
    c.Caption = cap: c.GroupName = grp
    c.Left = x: c.Top = y: c.Width = w: c.Height = 18
    Set AddOpt = c
End Function

Private Function AddLabel(ByVal nm As String, ByVal cap As String, ByVal x As Single, ByVal y As Single, _
                          ByVal w As Single) As MSForms.Label
    Dim c As MSForms.Label
    Set c = Me.Controls.Add("Forms.Label.1", nm)
    c.Caption = cap
    c.Left = x: c.Top = y: c.Width = w: c.Height = 14
    Set AddLabel = c
End Function

Private Sub UserForm_Initialize()
    Dim lb As MSForms.Label
    mLoading = True

    Me.Caption = "Make List"
    Me.Width = 470
    Me.Height = 330
    Me.Font.Name = "Segoe UI"
    Me.Font.Size = 9

    Set lb = AddLabel("lblP", "Preview", 12, 10, 200)
    lb.Font.Bold = True
    Set txtPrev = Me.Controls.Add("Forms.TextBox.1", "txtPrev")
    With txtPrev
        .Left = 12: .Top = 28: .Width = 436: .Height = 90
        .MultiLine = True
        .WordWrap = True
        .Locked = True
        .ScrollBars = fmScrollBarsVertical
        .BackColor = &HF7F7F7
        .Font.Name = "Consolas"
        .Font.Size = 10
    End With
    Set lblCount = AddLabel("lblCount", "", 12, 122, 436)

    Set lb = AddLabel("lblQ", "Quotes", 12, 150, 60): lb.Font.Bold = True
    Set optQS = AddOpt("optQS", "'a'", "q", 78, 147, 60)
    Set optQD = AddOpt("optQD", """a""", "q", 142, 147, 60)
    Set optQN = AddOpt("optQN", "none", "q", 206, 147, 70)

    Set lb = AddLabel("lblS", "Separator", 12, 176, 60): lb.Font.Bold = True
    Set optS1 = AddOpt("optS1", "comma+space  a, b", "s", 78, 173, 120)
    Set optS2 = AddOpt("optS2", "comma  a,b", "s", 200, 173, 80)
    Set optS3 = AddOpt("optS3", "new line", "s", 282, 173, 66)
    Set optS4 = AddOpt("optS4", "comma+new line", "s", 350, 173, 100)

    Set lb = AddLabel("lblO", "Options", 12, 202, 60): lb.Font.Bold = True
    Set chkParen = Me.Controls.Add("Forms.CheckBox.1", "chkParen")
    With chkParen
        .Caption = "wrap in ( )  -  for IN (...)": .Left = 78: .Top = 199: .Width = 180: .Height = 18
    End With
    Set chkDedup = Me.Controls.Add("Forms.CheckBox.1", "chkDedup")
    With chkDedup
        .Caption = "remove duplicates": .Left = 262: .Top = 199: .Width = 120: .Height = 18
    End With

    Set btnCopy = Me.Controls.Add("Forms.CommandButton.1", "btnCopy")
    With btnCopy
        .Caption = "Copy (Enter)": .Left = 270: .Top = 240: .Width = 92: .Height = 26
        .Default = True
        .Font.Bold = True
    End With
    Set btnClose = Me.Controls.Add("Forms.CommandButton.1", "btnClose")
    With btnClose
        .Caption = "Close": .Left = 368: .Top = 240: .Width = 80: .Height = 26
        .Cancel = True
    End With

    Select Case wtLsGet("q")
        Case "D": optQD.Value = True
        Case "N": optQN.Value = True
        Case Else: optQS.Value = True
    End Select
    Select Case wtLsGet("s")
        Case "C": optS2.Value = True
        Case "NL": optS3.Value = True
        Case "CN": optS4.Value = True
        Case Else: optS1.Value = True
    End Select
    chkParen.Value = (wtLsGet("p") = "Y")
    chkDedup.Value = (wtLsGet("d") = "Y")

    mLoading = False
    Refresh
End Sub

Private Sub Refresh()
    Dim s As String
    Dim n As Long, nSkip As Long
    If mLoading Then Exit Sub
    s = wtLsPreview(n, nSkip)
    If n = 0 Then
        txtPrev.Text = "(no values)"
    ElseIf Len(s) > 4000 Then
        txtPrev.Text = Left$(s, 4000) & " ..."
    Else
        txtPrev.Text = s
    End If
    lblCount.Caption = n & " items" & IIf(nSkip > 0, "   (blank / duplicate : " & nSkip & " skipped)", "")
    btnCopy.Enabled = (n > 0)
End Sub

Private Sub SetOpt(ByVal key As String, ByVal v As String)
    If mLoading Then Exit Sub
    wtLsSet key, v
    Refresh
End Sub

Private Sub optQS_Click(): SetOpt "q", "S": End Sub
Private Sub optQD_Click(): SetOpt "q", "D": End Sub
Private Sub optQN_Click(): SetOpt "q", "N": End Sub
Private Sub optS1_Click(): SetOpt "s", "CS": End Sub
Private Sub optS2_Click(): SetOpt "s", "C": End Sub
Private Sub optS3_Click(): SetOpt "s", "NL": End Sub
Private Sub optS4_Click(): SetOpt "s", "CN": End Sub
Private Sub chkParen_Click(): SetOpt "p", IIf(chkParen.Value, "Y", "N"): End Sub
Private Sub chkDedup_Click(): SetOpt "d", IIf(chkDedup.Value, "Y", "N"): End Sub

Private Sub btnCopy_Click()
    If wtLsCopy(txtPrev) Then Unload Me
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub
