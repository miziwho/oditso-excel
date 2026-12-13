VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmWtHeader 
   Caption         =   "머리글로 찾기"
   ClientHeight    =   3040
   ClientLeft      =   110
   ClientTop       =   450
   ClientWidth     =   4580
   OleObjectBlob   =   "frmWtHeader.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmWtHeader"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'============================================================
'  머리글로 찾기 창 (Ctrl+Alt+H)
'  컨트롤은 모두 코드로 만든다 (폼 파일에는 빈 창만 있음)
'============================================================
Private WithEvents lstHdr As MSForms.ListBox
Private WithEvents txtVals As MSForms.TextBox
Private WithEvents optFilter As MSForms.OptionButton
Private WithEvents optColor As MSForms.OptionButton
Private WithEvents btnFind As MSForms.CommandButton
Private WithEvents btnClear As MSForms.CommandButton
Private WithEvents btnClose As MSForms.CommandButton
Private WithEvents btnCopyMiss As MSForms.CommandButton
Private WithEvents btnSheet As MSForms.CommandButton
Private lblCount As MSForms.Label
Private lblResult As MSForms.Label
Private txtMiss As MSForms.TextBox
Private mTbl As Range
Private mMiss As String

Private Function AddLabel(ByVal nm As String, ByVal cap As String, ByVal x As Single, ByVal y As Single, _
                          ByVal w As Single, ByVal h As Single) As MSForms.Label
    Dim c As MSForms.Label
    Set c = Me.Controls.Add("Forms.Label.1", nm)
    c.Caption = cap
    c.Left = x: c.Top = y: c.Width = w: c.Height = h
    Set AddLabel = c
End Function

Private Function AddButton(ByVal nm As String, ByVal cap As String, ByVal x As Single, ByVal y As Single, _
                           ByVal w As Single) As MSForms.CommandButton
    Dim c As MSForms.CommandButton
    Set c = Me.Controls.Add("Forms.CommandButton.1", nm)
    c.Caption = cap
    c.Left = x: c.Top = y: c.Width = w: c.Height = 26
    Set AddButton = c
End Function

Private Sub UserForm_Initialize()
    Dim lb As MSForms.Label

    Me.Caption = "머리글로 찾기"
    Me.Width = 540
    Me.Height = 438
    Me.Font.Name = "맑은 고딕"
    Me.Font.Size = 9

    Set lb = AddLabel("lblH", "찾을 열 (머리글)", 12, 10, 200, 14)
    lb.Font.Bold = True
    Set lstHdr = Me.Controls.Add("Forms.ListBox.1", "lstHdr")
    With lstHdr
        .Left = 12: .Top = 28: .Width = 210: .Height = 224
    End With

    Set lb = AddLabel("lblV", "찾을 값 - 한 줄에 하나씩 (붙여넣기 가능)", 234, 10, 290, 14)
    lb.Font.Bold = True
    Set txtVals = Me.Controls.Add("Forms.TextBox.1", "txtVals")
    With txtVals
        .Left = 234: .Top = 28: .Width = 284: .Height = 224
        .MultiLine = True
        .EnterKeyBehavior = True
        .WordWrap = False
        .ScrollBars = fmScrollBarsVertical
    End With
    Set lblCount = AddLabel("lblCount", "", 234, 256, 284, 14)
    lblCount.TextAlign = fmTextAlignRight

    Set lb = AddLabel("lblM", "결과 보기 :", 12, 260, 70, 14)
    Set optFilter = Me.Controls.Add("Forms.OptionButton.1", "optFilter")
    With optFilter
        .Caption = "필터로 보기": .Left = 80: .Top = 256: .Width = 80: .Height = 18
        .GroupName = "mode"
    End With
    Set optColor = Me.Controls.Add("Forms.OptionButton.1", "optColor")
    With optColor
        .Caption = "행 색칠": .Left = 162: .Top = 256: .Width = 70: .Height = 18
        .GroupName = "mode"
    End With
    If wtHfMode() = "C" Then optColor.Value = True Else optFilter.Value = True

    Set lblResult = AddLabel("lblResult", "", 12, 284, 506, 16)
    lblResult.Font.Bold = True
    Set txtMiss = Me.Controls.Add("Forms.TextBox.1", "txtMiss")
    With txtMiss
        .Left = 12: .Top = 302: .Width = 394: .Height = 44
        .MultiLine = True
        .Locked = True
        .ScrollBars = fmScrollBarsVertical
        .BackColor = &HF4F4F4
        .Visible = False
    End With
    Set btnCopyMiss = AddButton("btnCopyMiss", "못 찾은 값 복사", 414, 302, 104)
    btnCopyMiss.Visible = False

    Set btnSheet = AddButton("btnSheet", "새 시트로 (입력 순서)", 12, 362, 136)
    btnSheet.ControlTipText = "붙여 넣은 값 순서대로, 못 찾은 값은 (없음) 줄로. 원래 시트는 그대로."
    Set btnFind = AddButton("btnFind", "찾기 (Ctrl+Enter)", 254, 362, 92)
    btnFind.Default = False
    btnFind.Font.Bold = True
    Set btnClear = AddButton("btnClear", "필터 해제", 352, 362, 80)
    Set btnClose = AddButton("btnClose", "닫기", 438, 362, 80)
    btnClose.Cancel = True
    UpdClear
End Sub

' v1.2.2: 해제 버튼은 모드에 따라 필터 해제 / 색칠 해제
Private Sub UpdClear()
    If btnClear Is Nothing Then Exit Sub
    btnClear.Caption = IIf(optColor.Value, "색칠 해제", "필터 해제")
    btnClear.ControlTipText = IIf(optColor.Value, "이 창으로 칠한 색을 칠하기 전 색으로 되돌립니다 (여러 번 칠한 것도 모두).", "이 표의 필터를 풉니다.")
End Sub

'--- Ctrl+Alt+H 에서 부른다 : 표 · 시작 열 · 미리 넣을 값 ---
Public Sub Setup(ByVal tbl As Range, ByVal curCol As Long, ByVal vals As String)
    Dim i As Long, h As String
    Set mTbl = tbl
    lstHdr.Clear
    For i = 1 To tbl.Columns.Count
        h = Trim$(CStr(tbl.Cells(1, i).Text))
        If Len(h) = 0 Then h = "(빈 머리글)"
        lstHdr.AddItem h & "   [" & Split(tbl.Cells(1, i).Address(True, False), "$")(0) & "]"
    Next i
    If curCol >= 1 And curCol <= lstHdr.ListCount Then lstHdr.ListIndex = curCol - 1
    txtVals.Text = vals
    Me.Caption = "머리글로 찾기  -  " & tbl.Worksheet.Name & "!" & tbl.Address(False, False)
    ShowCount
    ClearResult
End Sub

Private Sub UserForm_Activate()
    On Error Resume Next
    txtVals.SetFocus
    txtVals.SelStart = 0
    txtVals.SelLength = Len(txtVals.Text)
End Sub

Private Function Values() As Variant
    Values = wtSplitValues(txtVals.Text)
End Function

Private Sub ShowCount()
    Dim v As Variant
    v = Values()
    If IsEmpty(v) Then
        lblCount.Caption = "값 0개"
    Else
        lblCount.Caption = "값 " & (UBound(v) - LBound(v) + 1) & "개"
    End If
End Sub

Private Sub ClearResult()
    lblResult.Caption = ""
    txtMiss.Visible = False
    btnCopyMiss.Visible = False
    mMiss = ""
End Sub

Private Sub txtVals_Change()
    ShowCount
End Sub

Private Sub optFilter_Click()
    wtHfSetMode "F"
    UpdClear
End Sub

Private Sub optColor_Click()
    wtHfSetMode "C"
    UpdClear
End Sub

Private Sub lstHdr_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    btnFind_Click
End Sub

Private Sub txtVals_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    ' Ctrl+Enter 로도 찾기
    If KeyCode = vbKeyReturn And (Shift And 2) = 2 Then KeyCode = 0: btnFind_Click
End Sub

Private Sub lstHdr_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then KeyCode = 0: btnFind_Click
End Sub

Private Sub btnFind_Click()
    Dim v As Variant
    Dim nFound As Long, hitRows As Long, nMiss As Long
    Dim miss As String
    Dim col As Long

    ClearResult
    v = Values()
    If IsEmpty(v) Then
        lblResult.Caption = "찾을 값을 오른쪽 칸에 넣어주세요."
        txtVals.SetFocus
        Exit Sub
    End If
    col = lstHdr.ListIndex + 1
    If col < 1 Then
        lblResult.Caption = "왼쪽에서 찾을 열을 골라주세요."
        Exit Sub
    End If

    On Error GoTo Fail
    wtHfSearch mTbl, col, v, IIf(optColor.Value, "C", "F"), nFound, hitRows, miss, nMiss
    On Error GoTo 0

    If hitRows = 0 Then
        lblResult.Caption = "찾은 값이 없습니다.  (찾을 값 " & (UBound(v) - LBound(v) + 1) & "개)"
        lblResult.ForeColor = RGB(192, 0, 0)
    Else
        lblResult.Caption = "찾은 값 " & nFound & "개 (" & Format$(hitRows, "#,##0") & "행)   ·   못 찾은 값 " & nMiss & "개" & _
                            IIf(optColor.Value, "   ·   되돌리기는 [색칠 해제]", "")
        lblResult.ForeColor = IIf(nMiss = 0, RGB(0, 128, 64), RGB(0, 51, 153))
    End If
    If nMiss > 0 Then
        mMiss = miss
        txtMiss.Text = "못 찾은 값 :" & vbCrLf & miss
        txtMiss.Visible = True
        btnCopyMiss.Visible = True
    End If
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    lblResult.Caption = "찾지 못했습니다 : " & Err.Description
    lblResult.ForeColor = RGB(192, 0, 0)
End Sub

Private Sub btnClear_Click()
    If mTbl Is Nothing Then Exit Sub
    If optColor.Value Then
        If wtHfCanUndo() Then
            wtHfUndo
            lblResult.Caption = "색칠을 칠하기 전 색으로 되돌렸습니다."
        Else
            lblResult.Caption = "되돌릴 색칠이 없습니다."
        End If
        lblResult.ForeColor = RGB(90, 90, 90)
        Exit Sub
    End If
    wtHfClearFilter mTbl
    lblResult.Caption = "필터를 해제했습니다."
    lblResult.ForeColor = RGB(90, 90, 90)
End Sub

Private Sub btnCopyMiss_Click()
    If Len(mMiss) = 0 Then Exit Sub
    If wtCopyText(mMiss, txtMiss) Then
        lblResult.Caption = "못 찾은 값을 복사했습니다. Ctrl+V 로 붙여넣으세요."
    End If
End Sub

Private Sub btnSheet_Click()
    Dim v As Variant, col As Long, msg As String
    v = Values()
    If IsEmpty(v) Then
        lblResult.Caption = "찾을 값을 오른쪽 칸에 넣어주세요."
        Exit Sub
    End If
    col = lstHdr.ListIndex + 1
    If col < 1 Then
        lblResult.Caption = "왼쪽에서 찾을 열을 골라주세요."
        Exit Sub
    End If
    On Error GoTo Fail
    msg = wtHfToSheet(mTbl, col, v)
    lblResult.Caption = msg
    lblResult.ForeColor = RGB(0, 51, 153)
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    lblResult.Caption = "새 시트를 만들지 못했습니다 : " & Err.Description
    lblResult.ForeColor = RGB(192, 0, 0)
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub
