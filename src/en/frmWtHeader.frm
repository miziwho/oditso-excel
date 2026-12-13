VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmWtHeader 
   Caption         =   "Find by Header"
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
'  Find by Header window (Ctrl+Alt+H)
'  every control is created in code (the form file holds an empty window)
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

    Me.Caption = "Find by Header"
    Me.Width = 540
    Me.Height = 438
    Me.Font.Name = "Segoe UI"
    Me.Font.Size = 9

    Set lb = AddLabel("lblH", "Column to search (header)", 12, 10, 200, 14)
    lb.Font.Bold = True
    Set lstHdr = Me.Controls.Add("Forms.ListBox.1", "lstHdr")
    With lstHdr
        .Left = 12: .Top = 28: .Width = 210: .Height = 224
    End With

    Set lb = AddLabel("lblV", "Values to find - one per line (paste is fine)", 234, 10, 290, 14)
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

    Set lb = AddLabel("lblM", "Show result :", 12, 260, 70, 14)
    Set optFilter = Me.Controls.Add("Forms.OptionButton.1", "optFilter")
    With optFilter
        .Caption = "Filter": .Left = 80: .Top = 256: .Width = 80: .Height = 18
        .GroupName = "mode"
    End With
    Set optColor = Me.Controls.Add("Forms.OptionButton.1", "optColor")
    With optColor
        .Caption = "Colour rows": .Left = 162: .Top = 256: .Width = 70: .Height = 18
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
    Set btnCopyMiss = AddButton("btnCopyMiss", "Copy not found", 414, 302, 104)
    btnCopyMiss.Visible = False

    Set btnSheet = AddButton("btnSheet", "To new sheet (in order)", 12, 362, 136)
    btnSheet.ControlTipText = "In the order pasted; values not found get a (none) row. The original sheet is untouched."
    Set btnFind = AddButton("btnFind", "Find (Ctrl+Enter)", 254, 362, 92)
    btnFind.Default = False
    btnFind.Font.Bold = True
    Set btnClear = AddButton("btnClear", "Clear filter", 352, 362, 80)
    Set btnClose = AddButton("btnClose", "Close", 438, 362, 80)
    btnClose.Cancel = True
    UpdClear
End Sub

' v1.2.2: the clear button clears the filter or the colour, by mode
Private Sub UpdClear()
    If btnClear Is Nothing Then Exit Sub
    btnClear.Caption = IIf(optColor.Value, "Clear colour", "Clear filter")
    btnClear.ControlTipText = IIf(optColor.Value, "Puts back the colours that were there before this window coloured the rows (all of them).", "Clears the filter on this table.")
End Sub

'--- called by Ctrl+Alt+H : table, starting column, values to pre-fill ---
Public Sub Setup(ByVal tbl As Range, ByVal curCol As Long, ByVal vals As String)
    Dim i As Long, h As String
    Set mTbl = tbl
    lstHdr.Clear
    For i = 1 To tbl.Columns.Count
        h = Trim$(CStr(tbl.Cells(1, i).Text))
        If Len(h) = 0 Then h = "(blank header)"
        lstHdr.AddItem h & "   [" & Split(tbl.Cells(1, i).Address(True, False), "$")(0) & "]"
    Next i
    If curCol >= 1 And curCol <= lstHdr.ListCount Then lstHdr.ListIndex = curCol - 1
    txtVals.Text = vals
    Me.Caption = "Find by Header  -  " & tbl.Worksheet.Name & "!" & tbl.Address(False, False)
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
        lblCount.Caption = "0 values"
    Else
        lblCount.Caption = "" & (UBound(v) - LBound(v) + 1) & " values"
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
    ' Ctrl+Enter also searches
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
        lblResult.Caption = "Put the values to find in the box on the right."
        txtVals.SetFocus
        Exit Sub
    End If
    col = lstHdr.ListIndex + 1
    If col < 1 Then
        lblResult.Caption = "Pick the column to search on the left."
        Exit Sub
    End If

    On Error GoTo Fail
    wtHfSearch mTbl, col, v, IIf(optColor.Value, "C", "F"), nFound, hitRows, miss, nMiss
    On Error GoTo 0

    If hitRows = 0 Then
        lblResult.Caption = "Nothing was found.  (values: " & (UBound(v) - LBound(v) + 1) & ")"
        lblResult.ForeColor = RGB(192, 0, 0)
    Else
        lblResult.Caption = "Found " & nFound & "  (" & Format$(hitRows, "#,##0") & " rows)   ¡¤   not found " & nMiss & "" & _
                            IIf(optColor.Value, "   ¡¤   [Clear colour] puts it back", "")
        lblResult.ForeColor = IIf(nMiss = 0, RGB(0, 128, 64), RGB(0, 51, 153))
    End If
    If nMiss > 0 Then
        mMiss = miss
        txtMiss.Text = "Not found :" & vbCrLf & miss
        txtMiss.Visible = True
        btnCopyMiss.Visible = True
    End If
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    lblResult.Caption = "Could not search : " & Err.Description
    lblResult.ForeColor = RGB(192, 0, 0)
End Sub

Private Sub btnClear_Click()
    If mTbl Is Nothing Then Exit Sub
    If optColor.Value Then
        If wtHfCanUndo() Then
            wtHfUndo
            lblResult.Caption = "Colours put back as they were."
        Else
            lblResult.Caption = "There is no colouring to undo."
        End If
        lblResult.ForeColor = RGB(90, 90, 90)
        Exit Sub
    End If
    wtHfClearFilter mTbl
    lblResult.Caption = "Filter cleared."
    lblResult.ForeColor = RGB(90, 90, 90)
End Sub

Private Sub btnCopyMiss_Click()
    If Len(mMiss) = 0 Then Exit Sub
    If wtCopyText(mMiss, txtMiss) Then
        lblResult.Caption = "Copied the values not found. Paste with Ctrl+V."
    End If
End Sub

Private Sub btnSheet_Click()
    Dim v As Variant, col As Long, msg As String
    v = Values()
    If IsEmpty(v) Then
        lblResult.Caption = "Put the values to find in the box on the right."
        Exit Sub
    End If
    col = lstHdr.ListIndex + 1
    If col < 1 Then
        lblResult.Caption = "Pick the column to search on the left."
        Exit Sub
    End If
    On Error GoTo Fail
    msg = wtHfToSheet(mTbl, col, v)
    lblResult.Caption = msg
    lblResult.ForeColor = RGB(0, 51, 153)
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    lblResult.Caption = "Could not make the sheet : " & Err.Description
    lblResult.ForeColor = RGB(192, 0, 0)
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub
