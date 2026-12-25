VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmWtMenu 
   Caption         =   "Work Tools menu"
   ClientHeight    =   3040
   ClientLeft      =   110
   ClientTop       =   450
   ClientWidth     =   4580
   OleObjectBlob   =   "frmWtMenu.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmWtMenu"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'============================================================
'  Work Tools menu (Ctrl+Shift+M)
'  All controls are made in code (the form file holds an empty window)
'============================================================
Private WithEvents txtQ As MSForms.TextBox
Private WithEvents L0 As MSForms.ListBox
Private WithEvents L1 As MSForms.ListBox
Private WithEvents L2 As MSForms.ListBox
Private WithEvents L3 As MSForms.ListBox
Private WithEvents L4 As MSForms.ListBox
Private WithEvents L5 As MSForms.ListBox
Private WithEvents L6 As MSForms.ListBox
Private WithEvents L7 As MSForms.ListBox
Private WithEvents btnRun As MSForms.CommandButton
Private WithEvents btnClose As MSForms.CommandButton
Private lblDesc As MSForms.Label
Private mItems As Collection        ' each: Array(cat, name, macro, key, desc)
Private mFav As Collection          ' item numbers of the most-used
Private mRow(0 To 7) As Collection  ' item numbers shown in each list
Private mBusy As Boolean
Public Chosen As String

Public Sub SetItems(ByVal items As Collection, ByVal fav As Collection)
    Set mItems = items
    Set mFav = fav
    Fill
End Sub

Private Function Lst(ByVal i As Long) As MSForms.ListBox
    Select Case i
        Case 0: Set Lst = L0
        Case 1: Set Lst = L1
        Case 2: Set Lst = L2
        Case 3: Set Lst = L3
        Case 4: Set Lst = L4
        Case 5: Set Lst = L5
        Case 6: Set Lst = L6
        Case 7: Set Lst = L7
    End Select
End Function

Private Sub UserForm_Initialize()
    Dim i As Long, c As Long, r As Long
    Dim lb As MSForms.Label
    Dim cats As Variant
    Const W As Single = 228, H As Single = 150, GAP As Single = 8, X0 As Single = 10

    cats = Array("* Most used from menu","Find & Compare","Filter","Clean Up Data","Pivot & Report","Format","Sheets & Files","Help & Settings")
    Me.Caption = "Work Tools menu"
    Me.Font.Name = "Segoe UI"
    Me.Font.Size = 9
    Me.Width = X0 * 2 + W * 4 + GAP * 3 + 6
    Me.Height = 470

    Set lb = Me.Controls.Add("Forms.Label.1", "lblQ")
    lb.Caption = "Search:": lb.Left = X0: lb.Top = 13: lb.Width = 34: lb.Height = 14
    Set txtQ = Me.Controls.Add("Forms.TextBox.1", "txtQ")
    txtQ.Left = X0 + 36: txtQ.Top = 9: txtQ.Width = 300: txtQ.Height = 20
    txtQ.Font.Size = 10
    Set lb = Me.Controls.Add("Forms.Label.1", "lblHint")
    lb.Caption = "Type to filter ， Enter = run the first one ， Down = go to the lists"
    lb.Left = X0 + 344: lb.Top = 13: lb.Width = 500: lb.Height = 14: lb.ForeColor = &H808080

    For i = 0 To 7
        c = i Mod 4: r = i \ 4
        Set lb = Me.Controls.Add("Forms.Label.1", "lblC" & i)
        lb.Caption = cats(i)
        lb.Font.Bold = True
        lb.ForeColor = IIf(i = 0, &H762A1, &H417C10)
        lb.Left = X0 + c * (W + GAP): lb.Top = 38 + r * (H + 26): lb.Width = W: lb.Height = 14
        Set mRow(i) = New Collection
    Next i
    Set L0 = NewList(0, X0, W, H, GAP)
    Set L1 = NewList(1, X0, W, H, GAP)
    Set L2 = NewList(2, X0, W, H, GAP)
    Set L3 = NewList(3, X0, W, H, GAP)
    Set L4 = NewList(4, X0, W, H, GAP)
    Set L5 = NewList(5, X0, W, H, GAP)
    Set L6 = NewList(6, X0, W, H, GAP)
    Set L7 = NewList(7, X0, W, H, GAP)
    L0.BackColor = &HEAFBFF

    Set lblDesc = Me.Controls.Add("Forms.Label.1", "lblDesc")
    With lblDesc
        .Left = X0: .Top = 38 + 2 * (H + 26): .Width = W * 4 + GAP * 3: .Height = 30
        .BackColor = &HFFFFFF: .BorderStyle = fmBorderStyleSingle
        .WordWrap = True
        .Caption = " Pick a tool to see what it does."
    End With
    Set btnRun = Me.Controls.Add("Forms.CommandButton.1", "btnRun")
    btnRun.Caption = "Run (Enter)": btnRun.Width = 96: btnRun.Height = 24
    btnRun.Left = X0 + W * 4 + GAP * 3 - 200: btnRun.Top = lblDesc.Top + 38
    Set btnClose = Me.Controls.Add("Forms.CommandButton.1", "btnClose")
    btnClose.Caption = "Close (Esc)": btnClose.Width = 96: btnClose.Height = 24
    btnClose.Left = btnRun.Left + 104: btnClose.Top = btnRun.Top
    btnClose.Cancel = True
    Me.Height = btnRun.Top + btnRun.Height + 34
End Sub

Private Function NewList(ByVal i As Long, ByVal X0 As Single, ByVal W As Single, ByVal H As Single, ByVal GAP As Single) As MSForms.ListBox
    Dim l As MSForms.ListBox
    Set l = Me.Controls.Add("Forms.ListBox.1", "L" & i)
    l.Left = X0 + (i Mod 4) * (W + GAP): l.Top = 54 + (i \ 4) * (H + 26)
    l.Width = W: l.Height = H
    l.ColumnCount = 2
    l.ColumnWidths = (W - 82) & " pt;76 pt"
    l.Font.Size = 9
    Set NewList = l
End Function

Private Sub UserForm_Activate()
    On Error Resume Next
    txtQ.SetFocus
End Sub

'--- fill the lists, keeping only the items that match the search ---
Private Sub Fill()
    Dim q As String, i As Long, n As Long, k As Long
    Dim it As Variant, v As Variant
    If mItems Is Nothing Then Exit Sub
    mBusy = True
    q = LCase$(Trim$(txtQ.Text))
    For i = 0 To 7
        Lst(i).Clear
        Set mRow(i) = New Collection
    Next i
    If Not mFav Is Nothing Then
        For Each v In mFav
            AddRow 0, CLng(v), q
        Next v
    End If
    For n = 1 To mItems.Count
        it = mItems(n)
        k = CLng(it(0))
        If k >= 1 And k <= 7 Then AddRow k, n, q
    Next n
    If L0.ListCount = 0 And Len(q) = 0 Then
        L0.AddItem "(Nothing recorded yet)"
        mRow(0).Add 0
    End If
    If Len(q) = 0 Then
        L0.AddItem ""
        mRow(0).Add 0
        L0.AddItem "* 5 tools you open most from here"
        mRow(0).Add 0
        L0.AddItem "   Counts kept on this PC"
        mRow(0).Add 0
        L0.AddItem "   Clear: Help & Settings"
        mRow(0).Add 0
    End If
    mBusy = False
    ' while searching, preselect the first match so Enter's target is visible
    If Len(q) > 0 Then
        For k = 0 To 7
            If mRow(k).Count > 0 Then
                If CLng(mRow(k)(1)) > 0 Then
                    mBusy = True
                    Lst(k).ListIndex = 0
                    mBusy = False
                    ShowDesc k
                    Exit For
                End If
            End If
        Next k
    End If
End Sub

Private Sub AddRow(ByVal i As Long, ByVal n As Long, ByVal q As String)
    Dim it As Variant
    it = mItems(n)
    If Len(q) > 0 Then
        If InStr(1, LCase$(it(1) & " " & it(3)), q, vbBinaryCompare) = 0 Then Exit Sub
    End If
    With Lst(i)
        .AddItem it(1)
        .List(.ListCount - 1, 1) = it(3)
    End With
    mRow(i).Add n
End Sub

Private Sub txtQ_Change()
    lblDesc.Caption = ""
    Fill
End Sub

Private Sub txtQ_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Dim i As Long
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        If Len(txtQ.Text) = 0 Then Exit Sub
        For i = 0 To 7
            If Lst(i).ListIndex >= 0 Then RunFrom i: Exit Sub
        Next i
    ElseIf KeyCode = vbKeyDown Then
        For i = 0 To 7
            If Lst(i).ListCount > 0 And mRow(i).Count > 0 Then
                If CLng(mRow(i)(1)) > 0 Then
                    KeyCode = 0
                    Lst(i).SetFocus
                    Lst(i).ListIndex = 0
                    Exit Sub
                End If
            End If
        Next i
    End If
End Sub

Private Sub ListPicked(ByVal i As Long)
    Dim j As Long, n As Long, it As Variant
    If mBusy Then Exit Sub
    If Lst(i).ListIndex < 0 Then Exit Sub
    mBusy = True
    For j = 0 To 7
        If j <> i Then Lst(j).ListIndex = -1
    Next j
    mBusy = False
    ShowDesc i
End Sub

Private Sub ShowDesc(ByVal i As Long)
    Dim n As Long, it As Variant
    If Lst(i).ListIndex < 0 Then lblDesc.Caption = "": Exit Sub
    n = CLng(mRow(i)(Lst(i).ListIndex + 1))
    If n <= 0 Then lblDesc.Caption = "": Exit Sub
    it = mItems(n)
    lblDesc.Caption = " " & IIf(Len(txtQ.Text) > 0, "Enter -> ", "") & it(1) & IIf(Len(it(3)) > 0, "  ，  " & it(3), "") & "  -  " & it(4)
    If UBound(it) >= 6 Then
        If CLng(it(5)) > 0 Or CLng(it(6)) > 0 Then lblDesc.Caption = lblDesc.Caption & vbLf & " Uses (total): " & CLng(it(5)) & " ， From this menu: " & CLng(it(6)) & ""
    End If
End Sub

Private Sub RunFrom(ByVal i As Long)
    Dim n As Long
    If Lst(i).ListIndex < 0 Then Exit Sub
    n = CLng(mRow(i)(Lst(i).ListIndex + 1))
    If n <= 0 Then Exit Sub
    Chosen = ItemMacro(n)
    Me.Hide
End Sub

Private Function ItemMacro(ByVal n As Long) As String
    Dim it As Variant
    it = mItems(n)
    ItemMacro = CStr(it(2))
End Function

Private Sub btnRun_Click()
    Dim i As Long
    For i = 0 To 7
        If Lst(i).ListIndex >= 0 Then RunFrom i: Exit Sub
    Next i
End Sub

Private Sub btnClose_Click()
    Chosen = ""
    Me.Hide
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = 0 Then Cancel = True: Chosen = "": Me.Hide
End Sub

Private Sub L0_Click(): ListPicked 0: End Sub
Private Sub L0_DblClick(ByVal Cancel As MSForms.ReturnBoolean): RunFrom 0: End Sub
Private Sub L0_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then KeyCode = 0: RunFrom 0
End Sub

Private Sub L1_Click(): ListPicked 1: End Sub
Private Sub L1_DblClick(ByVal Cancel As MSForms.ReturnBoolean): RunFrom 1: End Sub
Private Sub L1_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then KeyCode = 0: RunFrom 1
End Sub

Private Sub L2_Click(): ListPicked 2: End Sub
Private Sub L2_DblClick(ByVal Cancel As MSForms.ReturnBoolean): RunFrom 2: End Sub
Private Sub L2_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then KeyCode = 0: RunFrom 2
End Sub

Private Sub L3_Click(): ListPicked 3: End Sub
Private Sub L3_DblClick(ByVal Cancel As MSForms.ReturnBoolean): RunFrom 3: End Sub
Private Sub L3_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then KeyCode = 0: RunFrom 3
End Sub

Private Sub L4_Click(): ListPicked 4: End Sub
Private Sub L4_DblClick(ByVal Cancel As MSForms.ReturnBoolean): RunFrom 4: End Sub
Private Sub L4_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then KeyCode = 0: RunFrom 4
End Sub

Private Sub L5_Click(): ListPicked 5: End Sub
Private Sub L5_DblClick(ByVal Cancel As MSForms.ReturnBoolean): RunFrom 5: End Sub
Private Sub L5_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then KeyCode = 0: RunFrom 5
End Sub

Private Sub L6_Click(): ListPicked 6: End Sub
Private Sub L6_DblClick(ByVal Cancel As MSForms.ReturnBoolean): RunFrom 6: End Sub
Private Sub L6_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then KeyCode = 0: RunFrom 6
End Sub

Private Sub L7_Click(): ListPicked 7: End Sub
Private Sub L7_DblClick(ByVal Cancel As MSForms.ReturnBoolean): RunFrom 7: End Sub
Private Sub L7_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then KeyCode = 0: RunFrom 7
End Sub
