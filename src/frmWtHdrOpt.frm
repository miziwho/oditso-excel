VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmWtHdrOpt 
   Caption         =   "시트별 머리글 한눈에"
   ClientHeight    =   3040
   ClientLeft      =   110
   ClientTop       =   450
   ClientWidth     =   4580
   OleObjectBlob   =   "frmWtHdrOpt.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmWtHdrOpt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'============================================================
'  시트별 머리글 한눈에 - 고르는 창 (Ctrl+Shift+B)
'  컨트롤은 모두 코드로 만든다
'============================================================
Private optSide As MSForms.OptionButton
Private optThis As MSForms.OptionButton
Private optAll As MSForms.OptionButton
Private chkHid As MSForms.CheckBox
Private WithEvents btnOk As MSForms.CommandButton
Private WithEvents btnCancel As MSForms.CommandButton
Private WithEvents btnPick As MSForms.CommandButton
Private WithEvents optThisE As MSForms.OptionButton
Private lblRng As MSForms.Label
Private mHidN As Long
Public OK As Boolean
Public PickRequested As Boolean

Private Sub UserForm_Initialize()
    Me.Caption = "시트별 머리글 한눈에"
    Me.Font.Name = "맑은 고딕"
    Me.Font.Size = 9
    Me.Width = 400
    Me.Height = 194
    Set optSide = NewOpt("optSide", 12, "나란히 보기  -  모든 시트를 시트별로 옆에 나란히 (시트끼리 비교)")
    Set optThis = NewOpt("optThis", 34, "자세히 보기  -  이 시트만 (열 · 머리글 · 첫 값 · 형식)")
    Set optAll = NewOpt("optAll", 56, "자세히 보기  -  모든 시트를 표 하나로")
    Set optThisE = optThis
    Set chkHid = Me.Controls.Add("Forms.CheckBox.1", "chkHid")
    chkHid.Left = 12: chkHid.Top = 80: chkHid.Width = 360: chkHid.Height = 18
    Set lblRng = Me.Controls.Add("Forms.Label.1", "lblRng")
    lblRng.Left = 12: lblRng.Top = 108: lblRng.Width = 250: lblRng.Height = 16
    Set btnPick = Me.Controls.Add("Forms.CommandButton.1", "btnPick")
    btnPick.Caption = "다른 범위 고르기"
    btnPick.Left = 270: btnPick.Top = 104: btnPick.Width = 108: btnPick.Height = 22
    Set btnOk = Me.Controls.Add("Forms.CommandButton.1", "btnOk")
    btnOk.Caption = "만들기 (Enter)": btnOk.Default = True
    btnOk.Left = 186: btnOk.Top = 136: btnOk.Width = 92: btnOk.Height = 24
    Set btnCancel = Me.Controls.Add("Forms.CommandButton.1", "btnCancel")
    btnCancel.Caption = "취소 (Esc)": btnCancel.Cancel = True
    btnCancel.Left = 286: btnCancel.Top = 136: btnCancel.Width = 92: btnCancel.Height = 24
End Sub

Private Function NewOpt(ByVal nm As String, ByVal tp As Single, ByVal cap As String) As MSForms.OptionButton
    Dim o As MSForms.OptionButton
    Set o = Me.Controls.Add("Forms.OptionButton.1", nm)
    o.Caption = cap: o.GroupName = "mode"
    o.Left = 12: o.Top = tp: o.Width = 370: o.Height = 18
    Set NewOpt = o
End Function

' mode: S = 나란히, T = 이 시트 자세히, A = 모든 시트 자세히
Public Sub Setup(ByVal mode As String, ByVal hidN As Long, ByVal canThis As Boolean)
    mHidN = hidN
    optThis.Enabled = canThis
    If mode = "T" And Not canThis Then mode = "S"
    optSide.Value = (mode = "S")
    optThis.Value = (mode = "T")
    optAll.Value = (mode = "A")
    If Not (optSide.Value Or optThis.Value Or optAll.Value) Then optSide.Value = True
    chkHid.Caption = "숨긴 시트 " & hidN & "개도 넣기 (모든 시트일 때)"
    chkHid.Visible = (hidN > 0)
    RefreshPick
End Sub

Public Sub SetRangeText(ByVal txt As String)
    lblRng.Caption = "이 시트 머리글:  " & txt
    RefreshPick
End Sub

Private Sub RefreshPick()
    lblRng.Enabled = optThis.Value And optThis.Enabled
    btnPick.Enabled = optThis.Enabled
End Sub

Private Sub optThisE_Change()
    RefreshPick
End Sub

Private Sub UserForm_Activate()
    On Error Resume Next
    btnOk.SetFocus
End Sub

Private Sub btnPick_Click()
    optThis.Value = True
    PickRequested = True
    OK = False
    Me.Hide
End Sub

Public Property Get Mode() As String
    If optThis.Value Then
        Mode = "T"
    ElseIf optAll.Value Then
        Mode = "A"
    Else
        Mode = "S"
    End If
End Property

Public Property Get WithHidden() As Boolean
    WithHidden = (chkHid.Value = True) And mHidN > 0
End Property

Private Sub btnOk_Click()
    PickRequested = False
    OK = True
    Me.Hide
End Sub

Private Sub btnCancel_Click()
    PickRequested = False
    OK = False
    Me.Hide
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = 0 Then Cancel = True: OK = False: PickRequested = False: Me.Hide
End Sub
