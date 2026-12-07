VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmKeys 
   Caption         =   "단축키 바꾸기"
   ClientHeight    =   4136
   ClientLeft      =   96
   ClientTop       =   416
   ClientWidth     =   5056
   OleObjectBlob   =   "frmKeys.frx":0000
   StartUpPosition =   1  '소유자 가운데
End
Attribute VB_Name = "frmKeys"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' SPDX-License-Identifier: MIT
' Copyright (c) 2026 JM - see LICENSE
' @desc 단축키 바꾸기 창의 목록 표시와 키 받기 담당
' @depends modShortcuts
Option Explicit

' 목록은 빌드 도구가 만들지 못해 실행 중에 붙인다
Private WithEvents lstKeys As MSForms.ListBox
Private mBindings As Variant ' 목록의 줄과 같은 순서의 (키, 매크로, 이름)

' 색, 글꼴, 라벨로 그린 단추는 행 거르기 설정 창(frmFilter01)의 값과 같다
Private Const FONT_NAME As String = "맑은 고딕"
Private Const COL_FORM As Long = &HE6E6E6
Private Const COL_TEXT As Long = &H505050
Private Const COL_BORDER As Long = &HC0C0C0
Private Const COL_HOVER As Long = &HE0E0E0
Private Const COL_MAIN As Long = &H606060
Private Const COL_MAIN_HOVER As Long = &H303030

Private Sub UserForm_Initialize()
    Set lstKeys = Me.Controls.Add("Forms.ListBox.1", "lstKeys", True)
    ' 글꼴보다 먼저 끈다: 켜진 채 글꼴이 바뀌어 높이가 줄에 맞춰지면 뒤에 준 크기가 그때 크기(폭 72pt)로 되돌아간다
    lstKeys.IntegralHeight = False
    Me.BackColor = COL_FORM
    StyleText lblHint
    StyleText lblStatus
    StyleButton lblOff, "고른 기능의 키를 없앱니다(Delete)."
    StyleButton lblDefault, "고른 기능을 처음의 키로 되돌립니다(Backspace)."
    StyleButton lblClose, "바뀐 키를 걸고 닫습니다(Esc)."
    With lstKeys
        .Font.Name = FONT_NAME
        .Font.Size = 9
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = COL_BORDER
        .Left = 6: .Top = 32: .Width = 240: .Height = 136
        .ColumnCount = 2
        .ColumnWidths = "140 pt;90 pt"
        .MatchEntry = fmMatchEntryNone
        .TabIndex = 0
    End With
    btnClose.Cancel = True ' Esc는 화면 밖의 진짜 단추가 받는다
    ResetHover
    ' 창이 떠 있는 동안 누른 조합이 기능을 실행하지 않게 모두 풀고, 닫을 때 바뀐 키로 다시 건다
    modShortcuts.BindKeys False
    Render 0
End Sub

Private Sub UserForm_Terminate()
    modShortcuts.BindKeys True
End Sub

Private Sub StyleText(ByVal lbl As MSForms.Label)
    lbl.Font.Name = FONT_NAME
    lbl.Font.Size = 8 ' Bold는 건드리지 않는다: 새 라벨에 False를 넣으면 굵게 그려진다
    lbl.ForeColor = COL_TEXT
    lbl.BackStyle = fmBackStyleTransparent
End Sub

Private Sub StyleButton(ByVal lbl As MSForms.Label, ByVal sTip As String)
    lbl.Font.Name = FONT_NAME
    lbl.Font.Size = 10
    lbl.Font.Bold = True
    lbl.TextAlign = fmTextAlignCenter
    lbl.BackStyle = fmBackStyleOpaque
    lbl.ControlTipText = sTip
End Sub

Private Sub ResetHover()
    lblOff.BackColor = vbButtonFace: lblOff.ForeColor = COL_TEXT
    lblDefault.BackColor = vbButtonFace: lblDefault.ForeColor = COL_TEXT
    lblClose.BackColor = COL_MAIN: lblClose.ForeColor = vbWhite
End Sub

Private Sub Render(ByVal lSelect As Long)
    Dim b As Variant
    mBindings = modShortcuts.KeyBindings
    lstKeys.Clear
    For Each b In mBindings
        lstKeys.AddItem b(2)
        lstKeys.List(lstKeys.ListCount - 1, 1) = modShortcuts.KeyLabel(b(0))
    Next b
    lstKeys.ListIndex = lSelect
End Sub

Private Sub ApplyKey(ByVal sKey As String)
    Dim i As Long, sMsg As String
    i = lstKeys.ListIndex
    If i < 0 Then Exit Sub
    sMsg = modShortcuts.SetKey(mBindings(i)(1), sKey)
    If Len(sMsg) = 0 Then sMsg = mBindings(i)(2) & ": " & modShortcuts.KeyLabel(sKey)
    Render i
    lblStatus.Caption = sMsg
    lstKeys.SetFocus
End Sub

Private Sub lstKeys_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Dim sKey As String
    ' 라벨 단추는 포커스를 받지 못하므로 목록에서 키로도 누른다
    If Shift = 0 And KeyCode.Value = vbKeyDelete Then KeyCode.Value = 0: lblOff_Click: Exit Sub
    If Shift = 0 And KeyCode.Value = vbKeyBack Then KeyCode.Value = 0: lblDefault_Click: Exit Sub
    sKey = modShortcuts.KeyFromCode(KeyCode.Value, Shift)
    If Len(sKey) = 0 Then Exit Sub
    KeyCode.Value = 0
    ApplyKey sKey
End Sub

Private Sub lblOff_Click()
    ApplyKey ""
End Sub

Private Sub lblDefault_Click()
    If lstKeys.ListIndex >= 0 Then ApplyKey modShortcuts.DefaultBindings()(lstKeys.ListIndex)(0)
End Sub

Private Sub lblClose_Click()
    Unload Me
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub

' 컨트롤에는 마우스가 벗어난 이벤트가 없어 폼 배경이 호버를 되돌린다 (로그 금지)
Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    ResetHover
End Sub

Private Sub lblOff_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    lblOff.BackColor = COL_HOVER
End Sub

Private Sub lblDefault_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    lblDefault.BackColor = COL_HOVER
End Sub

Private Sub lblClose_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    lblClose.BackColor = COL_MAIN_HOVER
End Sub
