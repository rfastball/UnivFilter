VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmKeys 
   Caption         =   "단축키 바꾸기"
   ClientHeight    =   5168
   ClientLeft      =   96
   ClientTop       =   416
   ClientWidth     =   6528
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

Private Sub UserForm_Initialize()
    Dim c As Object
    Set lstKeys = Me.Controls.Add("Forms.ListBox.1", "lstKeys", True)
    For Each c In Me.Controls
        c.Font.Name = "맑은 고딕"
        c.Font.Size = 10
    Next c
    With lstKeys
        .Left = 12: .Top = 46: .Width = 300: .Height = 144
        .IntegralHeight = False
        .ColumnCount = 2
        .ColumnWidths = "175 pt;115 pt"
        .MatchEntry = fmMatchEntryNone
        .TabIndex = 0
    End With
    cmdClose.Cancel = True
    ' 창이 떠 있는 동안 누른 조합이 기능을 실행하지 않게 모두 풀고, 닫을 때 바뀐 키로 다시 건다
    modShortcuts.BindKeys False
    Render 0
End Sub

Private Sub UserForm_Terminate()
    modShortcuts.BindKeys True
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
    sKey = modShortcuts.KeyFromCode(KeyCode.Value, Shift)
    If Len(sKey) = 0 Then Exit Sub
    KeyCode.Value = 0
    ApplyKey sKey
End Sub

Private Sub cmdOff_Click()
    ApplyKey ""
End Sub

Private Sub cmdDefault_Click()
    If lstKeys.ListIndex >= 0 Then ApplyKey modShortcuts.DefaultBindings()(lstKeys.ListIndex)(0)
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub
