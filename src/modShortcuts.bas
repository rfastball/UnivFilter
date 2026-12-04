Attribute VB_Name = "modShortcuts"
' SPDX-License-Identifier: MIT
' Copyright (c) 2026 JM - see LICENSE
' @desc 전역 단축키 핸들러와 폼 주입 담당
' @depends modUnivFilter, modFilterRun, modReport, ClipboardAPI, AutoCloseMsgAPI
Option Explicit

' ==========================================================
' [Ctrl + Shift + Q] 퀵 핸들러 (Quick Mode)
' 항상 즉시 실행. 매칭 0건이면 아무것도 적용하지 않고 알림만.
' 폼 미사용: 대상 해석은 ResolveFilterTarget - 폼 인스턴스화 고정비(~16ms) 제거.
' ==========================================================
' @desc 클립보드 값으로 활성 셀의 열을 즉시 필터함
Public Sub UnivFilter_QuickHandler()
    Dim rngBody As Range, rngArea As Range
    Dim lField As Long, sHeader As String
    Dim bAuto As Boolean
    bAuto = modUnivFilter.EnsureAutoFilter(ActiveCell)
    If Not modUnivFilter.ResolveFilterTarget(ActiveCell, rngBody, rngArea, lField, sHeader) Then
        If bAuto Then modUnivFilter.SetAutoFilter ActiveCell, False
        AutoCloseMsgAPI.AutoCloseMsgBox_Popup modUnivFilter.NoTargetMessage(ActiveCell), 2, "UnivFilter 알림"
        Exit Sub
    End If

    Dim sClip As String
    sClip = ClipboardAPI.GetClipboardText()
    If Trim(sClip) = "" Then
        If bAuto Then modUnivFilter.SetAutoFilter ActiveCell, False
        AutoCloseMsgBox_Popup "클립보드가 비어 있습니다.", 1, "알림"
        Exit Sub
    End If

    ' 2. 즉시 실행 (완전일치/포함/초기화 고정)
    Dim result As Object
    Set result = modFilterRun.RunQuickFilter(rngBody, rngArea, lField, sClip, _
                                             modUnivFilter.G_ValueCorrection, modUnivFilter.G_PasteOrder)
    ' 0건/오류면 이번에 켠 자동 필터도 끈다 - 퀵 0건 원상태 계약
    If bAuto Then
        If (Not result("Ok")) Or result("QuickNoMatch") Then modUnivFilter.SetAutoFilter ActiveCell, False
    End If

    ' 3. 결과 알림 (폼과 공용)
    modReport.ShowResult result
End Sub

' @desc 활성 셀의 필터 설정 폼을 엶
Public Sub UnivFilter_UIHandler()
    modUnivFilter.OpenFilterForm ActiveCell
End Sub
