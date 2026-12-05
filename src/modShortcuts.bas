Attribute VB_Name = "modShortcuts"
' SPDX-License-Identifier: MIT
' Copyright (c) 2026 JM - see LICENSE
' @desc 전역 단축키 핸들러와 폼 주입 담당
' @depends modUnivFilter, modFilterRun, modReport, modCopySource, ClipboardAPI, AutoCloseMsgAPI
Option Explicit

' ==========================================================
' [Ctrl + Shift + Q] 퀵 핸들러 (Quick Mode)
' 항상 즉시 실행. 남는 행이 없으면 아무것도 적용하지 않고 알림만.
' 폼 미사용: 대상 해석은 ResolveFilterTarget - 폼 인스턴스화 고정비(~16ms) 제거.
' ==========================================================
' @desc 클립보드 값으로 활성 셀의 열을 즉시 필터함
Public Sub UnivFilter_QuickHandler()
    Dim result As Object
    Set result = KeyFilter(ActiveCell, False, False)
    If Not result Is Nothing Then modReport.ShowResult result
End Sub

' 키의 뜻은 누른 키만으로 정한다: 완전일치 고정, 순서 정렬의 세션 값은 읽지 않는다(자동보정만 따른다).
' 거르기는 엑셀의 복사 상태를 지운다(K5) - 들어올 때 읽어 두고 나갈 때 되살려 다음 키가 같은 목록을 읽게 한다.
' @desc 대상 셀 받아 클립보드 목록으로 거른 결과 반환, 대상이나 목록 없으면 알리고 Nothing 반환
Public Function KeyFilter(ByVal cell As Range, ByVal bExclude As Boolean, ByVal bStack As Boolean) As Object
    Dim mode As Long, src As Range, sClip As String
    mode = Application.CutCopyMode
    If mode <> 0 Then Set src = modCopySource.LinkSource()
    sClip = ClipboardAPI.GetClipboardText()

    ' 아래 두 거절은 자동 필터 켜고 끄기만 했고 SetAutoFilter가 복사 상태를 스스로 되살린다
    Dim rngBody As Range, rngArea As Range, lField As Long, sHeader As String, bAuto As Boolean
    bAuto = modUnivFilter.EnsureAutoFilter(cell)
    If Not modUnivFilter.ResolveFilterTarget(cell, rngBody, rngArea, lField, sHeader) Then
        If bAuto Then modUnivFilter.SetAutoFilter cell, False
        AutoCloseMsgAPI.AutoCloseMsgBox_Popup modUnivFilter.NoTargetMessage(cell), 2, "UnivFilter 알림"
        Exit Function
    End If
    If Trim(sClip) = "" Then
        If bAuto Then modUnivFilter.SetAutoFilter cell, False
        AutoCloseMsgBox_Popup "클립보드가 비어 있습니다.", 1, "알림"
        Exit Function
    End If

    Dim result As Object
    Set result = modFilterRun.RunFilter(rngBody, rngArea, lField, sClip, bExclude, bStack, False, _
                                        bValueCorrection:=modUnivFilter.ValueCorrection)
    ' 걸지 않았거나 오류면 이번에 켠 자동 필터도 끈다 - 누르기 전 상태
    If bAuto Then
        If (Not result("Ok")) Or Len(result("NoApplyMessage")) > 0 Then modUnivFilter.SetAutoFilter cell, False
    End If
    modCopySource.RestoreCopy src, mode, sClip
    Set KeyFilter = result
End Function

' @desc 활성 셀의 필터 설정 폼을 엶
Public Sub UnivFilter_UIHandler()
    modUnivFilter.OpenFilterForm ActiveCell
End Sub
