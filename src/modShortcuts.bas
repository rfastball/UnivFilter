Attribute VB_Name = "modShortcuts"
' SPDX-License-Identifier: MIT
' Copyright (c) 2026 JM - see LICENSE
' @desc 전역 단축키 핸들러와 폼 주입 담당
' @depends modUnivFilter, modFilterRun, modReport, ClipboardAPI, AutoCloseMsgAPI
Option Explicit

' 키의 뜻은 누른 키만으로 정한다: 완전일치 고정, 창의 모드와 순서 정렬의 세션 값은 읽지 않는다(자동보정만 따른다).
' 거르기 넷은 남는 행이 없으면 아무것도 적용하지 않고 알림만. 폼 미사용: 대상 해석은 ResolveFilterTarget.

Private Const HEADER_UNSURE As String = "첫 줄에 빈 칸이 있어 머리글 줄을 정하지 못했습니다. 머리글 줄에 필터를 켠 뒤 다시 눌러 주세요."

' @desc 단축키와 매크로 이름 쌍의 배열 반환 (Workbook_Open이 걸고 BeforeClose가 푼다)
Public Function KeyBindings() As Variant
    KeyBindings = Array( _
        Array("^+Q", "modShortcuts.UnivFilter_QuickHandler"), _
        Array("^+W", "modShortcuts.UnivFilter_ExcludeHandler"), _
        Array("^%+Q", "modShortcuts.UnivFilter_StackHandler"), _
        Array("^%+W", "modShortcuts.UnivFilter_StackExcludeHandler"), _
        Array("^+A", "modShortcuts.UnivFilter_RowOrderHandler"), _
        Array("^+E", "modShortcuts.UnivFilter_MissingCopyHandler"), _
        Array("^+U", "modShortcuts.UnivFilter_UIHandler"), _
        Array("^+C", "modCompactCopy.CompactCopy"), _
        Array("^+V", "modVisiblePaste.VisiblePaste"), _
        Array("^+H", "modColAlign.ColAlign"))
End Function

' @desc 클립보드 목록에 있는 값의 행만 남김 (포함, 새검색)
Public Sub UnivFilter_QuickHandler()
    RunKey False, False
End Sub

' @desc 클립보드 목록에 있는 값의 행을 뺌 (제외, 새검색)
Public Sub UnivFilter_ExcludeHandler()
    RunKey True, False
End Sub

' @desc 지금 보이는 행 가운데 목록에 있는 값의 행만 남김 (포함, 결과내)
Public Sub UnivFilter_StackHandler()
    RunKey False, True
End Sub

' @desc 지금 보이는 행 가운데 목록에 있는 값의 행을 뺌 (제외, 결과내)
Public Sub UnivFilter_StackExcludeHandler()
    RunKey True, True
End Sub

' @desc 필터는 그대로 두고 보이는 행을 클립보드 목록 순서로 놓음
Public Sub UnivFilter_RowOrderHandler()
    RunKey False, False, True, True
End Sub

' @desc 클립보드 목록에서 활성 셀의 열에 없는 값만 클립보드에 넣음
Public Sub UnivFilter_MissingCopyHandler()
    Dim sMsg As String
    sMsg = MissingCopy(ActiveCell)
    If Len(sMsg) > 0 Then modReport.ShowStatusBar sMsg
End Sub

Private Sub RunKey(ByVal bExclude As Boolean, ByVal bStack As Boolean, _
                   Optional ByVal bMatchOnly As Boolean = False, Optional ByVal bOrder As Boolean = False)
    Dim result As Object
    Set result = KeyFilter(ActiveCell, bExclude, bStack, bMatchOnly, bOrder)
    If Not result Is Nothing Then modReport.ShowResult result
End Sub

' 복사 상태는 RunFilter가 되살리고, 자동 필터 켜고 끄기는 SetAutoFilter가 스스로 되살린다.
' bMatchOnly(행 순서 맞춤, 없는 값 복사)는 필터를 켜지 않는다 - 필터 없는 일반 범위는 현재 영역을 그대로 쓴다.
' @desc 대상 셀 받아 클립보드 목록으로 거르거나 맞춰 본 결과 반환, 대상이나 목록 없으면 알리고 Nothing 반환
Public Function KeyFilter(ByVal cell As Range, ByVal bExclude As Boolean, ByVal bStack As Boolean, _
                          Optional ByVal bMatchOnly As Boolean = False, _
                          Optional ByVal bOrder As Boolean = False) As Object
    Dim sClip As String
    ' 읽지 못한 클립보드를 빈 목록으로 알리지 않는다(복사 중이면 텍스트가 있어야 한다)
    If Not ClipboardAPI.TryGetClipboardText(sClip, Application.CutCopyMode <> 0) Then
        AutoCloseMsgAPI.AutoCloseMsgBox_Popup "클립보드를 읽지 못했습니다. 다시 시도해 주세요.", 2
        Exit Function
    End If
    Dim rngBody As Range, rngArea As Range, lField As Long, sHeader As String, bAuto As Boolean
    If Not bMatchOnly Then bAuto = modUnivFilter.EnsureAutoFilter(cell)
    If Not modUnivFilter.ResolveFilterTarget(cell, rngBody, rngArea, lField, sHeader) Then
        Set rngArea = Nothing
        If bMatchOnly Then Set rngArea = modUnivFilter.AutoFilterCandidate(cell)
        If rngArea Is Nothing Then
            If bAuto Then modUnivFilter.SetAutoFilter cell, False
            AutoCloseMsgAPI.AutoCloseMsgBox_Popup modUnivFilter.NoTargetMessage(cell), 2
            Exit Function
        End If
        ' 필터 없는 범위의 머리글은 첫 줄이라는 짐작이다 - 빈 칸이 있으면 제목 줄일 수 있어 행을 옮기지 않는다
        If bOrder Then
            If Application.WorksheetFunction.CountBlank(rngArea.Rows(1)) > 0 Then
                AutoCloseMsgAPI.AutoCloseMsgBox_Popup HEADER_UNSURE, 3
                Exit Function
            End If
        End If
        lField = cell.Column - rngArea.Column + 1
        Set rngBody = rngArea.Columns(lField).Offset(1).Resize(rngArea.Rows.Count - 1)
    End If
    If Trim(sClip) = "" Then
        If bAuto Then modUnivFilter.SetAutoFilter cell, False
        AutoCloseMsgBox_Popup "클립보드가 비어 있습니다.", 1
        Exit Function
    End If

    Dim result As Object
    Set result = modFilterRun.RunFilter(rngBody, rngArea, lField, sClip, bExclude, bStack, False, _
                                        bValueCorrection:=modUnivFilter.ValueCorrection, _
                                        bPasteOrder:=bOrder, bMatchOnly:=bMatchOnly)
    ' 걸지 않았거나 오류면 이번에 켠 자동 필터도 끈다 - 누르기 전 상태
    If bAuto Then
        If (Not result("Ok")) Or Len(result("NoApplyMessage")) > 0 Then modUnivFilter.SetAutoFilter cell, False
    End If
    Set KeyFilter = result
End Function

' 없는 값은 목록과 열 전체만으로 정해진다 - 거른 뒤나 행 순서 맞춤 뒤에 눌러도 거르기가 알린 것과 같다.
' 0건이면 클립보드를 그대로 둔다(원래 목록을 다음 동작에 쓴다). 표는 건드리지 않는다.
' @desc 대상 셀 받아 없는 값을 클립보드에 넣고 상태 표시줄 문장 반환, 대상/목록 없거나 실패 시 알리고 빈 문자열 반환
Public Function MissingCopy(ByVal cell As Range) As String
    Dim result As Object, vMissing As Variant, n As Long
    Set result = KeyFilter(cell, False, False, True)
    If result Is Nothing Then Exit Function
    If Not result("Ok") Then modReport.ShowResult result: Exit Function
    vMissing = result("Missing")
    If IsArray(vMissing) Then n = UBound(vMissing) - LBound(vMissing) + 1
    If n = 0 Then
        MissingCopy = "없는 값 복사: 목록의 " & result("InputCount") & "개가 모두 이 열에 있습니다."
    ElseIf modReport.CopyMissing(vMissing) Then
        MissingCopy = "없는 값 복사: " & result("InputCount") & "개 중 " & n & "건"
    Else
        AutoCloseMsgAPI.AutoCloseMsgBox_Popup "클립보드에 쓰지 못했습니다. 다시 시도해 주세요.", 2
    End If
End Function

' @desc 활성 셀의 필터 설정 폼을 엶
Public Sub UnivFilter_UIHandler()
    modUnivFilter.OpenFilterForm ActiveCell
End Sub
