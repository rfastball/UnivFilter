Attribute VB_Name = "modShortcuts"
' SPDX-License-Identifier: MIT
' Copyright (c) 2026 JM - see LICENSE
' @desc 전역 단축키 핸들러와 단축키 걸기/저장 담당
' @depends modUnivFilter, modFilterRun, modReport, ClipboardAPI, AutoCloseMsgAPI, Utilities
Option Explicit

' 키의 뜻은 누른 키만으로 정한다: 완전일치 고정, 창의 모드와 순서 정렬의 세션 값은 읽지 않는다(자동보정만 따른다).
' 거르기 넷은 남는 행이 없으면 아무것도 적용하지 않고 알림만. 폼 미사용: 대상 해석은 ResolveFilterTarget.

Private Const HEADER_UNSURE As String = "첫 줄에 빈 칸이 있어 머리글 줄을 정하지 못했습니다. 머리글 줄에 필터를 켠 뒤 다시 눌러 주세요."

' @desc 기본 단축키, 매크로 이름, 기능 이름 묶음의 배열 반환
Public Function DefaultBindings() As Variant
    DefaultBindings = Array( _
        Array("^+Q", "modShortcuts.UnivFilter_QuickHandler", "행 거르기 (포함, 새검색)"), _
        Array("^+W", "modShortcuts.UnivFilter_ExcludeHandler", "행 거르기 (제외, 새검색)"), _
        Array("^%+Q", "modShortcuts.UnivFilter_StackHandler", "행 거르기 (포함, 결과내)"), _
        Array("^%+W", "modShortcuts.UnivFilter_StackExcludeHandler", "행 거르기 (제외, 결과내)"), _
        Array("^+A", "modShortcuts.UnivFilter_RowOrderHandler", "행 순서 맞춤"), _
        Array("^+E", "modShortcuts.UnivFilter_MissingCopyHandler", "없는 값 복사"), _
        Array("^+U", "modShortcuts.UnivFilter_UIHandler", "행 거르기 설정 창"), _
        Array("^+C", "modCompactCopy.CompactCopy", "보이는 칸 복사"), _
        Array("^+V", "modVisiblePaste.VisiblePaste", "보이는 칸 붙여넣기"), _
        Array("^+H", "modColAlign.ColAlign", "열 맞춤"))
End Function

' 사용자가 바꾼 키는 레지스트리에 남는다(자동보정과 같은 곳). 빈 문자열은 끈 키다.
' @desc 지금 쓰는 단축키, 매크로 이름, 기능 이름 묶음의 배열 반환 (끈 키는 빈 문자열)
Public Function KeyBindings() As Variant
    Dim t As Variant, i As Long
    t = DefaultBindings()
    For i = LBound(t) To UBound(t)
        t(i)(0) = GetSetting("UnivFilter", "Keys", t(i)(1), t(i)(0))
    Next i
    KeyBindings = t
End Function

' @desc 지금 쓰는 단축키를 모두 걸거나 풂 (열 때와 닫을 때, 단축키 바꾸기 창을 여닫을 때)
Public Sub BindKeys(ByVal bOn As Boolean)
    Dim b As Variant
    For Each b In KeyBindings
        If Len(b(0)) > 0 Then
            ' 키는 지름길이다 - 손으로 고친 저장값이 틀려도(1004) 열기와 닫기를 막지 않는다
            On Error Resume Next
            If bOn Then Application.OnKey b(0), Utilities.MacroRef(b(1)) Else Application.OnKey b(0)
            On Error GoTo 0
        End If
    Next b
End Sub

' 글자는 Shift가 있으면 대문자, 없으면 소문자로 낸다(기본 키 표의 표기와 같다).
' shortcut: 글자, 숫자, F1~F12만 받는다, 다른 키(방향키, Home 등)를 요청받으면 여기에 더한다
' @desc 키 코드와 조합 키 받아 OnKey 문자열 반환, Ctrl/Alt가 없거나 받지 않는 키면 빈 문자열
Public Function KeyFromCode(ByVal lKeyCode As Long, ByVal iShift As Integer) As String
    Dim sKey As String
    If (iShift And 6) = 0 Then Exit Function ' Ctrl(2)도 Alt(4)도 없으면 시트의 글자 입력을 가로챈다
    Select Case lKeyCode
        Case vbKeyA To vbKeyZ: sKey = IIf((iShift And 1) <> 0, Chr$(lKeyCode), LCase$(Chr$(lKeyCode)))
        Case vbKey0 To vbKey9: sKey = Chr$(lKeyCode)
        Case vbKeyF1 To vbKeyF12: sKey = "{F" & (lKeyCode - vbKeyF1 + 1) & "}"
        Case Else: Exit Function
    End Select
    KeyFromCode = IIf((iShift And 2) <> 0, "^", "") & IIf((iShift And 4) <> 0, "%", "") & _
                  IIf((iShift And 1) <> 0, "+", "") & sKey
End Function

' @desc OnKey 문자열 받아 Ctrl+Shift+Q 꼴의 표시 문자열 반환, 빈 문자열이면 (끔)
Public Function KeyLabel(ByVal sKey As String) As String
    Dim i As Long, s As String
    If Len(sKey) = 0 Then KeyLabel = "(끔)": Exit Function
    For i = 1 To Len(sKey)
        Select Case Mid$(sKey, i, 1)
            Case "^": s = s & "Ctrl+"
            Case "%": s = s & "Alt+"
            Case "+": s = s & "Shift+"
            Case Else: Exit For
        End Select
    Next i
    KeyLabel = s & UCase$(Replace(Replace(Mid$(sKey, i), "{", ""), "}", ""))
End Function

' 저장만 한다 - 거는 일은 BindKeys가 한다(단축키 바꾸기 창이 열 때 모두 풀고 닫을 때 모두 건다).
' @desc 매크로 이름과 키 받아 저장하고 빈 문자열 반환, 다른 기능이 쓰는 키면 안내문 반환
Public Function SetKey(ByVal sMacro As String, ByVal sKey As String) As String
    Dim b As Variant
    If Len(sKey) > 0 Then
        For Each b In KeyBindings
            If b(1) <> sMacro Then
                If b(0) = sKey Then
                    SetKey = "이미 '" & b(2) & "'에 쓰는 키입니다: " & KeyLabel(sKey)
                    Exit Function
                End If
            End If
        Next b
    End If
    For Each b In DefaultBindings
        If b(1) = sMacro Then
            If b(0) = sKey Then
                ' 기본값은 저장하지 않는다 - 새 판이 기본 키를 바꾸면 따라간다
                On Error Resume Next ' 저장값이 없으면 DeleteSetting이 오류다
                DeleteSetting "UnivFilter", "Keys", sMacro
                On Error GoTo 0
            Else
                SaveSetting "UnivFilter", "Keys", sMacro, sKey
            End If
            Exit Function
        End If
    Next b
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
