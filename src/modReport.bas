Attribute VB_Name = "modReport"
' SPDX-License-Identifier: MIT
' Copyright (c) 2026 JM - see LICENSE
' @desc 결과 문구 구성과 알림 창/상태바 표시 담당
' @depends ClipboardAPI, AutoCloseMsgAPI, modLogger, Utilities
Option Explicit

Private Const MISSING_PREVIEW_MAX As Long = 5
Private Const STATUS_CLEAR_SECS As Long = 7

' 상태바 자동 소거 예약 관리 (재표시 시 이전 예약 취소용)
Private mStatusClearAt As Date
' 예약에 쓴 매크로 문자열 - 취소는 같은 문자열이어야 한다
Private mStatusProc As String
Private mStatusPending As Boolean

' 읽는 키: outcome(modMatch.Execute의 결과)의 MatchedCount, Missing, Corrections, 있으면 HiddenOnly. applyInfo의 DroppedLong.
' 돌려주는 키(전부 String): StatusMessage(상태 표시줄), MissingMessage(숨은 행에만 있는 값과 없는 값 나열),
'   CorrectionInline(자동보정 내역 한 줄), WarningMessage(255자 넘어 빠진 값). 해당이 없으면 빈 문자열.
' visibleRows: 건 뒤 보이는 행 수(포함의 괄호), 모르면 -1
' @desc 매칭 결과와 보이는 행 수 받아 상태/없는 값/보정 메시지 딕셔너리 반환
Public Function BuildMessages(ByVal outcome As Object, ByVal bExclude As Boolean, _
                              ByVal applyInfo As Object, ByVal visibleRows As Long) As Object
    Dim msgs As Object
    Set msgs = CreateObject("Scripting.Dictionary")

    Dim vMissing As Variant
    vMissing = outcome("Missing")
    Dim nMissing As Long
    nMissing = Utilities.ArrCount(vMissing)

    ' 결과내만 낸다: 열에는 있지만 지금 숨은 행에만 있는 값
    Dim vHidden As Variant, nHidden As Long
    If outcome.exists("HiddenOnly") Then
        vHidden = outcome("HiddenOnly")
        nHidden = Utilities.ArrCount(vHidden)
    End If

    Dim corrections As Object
    Set corrections = outcome("Corrections")

    ' 상태 메시지: 찾은 수와 행 수가 다르면 키가 겹친다(제외는 뒤에 값을 붙이는 흐름이 없어 행 수를 적지 않는다)
    Dim s As String
    If bExclude Then
        s = outcome("MatchedCount") & "건 제외"
    Else
        s = outcome("MatchedCount") & "건 찾음"
        If visibleRows >= 0 Then s = s & "(" & visibleRows & "행)"
    End If
    If nHidden > 0 Then s = s & ", 숨은 행에만 " & nHidden & "건"
    If nMissing > 0 Then s = s & ", 없는 값 " & nMissing & "건"
    If corrections.Count > 0 Then s = s & ", 자동보정 " & corrections.Count & "건"
    msgs("StatusMessage") = s

    ' 숨은 행에만 있는 값을 먼저 둔다(필터를 풀어 볼 수 있는 쪽). 없는 값은 포함 모드 전용
    Dim m As String
    If nHidden > 0 Then m = ValueList("다음 " & nHidden & "건은 지금 숨은 행에만 있습니다:", vHidden)
    If nMissing > 0 And Not bExclude Then m = m & ValueList("다음 " & nMissing & "건은 이 열에 없습니다:", vMissing)
    msgs("MissingMessage") = m

    Dim vKey As Variant
    ' 자동보정 인라인 요약 (상태바용 한 줄 - 보정은 결정론 동작이라 결과가 곧 피드백,
    ' 팝업 대신 상태바로만 알린다)
    If corrections.Count > 0 Then
        Dim inl As String
        For Each vKey In corrections.Keys
            If Len(inl) > 0 Then inl = inl & ", "
            inl = inl & CStr(vKey) & " -> " & CStr(corrections(vKey))
            If Len(inl) > 120 Then
                inl = inl & " ..."
                Exit For
            End If
        Next vKey
        msgs("CorrectionInline") = inl
    Else
        msgs("CorrectionInline") = ""
    End If

    ' 255자 초과 탈락 경고
    Dim vDropped As Variant
    vDropped = applyInfo("DroppedLong")
    If Utilities.ArrCount(vDropped) > 0 Then
        msgs("WarningMessage") = "255자를 초과하는 값 " & Utilities.ArrCount(vDropped) & _
                                 "건은 필터에 반영되지 못했습니다."
    Else
        msgs("WarningMessage") = ""
    End If

    Set BuildMessages = msgs
End Function

' @desc 결과 한 줄을 상태바에 표시함, 일정 시간 후 자동 소거 예약
Public Sub ShowStatusBar(ByVal sMsg As String)
    On Error Resume Next
    If mStatusPending Then
        Application.OnTime mStatusClearAt, mStatusProc, , False
        mStatusPending = False
    End If
    Application.StatusBar = sMsg
    mStatusClearAt = Now + TimeSerial(0, 0, STATUS_CLEAR_SECS)
    mStatusProc = Utilities.MacroRef("modReport.ClearStatusBar")
    Application.OnTime mStatusClearAt, mStatusProc
    mStatusPending = True
    On Error GoTo 0
End Sub

' @desc 상태바를 기본 상태로 되돌림 (OnTime 콜백)
Public Sub ClearStatusBar()
    On Error Resume Next
    ' 직접 불렸으면 남은 예약을 지운다 - 예약이 남은 채 통합 문서가 닫히면 Excel이 그 시각에 다시 연다(실측)
    If mStatusPending Then Application.OnTime mStatusClearAt, mStatusProc, , False
    mStatusPending = False
    Application.StatusBar = False
    On Error GoTo 0
End Sub

' @desc 없는 값 배열 받아 클립보드 복사 성공 여부 반환, 빈 배열이나 쓰기 실패 시 False 반환
Public Function CopyMissing(ByVal vMissing As Variant) As Boolean
    If Utilities.ArrCount(vMissing) = 0 Then Exit Function
    ' 줄바꿈/탭/따옴표가 든 값은 따옴표로 감싸 붙여넣기와 재검색 모두 한 값으로 유지한다
    CopyMissing = ClipboardAPI.SetClipboardText(QuotedMissingList(vMissing))
    If Not CopyMissing Then
        Log "CopyMissing: 클립보드 복사 실패", lvlWarning
    End If
End Function

Private Function QuotedMissingList(ByVal vMissing As Variant) As String
    Dim fields() As String, i As Long, t As String
    ReDim fields(LBound(vMissing) To UBound(vMissing))
    For i = LBound(vMissing) To UBound(vMissing)
        t = CStr(vMissing(i))
        If InStr(t, vbLf) > 0 Or InStr(t, vbCr) > 0 Or InStr(t, vbTab) > 0 Or InStr(t, """") > 0 Then
            t = """" & Replace(t, """", """""") & """"
        End If
        fields(i) = t
    Next i
    QuotedMissingList = Join(fields, vbCrLf)
End Function

Private Function ValueList(ByVal head As String, ByVal v As Variant) As String
    Dim m As String, i As Long, shown As Long
    m = head & vbCrLf
    For i = LBound(v) To UBound(v)
        If shown >= MISSING_PREVIEW_MAX Then
            m = m & "... 외 " & (Utilities.ArrCount(v) - shown) & "건" & vbCrLf
            Exit For
        End If
        m = m & "- " & CStr(v(i)) & vbCrLf
        shown = shown + 1
    Next i
    ValueList = m
End Function

' 폼과 키 공용(행 거르기, 행 순서 맞춤). 팝업은 실행 가능 정보(오류/걸지 않음/경고/없는 값)만 띄운다.
' 자동보정은 결정론 동작이라 결과가 곧 피드백 - 상태바 한 줄로만 알린다.
' @desc 결과 딕셔너리 받아 상태바와 알림 창으로 결과를 알림
Public Sub ShowResult(ByVal result As Object)
    If Not result("Ok") Then
        ' Esc 중단은 ErrMsg가 비어 있다 - 알림 없음
        If Len(result("ErrMsg")) > 0 Then AutoCloseMsgAPI.AutoCloseMsgBox_Popup result("ErrMsg"), 3
        Exit Sub
    End If
    If Len(result("NoApplyMessage")) > 0 Then
        ' 남는 행이 없어 걸지 않았다: 필터/클립보드 전부 원상태
        AutoCloseMsgAPI.AutoCloseMsgBox_Popup result("NoApplyMessage"), 2
    Else
        ShowStatusBar StatusLine(result)
        If Len(result("WarningMessage")) > 0 Then
            AutoCloseMsgAPI.AutoCloseMsgBox_Popup result("WarningMessage"), 3
        End If
        If Len(result("SelfCheckNote")) > 0 Then
            AutoCloseMsgAPI.AutoCloseMsgBox_Popup result("SelfCheckNote"), 3
        End If
    End If
    ' 최초 저속 스캔은 0건이어도 사후 안내한다(키는 폼이 없어 무표정 멈춤이 된다)
    If Len(result("ScanNote")) > 0 Then AutoCloseMsgAPI.AutoCloseMsgBox_Popup result("ScanNote"), 3
    If Len(result("NoApplyMessage")) = 0 Then
        If Len(result("MissingMessage")) > 0 Then AutoCloseMsgAPI.AutoCloseMsgBox_Popup result("MissingMessage"), 2
    End If
    ' OnUndo는 매크로의 마지막 동작이어야 뒤의 동작에 덮이지 않는다 - 키와 창이 함께 거치는 마지막 자리
    If result("Sorted") Then Application.OnUndo "행 순서 맞춤 취소", Utilities.MacroRef("modRowOrder.UndoRowOrder")
End Sub

' @desc 결과 딕셔너리 받아 상태바 요약 반환, 보정 있으면 인라인 병기
Public Function StatusLine(ByVal result As Object) As String
    StatusLine = result("Verb") & ": " & result("StatusMessage")
    If Len(result("CorrectionInline")) > 0 Then
        StatusLine = StatusLine & " | 보정: " & result("CorrectionInline")
    End If
End Function
