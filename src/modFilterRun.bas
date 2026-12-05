Attribute VB_Name = "modFilterRun"
' SPDX-License-Identifier: MIT
' Copyright (c) 2026 JM - see LICENSE
' @desc 필터 실행 파이프라인 오케스트레이션 담당
' @depends modCache, modInputParse, modMatch, modApply, modReport, modCopySource, ClipboardAPI, clsColAsset, Utilities, modLogger
Option Explicit

' 최초 스캔이 이 값을 넘으면 사후 안내(ScanNote). 캐시 적중은 즉시라 미스만 걸린다.
Private Const SCAN_SLOW_MS As Long = 800

' 거른 결과에 남는 행이 없으면 아무것도 걸지 않고 NoApplyMessage에 까닭을 담는다(포함/제외, 키/창 모두).
' 엑셀의 복사 상태는 들어올 때와 같게 두고 나간다: 다음 누름(행 순서 맞춤 등)이 같은 목록을 읽어야 한다.
' @desc 입력 받아 매칭-적용-리포트 실행 후 결과 딕셔너리 반환, 실패 시 Ok=False
Public Function RunFilter(ByVal rngBody As Range, ByVal rngFilterArea As Range, _
                          ByVal lField As Long, ByVal sRawText As String, _
                          ByVal bExclude As Boolean, ByVal bStack As Boolean, _
                          ByVal bPartial As Boolean, _
                          Optional ByVal bValueCorrection As Boolean = False, _
                          Optional ByVal bPasteOrder As Boolean = False) As Object
    Dim result As Object
    Set result = CreateObject("Scripting.Dictionary")
    result("Ok") = False
    result("NoApplyMessage") = ""
    result("ErrMsg") = ""
    result("MatchedCount") = 0&
    result("SelfCheckNote") = ""
    result("ScanNote") = ""

    ' 조건 적용뿐 아니라 계산 모드 대입(OptimizedMode)만으로도 복사 상태가 지워진다. 텍스트만 있던 클립보드는 지워지지 않는다(K7)
    Dim copyMode As Long, copySrc As Range, copyText As String
    copyMode = Application.CutCopyMode
    If copyMode <> 0 Then
        Set copySrc = modCopySource.LinkSource()
        copyText = ClipboardAPI.GetClipboardText()
    End If

    Dim originalCancelKey As XlEnableCancelKey
    originalCancelKey = Application.EnableCancelKey
    On Error GoTo Fail
    Application.EnableCancelKey = xlErrorHandler
    Utilities.OptimizedMode True

    ' 1. 자산 취득 (캐시가 지문 검증과 재빌드를 내부에서 처리)
    ' 최초 스캔 소요를 재서 느렸을 때만 사후에 원인(고유값 수)을 안내한다.
    ' 캐시 적중은 즉시 반환되므로 임계값이 미스만 걸러낸다.
    Dim tScan As Single
    tScan = Timer
    Dim asset As clsColAsset
    Set asset = modCache.GetColumnAsset(rngBody)
    Dim scanMs As Long
    scanMs = CLng((Timer - tScan) * 1000!)
    If scanMs > SCAN_SLOW_MS Then
        result("ScanNote") = "최초 스캔에 " & Format$(scanMs / 1000#, "0.0") & _
            "초 걸렸습니다(서로 다른 표시값 " & asset.RowCountByKey.Count & "개)." & vbCrLf & _
            "이 열은 값 종류가 많아 느릴 수 있습니다. 이후에는 캐시되어 빨라집니다."
    End If

    ' 2. 토큰화
    Dim tokens As Variant
    tokens = modInputParse.Tokenize(sRawText)
    If ArrCount(tokens) = 0 Then
        result("ErrMsg") = "검색할 내용이 없습니다."
        GoTo Cleanup
    End If

    ' 3. 매칭 (2레인)
    Dim outcome As Object
    Set outcome = modMatch.Execute(tokens, asset, bPartial, bValueCorrection)
    Dim matched As Object
    Set matched = outcome("Matched")
    result("MatchedCount") = outcome("MatchedCount")
    result("Missing") = outcome("Missing")
    ' 스캔 경로는 매칭 행수를 부산물로 반환(-1이면 인덱스 경로 - ExpectedRows로 대체)
    Dim matchedRows As Long
    matchedRows = outcome("MatchedRows")

    ' 4. 남는 행 판정: 맞는 값이 없거나 제외하면 남는 행이 없으면 표를 그대로 둔다(B1)
    If matched.Count = 0 Then
        result("NoApplyMessage") = "일치하는 값이 없어 필터를 적용하지 않았습니다."
        result("Ok") = True
        GoTo Cleanup
    End If
    Dim comp As Object, vKey As Variant
    If bExclude Then
        ' 여집합은 표기 단위다: 열의 표기 중 매칭되지 않은 것을 그대로 남긴다
        Set comp = CreateObject("Scripting.Dictionary")
        For Each vKey In asset.RowCountByKey.Keys
            If Not matched.exists(vKey) Then comp(vKey) = Empty
        Next vKey
        If comp.Count = 0 And Not asset.HasBlanks Then
            result("NoApplyMessage") = "목록이 이 열의 값을 모두 담고 있습니다." & vbCrLf & _
                                       "제외하면 남는 행이 없어 필터는 그대로 두었습니다."
            result("Ok") = True
            GoTo Cleanup
        End If
    End If

    ' 5. 적용
    ' 여기까지는 시트를 바꾸지 않았다. 여기부터는 중단 키를 막아 Esc가 "전혀 안 바뀜" 아니면
    ' "끝까지 적용" 둘 중 하나만 되게 한다(반쯤 적용된 필터 없음). 조건을 읽어 두었다 되돌리는
    ' 방식은 읽지 못하는 조건 종류가 있고 정렬은 되돌릴 수 없어 쓰지 않는다.
    Application.EnableCancelKey = xlDisabled
    Dim applyInfo As Object
    Dim expectedRows As Long
    If bExclude Then
        Set applyInfo = modApply.ApplyDisplays(rngFilterArea, lField, comp, _
                                               asset.HasBlanks, bStack, bNoDrop:=True)
        If matchedRows >= 0 Then
            expectedRows = asset.RowCount - matchedRows   ' 제외 가시 = 전체 - 매칭행
        Else
            expectedRows = asset.ExpectedRows(comp, asset.HasBlanks)
        End If
    Else
        Set applyInfo = modApply.ApplyDisplays(rngFilterArea, lField, matched, False, bStack)
        If matchedRows >= 0 Then
            expectedRows = matchedRows                        ' 스캔 계수 = 기대 가시행
        Else
            expectedRows = asset.ExpectedRows(matched, False)
        End If
    End If

    ' 6. 보이는 행 수: 포함이면 상태 표시줄에 적고, 새검색이면 기대 행수와 견준다(결과내는 다른 열 조건이 섞여 기대가 없다)
    ' -1: 필터 범위의 열이 모두 숨겨져 셀 수 없음 - 적지도 견주지도 않는다
    Dim vis As Long
    vis = -1
    If Not bExclude Or Not bStack Then vis = modApply.CountVisibleRows(rngFilterArea)
    If Not bStack And vis >= 0 And vis <> expectedRows Then
        result("SelfCheckNote") = "적용 결과(" & vis & "행)가 기대(" & _
                                  expectedRows & "행)와 다릅니다."
        Log "RunFilter: 자가검증 불일치 vis=" & vis & " expected=" & expectedRows, lvlWarning
    End If

    ' 6b. 목록 순서 정렬: 포함/완전일치로 실제 적용된 가시행만 대상 (P18)
    ' 부분일치는 키 하나에 여러 토큰이 걸려 순번이 모호하고, 제외의 가시행은 목록의 값이 아니다.
    Dim sortNote As String, sorted As Boolean
    If bPasteOrder And Not bExclude And Not bPartial Then
        sortNote = modApply.SortVisibleByRank(rngFilterArea, rngBody, asset, outcome("KeyRank"))
        sorted = (Len(sortNote) = 0)
    End If

    ' 7. 리포트 구성 (없는 값은 알리기만 하고 클립보드에 쓰지 않는다 - 클립보드는 다음 누름의 목록이다)
    Dim msgs As Object
    Set msgs = modReport.BuildMessages(outcome, bExclude, applyInfo, vis)
    result("StatusMessage") = msgs("StatusMessage")
    If sorted Then result("StatusMessage") = result("StatusMessage") & ", 목록 순서로 정렬"
    result("MissingMessage") = msgs("MissingMessage")
    result("CorrectionInline") = msgs("CorrectionInline")
    result("WarningMessage") = msgs("WarningMessage")
    If Len(sortNote) > 0 Then
        If Len(result("WarningMessage")) > 0 Then sortNote = vbCrLf & sortNote
        result("WarningMessage") = result("WarningMessage") & sortNote
    End If

    result("Ok") = True

Cleanup:
    ' 자동 계산 복원은 재계산을 유발할 수 있으므로 복구 전체에서 재중단을 막는다.
    Application.EnableCancelKey = xlDisabled
    On Error Resume Next
    Utilities.OptimizedMode False
    If Err.Number <> 0 Then
        result("Ok") = False
        result("ErrMsg") = "설정 복원 오류 " & Err.Number & ": " & Err.Description
    End If
    On Error GoTo 0
    If copyMode <> 0 Then modCopySource.RestoreCopy copySrc, copyMode, copyText
    Set RunFilter = result
    Application.EnableCancelKey = originalCancelKey
    Exit Function

Fail:
    Application.EnableCancelKey = xlDisabled
    result("Ok") = False
    If Err.Number = 18 Then
        ' Esc 중단은 Excel 기본 동작처럼 알림 없이 끝낸다 - ErrMsg를 비워 호출부가 팝업을 띄우지 않는다
        Log "RunFilter: 사용자 중단", lvlInfo
    Else
        result("ErrMsg") = "오류 " & Err.Number & ": " & Err.Description
        Log "RunFilter: " & result("ErrMsg"), lvlError
    End If
    Resume Cleanup
End Function

Private Function ArrCount(ByVal v As Variant) As Long
    If Not IsArray(v) Then Exit Function
    ArrCount = UBound(v) - LBound(v) + 1
    If ArrCount < 0 Then ArrCount = 0
End Function
