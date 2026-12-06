Attribute VB_Name = "modFilterRun"
' SPDX-License-Identifier: MIT
' Copyright (c) 2026 JM - see LICENSE
' @desc 필터 실행 파이프라인 오케스트레이션 담당
' @depends modCache, modInputParse, modMatch, modApply, modRowOrder, modReport, modCopySource, ClipboardAPI, clsColAsset, Utilities, modLogger
Option Explicit

' 최초 스캔이 이 값을 넘으면 사후 안내(ScanNote). 캐시 적중은 즉시라 미스만 걸린다.
Private Const SCAN_SLOW_MS As Long = 800

' 거른 결과에 남는 행이 없으면 아무것도 걸지 않고 NoApplyMessage에 까닭을 담는다(포함/제외, 키/창 모두).
' 엑셀의 복사 상태는 들어올 때와 같게 두고 나간다: 다음 누름(행 순서 맞춤 등)이 같은 목록을 읽어야 한다.
' bMatchOnly: 맞춰 보기만 하고 조건을 적용하지 않는다(행 순서 맞춤, 없는 값 복사). bPasteOrder와 함께면 보이는 행을 목록 순서로 놓는다.
' 결과 딕셔너리의 키(읽는 곳: modReport.ShowResult, frmFilter01, modShortcuts):
'  Ok(Boolean): 끝까지 갔는지. False면 ErrMsg를 본다
'  ErrMsg(String): 실패 까닭. 토큰이 없을 때도 여기 담긴다. Esc 중단은 빈 문자열
'  NoApplyMessage(String): Ok인데 표를 그대로 둔 까닭(남는 행 없음, 정렬 거절). 비어 있으면 적용했다
'  Verb(String): 상태 표시줄의 머리 - "행 거르기" 또는 "행 순서 맞춤"
'  Sorted(Boolean): 목록 순서로 정렬했는지(ShowResult가 OnUndo를 건다)
'  MatchedCount(Long): 적중한 검색어/후보 수(결과내와 행 순서 맞춤은 보이는 행 기준)
'  Missing(Variant 배열), InputCount(Long): 매칭까지 간 뒤에만 있다. 없는 값은 열 전체 기준
'  StatusMessage, CorrectionInline, WarningMessage(String): 조건을 걸었거나 행 순서를 맞춘 뒤에만 있다
'    (modReport.BuildMessages의 글에 정렬 꼬리와 결과내/정렬 경고를 더한 것)
'  MissingMessage(String): 조건을 건 뒤에만 있다
'  SelfCheckNote(String): 새검색에서 건 뒤 보이는 행 수가 기대와 다를 때의 경고
'  ScanNote(String): 최초 스캔이 SCAN_SLOW_MS를 넘었을 때의 안내
' @desc 입력 받아 매칭-적용-리포트 실행 후 결과 딕셔너리 반환, 실패 시 Ok=False
Public Function RunFilter(ByVal rngBody As Range, ByVal rngFilterArea As Range, _
                          ByVal lField As Long, ByVal sRawText As String, _
                          ByVal bExclude As Boolean, ByVal bStack As Boolean, _
                          ByVal bPartial As Boolean, _
                          Optional ByVal bValueCorrection As Boolean = False, _
                          Optional ByVal bPasteOrder As Boolean = False, _
                          Optional ByVal bMatchOnly As Boolean = False) As Object
    Dim result As Object
    Set result = CreateObject("Scripting.Dictionary")
    result("Ok") = False
    result("Verb") = "행 거르기"
    result("Sorted") = False
    result("NoApplyMessage") = ""
    result("ErrMsg") = ""
    result("MatchedCount") = 0&
    result("SelfCheckNote") = ""
    result("ScanNote") = ""

    ' 조건 적용뿐 아니라 계산 모드 대입(OptimizedMode)만으로도 복사 상태가 지워진다. 텍스트만 있던 클립보드는 지워지지 않는다(K7)
    Dim copyMode As Long, copySrc As Range, copyText As String, copyRead As Boolean
    copyMode = Application.CutCopyMode
    If copyMode <> 0 Then
        Set copySrc = modCopySource.LinkSource()
        copyRead = ClipboardAPI.TryGetClipboardText(copyText, True)
    End If

    Dim originalCancelKey As XlEnableCancelKey
    originalCancelKey = Application.EnableCancelKey
    On Error GoTo Fail
    Application.EnableCancelKey = xlErrorHandler
    Utilities.OptimizedMode True

    ' 1. 자산 취득 (캐시가 지문 검증과 재빌드를 내부에서 처리)
    ' 최초 스캔 소요를 재서 느렸을 때만 사후에 안내한다. 고유값 수는 적지 않는다:
    ' 세려면 포함/완전일치에 필요 없는 인덱스를 만들어야 한다(고유 80만 행 6.5초 - 실측).
    ' 캐시 적중은 즉시 반환되므로 임계값이 미스만 걸러낸다.
    Dim tScan As Single
    tScan = Timer
    Dim asset As clsColAsset
    Set asset = modCache.GetColumnAsset(rngBody)
    Dim scanMs As Long
    scanMs = CLng((Timer - tScan) * 1000!)
    If scanMs > SCAN_SLOW_MS Then
        result("ScanNote") = "최초 스캔에 " & Format$(scanMs / 1000#, "0.0") & "초 걸렸습니다." & vbCrLf & _
            "이 열은 행이 많아 느릴 수 있습니다. 이후에는 캐시되어 빨라집니다."
    End If

    ' 2. 토큰화
    Dim tokens As Variant
    tokens = modInputParse.Tokenize(sRawText)
    If Utilities.ArrCount(tokens) = 0 Then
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
    result("InputCount") = outcome("InputCount")
    ' 스캔 경로는 매칭 행수를 부산물로 반환(-1이면 인덱스 경로 - ExpectedRows로 대체)
    Dim matchedRows As Long
    matchedRows = outcome("MatchedRows")

    Dim visible() As Boolean, vOutcome As Object, msgs As Object, sortNote As String
    Dim expectedRows As Long
    If bMatchOnly Then
        If bPasteOrder Then OrderRows result, outcome, tokens, asset, rngFilterArea, rngBody, bValueCorrection
        result("Ok") = True
        GoTo Cleanup
    End If

    ' 4. 남는 행 판정: 맞는 값이 없거나 제외하면 남는 행이 없으면 표를 그대로 둔다(B1)
    If matched.Count = 0 Then
        result("NoApplyMessage") = "일치하는 값이 없어 필터를 적용하지 않았습니다."
        result("Ok") = True
        GoTo Cleanup
    End If
    Dim keep As Object, vKey As Variant, bBlanks As Boolean, kind As String
    Const NO_ROWS_LEFT As String = "목록이 이 열의 값을 모두 담고 있습니다." & vbCrLf & _
                                   "제외하면 남는 행이 없어 필터는 그대로 두었습니다."
    If bStack Then
        ' 결과내는 지금 보이는 표만 새 시트에 복사해 거른 것과 같다: 보이는 행에서 다시 맞추고(자동보정도),
        ' 없는 값만 열 전체 기준으로 둔다. 두 결과의 차이가 숨은 행에만 있는 값이다.
        modApply.VisibleRowMask rngFilterArea, rngBody, visible
        Set vOutcome = modMatch.Execute(tokens, asset.VisibleOnly(visible), bPartial, bValueCorrection)
        vOutcome("HiddenOnly") = Subtract(vOutcome("Missing"), outcome("Missing"))
        vOutcome("Missing") = outcome("Missing")
        Set outcome = vOutcome
        Set matched = outcome("Matched")
        result("MatchedCount") = outcome("MatchedCount")
        If matched.Count = 0 Then
            result("NoApplyMessage") = "목록의 값이 지금 보이는 행에는 없습니다." & vbCrLf & _
                                       "필터는 그대로 두었습니다."
            result("Ok") = True
            GoTo Cleanup
        End If
        Set keep = VisibleKeep(asset, visible, matched, bExclude, bBlanks, expectedRows)
        If expectedRows = 0 Then
            result("NoApplyMessage") = NO_ROWS_LEFT
            result("Ok") = True
            GoTo Cleanup
        End If
        ' 조건은 경고에 종류를 적으려고만 읽는다(결과를 내는 데 쓰지 않고 되돌리지 않는다)
        kind = FilterKind(rngFilterArea, lField)
    ElseIf bExclude Then
        ' 여집합은 표기 단위다: 열의 표기 중 매칭되지 않은 것을 그대로 남긴다
        Set keep = CreateObject("Scripting.Dictionary")
        For Each vKey In asset.RowCountByKey.Keys
            If Not matched.exists(vKey) Then keep(vKey) = Empty
        Next vKey
        bBlanks = asset.HasBlanks
        If keep.Count = 0 And Not bBlanks Then
            result("NoApplyMessage") = NO_ROWS_LEFT
            result("Ok") = True
            GoTo Cleanup
        End If
    Else
        Set keep = matched
    End If

    ' 5. 적용
    ' 여기까지는 시트를 바꾸지 않았다. 여기부터는 중단 키를 막아 Esc가 "전혀 안 바뀜" 아니면
    ' "끝까지 적용" 둘 중 하나만 되게 한다(반쯤 적용된 필터 없음). 조건을 읽어 두었다 되돌리는
    ' 방식은 읽지 못하는 조건 종류가 있어 쓰지 않는다.
    Application.EnableCancelKey = xlDisabled
    Dim applyInfo As Object
    Set applyInfo = modApply.ApplyDisplays(rngFilterArea, lField, keep, bBlanks, bStack, bNoDrop:=bExclude)
    If Not bStack Then
        If matchedRows < 0 Then
            expectedRows = asset.ExpectedRows(keep, bBlanks)
        ElseIf bExclude Then
            expectedRows = asset.RowCount - matchedRows   ' 제외 가시 = 전체 - 매칭행
        Else
            expectedRows = matchedRows                    ' 스캔 계수 = 기대 가시행
        End If
    End If

    ' 6. 보이는 행 수: 상태 표시줄의 괄호. 새검색은 기대 행수와 견주고(자가검증), 결과내는 더 보이면 경고한다
    ' -1: 필터 범위의 열이 모두 숨겨져 셀 수 없음 - 적지도 견주지도 않는다
    Dim vis As Long, stackNote As String
    vis = modApply.CountVisibleRows(rngFilterArea)
    If bStack Then
        ' 255자 넘어 조건에서 빠진 표기의 행은 기대에서 뺀다 - 빼지 않으면 다시 나타난 행과 상쇄되어 경고가 사라진다
        For Each vKey In applyInfo("DroppedLong")
            expectedRows = expectedRows - keep(vKey)
        Next vKey
        If vis > expectedRows Then stackNote = StackWarning(kind, vis - expectedRows)
    ElseIf vis >= 0 And vis <> expectedRows Then
        result("SelfCheckNote") = "검증 경고: 적용 결과(" & vis & "행)가 기대(" & _
                                  expectedRows & "행)와 다릅니다."
        Log "RunFilter: 자가검증 불일치 vis=" & vis & " expected=" & expectedRows, lvlWarning
    End If

    ' 6b. 목록 순서 정렬: 포함/완전일치로 실제 적용된 가시행만 대상 (P18)
    ' 부분일치는 키 하나에 여러 토큰이 걸려 순번이 모호하고, 제외의 가시행은 목록의 값이 아니다.
    If bPasteOrder And Not bExclude And Not bPartial Then
        sortNote = modRowOrder.SortVisibleByRank(rngFilterArea, rngBody, asset, outcome("KeyRank"))
        result("Sorted") = (Len(sortNote) = 0)
    End If

    ' 7. 리포트 구성 (없는 값은 알리기만 하고 클립보드에 쓰지 않는다 - 클립보드는 다음 누름의 목록이다)
    Set msgs = modReport.BuildMessages(outcome, bExclude, applyInfo, vis)
    result("StatusMessage") = msgs("StatusMessage")
    If result("Sorted") Then result("StatusMessage") = result("StatusMessage") & ", 목록 순서로 정렬"
    result("MissingMessage") = msgs("MissingMessage")
    result("CorrectionInline") = msgs("CorrectionInline")
    result("WarningMessage") = JoinLines(JoinLines(msgs("WarningMessage"), stackNote), sortNote)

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
    If copyMode <> 0 Then modCopySource.RestoreCopy copySrc, copyMode, copyText, copyRead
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
        ' 이 코드가 올린 오류(vbObjectError 기반)는 설명만 보인다. Excel이 낸 런타임 오류는 번호를 남긴다
        If Err.Number >= vbObjectError And Err.Number < vbObjectError + 65536 Then
            result("ErrMsg") = Err.Description
        Else
            result("ErrMsg") = "오류 " & Err.Number & ": " & Err.Description
        End If
        Log "RunFilter: " & result("ErrMsg"), lvlError
    End If
    Resume Cleanup
End Function

' 행 순서 맞춤: 필터는 그대로 두고 보이는 행을 목록 순서로 놓는다. 찾음은 보이는 행 기준, 없는 값은 열 전체 기준(outcome).
' 숨은 행에만 있는 값은 따로 세지 않는다. 정렬을 거절하면 표는 그대로다 - 걸지 않은 거르기처럼 NoApplyMessage로 알린다
Private Sub OrderRows(ByVal result As Object, ByVal outcome As Object, ByVal tokens As Variant, _
                      ByVal asset As clsColAsset, ByVal rngFilterArea As Range, ByVal rngBody As Range, _
                      ByVal bValueCorrection As Boolean)
    Dim visible() As Boolean, vOutcome As Object, msgs As Object, i As Long, restRows As Long
    result("Verb") = "행 순서 맞춤"
    modApply.VisibleRowMask rngFilterArea, rngBody, visible
    Set vOutcome = modMatch.Execute(tokens, asset.VisibleOnly(visible), False, bValueCorrection)
    vOutcome("Missing") = outcome("Missing")
    result("MatchedCount") = vOutcome("MatchedCount")
    If vOutcome("Matched").Count = 0 Then
        result("NoApplyMessage") = "목록의 값이 지금 보이는 행에는 없습니다."
        Exit Sub
    End If
    Application.EnableCancelKey = xlDisabled
    result("NoApplyMessage") = modRowOrder.SortVisibleByRank(rngFilterArea, rngBody, asset, vOutcome("KeyRank"))
    result("Sorted") = (Len(result("NoApplyMessage")) = 0)
    Set msgs = modReport.BuildMessages(vOutcome, False, NoDrop(), vOutcome("MatchedRows"))
    For i = 1 To asset.RowCount
        If visible(i) Then restRows = restRows + 1
    Next i
    restRows = restRows - vOutcome("MatchedRows")      ' 목록에 없는 보이는 행
    result("StatusMessage") = msgs("StatusMessage")
    If restRows > 0 Then result("StatusMessage") = result("StatusMessage") & ", 목록에 없는 " & restRows & "행은 뒤에"
    result("CorrectionInline") = msgs("CorrectionInline")
    result("WarningMessage") = ""
End Sub

' 결과내: 보이는 행 가운데 남길 행(포함은 맞은 행, 제외는 맞지 않은 행)의 표기 -> 그 표기의 보이는 행 수.
' 남길 행 수를 lRows에 더하고, 남길 행에 빈칸이 있으면 bBlanks를 켠다
Private Function VisibleKeep(ByVal asset As clsColAsset, ByRef visible() As Boolean, ByVal matched As Object, _
                             ByVal bExclude As Boolean, ByRef bBlanks As Boolean, ByRef lRows As Long) As Object
    Dim keep As Object, i As Long, k As String
    Set keep = CreateObject("Scripting.Dictionary")
    For i = 1 To asset.RowCount
        If visible(i) Then
            k = asset.RowKey(i)
            If matched.exists(k) <> bExclude Then
                lRows = lRows + 1
                If Len(k) = 0 Then bBlanks = True Else keep(k) = keep(k) + 1
            End If
        End If
    Next i
    Set VisibleKeep = keep
End Function

' 결과내로 건 뒤 기대보다 더 보이는 행(lExtra)의 경고. 엑셀은 조건을 걸 때 손으로 숨긴 행을 다시 보여 주고,
' 값 목록이 아닌 조건은 값 목록과 함께 걸리지 않는다(실측). sKind: 걸기 전 이 열에 있던 조건의 종류(FilterKind)
Private Function StackWarning(ByVal sKind As String, ByVal lExtra As Long) As String
    If Len(sKind) > 0 Then
        StackWarning = "이 열의 " & sKind & "가 풀렸습니다." & vbCrLf & "한 열에 " & sKind & _
                       "와 값 필터를 함께 걸 수 없어, 숨어 있던 " & lExtra & "행이 함께 보입니다."
    Else
        StackWarning = "손으로 숨겨 둔 " & lExtra & "행이 함께 보입니다."
    End If
End Function

' 적용하지 않은 결과의 BuildMessages 인자(255자 탈락 없음)
Private Function NoDrop() As Object
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d("DroppedLong") = Array()
    Set NoDrop = d
End Function

Private Function JoinLines(ByVal a As String, ByVal b As String) As String
    If Len(a) > 0 And Len(b) > 0 Then JoinLines = a & vbCrLf & b Else JoinLines = a & b
End Function

' a에 있고 b에 없는 값(a의 순서 그대로, 없으면 빈 배열)
Private Function Subtract(ByVal a As Variant, ByVal b As Variant) As Variant
    Dim inB As Object, out() As Variant, n As Long, v As Variant
    Subtract = Array()
    If Utilities.ArrCount(a) = 0 Then Exit Function
    Set inB = CreateObject("Scripting.Dictionary")
    For Each v In b
        inB(v) = Empty
    Next v
    ReDim out(0 To Utilities.ArrCount(a) - 1)
    For Each v In a
        If Not inB.exists(v) Then
            out(n) = v
            n = n + 1
        End If
    Next v
    If n = 0 Then Exit Function
    ReDim Preserve out(0 To n - 1)
    Subtract = out
End Function

' 결과내 경고의 첫 문장에 적을, 이 열에 걸려 있던 값 목록 아닌 조건의 종류. 값 목록이거나 조건이 없으면 빈 문자열
Private Function FilterKind(ByVal rngFilterArea As Range, ByVal lField As Long) As String
    Dim ft As Excel.Filter
    On Error GoTo Done
    If rngFilterArea.ListObject Is Nothing Then
        Set ft = rngFilterArea.Worksheet.AutoFilter.Filters(lField)
    Else
        Set ft = rngFilterArea.ListObject.AutoFilter.Filters(lField)
    End If
    If Not ft.On Then Exit Function
    Select Case ft.Operator
    Case xlFilterValues
        ' 머리글 단추의 날짜 묶음은 Count가 0이고 내용이 읽히지 않는다(손 측정 4번, 5번)
        If ft.Count = 0 Then FilterKind = "날짜 필터"
    Case xlFilterCellColor, xlFilterFontColor, xlFilterNoFill, xlFilterAutomaticFontColor
        FilterKind = "색 필터"
    Case xlFilterIcon, xlFilterNoIcon
        FilterKind = "아이콘 필터"
    Case xlFilterDynamic
        If ft.Criteria1 = xlFilterAboveAverage Or ft.Criteria1 = xlFilterBelowAverage Then
            FilterKind = "숫자 조건 필터"
        Else
            FilterKind = "날짜 필터"
        End If
    Case xlTop10Items, xlBottom10Items, xlTop10Percent, xlBottom10Percent
        FilterKind = "숫자 조건 필터"
    Case Else
        ' 등호 조건(머리글 단추의 체크 하나나 둘, 패턴)은 값 목록처럼 표시 문자열로 맞춘다(실측 원장 1번)
        If Left$(CStr(ft.Criteria1), 1) <> "=" Then
            FilterKind = "숫자 조건 필터"
        ElseIf ft.Operator = xlAnd Or ft.Operator = xlOr Then
            If Left$(CStr(ft.Criteria2), 1) <> "=" Then FilterKind = "숫자 조건 필터"
        End If
    End Select
Done:
End Function
