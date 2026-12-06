Attribute VB_Name = "modApply"
' SPDX-License-Identifier: MIT
' Copyright (c) 2026 JM - see LICENSE
' @desc 표시 키 집합의 AutoFilter 적용과 행 순서 정렬 담당
' @depends clsColAsset, modReport, modLogger, AutoCloseMsgAPI, Utilities
Option Explicit

Private Const SAFE_MAX_AREAS As Long = 1000

' 실측 근거 (AutoFilterTest gap-probe-findings.md):
'  - xlFilterValues 배열이 단일 Tier (날짜/회계 접힌형/분수 전부 소화, P2/P5/P6)
'  - 배열 항목 255자 초과는 조용히 0건(P1) -> 등호 스칼라(<=2건) 또는 탈락 기록
'  - 배열 항목 65,536개 초과는 오류 없이 앞의 (항목 수 - 65,536)개만 적용 -> 적용 전에 거부
'    (docs/reference/2026-12-04_ghost_bug_candidates.md 4절, 중복/빈칸 항목도 개수에 든다)
'  - 빈칸 포함은 배열 항목 "=" (P3)
'  - 등호 스칼라와 2항목 이하 배열은 * ? 를 와일드카드로 해석 -> 리터럴화 필수,
'    3항목 이상 배열은 리터럴 값 목록이라 이스케이프하면 오히려 0건 (P15/P15c/P15d)

Private Const MAX_ITEM_LEN As Long = 255
Private Const MAX_ITEMS As Long = 65536
Private Const UNRANKED As Long = 2147483647   ' 순번 없는 가시행(겹침 필터 등)은 맨 뒤

' 마지막 순서 정렬의 실행 취소 상태: 본문 행마다 원래 자리(숨은 행은 Empty), 정렬 직후의 대상 열 값
Private mHasSortUndo As Boolean
Private mSortWs As Worksheet
Private mSortArea As String, mSortBody As String
Private mSortOrig() As Variant
Private mSortAfter As Variant

' 결과 딕셔너리의 키:
'  Mode(String): "none"(넘길 것이 없어 걸지 않음) / "scalar"(255자 넘는 1~2건을 등호로) / "array"(xlFilterValues)
'  Applied(Long): 조건에 넣은 항목 수(빈칸 "=" 포함)
'  DroppedLong(Variant 배열): 255자를 넘어 배열에서 빠진 표기, 없으면 빈 배열
' bNoDrop: 배열 경로에서 255자 초과 항목이 탈락하면 적용 전에 거부(제외 모드 전용)
' displayKeys: 키가 조건에 넣을 표기인 Dictionary(값은 쓰지 않는다)
' @desc 표기 딕셔너리 적용해 결과(모드/적용수/탈락) 딕셔너리 반환, 표기 없으면 무적용 반환
Public Function ApplyDisplays(ByVal rngFilterArea As Range, ByVal lField As Long, _
                              ByVal displayKeys As Object, ByVal bIncludeBlanks As Boolean, _
                              ByVal bStack As Boolean, _
                              Optional ByVal bNoDrop As Boolean = False) As Object
    Dim result As Object
    Set result = CreateObject("Scripting.Dictionary")
    result("Mode") = "none"
    result("Applied") = 0&
    result("DroppedLong") = Array()

    ' 항목 분류: 배열 가능(<=255자) / 초과
    Dim shortItems As New Collection, longItems As New Collection
    Dim vKey As Variant
    For Each vKey In displayKeys.Keys
        If Len(CStr(vKey)) > MAX_ITEM_LEN Then
            longItems.Add CStr(vKey)
        Else
            shortItems.Add CStr(vKey)
        End If
    Next vKey

    Dim nShort As Long, nLong As Long
    nShort = shortItems.Count
    nLong = longItems.Count

    If nShort = 0 And nLong = 0 And Not bIncludeBlanks Then
        Set ApplyDisplays = result
        Exit Function
    End If

    If nShort = 0 And Not bIncludeBlanks And nLong <= 2 Then
        ' 등호 스칼라 경로: 긴 항목만 1~2건 (P1: 등호는 길이 무제한)
        If Not bStack Then ResetFilters rngFilterArea
        If nLong = 1 Then
            rngFilterArea.AutoFilter Field:=lField, Criteria1:=LiteralCriterion(longItems(1))
        Else
            rngFilterArea.AutoFilter Field:=lField, Criteria1:=LiteralCriterion(longItems(1)), _
                Operator:=xlOr, Criteria2:=LiteralCriterion(longItems(2))
        End If
        result("Mode") = "scalar"
        result("Applied") = nLong
    Else
        ' 기본 경로: xlFilterValues 배열 (긴 항목은 탈락 기록)
        Dim arr() As Variant
        Dim n As Long
        n = nShort + IIf(bIncludeBlanks, 1, 0)
        If n = 0 Then
            Err.Raise vbObjectError + 2101, "modApply.ApplyDisplays", _
                "255자 초과 값만 3개 이상이어서 적용할 수 없습니다. 기존 필터를 유지합니다."
        End If
        ' 제외 모드에서 탈락은 사용자가 고르지 않은 행을 숨긴다. "<>" 스칼라는 값 강제변환이라 대안 없음(P10/P15).
        If bNoDrop And nLong > 0 Then
            Err.Raise vbObjectError + 2102, "modApply.ApplyDisplays", _
                "제외 후 남길 값 중 255자를 넘는 값이 있어 정확히 적용할 수 없습니다. 기존 필터를 유지합니다."
        End If
        ' "<>" 스칼라와 나눠 걸기는 대안이 못 된다(P10, 필드당 조건 배열 하나).
        If n > MAX_ITEMS Then
            Err.Raise vbObjectError + 2103, "modApply.ApplyDisplays", _
                "남길 값이 " & Format$(n, "#,##0") & "개여서 적용할 수 없습니다(Excel 필터 한도 " & _
                Format$(MAX_ITEMS, "#,##0") & "개). 기존 필터를 유지합니다."
        End If
        ReDim arr(0 To n - 1)
        Dim i As Long
        ' 숫자 인덱스 반복 조회는 대규모 Collection에서 급격히 느려진다.
        For Each vKey In shortItems
            ' 배열 항목도 앞 글자 < > 는 1004, = 는 등호 연산자로 소비된다(P19, 항목 수 무관).
            ' "="를 하나 더 붙이면 모든 항목 수에서 리터럴로 매칭된다.
            Select Case Left$(vKey, 1)
                Case "=", "<", ">": arr(i) = "=" & vKey
                Case Else: arr(i) = vKey
            End Select
            i = i + 1
        Next vKey
        If bIncludeBlanks Then arr(n - 1) = "="
        ' 2항목 이하 배열은 패턴(Criteria1/2)으로 해석되고 3항목 이상은 리터럴 값 목록이다(P15d).
        ' shortcut: 이스케이프로 255자를 넘는 항목은 미실측, 그런 값이 보고되면 등호 경로로 보낸다.
        If n <= 2 Then
            For i = 0 To n - 1
                arr(i) = EscapeWildcards(CStr(arr(i)))
            Next i
        End If

        If Not bStack Then ResetFilters rngFilterArea
        rngFilterArea.AutoFilter Field:=lField, Criteria1:=arr, Operator:=xlFilterValues
        result("Mode") = "array"
        result("Applied") = n
        If nLong > 0 Then
            result("DroppedLong") = Utilities.ToArray(longItems)
            Log "ApplyDisplays: 255자 초과 항목 " & nLong & "건 탈락", lvlWarning
        End If
    End If

    Set ApplyDisplays = result
End Function

' 목록 순서 정렬 (AutoFilterTest P18 실측, 계약 docs/contracts/row_order.md):
'  - 필터 중 정렬은 가시행끼리만 자리를 바꾸고 숨김행/필터는 그대로 둔다 -> 순번은 가시 셀에만 필요
'  - 필터 범위에 배열을 한 번에 쓰면 숨김 셀을 건너뛰고 가시 Area마다 첫 원소부터 다시 채운다
'    -> 보조 순번열에 가시 Area별 조각 쓰기 + 네이티브 정렬 1회 (CustomOrder는 콤마 분해/등록 한도로 기각)
'  - 표 오른쪽 인접 셀에 쓰면 표가 자동 확장되고, 표 밖 열을 키로 한 정렬은 1004로 거부된다.
'    표는 lo.Resize로 빈 오른쪽 열을 잠시 편입했다 되돌린다(실 fixture 91k: 8ms, ListColumns.Add/Delete는
'    86ms). 오른쪽 열이 차 있으면 셀을 밀어내는 ListColumns.Add/Delete로 대체한다.

' 되돌리기(Ctrl+Z)는 원래 자리를 키로 보이는 행을 다시 정렬한다(실측: 숨은 행을 포함한 값, 수식, 색, 숨김이 전과 같다).
' @desc 필터 영역/본문/자산/키 순번 받아 가시행을 순번대로 정렬 후 안내문 반환, 성공 시 빈 문자열
Public Function SortVisibleByRank(ByVal rngFilterArea As Range, ByVal rngBody As Range, _
                                  ByVal asset As clsColAsset, ByVal keyRank As Object) As String
    If Not asset.HasRendered Then mHasSortUndo = False: Exit Function
    ' 표의 특정 칸, 다른 행, 같은 행이라도 표 밖의 칸을 가리키는 수식은 정렬 뒤 다른 행의 값을 읽고 되돌릴 수도 없다(실측). 표 밖 수식은 보지 않는다.
    If Not SortSafeFormulas(Intersect(rngFilterArea, rngBody.EntireRow)) Then
        SortVisibleByRank = "정렬하면 값이 달라질 수 있는 수식이 표에 있어 목록 순서로 정렬하지 않았습니다."
        Exit Function
    End If
    ' 순번 뒤에 원래 자리를 붙여 행마다 키가 다르다: 정렬 뒤 보조열을 읽으면 행마다 원래 자리가 나온다
    Dim n As Long, m As Double, keys() As Variant, i As Long, k As String, rank As Double, after As Variant
    n = rngBody.Rows.Count
    m = n + 1
    ReDim keys(1 To n)
    For i = 1 To n
        k = asset.RowKey(i)
        If keyRank.exists(k) Then rank = keyRank(k) Else rank = UNRANKED
        keys(i) = rank * m + i
    Next i
    SortVisibleByRank = SortByHelper(rngFilterArea, rngBody, keys, after)
    ' 거절되면 표가 그대로다 - 앞의 순서 맞춤은 계속 되돌릴 수 있게 둔다
    If Len(SortVisibleByRank) > 0 Then Exit Function
    mHasSortUndo = False
    If n = 1 Then Exit Function
    ReDim mSortOrig(1 To n)
    For i = 1 To n
        If Not IsEmpty(after(i, 1)) Then mSortOrig(i) = after(i, 1) - Int(after(i, 1) / m) * m
    Next i
    Set mSortWs = rngBody.Worksheet
    mSortArea = rngFilterArea.Address
    mSortBody = rngBody.Address
    mSortAfter = rngBody.Value2
    mHasSortUndo = True
End Function

' @desc 마지막 행 순서 맞춤을 원래 순서로 되돌림 (OnUndo 콜백)
Public Sub UndoRowOrder()
    Dim sMsg As String
    If UndoRowOrderCore(sMsg) Then
        modReport.ShowStatusBar sMsg
    ElseIf Len(sMsg) > 0 Then
        AutoCloseMsgAPI.AutoCloseMsgBox_Popup sMsg, 3
    End If
End Sub

' 보이는 행이 그때와 다르면 기억한 자리가 다른 행이다 - 엉뚱한 순서로 섞지 않는다
' @desc 마지막 행 순서 맞춤을 되돌리고 성공 여부 반환, 표가 바뀌었으면 되돌리지 않고 False 반환
Public Function UndoRowOrderCore(ByRef sMsg As String) As Boolean
    Dim prevKey As XlEnableCancelKey, area As Range, body As Range, vis() As Boolean, cur As Variant, i As Long
    If Not mHasSortUndo Then Exit Function
    mHasSortUndo = False
    prevKey = Application.EnableCancelKey
    Application.EnableCancelKey = xlDisabled
    On Error GoTo Fail
    Set area = mSortWs.Range(mSortArea)
    Set body = mSortWs.Range(mSortBody)
    sMsg = "행 순서 맞춤 뒤에 표가 바뀌어 되돌리지 않았습니다."
    ' 표나 필터 범위의 크기가 바뀌었는데 기억한 주소로 되돌리면 표가 줄어든다
    If LiveArea(area, body) <> mSortArea Then GoTo Done
    VisibleRowMask area, body, vis
    cur = body.Value2
    For i = 1 To UBound(mSortOrig)
        If vis(i) = IsEmpty(mSortOrig(i)) Then GoTo Done
        If CStr(cur(i, 1)) <> CStr(mSortAfter(i, 1)) Then GoTo Done
    Next i
    Utilities.OptimizedMode True
    If Len(SortByHelper(area, body, mSortOrig, cur)) > 0 Then
        sMsg = "행 순서 맞춤을 되돌리지 못했습니다."
    Else
        sMsg = "행 순서 맞춤을 취소했습니다."
        UndoRowOrderCore = True
    End If
Done:
    On Error Resume Next
    Utilities.OptimizedMode False
    On Error GoTo 0
    Application.EnableCancelKey = prevKey
    Exit Function
Fail:
    sMsg = "행 순서 맞춤을 되돌리지 못했습니다: " & Err.Description
    Resume Done
End Function

' 대상의 지금 주소: 표는 표 전체, 본문에 걸친 자동 필터 범위는 그 범위, 아니면 기억한 주소 그대로
Private Function LiveArea(ByVal area As Range, ByVal body As Range) As String
    Dim ws As Worksheet
    Set ws = body.Worksheet
    LiveArea = area.Address
    If Not body.Cells(1).ListObject Is Nothing Then
        LiveArea = body.Cells(1).ListObject.Range.Address
    ElseIf ws.AutoFilterMode Then
        If Not Intersect(ws.AutoFilter.Range, body) Is Nothing Then LiveArea = ws.AutoFilter.Range.Address
    End If
End Function

' keys(본문 행 번호)를 보이는 행의 보조열에 쓰고 그 열로 정렬한다. after: 정렬 뒤 보조열(숨은 행은 빈 칸)
Private Function SortByHelper(ByVal rngFilterArea As Range, ByVal rngBody As Range, _
                              ByRef keys() As Variant, ByRef after As Variant) As String
    Dim ws As Worksheet, lo As ListObject, lc As ListColumn
    Dim helperCol As Long, owned As Boolean, nCols As Long, rightEmpty As Boolean, resized As Boolean
    Dim errNum As Long, errDesc As String, bodyHelper As Range
    Set ws = rngFilterArea.Parent
    Set lo = rngFilterArea.ListObject
    On Error GoTo Fail
    nCols = rngFilterArea.Columns.Count
    helperCol = rngFilterArea.Column + nCols
    ' 사용자 데이터를 덮어쓰지 않도록 빈 열일 때만 바로 오른쪽 열을 보조열로 쓴다
    If helperCol <= ws.Columns.Count Then
        rightEmpty = (Application.WorksheetFunction.CountA(rngFilterArea.Columns(nCols).Offset(0, 1)) = 0)
    End If
    If lo Is Nothing Then
        If Not rightEmpty Then
            SortByHelper = "필터 범위 바로 오른쪽 열이 비어 있지 않아 목록 순서로 정렬하지 못했습니다."
            Exit Function
        End If
    ElseIf rightEmpty Then
        lo.Resize rngFilterArea.Resize(, nCols + 1)
        resized = True
    Else
        Set lc = lo.ListColumns.Add
        helperCol = lc.Range.Column
    End If
    owned = True

    Set bodyHelper = ws.Range(ws.Cells(rngBody.Row, helperCol), ws.Cells(rngBody.Row + rngBody.Rows.Count - 1, helperCol))
    ' 보이는 행마다 순번이 들어가야 정렬한다 - 빠진 행이 있으면 정렬하지 않는다(되거나 안 되거나)
    If Application.WorksheetFunction.CountA(bodyHelper) <> WriteVisible(rngFilterArea, rngBody, bodyHelper, keys) Then
        SortByHelper = "보조 열에 순번을 쓰지 못해 목록 순서로 정렬하지 못했습니다."
        GoTo Cleanup
    End If
    If lo Is Nothing Then
        ' 생략한 인수는 시트에 기억된 마지막 정렬 설정을 따른다 - 좌우 정렬이 남아 있으면 행이 정렬되지 않는다(실측)
        rngFilterArea.Resize(, rngFilterArea.Columns.Count + 1).Sort _
            Key1:=ws.Cells(rngFilterArea.Row, helperCol), Order1:=xlAscending, Header:=xlYes, _
            OrderCustom:=1, MatchCase:=False, Orientation:=xlTopToBottom
    Else
        With lo.Sort
            .SortFields.Clear
            .SortFields.Add Key:=bodyHelper, SortOn:=xlSortOnValues, Order:=xlAscending
            .Header = xlYes
            .Apply
            .SortFields.Clear
        End With
    End If
    after = bodyHelper.Value2
    GoTo Cleanup
Fail:
    errNum = Err.Number
    errDesc = Err.Description
    Resume Cleanup
Cleanup:
    On Error Resume Next
    If owned Then
        If lc Is Nothing Then
            If resized Then lo.Resize rngFilterArea
            ws.Range(ws.Cells(rngFilterArea.Row, helperCol), _
                     ws.Cells(rngFilterArea.Row + rngFilterArea.Rows.Count - 1, helperCol)).ClearContents
        Else
            lc.Delete
        End If
    End If
    On Error GoTo 0
    If errNum = 18 Then Err.Raise 18          ' Esc 중단은 RunFilter가 보고한다
    If errNum <> 0 Then
        SortByHelper = "목록 순서로 정렬하지 못했습니다(오류 " & errNum & ": " & errDesc & ")."
        Log "SortByHelper: " & SortByHelper, lvlWarning
    End If
End Function

' 같은 행에서 정렬되는 범위 안의 칸만 참조하는 수식은 행과 함께 옮겨져 값이 유지된다(실측: 같은 행 계산, 열 전체를 찾는
' VLOOKUP/SUMIF, 표의 [@열], 다른 시트의 같은 행). 같은 시트에서 범위 밖 열의 같은 행(=G2)은 정렬 뒤 다른 행을 읽는다(실측).
' R1C1 표기에서는 다른 행이나 고정된 행을 가리킬 때만 R 뒤에 대괄호나 숫자가 붙으므로 수식을 해석하지 않고 글자로 가린다.
' 같은 행 참조(RC, RC[n], RCn)는 가리키는 열이 범위 안인지 본다.
' 열마다 수식 하나만 읽고 나머지는 ColumnDifferences로 같은 수식인지 본다(필터로 숨은 행의 다른 수식도 잡는다 - 실측).
' 수식이 많은 표에서 SpecialCells(수식)는 느리다(10만 행 x 수식 5열에 690ms) - 첫 칸이 값인 열에만 쓴다(수식이 없으면 1ms).
' 한 열에 서로 다른 수식이 섞여 있으면 따져 보지 않고 거절한다.
' 다른 시트의 고정 범위나 고정 칸($A$1)을 가리키는 수식은 안전해도 거절된다(참조마다 시트와 행을 따져야 해서 받지 않는다).
' @desc 본문 범위 받아 정렬해도 값이 유지되는 수식뿐인지 반환, 가려낼 수 없으면 False 반환
Public Function SortSafeFormulas(ByVal body As Range) As Boolean
    Dim col As Range, first As Range, part As Range, diff As Range
    If body Is Nothing Then SortSafeFormulas = True: Exit Function
    ' 한 행은 자리를 바꿀 상대가 없다
    If body.Rows.Count = 1 Then SortSafeFormulas = True: Exit Function
    ' 보호된 시트는 SpecialCells가 수식이 있어도 1004다 - 가려낼 수 없으므로 수식이 있으면 거절
    If body.Worksheet.ProtectContents Then SortSafeFormulas = Not Utilities.AnyFormula(body): Exit Function
    For Each col In body.Columns
        Set first = col.Cells(1)
        If Not CBool(first.HasFormula) Then
            ' 첫 칸이 값인 열: 아래에 수식이 있으면 그 첫 수식을 기준으로 삼는다
            Set part = Nothing
            On Error Resume Next
            Set part = col.SpecialCells(xlCellTypeFormulas)
            On Error GoTo 0
            If part Is Nothing Then Set first = Nothing Else Set first = part.Areas(1).Cells(1)
        End If
        If Not first Is Nothing Then
            If Not RowSafe(first.FormulaR1C1, first.Column, body.Column, body.Column + body.Columns.Count - 1, _
                           body.Worksheet.Name) Then Exit Function
            Set diff = Nothing
            On Error Resume Next
            Set diff = col.ColumnDifferences(first)     ' 다른 칸이 없으면 1004
            On Error GoTo 0
            ' 값 칸은 달라도 된다. 기준 수식과 다른 수식 칸이 있으면 거절
            If Not diff Is Nothing Then
                ' shortcut: 다른 칸 조각이 SAFE_MAX_AREAS개를 넘는 열은 따져 보지 않고 거절한다, 그런 표에서 정렬이 필요해지면 조각별 확인으로 올린다
                If diff.Areas.Count > SAFE_MAX_AREAS Then Exit Function
                If Utilities.AnyFormula(diff) Then Exit Function
            End If
        End If
    Next col
    SortSafeFormulas = True
End Function

' ROW()로 행 번호를 계산해 다른 행을 읽는 수식(=INDEX(C:C,ROW()-1))은 글자로 구분되지 않아 ROW( 자체를 막는다.
' 연번 수식 =ROW()-1도 함께 막힌다(사용자 결정). 상대 참조로 정의한 이름은 글자에 이름만 보여 놓친다.
' 같은 행 참조는 lCol(수식 칸의 열) 기준으로 열을 셈해 lFirst..lLast 밖이면 거절한다. ! 바로 뒤(다른 시트)는 받는다.
' 자기 시트 이름이 붙은 같은 행 참조(=Sheet1!B2)는 정렬해도 주소가 그대로라 다른 행을 읽는다(실측: 8행 중 5행) - 거절한다.
' 이름이 sSheet로 끝나는 다른 시트도 함께 거절된다.
' 이름이나 글자의 일부인지 가려낼 수 없으면(앞뒤에 글자가 붙음) 거절 쪽으로 둔다 - 안전한 수식을 거절하는 편이 낫다.
Private Function RowSafe(ByVal sR1C1 As String, ByVal lCol As Long, ByVal lFirst As Long, ByVal lLast As Long, _
                         ByVal sSheet As String) As Boolean
    Dim i As Long, j As Long, k As Long, c As Long, sPrev As String, sNum As String, sHead As String, sQuoted As String
    sQuoted = "'" & Replace(sSheet, "'", "''") & "'"
    If sR1C1 Like "*R[[]*" Then Exit Function
    If sR1C1 Like "*R#*" Then Exit Function
    If InStr(1, sR1C1, "OFFSET(", vbTextCompare) > 0 Then Exit Function
    If InStr(1, sR1C1, "INDIRECT(", vbTextCompare) > 0 Then Exit Function
    If InStr(1, sR1C1, "ROW(", vbTextCompare) > 0 Then Exit Function
    i = InStr(1, sR1C1, "RC", vbBinaryCompare)
    Do While i > 0
        If i > 1 Then sPrev = Mid$(sR1C1, i - 1, 1) Else sPrev = ""
        ' 영문자나 숫자 뒤의 RC는 함수 이름의 일부다(SEARCH)
        If sPrev = "!" Then
            sHead = Left$(sR1C1, i - 2)
            If StrComp(Right$(sHead, Len(sSheet)), sSheet, vbTextCompare) = 0 Then Exit Function
            If StrComp(Right$(sHead, Len(sQuoted)), sQuoted, vbTextCompare) = 0 Then Exit Function
        ElseIf Not sPrev Like "[A-Za-z0-9_.]" Then
            j = i + 2
            If Mid$(sR1C1, j, 1) = "[" Then
                k = InStr(j, sR1C1, "]")
                If k = 0 Then Exit Function
                sNum = Mid$(sR1C1, j + 1, k - j - 1)
                If Len(sNum) = 0 Or Len(sNum) > 6 Or sNum Like "*[!0-9-]*" Then Exit Function
                c = lCol + CLng(sNum)
                j = k + 1
            ElseIf Mid$(sR1C1, j, 1) Like "#" Then
                k = j
                Do While Mid$(sR1C1, j, 1) Like "#"
                    j = j + 1
                Loop
                If j - k > 5 Then Exit Function
                c = CLng(Mid$(sR1C1, k, j - k))
            Else
                c = lCol
            End If
            If Mid$(sR1C1, j, 1) Like "[A-Za-z0-9_.(]" Then Exit Function
            If c < lFirst Or c > lLast Then Exit Function
        End If
        i = InStr(i + 2, sR1C1, "RC", vbBinaryCompare)
    Loop
    RowSafe = True
End Function

' 이어진 보이는 행마다 그 행들의 키 조각만 쓰고 쓴 행 수를 돌려준다. 보이는 행은 보조열이 아니라 필터 범위로 정한다
' (숨긴 오른쪽 열을 보조열로 쓰면 그 열에는 보이는 셀이 없다).
Private Function WriteVisible(ByVal rngFilterArea As Range, ByVal rngBody As Range, _
                              ByVal bodyHelper As Range, ByRef keys() As Variant) As Long
    Dim vis() As Boolean, sl() As Variant, i As Long, j As Long, k As Long
    VisibleRowMask rngFilterArea, rngBody, vis
    i = 1
    Do While i <= UBound(vis)
        If vis(i) Then
            j = i
            Do While j < UBound(vis)
                If Not vis(j + 1) Then Exit Do
                j = j + 1
            Loop
            ReDim sl(1 To j - i + 1, 1 To 1)
            For k = i To j
                sl(k - i + 1, 1) = keys(k)
            Next k
            bodyHelper.Cells(i, 1).Resize(j - i + 1).Value2 = sl
            WriteVisible = WriteVisible + j - i + 1
            i = j + 1
        Else
            i = i + 1
        End If
    Loop
End Function

' @desc 영역의 모든 필터 조건을 해제함(Reset 모드)
Public Sub ResetFilters(ByVal rngFilterArea As Range)
    On Error Resume Next
    If Not rngFilterArea.ListObject Is Nothing Then
        rngFilterArea.ListObject.AutoFilter.ShowAllData
    Else
        rngFilterArea.Parent.ShowAllData
    End If
    On Error GoTo 0
End Sub

' 숨긴 열의 셀은 보이는 셀로 잡히지 않는다 - 숨기지 않은 첫 열의 번호, 없으면 0
Private Function VisibleColumn(ByVal rngFilterArea As Range) As Long
    Dim c As Long
    For c = 1 To rngFilterArea.Columns.Count
        If Not rngFilterArea.Columns(c).EntireColumn.Hidden Then VisibleColumn = c: Exit Function
    Next c
End Function

' 행마다 셀을 읽지 않고 보이는 조각마다 표시한다(10만 행, 조각 50,000개에 약 125 ms - 실측)
' @desc 본문 행별 보임 여부를 배열에 채움
Public Sub VisibleRowMask(ByVal rngFilterArea As Range, ByVal rngBody As Range, _
                          ByRef visible() As Boolean)
    Dim c As Long, n As Long, col As Range, vis As Range, ar As Range, i As Long, off As Long
    n = rngBody.Rows.Count
    ReDim visible(1 To n)
    c = VisibleColumn(rngFilterArea)
    If n > 1 And c > 0 Then
        c = rngFilterArea.Columns(c).Column
        Set col = rngBody.Worksheet.Range(rngBody.Worksheet.Cells(rngBody.Row, c), _
                                          rngBody.Worksheet.Cells(rngBody.Row + n - 1, c))
        On Error Resume Next
        Set vis = col.SpecialCells(xlCellTypeVisible)
        On Error GoTo 0
        ' 보이는 행이 하나도 없으면 1004다(모두 숨김)
        If vis Is Nothing And Not rngBody.Worksheet.ProtectContents Then Exit Sub
    End If
    ' 한 셀의 SpecialCells는 시트 전체로 넓어지고, 열이 모두 숨으면 보이는 셀이 없고, 보호된 시트는 SpecialCells가 1004다
    ' - 행의 숨김을 하나씩 읽는다(드물다)
    If vis Is Nothing Then
        For i = 1 To n
            visible(i) = Not rngBody.Rows(i).EntireRow.Hidden
        Next i
        Exit Sub
    End If
    For Each ar In vis.Areas
        off = ar.Row - rngBody.Row
        For i = 1 To ar.Rows.Count
            visible(off + i) = True
        Next i
    Next ar
End Sub

' @desc 필터 영역의 가시 데이터 행수 반환, 전부 숨김이면 0, 열이 모두 숨김이면 -1 반환
Public Function CountVisibleRows(ByVal rngFilterArea As Range) As Long
    Dim body As Range, c As Long
    c = VisibleColumn(rngFilterArea)
    If c = 0 Then
        CountVisibleRows = -1
        Exit Function
    End If
    On Error GoTo Fail
    ' 헤더 1행 제외한 본문
    Set body = rngFilterArea.Parent.Range( _
        rngFilterArea.Cells(2, c), _
        rngFilterArea.Cells(rngFilterArea.Rows.Count, c))
    Dim lo As ListObject
    Set lo = rngFilterArea.ListObject
    If Not lo Is Nothing Then
        If lo.ShowTotals Then Set body = Application.Intersect(body, lo.DataBodyRange)
    End If
    ' 본문이 한 셀이면 SpecialCells가 범위를 확장하므로 본문과 다시 교차한다.
    ' 교차는 보이는 조각 수의 제곱에 가깝게 느려(10만 행, 조각 50,000개에 약 2초 - 실측) 한 셀일 때만 한다.
    If body.Cells.Count = 1 Then
        CountVisibleRows = Application.Intersect(body, body.SpecialCells(xlCellTypeVisible)).Count
    Else
        CountVisibleRows = body.SpecialCells(xlCellTypeVisible).Count
    End If
    Exit Function
Fail:
    ' SpecialCells는 가시 셀 0개에서 오류를 낸다
    CountVisibleRows = 0
End Function

Private Function LiteralCriterion(ByVal text As String) As String
    LiteralCriterion = "=" & EscapeWildcards(text)
End Function

' 패턴 criteria는 * ? 가 있으면 와일드카드로 해석된다(P15). 패턴일 때만 ~ * ? 를 모두
' 이스케이프하고, 와일드카드가 없으면 ~ 도 리터럴이라 그대로 둔다(P15c: "a~~b"는 0건).
Private Function EscapeWildcards(ByVal text As String) As String
    If InStr(text, "*") = 0 Then
        If InStr(text, "?") = 0 Then
            EscapeWildcards = text
            Exit Function
        End If
    End If
    text = Replace(text, "~", "~~")
    text = Replace(text, "*", "~*")
    EscapeWildcards = Replace(text, "?", "~?")
End Function
