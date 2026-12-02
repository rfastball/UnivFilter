Attribute VB_Name = "modApply"
' SPDX-License-Identifier: MIT
' Copyright (c) 2026 JM - see LICENSE
' @desc 표시 키 집합의 AutoFilter 적용 담당
' @depends clsSet, clsColAsset, modLogger, Utilities
Option Explicit

' 실측 근거 (AutoFilterTest gap-probe-findings.md):
'  - xlFilterValues 배열이 단일 Tier (날짜/회계 접힌형/분수 전부 소화, P2/P5/P6)
'  - 배열 항목 255자 초과는 조용히 0건(P1) -> 등호 스칼라(<=2건) 또는 탈락 기록
'  - 빈칸 포함은 배열 항목 "=" (P3)
'  - 등호 스칼라와 2항목 이하 배열은 * ? 를 와일드카드로 해석 -> 리터럴화 필수,
'    3항목 이상 배열은 리터럴 값 목록이라 이스케이프하면 오히려 0건 (P15/P15c/P15d)

Private Const MAX_ITEM_LEN As Long = 255
Private Const NOMATCH_SENTINEL As String = "###UF_NOMATCH###"
Private Const UNRANKED As Long = 2147483647   ' 순번 없는 가시행(겹침 필터 등)은 맨 뒤

' bNoDrop: 배열 경로에서 255자 초과 항목이 탈락하면 적용 전에 거부(제외 모드 전용)
' @desc 표시 키 집합 적용해 결과(모드/적용수/탈락) 딕셔너리 반환, 키 없으면 무적용 반환
Public Function ApplyDisplays(ByVal rngFilterArea As Range, ByVal lField As Long, _
                              ByVal displaySet As clsSet, ByVal bIncludeBlanks As Boolean, _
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
    For Each vKey In displaySet.KeysArray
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
            result("DroppedLong") = ToArray(longItems)
            Log "ApplyDisplays: 255자 초과 항목 " & nLong & "건 탈락", lvlWarning
        End If
    End If

    Set ApplyDisplays = result
End Function

' 붙여넣은 순서 정렬 (AutoFilterTest P18 실측):
'  - 필터 중 정렬은 가시행끼리만 자리를 바꾸고 숨김행/필터는 그대로 둔다 -> 순번은 가시 셀에만 필요
'  - 필터 범위에 배열을 한 번에 쓰면 숨김 셀을 건너뛰고 가시 Area마다 첫 원소부터 다시 채운다
'    -> 보조 순번열에 가시 Area별 조각 쓰기 + 네이티브 정렬 1회 (CustomOrder는 콤마 분해/등록 한도로 기각)
'  - 표 오른쪽 인접 셀에 쓰면 표가 자동 확장되고, 표 밖 열을 키로 한 정렬은 1004로 거부된다.
'    표는 lo.Resize로 빈 오른쪽 열을 잠시 편입했다 되돌린다(실 fixture 91k: 8ms, ListColumns.Add/Delete는
'    86ms). 오른쪽 열이 차 있으면 셀을 밀어내는 ListColumns.Add/Delete로 대체한다.

' @desc 필터 영역/본문/자산/키 순번 받아 가시행을 순번대로 정렬 후 안내문 반환, 성공 시 빈 문자열
Public Function SortVisibleByRank(ByVal rngFilterArea As Range, ByVal rngBody As Range, _
                                  ByVal asset As clsColAsset, ByVal keyRank As Object) As String
    If Not asset.HasRendered Then Exit Function
    ' 표의 특정 칸이나 다른 행을 가리키는 수식은 정렬 뒤 다른 행의 값을 읽고 되돌릴 수도 없다(실측).
    ' 안전한 수식만 가려내려면 수식을 해석해야 하므로 본문에 수식이 있으면 정렬하지 않는다. 표 밖 수식은 보지 않는다.
    If Utilities.AnyFormula(Intersect(rngFilterArea, rngBody.EntireRow)) Then
        SortVisibleByRank = "표에 수식이 있어 붙여넣은 순서로 정렬하지 않았습니다."
        Exit Function
    End If
    Dim ws As Worksheet, lo As ListObject, lc As ListColumn
    Dim helperCol As Long, owned As Boolean, nCols As Long, rightEmpty As Boolean, resized As Boolean
    Dim errNum As Long, errDesc As String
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
            SortVisibleByRank = "필터 범위 바로 오른쪽 열이 비어 있지 않아 붙여넣은 순서로 정렬하지 못했습니다."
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

    WriteVisibleRanks ws.Range(ws.Cells(rngBody.Row, helperCol), _
                               ws.Cells(rngBody.Row + rngBody.Rows.Count - 1, helperCol)), _
                      asset, keyRank
    If lo Is Nothing Then
        ' 생략한 인수는 시트에 기억된 마지막 정렬 설정을 따른다 - 좌우 정렬이 남아 있으면 행이 정렬되지 않는다(실측)
        rngFilterArea.Resize(, rngFilterArea.Columns.Count + 1).Sort _
            Key1:=ws.Cells(rngFilterArea.Row, helperCol), Order1:=xlAscending, Header:=xlYes, _
            OrderCustom:=1, MatchCase:=False, Orientation:=xlTopToBottom
    Else
        With lo.Sort
            .SortFields.Clear
            .SortFields.Add Key:=ws.Range(ws.Cells(rngBody.Row, helperCol), _
                                          ws.Cells(rngBody.Row + rngBody.Rows.Count - 1, helperCol)), _
                            SortOn:=xlSortOnValues, Order:=xlAscending
            .Header = xlYes
            .Apply
            .SortFields.Clear
        End With
    End If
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
        SortVisibleByRank = "붙여넣은 순서로 정렬하지 못했습니다(오류 " & errNum & ": " & errDesc & ")."
        Log "SortVisibleByRank: " & SortVisibleByRank, lvlWarning
    End If
End Function

' 가시 Area마다 그 행들의 순번 조각만 쓴다. 단일 셀 SpecialCells는 시트 전체로 확장되므로 따로 처리.
Private Sub WriteVisibleRanks(ByVal bodyHelper As Range, ByVal asset As clsColAsset, _
                              ByVal keyRank As Object)
    Dim vis As Range, ar As Range, sl() As Variant, i As Long, off As Long, k As String
    If bodyHelper.Cells.Count = 1 Then
        If bodyHelper.EntireRow.Hidden Then Exit Sub
        Set vis = bodyHelper
    Else
        On Error Resume Next
        Set vis = bodyHelper.SpecialCells(xlCellTypeVisible)
        On Error GoTo 0
        If vis Is Nothing Then Exit Sub
    End If
    For Each ar In vis.Areas
        off = ar.Row - bodyHelper.Row
        ReDim sl(1 To ar.Rows.Count, 1 To 1)
        For i = 1 To ar.Rows.Count
            k = asset.RowKey(off + i)
            If keyRank.exists(k) Then sl(i, 1) = keyRank(k) Else sl(i, 1) = UNRANKED
        Next i
        ar.Value2 = sl
    Next ar
End Sub

' @desc 매칭 0건 상태를 전체 숨김으로 적용함(포함 모드 폼 경로 전용)
Public Sub ApplyHideAll(ByVal rngFilterArea As Range, ByVal lField As Long, _
                        ByVal bStack As Boolean)
    If Not bStack Then ResetFilters rngFilterArea
    rngFilterArea.AutoFilter Field:=lField, Criteria1:="=" & NOMATCH_SENTINEL
End Sub

' @desc 지정 필드의 필터만 해제함(제외 0건의 no-op 경로)
Public Sub ClearField(ByVal rngFilterArea As Range, ByVal lField As Long)
    On Error Resume Next
    rngFilterArea.AutoFilter Field:=lField
    On Error GoTo 0
End Sub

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

' @desc 필터 영역의 가시 데이터 행수 반환, 전부 숨김이면 0, 열이 모두 숨김이면 -1 반환
Public Function CountVisibleRows(ByVal rngFilterArea As Range) As Long
    Dim body As Range, c As Long
    ' 숨긴 열의 셀은 보이는 셀로 잡히지 않는다 - 숨기지 않은 첫 열로 센다
    For c = 1 To rngFilterArea.Columns.Count
        If Not rngFilterArea.Columns(c).EntireColumn.Hidden Then Exit For
    Next c
    If c > rngFilterArea.Columns.Count Then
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
    CountVisibleRows = Application.Intersect(body, body.SpecialCells(xlCellTypeVisible)).Count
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

Private Function ToArray(ByVal col As Collection) As Variant
    Dim arr() As Variant
    ReDim arr(0 To col.Count - 1)
    Dim i As Long
    For i = 1 To col.Count
        arr(i - 1) = col(i)
    Next i
    ToArray = arr
End Function
