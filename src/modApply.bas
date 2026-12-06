Attribute VB_Name = "modApply"
' SPDX-License-Identifier: MIT
' Copyright (c) 2026 JM - see LICENSE
' @desc 표시 키 집합의 AutoFilter 적용과 보이는 행 판정 담당
' @depends modLogger, Utilities
Option Explicit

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
