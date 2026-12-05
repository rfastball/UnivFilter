Attribute VB_Name = "modCopySource"
' SPDX-License-Identifier: MIT
' Copyright (c) 2026 JM - see LICENSE
' @desc 엑셀 복사 원본 범위 해석과 복사 상태 복원 담당
' @depends ClipboardAPI
Option Explicit

' 보이는 행 붙여넣기, 열 맞춤, 자동 필터 켜기, 행 거르기 키가 함께 쓴다.

' 원본을 알면 텍스트를 보지 않고 원본의 보이는 행 x 열과 실제 값을 쓴다. Excel 텍스트는 그 원본으로 만든 사본인데
' 수동 숨김 행으로 시작하면 빈 줄이 붙고 수동 숨김 열로 시작하면 한 줄로 뭉친다
' (docs/tasks/2026-12-01_multiarea_copy_probe.md 3차, 5차). 끝은 Excel 텍스트처럼 사용 범위 끝에서 자른다(열/행 전체 선택).
' @desc 복사 원본 범위 받아 보이는 행 x 열의 값 격자 채우고 성공 여부 반환, 원본 없으면 False 반환
Public Function SourceGrid(ByVal src As Range, ByRef nR As Long, ByRef nC As Long, ByRef grid As Variant) As Boolean
    If src Is Nothing Then Exit Function

    Dim used As Range, lastR As Long, lastC As Long
    Set used = src.Worksheet.UsedRange
    lastR = Application.Min(src.Row + src.Rows.Count - 1, used.Row + used.Rows.Count - 1)
    lastC = Application.Min(src.Column + src.Columns.Count - 1, used.Column + used.Columns.Count - 1)
    If lastR < src.Row Or lastC < src.Column Then Exit Function
    Set src = src.Resize(lastR - src.Row + 1, lastC - src.Column + 1)

    Dim rIdx() As Long, cIdx() As Long
    nR = VisibleIndexes(src, True, rIdx)
    nC = VisibleIndexes(src, False, cIdx)
    If nR = 0 Or nC = 0 Then Exit Function

    Dim v As Variant, g() As Variant, i As Long, j As Long
    v = src.Value2
    ReDim g(1 To nR, 1 To nC)
    If IsArray(v) Then
        For i = 1 To nR
            For j = 1 To nC
                g(i, j) = v(rIdx(i), cIdx(j))
            Next j
        Next i
    Else
        g(1, 1) = v
    End If
    grid = g
    SourceGrid = True
End Function

' 범위 안 보이는 행(또는 열)의 상대 인덱스를 채우고 개수를 돌려준다
Private Function VisibleIndexes(ByVal rng As Range, ByVal isRow As Boolean, ByRef idx() As Long) As Long
    Dim n As Long, i As Long, isHidden As Boolean, total As Long
    If isRow Then total = rng.Rows.Count Else total = rng.Columns.Count
    ReDim idx(1 To total)
    For i = 1 To total
        If isRow Then isHidden = rng.Rows(i).EntireRow.Hidden Else isHidden = rng.Columns(i).EntireColumn.Hidden
        If Not isHidden Then n = n + 1: idx(n) = i
    Next i
    VisibleIndexes = n
End Function

' 클립보드 Link 형식("Excel\0경로\[통합문서]시트\0R1C1참조\0\0")이 가리키는 원본 범위, 못 찾으면 Nothing
' @desc 클립보드 Link 받아 엑셀 복사 원본 범위 반환, 못 찾으면 Nothing 반환
Public Function LinkSource() As Range
    Dim raw As String, parts() As String, topic As String, lb As Long, rb As Long
    raw = ClipboardAPI.GetClipboardLink()
    If Len(raw) = 0 Then Exit Function
    parts = Split(raw, vbNullChar)
    If UBound(parts) < 2 Then Exit Function
    topic = parts(1)
    lb = InStrRev(topic, "[")
    rb = InStrRev(topic, "]")
    If lb = 0 Or rb < lb Then Exit Function
    ' Link의 이름은 ANSI 왕복형이라(ClipboardAPI.LinkName) 서로 다른 이름이 같아질 수 있다 - 하나로 정해질 때만 쓴다
    Dim wbName As String, wsName As String, wb As Workbook, ws As Worksheet, hit As Worksheet, n As Long
    wbName = Mid$(topic, lb + 1, rb - lb - 1)
    wsName = Mid$(topic, rb + 1)
    For Each wb In Application.Workbooks
        If ClipboardAPI.LinkName(wb.Name) = wbName Then
            For Each ws In wb.Worksheets
                If ClipboardAPI.LinkName(ws.Name) = wsName Then
                    n = n + 1
                    Set hit = ws
                End If
            Next ws
        End If
    Next wb
    If n <> 1 Then Exit Function
    On Error Resume Next
    Set LinkSource = hit.Range(Application.ConvertFormula(parts(2), xlR1C1, xlA1))
    On Error GoTo 0
End Function

' Range 변수는 옮겨진 셀을 따라가며 모양이 바뀐다(실측) - 대상 범위 안의 원본은 옮기기 전에 버린다.
' @desc 복사 원본과 대상 범위 받아 다시 복사할 수 있는 원본 반환, 대상 범위와 겹치면 Nothing 반환
Public Function OutsideSource(ByVal src As Range, ByVal area As Range) As Range
    If src Is Nothing Then Exit Function
    If src.Worksheet Is area.Worksheet Then
        If Not Intersect(src, area) Is Nothing Then Exit Function
    End If
    Set OutsideSource = src
End Function

' 열 옮기기, 필터 켜기와 거르기는 복사 모드와 클립보드를 지운다(P17, P18, K5). 원본을 다시 복사하고,
' 원본을 모르면(다른 프로그램의 텍스트, 대상 범위 안의 원본) 텍스트만 되살린다.
' bRead: 원래 텍스트를 읽었는지. 클립보드 읽기는 경합으로 실패할 수 있어(ClipboardAPI) 읽지 못한 텍스트로는 덮어쓰지 않는다.
' @desc 복사 원본과 모드, 원래 텍스트 받아 복사 상태를 되살림
Public Sub RestoreCopy(ByVal src As Range, ByVal mode As Long, ByVal sClip As String, _
                       Optional ByVal bRead As Boolean = True)
    Dim cur As String, k As Long
    On Error Resume Next
    ' 복사 모드가 남아 있으면 지워지지 않았다 - 텍스트 읽기에 기대지 않는다
    If mode <> 0 Then
        If Application.CutCopyMode = mode Then Exit Sub
    End If
    If Not src Is Nothing Then
        ' 다시 복사한 직후 감시 프로세스와 다투면 텍스트 형식이 없는 채로 남는다(실측) - 읽힐 때까지 세 번까지 복사한다
        For k = 1 To 3
            If mode = xlCut Then src.Cut Else src.Copy
            If ClipboardAPI.TryGetClipboardText(cur, True) Then Exit For
        Next k
        ' 거르기로 숨은 원본 행은 다시 복사하면 빠진다(K6) - 목록이 달라졌으면 텍스트로 되살린다. 견줄 수 없으면 다시 복사한 채로 둔다
        If k > 3 Or Not bRead Then Exit Sub
    Else
        ' 텍스트만 있던 클립보드는 지워지지 않는다(K7) - 읽지 못했으면 그대로 둔다
        If Not bRead Then Exit Sub
        If Not ClipboardAPI.TryGetClipboardText(cur) Then Exit Sub
    End If
    If cur = sClip Then Exit Sub
    If Len(sClip) > 0 Then ClipboardAPI.SetClipboardText sClip
End Sub
