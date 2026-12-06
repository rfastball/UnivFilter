Attribute VB_Name = "modVisiblePaste"
' SPDX-License-Identifier: MIT
' Copyright (c) 2026 JM - see LICENSE
' @desc 클립보드 값을 보이는 행에만 차례로 붙여넣기 담당
' @depends modCopySource, modInputParse, ClipboardAPI, modReport, AutoCloseMsgAPI, Utilities
Option Explicit

' Excel의 여러 행 붙여넣기는 필터/수동 숨김/표 모두 숨은 행을 덮어쓴다
' (docs/tasks/2026-12-01_filtered_paste_probe.md). 활성 셀부터 보이는 행/열에만 값을 쓴다.
' 원본: 같은 Excel의 복사 중이면 Link가 가리키는 원본 셀의 실제 값(Value2), 아니면 클립보드 텍스트.
' 텍스트는 표시 문자열이라 서식 반올림(1.41 -> 1.4)이 섞이므로 엑셀 원본은 실제 값을 쓴다.


' 실행 취소 스냅숏: 대상 셀별 원래 값(수식이면 수식 문자열)과 표시 형식
Private mHasUndo As Boolean
Private mUndoSheet As Worksheet
Private mUndoRows() As Long, mUndoCols() As Long
Private mUndoVal() As Variant, mUndoIsFormula() As Boolean, mUndoFmt() As Variant
' 묶음(보이는 행 묶음 x 열 묶음, WriteBlocks와 같은 순서)별 표시 형식. 칸마다 찍은 묶음은 Null이다
Private mUndoBlkFmt() As Variant
Private mLastRange As Range

' @desc 클립보드 값을 활성 셀부터 보이는 행에만 붙여넣음
Public Sub VisiblePaste()
    Dim sMsg As String, prevKey As XlEnableCancelKey
    prevKey = Application.EnableCancelKey
    ' Esc는 PasteVisible이 오류 18로 받아 되돌린다 - 그 앞뒤의 선택/알림에서는 VBA 중단 대화상자가 뜨지 않게 막는다
    Application.EnableCancelKey = xlDisabled
    If TypeName(Selection) <> "Range" Then
        AutoCloseMsgAPI.AutoCloseMsgBox_Popup "셀을 선택한 뒤 실행해 주세요.", 1
    ElseIf PasteVisible(ActiveCell, ClipboardAPI.GetClipboardText(), sMsg) Then
        mLastRange.Select
        modReport.ShowStatusBar sMsg
        Application.OnUndo "보이는 칸 붙여넣기 취소", Utilities.MacroRef("modVisiblePaste.UndoVisiblePaste")
    ElseIf Len(sMsg) > 0 Then
        AutoCloseMsgAPI.AutoCloseMsgBox_Popup sMsg, 2
    End If
    Application.EnableCancelKey = prevKey
End Sub

' @desc 시작 셀과 클립보드 텍스트 받아 보이는 행에 쓰고 성공 여부 반환, 행 부족/중단 시 False 반환
Public Function PasteVisible(ByVal start As Range, ByVal sClip As String, ByRef sMsg As String) As Boolean
    Dim prevScreen As Boolean, prevCalc As XlCalculation, prevKey As XlEnableCancelKey, saved As Boolean
    prevScreen = Application.ScreenUpdating
    prevCalc = Application.Calculation
    prevKey = Application.EnableCancelKey
    On Error GoTo Fail
    ' Esc/Ctrl+Break를 오류 18로 받는다 - 기본값(VBA 중단 대화상자)은 반쯤 쓴 채 멈추고 "종료"가 스냅숏을 지운다
    Application.EnableCancelKey = xlErrorHandler

    Dim lines As Collection, nR As Long, nC As Long, grid As Variant, exact As Boolean
    Dim src As Range
    If Application.CutCopyMode <> 0 Then Set src = modCopySource.LinkSource()
    exact = modCopySource.SourceGrid(src, nR, nC, grid)
    If Not exact Then
        Set lines = modInputParse.SplitGrid(sClip, True)
        If lines.Count = 0 Then sMsg = "클립보드가 비어 있습니다.": GoTo Done
        nR = lines.Count
        nC = MaxFields(lines)
        grid = TextGrid(lines, nR, nC)
    End If

    Dim ws As Worksheet, rowNos() As Long, colNos() As Long, limit As Long, rest As Long
    Set ws = start.Worksheet
    limit = RowLimit(start)
    If modCopySource.VisibleRowNos(ws, start.Column, start.Row, IIf(limit = 0, ws.Rows.Count, limit), nR, rowNos) < nR Then
        sMsg = "붙여넣을 " & nR & "행이 남은 보이는 행보다 많아 붙여넣지 않았습니다."
        GoTo Done
    End If
    If Not VisibleColRun(ws, start.Column, nC, colNos) Then
        sMsg = "붙여넣을 " & nC & "열이 시트 끝을 넘어 붙여넣지 않았습니다."
        GoTo Done
    End If
    ' 키가 겹친 행이 있으면 거절 없이 한 행씩 밀려 들어간다(D1, D4) - 필터 범위에 남은 보이는 행을 알린다
    If limit > 0 Then rest = VisibleCount(ws, colNos(1), rowNos(nR) + 1, limit)

    Application.ScreenUpdating = False
    SaveUndo ws, rowNos, colNos
    saved = True
    ' 보이는 행 묶음마다 따로 쓰므로 자동 계산이면 묶음 수만큼 재계산이 돈다 - 쓰는 동안만 수동으로 둔다
    Application.Calculation = xlCalculationManual
    WriteBlocks ws, rowNos, colNos, grid, exact
    ' 다 쓴 뒤의 재계산은 끊지 않는다
    Application.EnableCancelKey = xlDisabled
    Application.Calculation = prevCalc
    Application.CutCopyMode = False
    sMsg = "보이는 칸 붙여넣기: " & nR & "행 x " & nC & "열"
    If rest > 0 Then sMsg = sMsg & ", 아래에 보이는 행 " & rest & "개 남음"
    PasteVisible = True
Done:
    Application.ScreenUpdating = prevScreen
    Application.EnableCancelKey = prevKey
    Exit Function
Fail:
    Application.EnableCancelKey = xlDisabled
    ' Esc 중단은 Excel 기본 동작처럼 조용히 되돌린다 - 안내문 없음
    If Err.Number <> 18 Then sMsg = "붙여넣기에 실패해 원래 값으로 되돌렸습니다: " & Err.Description
    ' 처리기 안에서는 On Error가 듣지 않는다 - Resume으로 빠져나와 되돌리기 중 오류를 넘긴다
    Resume Recover
Recover:
    On Error Resume Next
    ' 스냅숏이 다 찍힌 뒤에만 되돌린다 - 찍다 만 스냅숏으로 되돌리면 빈 값이 들어간다
    If saved Then
        RestoreUndo
        mHasUndo = False
    End If
    Application.Calculation = prevCalc
    Application.ScreenUpdating = prevScreen
    Application.EnableCancelKey = prevKey
End Function

' @desc 마지막 보이는 칸 붙여넣기의 대상 셀 값과 표시 형식을 되돌림
Public Sub UndoVisiblePaste()
    Dim prevScreen As Boolean, prevCalc As XlCalculation, prevKey As XlEnableCancelKey, sErr As String
    If Not mHasUndo Then Exit Sub
    mHasUndo = False
    prevScreen = Application.ScreenUpdating
    prevCalc = Application.Calculation
    prevKey = Application.EnableCancelKey
    ' 붙여넣기와 같은 보호: 묶음마다 쓰므로 재계산과 화면 갱신을 멈추고, Esc가 반쯤 되돌린 채 끊지 못하게 한다
    Application.EnableCancelKey = xlDisabled
    On Error GoTo Fail
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    RestoreUndo
Done:
    On Error Resume Next
    Application.Calculation = prevCalc
    Application.ScreenUpdating = prevScreen
    Application.EnableCancelKey = prevKey
    On Error GoTo 0
    If Len(sErr) = 0 Then
        modReport.ShowStatusBar "보이는 칸 붙여넣기를 취소했습니다."
    Else
        AutoCloseMsgAPI.AutoCloseMsgBox_Popup sErr, 3
    End If
    Exit Sub
Fail:
    sErr = "붙여넣기를 되돌리지 못했습니다: " & Err.Description
    Resume Done
End Sub

Private Function MaxFields(ByVal lines As Collection) As Long
    Dim f As Collection
    For Each f In lines
        If f.Count > MaxFields Then MaxFields = f.Count
    Next f
End Function

Private Function TextGrid(ByVal lines As Collection, ByVal nR As Long, ByVal nC As Long) As Variant
    ' Collection 인덱스 접근은 앞에서부터 세므로 For Each로 돈다(2만 행에서 수 초 차이)
    Dim g() As Variant, i As Long, j As Long, f As Collection, fld As Variant
    ReDim g(1 To nR, 1 To nC)
    For Each f In lines
        i = i + 1
        j = 0
        For Each fld In f
            j = j + 1
            g(i, j) = fld
        Next fld
    Next f
    TextGrid = g
End Function

' 필터 범위의 마지막 행: 표 안이면 표 본문 끝, 자동 필터 범위 안이면 그 끝, 아니면 0(시트 끝까지)
Private Function RowLimit(ByVal start As Range) As Long
    Dim ws As Worksheet, lo As ListObject, area As Range
    Set ws = start.Worksheet
    On Error Resume Next
    Set lo = start.ListObject
    On Error GoTo 0
    If Not lo Is Nothing Then
        If lo.DataBodyRange Is Nothing Then Set area = lo.Range Else Set area = lo.DataBodyRange
    ElseIf ws.AutoFilterMode Then
        If Not Application.Intersect(start, ws.AutoFilter.Range) Is Nothing Then Set area = ws.AutoFilter.Range
    End If
    If Not area Is Nothing Then RowLimit = area.Row + area.Rows.Count - 1
End Function

' first부터 오른쪽으로 보이는 열 need개를 모은다. 시트 끝까지 모자라면 False
Private Function VisibleColRun(ByVal ws As Worksheet, ByVal first As Long, ByVal need As Long, ByRef nos() As Long) As Boolean
    Dim i As Long, n As Long
    ReDim nos(1 To need)
    i = first
    Do While n < need
        If i > ws.Columns.Count Then Exit Function
        If Not ws.Columns(i).Hidden Then n = n + 1: nos(n) = i
        i = i + 1
    Loop
    VisibleColRun = True
End Function

' first부터 limit까지 보이는 행 수(col은 보이는 열). 행마다 숨김을 읽으면 10만 행에 250 ms라 보이는 칸으로 센다(실측)
Private Function VisibleCount(ByVal ws As Worksheet, ByVal col As Long, ByVal first As Long, ByVal limit As Long) As Long
    Dim i As Long, rng As Range
    If first > limit Then Exit Function
    Set rng = ws.Range(ws.Cells(first, col), ws.Cells(limit, col))
    ' 한 칸이면 SpecialCells가 시트로 번지고, 보호된 시트는 1004라 행마다 읽는다
    If rng.CountLarge > 1 And Not ws.ProtectContents Then
        On Error Resume Next
        VisibleCount = rng.SpecialCells(xlCellTypeVisible).CountLarge  ' 보이는 칸이 없으면 1004 - 0으로 둔다
        Exit Function
    End If
    For i = first To limit
        If Not ws.Rows(i).Hidden Then VisibleCount = VisibleCount + 1
    Next i
End Function

' 연속 번호 묶음마다 Array(시작 인덱스, 길이)
Private Function Runs(ByRef nos() As Long) As Collection
    Dim c As New Collection, i As Long, s As Long
    s = 1
    For i = 2 To UBound(nos) + 1
        If i > UBound(nos) Then
            c.Add Array(s, i - s)
        ElseIf nos(i) <> nos(i - 1) + 1 Then
            c.Add Array(s, i - s)
            s = i
        End If
    Next i
    Set Runs = c
End Function

' 보이는 행 묶음 x 보이는 열 묶음 블록마다 배열을 한 번에 쓴다
Private Sub WriteBlocks(ByVal ws As Worksheet, ByRef rowNos() As Long, ByRef colNos() As Long, ByVal grid As Variant, _
                        ByVal guardText As Boolean)
    Dim rr As Variant, cr As Variant, blk() As Variant, i As Long, j As Long, target As Range, colRuns As Collection
    ' 쓴 칸 = 감싸는 사각형의 보이는 칸. 블록마다 Union을 누적하면 Area 수에 대해 세제곱으로 느려진다(4천 행 17초).
    ' 단일 셀 SpecialCells는 시트 전체로 번지므로 그대로 쓴다(시작 칸은 보이는 칸).
    Set target = ws.Range(ws.Cells(rowNos(1), colNos(1)), ws.Cells(rowNos(UBound(rowNos)), colNos(UBound(colNos))))
    If target.CountLarge = 1 Then Set mLastRange = target Else Set mLastRange = target.SpecialCells(xlCellTypeVisible)
    Set colRuns = Runs(colNos)
    For Each rr In Runs(rowNos)
        For Each cr In colRuns
            ReDim blk(1 To rr(1), 1 To cr(1))
            For i = 1 To rr(1)
                For j = 1 To cr(1)
                    blk(i, j) = grid(rr(0) + i - 1, cr(0) + j - 1)
                Next j
            Next i
            Set target = ws.Cells(rowNos(rr(0)), colNos(cr(0))).Resize(rr(1), cr(1))
            WriteValues target, blk, guardText
        Next cr
    Next rr
End Sub

' 값을 쓰고, guardText면 Excel이 숫자/날짜/수식으로 바꿔 버린 문자열만 ' 접두로 다시 써서 텍스트로 지킨다
Private Sub WriteValues(ByVal target As Range, ByRef blk() As Variant, ByVal guardText As Boolean)
    Dim back As Variant, i As Long, j As Long, got As Variant
    target.Value2 = blk
    If Not guardText Then Exit Sub
    back = target.Value2
    For i = 1 To UBound(blk, 1)
        For j = 1 To UBound(blk, 2)
            If VarType(blk(i, j)) = vbString Then
                If Len(blk(i, j)) > 0 Then
                    If IsArray(back) Then got = back(i, j) Else got = back
                    If VarType(got) <> vbString Then
                        target.Cells(i, j).Value2 = "'" & blk(i, j)
                    ElseIf got <> blk(i, j) Then
                        target.Cells(i, j).Value2 = "'" & blk(i, j)
                    End If
                End If
            End If
        Next j
    Next i
End Sub

' 수식이 없고 표시 형식이 하나인 묶음은 값 배열과 형식을 한 번에 읽는다(10만 칸 47 ms, 칸마다 읽으면 약 0.7초 - 실측).
' 수식이나 형식이 섞인 묶음(HasFormula/NumberFormat이 Null)과 한 칸짜리 묶음은 칸마다 읽는다.
Private Sub SaveUndo(ByVal ws As Worksheet, ByRef rowNos() As Long, ByRef colNos() As Long)
    Dim rr As Variant, cr As Variant, rowRuns As Collection, colRuns As Collection, b As Long
    Dim i As Long, j As Long, cell As Range, rng As Range, hf As Variant, v As Variant
    ' 찍는 도중 끊기면 이전 스냅숏도 못 쓴다
    mHasUndo = False
    Set mUndoSheet = ws
    mUndoRows = rowNos
    mUndoCols = colNos
    ReDim mUndoVal(1 To UBound(rowNos), 1 To UBound(colNos))
    ReDim mUndoIsFormula(1 To UBound(rowNos), 1 To UBound(colNos))
    ReDim mUndoFmt(1 To UBound(rowNos), 1 To UBound(colNos))
    Set rowRuns = Runs(rowNos)
    Set colRuns = Runs(colNos)
    ReDim mUndoBlkFmt(1 To rowRuns.Count * colRuns.Count)
    For Each rr In rowRuns
        For Each cr In colRuns
            b = b + 1
            mUndoBlkFmt(b) = Null
            If rr(1) > 1 Or cr(1) > 1 Then
                Set rng = ws.Cells(rowNos(rr(0)), colNos(cr(0))).Resize(rr(1), cr(1))
                hf = rng.HasFormula
                If Not IsNull(hf) Then
                    If Not hf Then mUndoBlkFmt(b) = rng.NumberFormat
                End If
            End If
            If IsNull(mUndoBlkFmt(b)) Then
                For i = rr(0) To rr(0) + rr(1) - 1
                    For j = cr(0) To cr(0) + cr(1) - 1
                        Set cell = ws.Cells(rowNos(i), colNos(j))
                        mUndoIsFormula(i, j) = cell.HasFormula
                        If mUndoIsFormula(i, j) Then mUndoVal(i, j) = cell.Formula Else mUndoVal(i, j) = cell.Value2
                        mUndoFmt(i, j) = cell.NumberFormat
                    Next j
                Next i
            Else
                v = rng.Value2
                For i = 1 To rr(1)
                    For j = 1 To cr(1)
                        mUndoVal(rr(0) + i - 1, cr(0) + j - 1) = v(i, j)
                    Next j
                Next i
            End If
        Next cr
    Next rr
    mHasUndo = True
End Sub

' 묶음 단위로 찍은 묶음은 형식 한 번, 값 배열 한 번으로 되돌린다(10만 칸 47 ms, 칸마다 쓰면 3초 - 실측)
Private Sub RestoreUndo()
    Dim rr As Variant, cr As Variant, colRuns As Collection, b As Long
    Dim i As Long, j As Long, cell As Range, rng As Range, one(1 To 1, 1 To 1) As Variant, blk() As Variant
    Set colRuns = Runs(mUndoCols)
    For Each rr In Runs(mUndoRows)
        For Each cr In colRuns
            b = b + 1
            If IsNull(mUndoBlkFmt(b)) Then
                For i = rr(0) To rr(0) + rr(1) - 1
                    For j = cr(0) To cr(0) + cr(1) - 1
                        Set cell = mUndoSheet.Cells(mUndoRows(i), mUndoCols(j))
                        cell.NumberFormat = mUndoFmt(i, j)
                        If mUndoIsFormula(i, j) Then
                            cell.Formula = mUndoVal(i, j)
                        Else
                            one(1, 1) = mUndoVal(i, j)
                            WriteValues cell, one, True
                        End If
                    Next j
                Next i
            Else
                Set rng = mUndoSheet.Cells(mUndoRows(rr(0)), mUndoCols(cr(0))).Resize(rr(1), cr(1))
                rng.NumberFormat = mUndoBlkFmt(b)
                ReDim blk(1 To rr(1), 1 To cr(1))
                For i = 1 To rr(1)
                    For j = 1 To cr(1)
                        blk(i, j) = mUndoVal(rr(0) + i - 1, cr(0) + j - 1)
                    Next j
                Next i
                WriteValues rng, blk, True
            End If
        Next cr
    Next rr
End Sub
