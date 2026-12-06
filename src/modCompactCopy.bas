Attribute VB_Name = "modCompactCopy"
' SPDX-License-Identifier: MIT
' Copyright (c) 2026 JM - see LICENSE
' @desc 띄엄띄엄 선택한 보이는 셀만 텍스트로 복사 담당
' @depends modInputParse, modCopySource, ClipboardAPI, modReport, AutoCloseMsgAPI
Option Explicit

Private Const BUSY_MSG As String = "다른 프로그램이 클립보드를 쓰고 있어 복사하지 못했습니다. 다시 시도해 주세요."

' Excel은 다중 영역 복사의 텍스트/HTML을 감싸는 사각형 전체로 렌더한다
' (docs/tasks/2026-12-01_multiarea_copy_probe.md). 연속 영역 하나의 텍스트는 정확하므로
' 영역마다 Excel에 렌더시키고 행/열 좌표로 다시 모은다. 서식/따옴표 처리는 Excel 것 그대로다.

' 연속 영역 하나에서 Excel이 렌더한 글: grid(i, j)는 (rowNos(i), colNos(j)) 자리다
Private Type TPiece
    rowNos() As Long
    colNos() As Long
    grid() As String
End Type

' @desc 선택 영역의 보이는 셀만 행 순서 텍스트로 클립보드에 복사함
Public Sub CompactCopy()
    Dim sText As String, nRows As Long, nCols As Long, prevKey As XlEnableCancelKey
    prevKey = Application.EnableCancelKey
    ' Esc는 CompactText가 오류 18로 받는다 - 그 앞뒤의 알림/클립보드 쓰기에서는 VBA 중단 대화상자가 뜨지 않게 막는다
    Application.EnableCancelKey = xlDisabled
    On Error GoTo Fail
    If TypeName(Selection) <> "Range" Then
        AutoCloseMsgAPI.AutoCloseMsgBox_Popup "셀을 선택한 뒤 실행해 주세요.", 1
        GoTo Done
    End If
    sText = CompactText(Selection, nRows, nCols)
    If nRows = 0 Then
        AutoCloseMsgAPI.AutoCloseMsgBox_Popup "복사할 보이는 셀이 없습니다.", 1
    ElseIf ClipboardAPI.SetClipboardText(sText) Then
        modReport.ShowStatusBar "보이는 칸 복사: " & nRows & "행 x " & nCols & "열"
    Else
        AutoCloseMsgAPI.AutoCloseMsgBox_Popup "클립보드에 쓰지 못했습니다. 다시 시도해 주세요.", 2
    End If
Done:
    Application.EnableCancelKey = prevKey
    Exit Sub
Fail:
    ' Esc 중단은 Excel 기본 동작처럼 조용히 끝낸다
    If Err.Number <> 18 Then
        AutoCloseMsgAPI.AutoCloseMsgBox_Popup "보이는 칸 복사에 실패했습니다: " & Err.Description, 3
    End If
    Resume Done
End Sub

' @desc 범위 받아 보이는 셀만 모은 TSV 텍스트 반환, 보이는 셀 없으면 빈 문자열 반환
Public Function CompactText(ByVal sel As Range, ByRef nRows As Long, ByRef nCols As Long) As String
    ' 조각마다 보이는 행 번호, 열 번호, 글 격자를 모았다가 끝에 한 번 출력 격자에 맞춘다.
    ' 칸마다 "행:열" 키로 Dictionary에 넣으면 10만 칸에 0.6초, 30만 칸에 2.2초가 든다(실측).
    Dim pieces() As TPiece, nPieces As Long
    nRows = 0: nCols = 0

    Dim prevScreen As Boolean, prevKey As XlEnableCancelKey, errNum As Long, errDesc As String
    prevScreen = Application.ScreenUpdating
    prevKey = Application.EnableCancelKey
    On Error GoTo Fail
    ' Esc/Ctrl+Break를 오류 18로 받아 복사 모드와 화면 갱신을 정리한 뒤 호출부에 넘긴다
    Application.EnableCancelKey = xlErrorHandler
    Application.ScreenUpdating = False

    Dim area As Range, clipped As Range, used As Range
    Set used = sel.Worksheet.UsedRange
    For Each area In sel.Areas
        ' 열/행 전체 선택은 데이터가 있는 범위까지만
        Set clipped = Application.Intersect(area, used)
        If Not clipped Is Nothing Then CollectArea clipped, pieces, nPieces
    Next area

    ' 영역별 Copy가 남긴 복사 모드를 끈다. 남겨 두면 엑셀 안 붙여넣기가 마지막 영역을 붙인다.
    Application.CutCopyMode = False
    Application.ScreenUpdating = prevScreen
    ' shortcut: 조각이 하나여도 글을 쪼개 격자에 담았다가 다시 잇는다(10만 행 한 열 90 ms 중 Excel 복사가 23 ms - 실측),
    ' 영역 하나짜리 큰 복사가 느리다는 말이 나오면 모양만 세어 확인하고 Excel 글을 그대로 돌려준다
    If nPieces > 0 Then CompactText = BuildText(pieces, nPieces, sel.Worksheet, nRows, nCols)
    Application.EnableCancelKey = prevKey
    Exit Function
Fail:
    errNum = Err.Number: errDesc = Err.Description
    Application.EnableCancelKey = xlDisabled
    Application.CutCopyMode = False
    Application.ScreenUpdating = prevScreen
    Application.EnableCancelKey = prevKey
    Err.Raise errNum, "modCompactCopy", errDesc
End Function

' 연속 영역 하나를 Excel로 렌더해 보이는 행/열 좌표에 필드를 넣는다.
' 숨김이 섞이면 Excel의 텍스트/Link 규칙이 모드마다 다르다(docs/tasks/2026-12-01_multiarea_copy_probe.md 3차):
' 필터는 Link를 보이는 셀 사각형으로 줄이고, 수동 숨김 행으로 시작하면 텍스트 앞에 빈 줄이 붙는다.
' 그래서 통째 복사는 보이는 행/열 수와 맞을 때만 쓰고, 아니면 완전히 보이는 조각마다 복사한다.
Private Sub CollectArea(ByVal rng As Range, ByRef pieces() As TPiece, ByRef nPieces As Long)
    Dim ws As Worksheet, visRows() As Long, visCols() As Long, nR As Long, nC As Long
    Set ws = rng.Worksheet
    nC = VisibleCols(rng.Columns.Count, rng.Column, ws, visCols)
    If nC = 0 Then Exit Sub
    nR = modCopySource.VisibleRowNos(ws, visCols(1), rng.Row, rng.Row + rng.Rows.Count - 1, rng.Rows.Count, visRows)
    If nR = 0 Then Exit Sub

    Dim full As String, vbox As String, txt As String, grid() As String, piece As Range, fits As Boolean
    full = rng.Address(ReferenceStyle:=xlR1C1)
    If nR = rng.Rows.Count And nC = rng.Columns.Count Then
        txt = CopyText(rng, full, full)
        If Len(txt) = 0 Then Err.Raise vbObjectError + 702, "modCompactCopy", BUSY_MSG
        If Not FitGrid(txt, nR, nC, grid) Then Err.Raise vbObjectError + 701, "modCompactCopy", _
            "Excel 복사 텍스트의 모양이 선택(" & nR & "행 x " & nC & "열)과 다릅니다."
        fits = True
    Else
        vbox = ws.Range(ws.Cells(visRows(1), visCols(1)), ws.Cells(visRows(nR), visCols(nC))).Address(ReferenceStyle:=xlR1C1)
        txt = CopyText(rng, full, vbox)
        If Len(txt) > 0 Then fits = FitGrid(txt, nR, nC, grid)
    End If
    If fits Then
        nPieces = nPieces + 1
        ReDim Preserve pieces(1 To nPieces)
        pieces(nPieces).rowNos = visRows
        pieces(nPieces).colNos = visCols
        pieces(nPieces).grid = grid
        Exit Sub
    End If
    ' 숨김과 보이는 칸이 섞인 영역은 2칸 이상이라 SpecialCells가 시트 전체로 번지지 않는다
    For Each piece In Application.Intersect(rng, rng.SpecialCells(xlCellTypeVisible)).Areas
        CollectArea piece, pieces, nPieces
    Next piece
End Sub

' 클립보드 감시 프로그램(클립보드 기록 등)과 겹치면 Copy가 반영되지 않아 이전 내용이 남을 수 있다.
' Link가 이 영역(want1 또는 want2)을 가리킬 때까지 1초 동안 다시 복사하고, 못 맞추면 빈 문자열.
' Link를 먼저 확인해야 뒤에 읽은 텍스트도 이 복사의 것이다.
Private Function CopyText(ByVal rng As Range, ByVal want1 As String, ByVal want2 As String) As String
    Dim prefix As String, got As String, txt As String, t0 As Single
    prefix = "[" & ClipboardAPI.LinkName(rng.Worksheet.Parent.Name) & "]" & _
             ClipboardAPI.LinkName(rng.Worksheet.Name) & "!"
    t0 = Timer
    Do
        rng.Copy
        got = LinkItem(ClipboardAPI.GetClipboardLink())
        If got = prefix & want1 Or got = prefix & want2 Then
            txt = ClipboardAPI.GetClipboardText()
            If Len(txt) > 0 Then
                CopyText = txt
                Exit Function
            End If
        End If
        If Abs(Timer - t0) >= 1 Then Exit Function
        DoEvents
    Loop
End Function

' 텍스트가 nR행이고 모든 행이 nC필드면 격자에 담고 True
Private Function FitGrid(ByRef txt As String, ByVal nR As Long, ByVal nC As Long, ByRef grid() As String) As Boolean
    Dim gotC As Long, ragged As Boolean
    If modInputParse.SplitGrid(txt, False, grid, gotC, ragged) <> nR Then Exit Function
    FitGrid = (gotC = nC And Not ragged)
End Function

' Link 원문을 "[통합문서]시트!R1C1참조"로, 형식이 아니면 빈 문자열
Private Function LinkItem(ByVal raw As String) As String
    Dim parts() As String, lb As Long
    parts = Split(raw, vbNullChar)
    If UBound(parts) < 2 Then Exit Function
    lb = InStrRev(parts(1), "[")
    If lb > 0 Then LinkItem = Mid$(parts(1), lb) & "!" & parts(2)
End Function

' 보이는 열 번호를 앞에서부터 채우고 개수를 돌려준다
Private Function VisibleCols(ByVal n As Long, ByVal start As Long, ByVal ws As Worksheet, ByRef nos() As Long) As Long
    Dim i As Long, k As Long
    ReDim nos(1 To n)
    For i = start To start + n - 1
        If Not ws.Columns(i).Hidden Then k = k + 1: nos(k) = i
    Next i
    VisibleCols = k
End Function

' 행/열 번호 순으로 TSV를 만든다. 선택되지 않은 격자 칸은 빈 필드다.
Private Function BuildText(ByRef pieces() As TPiece, ByVal nPieces As Long, ByVal ws As Worksheet, _
                           ByRef nRows As Long, ByRef nCols As Long) As String
    Dim rowAt() As Long, colAt() As Long, k As Long, i As Long, li As Long, fi As Long, n As Long, r As Long
    Dim minR As Long, maxR As Long, minC As Long, maxC As Long
    ' 시트의 행/열 번호를 그대로 첨자로 쓴다(행 104만 개 = 4MB). 나온 번호에 1을 적고 아래에서 출력 자리로 바꾼다.
    ReDim rowAt(1 To ws.Rows.Count)
    ReDim colAt(1 To ws.Columns.Count)
    minR = ws.Rows.Count: minC = ws.Columns.Count
    For k = 1 To nPieces
        With pieces(k)
            n = UBound(.grid, 1)
            For i = 1 To n: rowAt(.rowNos(i)) = 1: Next i
            ' 번호는 오름차순이라 처음과 끝만 본다
            If .rowNos(1) < minR Then minR = .rowNos(1)
            If .rowNos(n) > maxR Then maxR = .rowNos(n)
            n = UBound(.grid, 2)
            For i = 1 To n: colAt(.colNos(i)) = 1: Next i
            If .colNos(1) < minC Then minC = .colNos(1)
            If .colNos(n) > maxC Then maxC = .colNos(n)
        End With
    Next k
    nRows = 0: nCols = 0
    For i = minR To maxR
        If rowAt(i) = 1 Then rowAt(i) = nRows: nRows = nRows + 1
    Next i
    For i = minC To maxC
        If colAt(i) = 1 Then colAt(i) = nCols: nCols = nCols + 1
    Next i

    Dim grid() As String, out() As String, parts() As String
    ReDim grid(0 To nRows - 1, 0 To nCols - 1)
    For k = 1 To nPieces
        With pieces(k)
            For li = 1 To UBound(.grid, 1)
                r = rowAt(.rowNos(li))
                For fi = 1 To UBound(.grid, 2)
                    grid(r, colAt(.colNos(fi))) = .grid(li, fi)
                Next fi
            Next li
        End With
    Next k

    ReDim out(0 To nRows - 1)
    ReDim parts(0 To nCols - 1)
    For i = 0 To nRows - 1
        For fi = 0 To nCols - 1
            parts(fi) = grid(i, fi)
        Next fi
        out(i) = Join(parts, vbTab)
    Next i
    BuildText = Join(out, vbCrLf) & vbCrLf
End Function
