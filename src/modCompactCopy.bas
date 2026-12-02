Attribute VB_Name = "modCompactCopy"
' SPDX-License-Identifier: MIT
' Copyright (c) 2026 JM - see LICENSE
' @desc 띄엄띄엄 선택한 보이는 셀만 텍스트로 복사 담당
' @depends modInputParse, ClipboardAPI, modReport, AutoCloseMsgAPI
Option Explicit

Private Const BUSY_MSG As String = "다른 프로그램이 클립보드를 쓰고 있어 복사하지 못했습니다. 다시 시도해 주세요."

' Excel은 다중 영역 복사의 텍스트/HTML을 감싸는 사각형 전체로 렌더한다
' (docs/tasks/2026-12-01_multiarea_copy_probe.md). 연속 영역 하나의 텍스트는 정확하므로
' 영역마다 Excel에 렌더시키고 행/열 좌표로 다시 모은다. 서식/따옴표 처리는 Excel 것 그대로다.

' @desc 선택 영역의 보이는 셀만 행 순서 텍스트로 클립보드에 복사함
Public Sub CompactCopy()
    Dim sText As String, nRows As Long, nCols As Long, prevKey As XlEnableCancelKey
    prevKey = Application.EnableCancelKey
    ' Esc는 CompactText가 오류 18로 받는다 - 그 앞뒤의 알림/클립보드 쓰기에서는 VBA 중단 대화상자가 뜨지 않게 막는다
    Application.EnableCancelKey = xlDisabled
    On Error GoTo Fail
    If TypeName(Selection) <> "Range" Then
        AutoCloseMsgAPI.AutoCloseMsgBox_Popup "셀을 선택한 뒤 실행해 주세요.", 1, "UnivFilter 알림"
        GoTo Done
    End If
    sText = CompactText(Selection, nRows, nCols)
    If nRows = 0 Then
        AutoCloseMsgAPI.AutoCloseMsgBox_Popup "복사할 보이는 셀이 없습니다.", 1, "UnivFilter 알림"
    ElseIf ClipboardAPI.SetClipboardText(sText) Then
        modReport.ShowStatusBar "압축 복사: " & nRows & "행 x " & nCols & "열"
    Else
        AutoCloseMsgAPI.AutoCloseMsgBox_Popup "클립보드에 쓰지 못했습니다. 다시 시도해 주세요.", 2, "오류"
    End If
Done:
    Application.EnableCancelKey = prevKey
    Exit Sub
Fail:
    ' Esc 중단은 Excel 기본 동작처럼 조용히 끝낸다
    If Err.Number <> 18 Then
        AutoCloseMsgAPI.AutoCloseMsgBox_Popup "압축 복사에 실패했습니다: " & Err.Description, 3, "오류"
    End If
    Resume Done
End Sub

' @desc 범위 받아 보이는 셀만 모은 TSV 텍스트 반환, 보이는 셀 없으면 빈 문자열 반환
Public Function CompactText(ByVal sel As Range, ByRef nRows As Long, ByRef nCols As Long) As String
    ' 행마다 Dictionary를 두면 새 Dictionary 첫 쓰기가 느려 2만 행에 9초가 걸린다(실측). "행:열" 평평한 키로 한 곳에 둔다.
    Dim rowMap As Object, colSeen As Object, cells As Object
    Set rowMap = CreateObject("Scripting.Dictionary")   ' 보이는 행 집합
    Set colSeen = CreateObject("Scripting.Dictionary")
    Set cells = CreateObject("Scripting.Dictionary")    ' "행:열" -> Excel 원문 필드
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
        If Not clipped Is Nothing Then CollectArea clipped, rowMap, colSeen, cells
    Next area

    ' 영역별 Copy가 남긴 복사 모드를 끈다. 남겨 두면 엑셀 안 붙여넣기가 마지막 영역을 붙인다.
    Application.CutCopyMode = False
    Application.ScreenUpdating = prevScreen
    If rowMap.Count > 0 Then
        CompactText = BuildText(rowMap, colSeen, cells)
        nRows = rowMap.Count
        nCols = colSeen.Count
    End If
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
Private Sub CollectArea(ByVal rng As Range, ByVal rowMap As Object, ByVal colSeen As Object, ByVal cells As Object)
    Dim ws As Worksheet, visRows() As Long, visCols() As Long, nR As Long, nC As Long
    Set ws = rng.Worksheet
    nR = VisibleNos(rng.Rows.Count, rng.Row, True, ws, visRows)
    nC = VisibleNos(rng.Columns.Count, rng.Column, False, ws, visCols)
    If nR = 0 Or nC = 0 Then Exit Sub

    Dim full As String, vbox As String, lines As Collection, piece As Range
    full = rng.Address(ReferenceStyle:=xlR1C1)
    If nR = rng.Rows.Count And nC = rng.Columns.Count Then
        Set lines = CopyLines(rng, full, full)
        If lines Is Nothing Then Err.Raise vbObjectError + 702, "modCompactCopy", BUSY_MSG
        If Not Fits(lines, nR, nC) Then Err.Raise vbObjectError + 701, "modCompactCopy", _
            "Excel 복사 텍스트의 모양이 선택(" & nR & "행 x " & nC & "열)과 다릅니다."
        PutLines lines, visRows, visCols, rowMap, colSeen, cells
        Exit Sub
    End If

    vbox = ws.Range(ws.Cells(visRows(1), visCols(1)), ws.Cells(visRows(nR), visCols(nC))).Address(ReferenceStyle:=xlR1C1)
    Set lines = CopyLines(rng, full, vbox)
    If Not lines Is Nothing Then
        If Fits(lines, nR, nC) Then
            PutLines lines, visRows, visCols, rowMap, colSeen, cells
            Exit Sub
        End If
    End If
    ' 숨김과 보이는 칸이 섞인 영역은 2칸 이상이라 SpecialCells가 시트 전체로 번지지 않는다
    For Each piece In Application.Intersect(rng, rng.SpecialCells(xlCellTypeVisible)).Areas
        CollectArea piece, rowMap, colSeen, cells
    Next piece
End Sub

' 클립보드 감시 프로그램(클립보드 기록 등)과 겹치면 Copy가 반영되지 않아 이전 내용이 남을 수 있다.
' Link가 이 영역(want1 또는 want2)을 가리킬 때까지 1초 동안 다시 복사하고, 못 맞추면 Nothing.
' Link를 먼저 확인해야 뒤에 읽은 텍스트도 이 복사의 것이다.
Private Function CopyLines(ByVal rng As Range, ByVal want1 As String, ByVal want2 As String) As Collection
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
                Set CopyLines = modInputParse.SplitGrid(txt, False)
                Exit Function
            End If
        End If
        If Abs(Timer - t0) >= 1 Then Exit Function
        DoEvents
    Loop
End Function

' 텍스트가 nR행이고 모든 행이 nC필드인지
Private Function Fits(ByVal lines As Collection, ByVal nR As Long, ByVal nC As Long) As Boolean
    Dim f As Collection
    If lines.Count <> nR Then Exit Function
    For Each f In lines
        If f.Count <> nC Then Exit Function
    Next f
    Fits = True
End Function

' i번째 줄 j번째 필드를 (visRows(i), visCols(j)) 자리에 둔다
Private Sub PutLines(ByVal lines As Collection, ByRef visRows() As Long, ByRef visCols() As Long, _
                     ByVal rowMap As Object, ByVal colSeen As Object, ByVal cells As Object)
    ' Collection 인덱스 접근은 앞에서부터 세므로 For Each로 돈다(2만 행에서 수 초 차이)
    Dim li As Long, fi As Long, f As Collection, fld As Variant
    For Each f In lines
        li = li + 1
        rowMap(visRows(li)) = True
        fi = 0
        For Each fld In f
            fi = fi + 1
            cells(visRows(li) & ":" & visCols(fi)) = fld
            colSeen(visCols(fi)) = True
        Next fld
    Next f
End Sub

' Link 원문을 "[통합문서]시트!R1C1참조"로, 형식이 아니면 빈 문자열
Private Function LinkItem(ByVal raw As String) As String
    Dim parts() As String, lb As Long
    parts = Split(raw, vbNullChar)
    If UBound(parts) < 2 Then Exit Function
    lb = InStrRev(parts(1), "[")
    If lb > 0 Then LinkItem = Mid$(parts(1), lb) & "!" & parts(2)
End Function

' 보이는 행(또는 열) 번호를 앞에서부터 채우고 개수를 돌려준다
Private Function VisibleNos(ByVal n As Long, ByVal start As Long, ByVal isRow As Boolean, ByVal ws As Worksheet, _
                            ByRef nos() As Long) As Long
    Dim i As Long, isHidden As Boolean, k As Long
    ReDim nos(1 To n)
    For i = start To start + n - 1
        If isRow Then isHidden = ws.Rows(i).Hidden Else isHidden = ws.Columns(i).Hidden
        If Not isHidden Then k = k + 1: nos(k) = i
    Next i
    VisibleNos = k
End Function

' 행/열 번호 순으로 TSV를 만든다. 선택되지 않은 격자 칸은 빈 필드다.
Private Function BuildText(ByVal rowMap As Object, ByVal colSeen As Object, ByVal cells As Object) As String
    Dim k As Variant, minR As Long, maxR As Long, minC As Long, maxC As Long
    minR = 2147483647: minC = minR
    For Each k In rowMap.Keys
        If k < minR Then minR = k
        If k > maxR Then maxR = k
    Next k
    For Each k In colSeen.Keys
        If k < minC Then minC = k
        If k > maxC Then maxC = k
    Next k

    Dim cols() As Long, n As Long, c As Long, r As Long
    ReDim cols(0 To colSeen.Count - 1)
    For c = minC To maxC
        If colSeen.Exists(c) Then cols(n) = c: n = n + 1
    Next c

    Dim lines() As String, parts() As String, key As String, li As Long, i As Long
    ReDim lines(0 To rowMap.Count - 1)
    For r = minR To maxR
        If rowMap.Exists(r) Then
            ReDim parts(0 To UBound(cols))
            For i = 0 To UBound(cols)
                key = r & ":" & cols(i)
                If cells.Exists(key) Then parts(i) = cells(key)
            Next i
            lines(li) = Join(parts, vbTab)
            li = li + 1
        End If
    Next r
    BuildText = Join(lines, vbCrLf) & vbCrLf
End Function
