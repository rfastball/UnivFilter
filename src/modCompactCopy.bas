Attribute VB_Name = "modCompactCopy"
' SPDX-License-Identifier: MIT
' Copyright (c) 2026 JM - see LICENSE
' @desc 띄엄띄엄 선택한 보이는 셀만 텍스트로 복사 담당
' @depends modInputParse, ClipboardAPI, modReport, AutoCloseMsgAPI
Option Explicit

' Excel은 다중 영역 복사의 텍스트/HTML을 감싸는 사각형 전체로 렌더한다
' (docs/tasks/2026-12-01_multiarea_copy_probe.md). 연속 영역 하나의 텍스트는 정확하므로
' 영역마다 Excel에 렌더시키고 행/열 좌표로 다시 모은다. 서식/따옴표 처리는 Excel 것 그대로다.

' @desc 선택 영역의 보이는 셀만 행 순서 텍스트로 클립보드에 복사함
Public Sub CompactCopy()
    If TypeName(Selection) <> "Range" Then
        AutoCloseMsgAPI.AutoCloseMsgBox_Popup "셀을 선택한 뒤 실행해 주세요.", 1, "UnivFilter 알림"
        Exit Sub
    End If

    Dim sText As String, nRows As Long, nCols As Long
    On Error GoTo Fail
    sText = CompactText(Selection, nRows, nCols)
    On Error GoTo 0

    If nRows = 0 Then
        AutoCloseMsgAPI.AutoCloseMsgBox_Popup "복사할 보이는 셀이 없습니다.", 1, "UnivFilter 알림"
    ElseIf ClipboardAPI.SetClipboardText(sText) Then
        modReport.ShowStatusBar "압축 복사: " & nRows & "행 x " & nCols & "열"
    Else
        AutoCloseMsgAPI.AutoCloseMsgBox_Popup "클립보드에 쓰지 못했습니다. 다시 시도해 주세요.", 2, "오류"
    End If
    Exit Sub
Fail:
    AutoCloseMsgAPI.AutoCloseMsgBox_Popup "압축 복사에 실패했습니다: " & Err.Description, 3, "오류"
End Sub

' @desc 범위 받아 보이는 셀만 모은 TSV 텍스트 반환, 보이는 셀 없으면 빈 문자열 반환
Public Function CompactText(ByVal sel As Range, ByRef nRows As Long, ByRef nCols As Long) As String
    Dim rowMap As Object, colSeen As Object
    Set rowMap = CreateObject("Scripting.Dictionary")   ' 행 -> Dictionary(열 -> Excel 원문 필드)
    Set colSeen = CreateObject("Scripting.Dictionary")
    nRows = 0: nCols = 0

    Dim prevScreen As Boolean, errNum As Long, errDesc As String
    prevScreen = Application.ScreenUpdating
    Application.ScreenUpdating = False
    On Error GoTo Fail

    Dim area As Range, clipped As Range, used As Range
    Set used = sel.Worksheet.UsedRange
    For Each area In sel.Areas
        ' 열/행 전체 선택은 데이터가 있는 범위까지만
        Set clipped = Application.Intersect(area, used)
        If Not clipped Is Nothing Then CollectArea clipped, rowMap, colSeen
    Next area

    ' 영역별 Copy가 남긴 복사 모드를 끈다. 남겨 두면 엑셀 안 붙여넣기가 마지막 영역을 붙인다.
    Application.CutCopyMode = False
    Application.ScreenUpdating = prevScreen
    If rowMap.Count = 0 Then Exit Function

    CompactText = BuildText(rowMap, colSeen)
    nRows = rowMap.Count
    nCols = colSeen.Count
    Exit Function
Fail:
    errNum = Err.Number: errDesc = Err.Description
    Application.CutCopyMode = False
    Application.ScreenUpdating = prevScreen
    Err.Raise errNum, "modCompactCopy", errDesc
End Function

' 연속 영역 하나를 Excel로 렌더해 보이는 행/열 좌표에 필드를 넣는다
Private Sub CollectArea(ByVal rng As Range, ByVal rowMap As Object, ByVal colSeen As Object)
    Dim rowNos() As Long, rowVis() As Boolean, nVisR As Long
    Dim colNos() As Long, colVis() As Boolean, nVisC As Long
    nVisR = Visibility(rng.Rows.Count, rng.Row, True, rng.Worksheet, rowNos, rowVis)
    nVisC = Visibility(rng.Columns.Count, rng.Column, False, rng.Worksheet, colNos, colVis)
    If nVisR = 0 Or nVisC = 0 Then Exit Sub

    ' 클립보드 감시 프로그램(클립보드 기록 등)과 겹치면 Copy가 반영되지 않아 이전 영역 내용이 남을 수 있다.
    ' Link가 이 영역을 가리킬 때까지 다시 복사한다. Link를 먼저 확인해야 뒤에 읽은 텍스트도 이 복사의 것이다.
    Dim txt As String, want As String, t0 As Single
    want = "[" & rng.Worksheet.Parent.Name & "]" & rng.Worksheet.Name & "!" & rng.Address(ReferenceStyle:=xlR1C1)
    t0 = Timer
    Do
        rng.Copy
        If LinkItem(ClipboardAPI.GetClipboardLink()) = want Then
            txt = ClipboardAPI.GetClipboardText()
            If Len(txt) > 0 Then Exit Do
        End If
        If Abs(Timer - t0) >= 1 Then
            Err.Raise vbObjectError + 702, "modCompactCopy", "다른 프로그램이 클립보드를 쓰고 있어 복사하지 못했습니다. 다시 시도해 주세요."
        End If
        DoEvents
    Loop
    Dim lines As Collection
    Set lines = modInputParse.SplitGrid(txt, False)

    ' Excel 텍스트는 숨김 행을 뺀다(실측). 숨김 열은 미실측이라 어느 쪽이든 받고 숨김은 버린다.
    Dim useAllRows As Boolean, useAllCols As Boolean
    useAllRows = MatchCount(lines.Count, nVisR, rng.Rows.Count, "행")

    Dim fields As Collection, li As Long, ri As Long, fi As Long, ci As Long
    Dim r As Long, rowD As Object
    ri = 0
    For li = 1 To lines.Count
        ri = NextIndex(ri, rowVis, useAllRows)
        Set fields = lines(li)
        If li = 1 Then useAllCols = MatchCount(fields.Count, nVisC, rng.Columns.Count, "열")
        If rowVis(ri) Then
            r = rowNos(ri)
            If rowMap.Exists(r) Then
                Set rowD = rowMap(r)
            Else
                Set rowD = CreateObject("Scripting.Dictionary")
                rowMap.Add r, rowD
            End If
            ci = 0
            For fi = 1 To fields.Count
                ci = NextIndex(ci, colVis, useAllCols)
                If colVis(ci) Then
                    rowD(colNos(ci)) = fields(fi)
                    colSeen(colNos(ci)) = True
                End If
            Next fi
        End If
    Next li
End Sub

' Link 원문을 "[통합문서]시트!R1C1참조"로, 형식이 아니면 빈 문자열
Private Function LinkItem(ByVal raw As String) As String
    Dim parts() As String, lb As Long
    parts = Split(raw, vbNullChar)
    If UBound(parts) < 2 Then Exit Function
    lb = InStrRev(parts(1), "[")
    If lb > 0 Then LinkItem = Mid$(parts(1), lb) & "!" & parts(2)
End Function

' 행/열 번호와 표시 여부를 채우고 보이는 개수를 돌려준다
Private Function Visibility(ByVal n As Long, ByVal start As Long, ByVal isRow As Boolean, ByVal ws As Worksheet, _
                            ByRef nos() As Long, ByRef vis() As Boolean) As Long
    Dim i As Long, hidden As Boolean
    ReDim nos(1 To n): ReDim vis(1 To n)
    For i = 1 To n
        nos(i) = start + i - 1
        If isRow Then hidden = ws.Rows(nos(i)).Hidden Else hidden = ws.Columns(nos(i)).Hidden
        vis(i) = Not hidden
        If vis(i) Then Visibility = Visibility + 1
    Next i
End Function

' 텍스트 개수가 보이는 개수면 False, 전체 개수면 True(숨김 포함 렌더), 둘 다 아니면 오류
Private Function MatchCount(ByVal got As Long, ByVal nVisible As Long, ByVal nAll As Long, ByVal what As String) As Boolean
    If got = nVisible Then
        MatchCount = False
    ElseIf got = nAll Then
        MatchCount = True
    Else
        Err.Raise vbObjectError + 701, "modCompactCopy", _
            "Excel 복사 텍스트의 " & what & " 수(" & got & ")가 선택(" & nVisible & ")과 다릅니다."
    End If
End Function

' 다음 텍스트 필드가 대응하는 인덱스: 숨김 포함 렌더면 다음 칸, 아니면 다음 보이는 칸
Private Function NextIndex(ByVal cur As Long, ByRef vis() As Boolean, ByVal useAll As Boolean) As Long
    NextIndex = cur + 1
    If Not useAll Then
        Do While Not vis(NextIndex)
            NextIndex = NextIndex + 1
        Loop
    End If
End Function


' 행/열 번호 순으로 TSV를 만든다. 선택되지 않은 격자 칸은 빈 필드다.
Private Function BuildText(ByVal rowMap As Object, ByVal colSeen As Object) As String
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

    Dim lines() As String, parts() As String, rowD As Object, li As Long, i As Long
    ReDim lines(0 To rowMap.Count - 1)
    For r = minR To maxR
        If rowMap.Exists(r) Then
            Set rowD = rowMap(r)
            ReDim parts(0 To UBound(cols))
            For i = 0 To UBound(cols)
                If rowD.Exists(cols(i)) Then parts(i) = rowD(cols(i))
            Next i
            lines(li) = Join(parts, vbTab)
            li = li + 1
        End If
    Next r
    BuildText = Join(lines, vbCrLf) & vbCrLf
End Function
