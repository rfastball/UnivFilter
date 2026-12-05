Attribute VB_Name = "Test_CompactCopy"
' SPDX-License-Identifier: MIT
' Copyright (c) 2026 JM - see LICENSE
' @desc 보이는 칸 복사의 선택 모양별 텍스트 계약 테스트 담당
' @depends modCompactCopy, modReport, ClipboardAPI, LogShim
Option Explicit

Private Const SHEET_NAME As String = "UF_CompactTest"

' @desc 같은 열 띄엄띄엄 선택이 선택한 셀만 행 순서로 나오는지 검증함
Public Sub Test_CC_SameColumnCells()
    Dim ws As Worksheet: Set ws = PrepSheet()
    AssertText "cc_same_col", ws.Range("A2,A5,A9"), "a2|a5|a9", 3, 1
    AssertText "cc_reverse", ws.Range("A9,A2,A5"), "a2|a5|a9", 3, 1
    AssertText "cc_blocks", ws.Range("A2:A3,A6:A7"), "a2|a3|a6|a7", 4, 1
    AssertText "cc_overlap", ws.Range("A2:A4,A3"), "a2|a3|a4", 3, 1
    DropSheet
End Sub

' @desc 여러 열 선택이 행/열 모두 압축되는지 검증함
Public Sub Test_CC_MultiColumn()
    Dim ws As Worksheet: Set ws = PrepSheet()
    AssertText "cc_two_col_rows", ws.Range("A2:B2,A5:B5"), "a2>b2|a5>b5", 2, 2
    AssertText "cc_split_cols", ws.Range("A2:A3,C2:C3"), "a2>c2|a3>c3", 2, 2
    AssertText "cc_diagonal", ws.Range("A2,C5"), "a2>|>c5", 2, 2
    AssertText "cc_whole_cols", ws.Range("A:A,C:C"), "a1>c1|a2>c2|a3>c3|a4>c4|a5>c5|a6>c6|a7>c7|a8>c8|a9>c9|a10>c10", 10, 2
    DropSheet
End Sub

' @desc 숨김 행/열이 빠지고 전부 숨긴 선택은 빈 결과인지 검증함
Public Sub Test_CC_Hidden()
    Dim ws As Worksheet: Set ws = PrepSheet()
    ws.Rows(3).Hidden = True
    ws.Columns(2).Hidden = True
    AssertText "cc_hidden", ws.Range("A2:C4"), "a2>c2|a4>c4", 2, 2
    AssertText "cc_all_hidden", ws.Range("B2:B4"), "", 0, 0
    DropSheet
End Sub

' @desc 필터 중 숨은 행으로 시작/끝나는 범위와 띄엄띄엄 선택이 보이는 선택 셀만 나오는지 검증함
' 필터는 Link를 보이는 셀 사각형으로 줄인다(3차 실측) - 숨은 끝 행이 있으면 범위 주소와 다르다.
Public Sub Test_CC_FilteredEdges()
    Dim ws As Worksheet: Set ws = PrepSheet()
    ws.Range("A1:C10").AutoFilter Field:=1, Criteria1:=Array("a2", "a4", "a6", "a8", "a10"), Operator:=xlFilterValues
    AssertText "cc_flt_trail", ws.Range("B2:B9"), "b2|b4|b6|b8", 4, 1
    AssertText "cc_flt_lead_trail", ws.Range("B3:B9"), "b4|b6|b8", 3, 1
    AssertText "cc_flt_multi", ws.Range("B2,B6"), "b2|b6", 2, 1
    AssertText "cc_flt_block_cell", ws.Range("B2:B5,B8"), "b2|b4|b8", 3, 1
    DropSheet
End Sub

' @desc 수동 숨김 행으로 시작하는 범위에서 Excel 텍스트 앞 빈 줄이 섞이지 않는지 검증함
Public Sub Test_CC_ManualHiddenLeading()
    Dim ws As Worksheet, r As Long
    Set ws = PrepSheet()
    For r = 3 To 9 Step 2: ws.Rows(r).Hidden = True: Next r
    AssertText "cc_man_lead", ws.Range("B3:B9"), "b4|b6|b8", 3, 1
    AssertText "cc_man_multi", ws.Range("B2:B4,B8"), "b2|b4|b8", 3, 1
    DropSheet
End Sub

' @desc 서식 표시값과 셀 안 줄바꿈 따옴표가 Excel 복사와 같은지 검증함
Public Sub Test_CC_ExcelRendering()
    Dim ws As Worksheet: Set ws = PrepSheet()
    ws.Range("A2").Value2 = 1000
    ws.Range("A2").NumberFormat = "#,##0"
    ws.Range("A5").Value = DateSerial(2024, 1, 3)
    ws.Range("A5").NumberFormat = "yyyy-mm-dd"
    ws.Range("A9").Value2 = "x" & vbLf & "y"
    ws.Columns(1).ColumnWidth = 1   ' 좁은 열의 ### 표시가 텍스트에 섞이지 않아야 한다
    AssertText "cc_render", ws.Range("A2,A5,A9"), "1,000|2024-01-03|""x" & vbLf & "y""", 3, 1
    DropSheet
End Sub

' @desc 단축키 진입점이 클립보드에 보이는 칸 텍스트를 쓰고 복사 모드를 끄는지 검증함
Public Sub Test_CC_HandlerClipboard()
    Dim ws As Worksheet: Set ws = PrepSheet()
    Dim key As XlEnableCancelKey: key = Application.EnableCancelKey
    ws.Activate
    ws.Range("A2,A5").Select
    modCompactCopy.CompactCopy
    LogShim.AssertEq "cc_handler_cancelkey", CLng(key), CLng(Application.EnableCancelKey)
    LogShim.AssertEq "cc_handler_clip", "a2" & vbCrLf & "a5" & vbCrLf, ClipboardAPI.GetClipboardText()
    LogShim.AssertEq "cc_handler_cutcopy", 0, CLng(Application.CutCopyMode)
    LogShim.AssertEq "cc_handler_status", "보이는 칸 복사: 2행 x 1열", CStr(Application.StatusBar)
    modReport.ClearStatusBar ' 예약된 상태바 소거를 지운다 - 남으면 테스트 뒤 닫힌 통합 문서를 Excel이 다시 연다
    DropSheet
End Sub

' @desc CP949에 없는 글자가 든 시트 이름에서도 Link 확인이 통과해 복사되는지 검증함
Public Sub Test_CC_LossySheetName()
    Dim ws As Worksheet: Set ws = PrepSheet()
    ws.Name = "UF_" & ChrW(&HE9) & ChrW(&H62A5) & ChrW(&H8BA2)
    AssertText "cc_lossy", ws.Range("A2:A3"), "a2|a3", 2, 1
    ws.Name = SHEET_NAME
    DropSheet
End Sub

' 기대값은 행 |, 열 > 로 적는다
Private Sub AssertText(ByVal name As String, ByVal rng As Range, ByVal expected As String, _
                       ByVal expRows As Long, ByVal expCols As Long)
    Dim nRows As Long, nCols As Long, want As String
    If Len(expected) > 0 Then want = Replace(Replace(expected, "|", vbCrLf), ">", vbTab) & vbCrLf
    LogShim.AssertEq name & "_text", want, modCompactCopy.CompactText(rng, nRows, nCols)
    LogShim.AssertEq name & "_rows", expRows, nRows
    LogShim.AssertEq name & "_cols", expCols, nCols
End Sub

Private Function PrepSheet() As Worksheet
    Dim ws As Worksheet, r As Long
    DropSheet
    Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    ws.Name = SHEET_NAME
    For r = 1 To 10
        ws.Cells(r, 1).Value2 = "a" & r
        ws.Cells(r, 2).Value2 = "b" & r
        ws.Cells(r, 3).Value2 = "c" & r
    Next r
    Set PrepSheet = ws
End Function

Private Sub DropSheet()
    Dim prev As Boolean
    prev = Application.DisplayAlerts
    Application.DisplayAlerts = False
    On Error Resume Next
    ThisWorkbook.Worksheets(SHEET_NAME).Delete
    On Error GoTo 0
    Application.DisplayAlerts = prev
End Sub
