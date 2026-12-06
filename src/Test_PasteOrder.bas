Attribute VB_Name = "Test_PasteOrder"
' SPDX-License-Identifier: MIT
' Copyright (c) 2026 JM - see LICENSE
' @desc 목록 순서 정렬 옵션의 e2e 계약 테스트 담당
' @depends modFilterRun, modRowOrder, modCache, modUnivFilter, modShortcuts, ClipboardAPI, LogShim
Option Explicit

Private Const SHEET_NAME As String = "UF_OrderTest"
Private Const OTHER_NAME As String = "UF_OrderOther"
' 행 2..9 키/원번호: c1 a2 b3 a4 d5 b6 1000(#,##0)7 e8
' 붙여넣기 b, a, zz(누락), 1000(보정 -> 1,000), c -> 가시 원번호 3,6,2,4,7,1, 숨김 5/8은 제자리
Private Const PASTE As String = "b" & vbLf & "a" & vbLf & "zz" & vbLf & "1000" & vbLf & "c"
Private Const EXPECT_SORTED As String = "3,6,2,4,7,1"
Private Const EXPECT_ORIGINAL As String = "1,2,3,4,6,7"

' @desc 일반 자동 필터 범위에서 가시행이 붙여넣은 순서로 정렬되고 숨김행/보조열이 원상인지 검증함
Public Sub Test_PO_PlainRange()
    Dim ws As Worksheet, r As Object
    Set ws = PrepSheet()
    Set r = modFilterRun.RunFilter(ws.Range("A2:A9"), ws.Range("A1:B9"), 1, PASTE, False, False, False, _
                                   bValueCorrection:=True, bPasteOrder:=True)
    LogShim.AssertEq "po_plain_ok", True, r("Ok")
    LogShim.AssertEq "po_plain_order", EXPECT_SORTED, VisibleOrig(ws)
    LogShim.AssertEq "po_plain_hidden_d", 5, ws.Range("B6").Value2
    LogShim.AssertEq "po_plain_hidden_e", 8, ws.Range("B9").Value2
    LogShim.AssertEq "po_plain_helper_clear", 0, Application.WorksheetFunction.CountA(ws.Columns(3))
    LogShim.AssertEq "po_plain_filter_kept", True, ws.FilterMode
    LogShim.AssertEq "po_plain_no_warning", "", CStr(r("WarningMessage"))
    LogShim.AssertEq "po_plain_selfcheck", "", CStr(r("SelfCheckNote"))
    DropSheet
End Sub

' @desc 시트에 좌우 정렬 설정이 남아 있어도 행 기준으로 정렬하는지 검증함
Public Sub Test_PO_SavedOrientation()
    Dim ws As Worksheet, r As Object
    Set ws = PrepSheet()
    ' Range.Sort는 생략한 Orientation을 시트에 기억된 값으로 채운다 - 좌우 정렬을 한 번 남겨 둔다
    ws.Range("E1:F1").Value2 = Array(2, 1)
    ws.Range("E1:F1").Sort Key1:=ws.Range("E1"), Order1:=xlAscending, Header:=xlNo, Orientation:=xlLeftToRight
    ws.Range("E1:F1").ClearContents
    Set r = modFilterRun.RunFilter(ws.Range("A2:A9"), ws.Range("A1:B9"), 1, PASTE, False, False, False, _
                                   bValueCorrection:=True, bPasteOrder:=True)
    LogShim.AssertEq "po_orient_ok", True, r("Ok")
    LogShim.AssertEq "po_orient_order", EXPECT_SORTED, VisibleOrig(ws)
    LogShim.AssertEq "po_orient_headers", "K,N", ws.Range("A1").Value2 & "," & ws.Range("B1").Value2
    LogShim.AssertEq "po_orient_no_warning", "", CStr(r("WarningMessage"))
    DropSheet
End Sub

' @desc 다른 행을 읽는 수식이 있으면 필터만 걸고 정렬은 건너뛰며 안내하는지 검증함
Public Sub Test_PO_FormulaSkipped()
    Dim ws As Worksheet, r As Object
    Set ws = PrepSheet()
    ' 윗행을 읽는 수식(값은 원번호 3 그대로)
    ws.Range("B4").Formula = "=B3+1"
    Set r = modFilterRun.RunFilter(ws.Range("A2:A9"), ws.Range("A1:B9"), 1, PASTE, False, False, False, _
                                   bValueCorrection:=True, bPasteOrder:=True)
    LogShim.AssertEq "po_formula_ok", True, r("Ok")
    LogShim.AssertEq "po_formula_order", EXPECT_ORIGINAL, VisibleOrig(ws)
    LogShim.AssertEq "po_formula_filter_kept", True, ws.FilterMode
    LogShim.AssertEq "po_formula_warning", True, InStr(CStr(r("WarningMessage")), "수식") > 0
    LogShim.AssertEq "po_formula_no_sort_status", 0, InStr(r("StatusMessage"), "목록 순서로 정렬")
    LogShim.AssertEq "po_formula_helper_clear", 0, Application.WorksheetFunction.CountA(ws.Columns(3))
    DropSheet
End Sub

' @desc 같은 행만 참조하는 수식은 정렬되고 행을 따라가 값이 유지되는지 검증함
Public Sub Test_PO_RowSafeFormulaSorted()
    Dim ws As Worksheet, r As Object, i As Long, bad As Long
    Set ws = PrepSheet()
    ws.Range("C1").Value2 = "F"
    ws.Range("C2:C9").Formula = "=B2*10"
    ' 값 사이에 낀 수식 한 칸도 같은 행만 보면 정렬한다
    ws.Range("B4").Formula = "=1+2"
    Set r = modFilterRun.RunFilter(ws.Range("A2:A9"), ws.Range("A1:C9"), 1, PASTE, False, False, False, _
                                   bValueCorrection:=True, bPasteOrder:=True)
    LogShim.AssertEq "po_safe_ok", True, r("Ok")
    LogShim.AssertEq "po_safe_order", EXPECT_SORTED, VisibleOrig(ws)
    LogShim.AssertEq "po_safe_no_warning", "", CStr(r("WarningMessage"))
    For i = 2 To 9
        If ws.Cells(i, 3).Value2 <> ws.Cells(i, 2).Value2 * 10 Then bad = bad + 1
    Next i
    LogShim.AssertEq "po_safe_values", 0, bad
    LogShim.AssertEq "po_safe_formula", "=B2*10", ws.Range("C2").Formula
    LogShim.AssertEq "po_safe_helper_clear", 0, Application.WorksheetFunction.CountA(ws.Columns(4))
    DropSheet
End Sub

' @desc 수식 종류별로 정렬 허용과 거절이 실측 기준대로 갈리는지 검증함
Public Sub Test_PO_SortSafeFormulas()
    Dim ws As Worksheet, body As Range, f As Variant, i As Long
    Set ws = PrepSheet()
    Set body = ws.Range("A2:C9")
    LogShim.AssertEq "po_ss_values", True, modRowOrder.SortSafeFormulas(body)
    f = Array("=B2*2", "=$B2&""-""&A2", "=SUMIF(A:A,A2,B:B)", "=B2/SUM(B:B)", "=IF(B2>3,""H"",""L"")")
    For i = 0 To UBound(f)
        ws.Range("C2:C9").Formula = f(i)
        LogShim.AssertEq "po_ss_safe_" & (i + 1), True, modRowOrder.SortSafeFormulas(body)
    Next i
    f = Array("=B2+N(C1)", "=B3", "=B2/$B$2", "=B2*$Z$1", "=COUNTIF(A$2:A2,A2)", "=ROW()-1", _
              "=OFFSET(B2,-1,0)", "=INDIRECT(""B""&2)", "=G2", "=B2+$G2", "=SUM(B2:G2)")
    For i = 0 To UBound(f)
        ws.Range("C2:C9").Formula = f(i)
        LogShim.AssertEq "po_ss_unsafe_" & (i + 1), False, modRowOrder.SortSafeFormulas(body)
    Next i

    ' 한 열에 서로 다른 수식이 섞이면 거절, 값과 한 가지 수식이 섞이면 허용
    ws.Range("C2:C9").Formula = "=B2*2"
    ws.Range("C5").Formula = "=B5*3"
    LogShim.AssertEq "po_ss_mixed_formulas", False, modRowOrder.SortSafeFormulas(body)
    ws.Range("C5").Value2 = 7
    LogShim.AssertEq "po_ss_mixed_values", True, modRowOrder.SortSafeFormulas(body)

    ' 필터로 숨은 행의 수식도 본다
    ws.Range("C6").Formula = "=B5*2"
    ws.Range("A1:C9").AutoFilter Field:=1, Criteria1:="a"
    LogShim.AssertEq "po_ss_hidden_row", False, modRowOrder.SortSafeFormulas(body)
    ws.AutoFilterMode = False

    ' 한 행은 자리를 바꿀 상대가 없고, 보호된 시트는 가려낼 수 없어 거절
    LogShim.AssertEq "po_ss_one_row", True, modRowOrder.SortSafeFormulas(ws.Range("A6:C6"))
    ws.Range("C2:C9").Formula = "=B2*2"
    ws.Protect
    LogShim.AssertEq "po_ss_protected", False, modRowOrder.SortSafeFormulas(body)
    ws.Unprotect
    DropSheet
End Sub

' @desc 같은 행이라도 표 밖의 칸을 가리키는 수식은 거절하고 표 안, 열 전체, 다른 시트, [@열]은 정렬하는지 검증함
Public Sub Test_PO_SameRowOutside()
    Dim t As Variant, f As Variant, i As Long, sOther As String
    sOther = "'" & PrepOther() & "'!B2"
    For Each t In Array(False, True)
        ' G열은 범위 밖이다: 정렬하면 다른 행의 G를 읽는다(실측) - 필터만 걸고 알린다
        LogShim.AssertEq "po_out_refused_" & t, EXPECT_ORIGINAL & "|True|0", OrderCase(CBool(t), "=G2")
        LogShim.AssertEq "po_out_self_sheet_" & t, EXPECT_ORIGINAL & "|True|0", OrderCase(CBool(t), "=" & SHEET_NAME & "!B2*2")
        f = Array("=B2*2", "=VLOOKUP(A2,$A:$B,2,FALSE)", "=" & sOther)
        For i = 0 To UBound(f)
            LogShim.AssertEq "po_out_safe_" & t & "_" & (i + 1), EXPECT_SORTED & "|False|0", OrderCase(CBool(t), CStr(f(i)))
        Next i
    Next t
    LogShim.AssertEq "po_out_table_col", EXPECT_SORTED & "|False|0", OrderCase(True, "=[@N]*2")
    DropOther
End Sub

' 정렬 결과|수식 안내가 있는지|값이 행을 따라가지 않은 행 수 (B열이 행마다 다른 원번호다)
Private Function OrderCase(ByVal bTable As Boolean, ByVal sFormula As String) As String
    Dim ws As Worksheet, lo As ListObject, r As Object, kept As Object, i As Long, bad As Long
    Set ws = PrepSheet()
    ws.Range("C1").Value2 = "F"
    For i = 2 To 9
        ws.Cells(i, 7).Value2 = i * 100
    Next i
    If bTable Then Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("A1:C9"), , xlYes)
    ws.Range("C2:C9").Formula = sFormula
    Set kept = CreateObject("Scripting.Dictionary")
    For i = 2 To 9
        kept(ws.Cells(i, 2).Value2) = ws.Cells(i, 3).Value2
    Next i
    If bTable Then
        Set r = modFilterRun.RunFilter(lo.DataBodyRange.Columns(1), lo.Range, 1, PASTE, False, False, False, _
                                       bValueCorrection:=True, bPasteOrder:=True)
    Else
        Set r = modFilterRun.RunFilter(ws.Range("A2:A9"), ws.Range("A1:C9"), 1, PASTE, False, False, False, _
                                       bValueCorrection:=True, bPasteOrder:=True)
    End If
    For i = 2 To 9
        If ws.Cells(i, 3).Value2 <> kept(ws.Cells(i, 2).Value2) Then bad = bad + 1
    Next i
    OrderCase = VisibleOrig(ws) & "|" & (InStr(CStr(r("WarningMessage")), "수식") > 0) & "|" & bad
    DropSheet
End Function

Private Function PrepOther() As String
    Dim ws As Worksheet, i As Long
    DropOther
    Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    ws.Name = OTHER_NAME
    For i = 2 To 9
        ws.Cells(i, 2).Value2 = 1000 + i
    Next i
    PrepOther = OTHER_NAME
End Function

Private Sub DropOther()
    Dim prev As Boolean
    prev = Application.DisplayAlerts
    Application.DisplayAlerts = False
    On Error Resume Next
    ThisWorkbook.Worksheets(OTHER_NAME).Delete
    On Error GoTo 0
    Application.DisplayAlerts = prev
End Sub

' @desc 오른쪽 열에 데이터가 있으면 덮어쓰지 않고 정렬을 건너뛰며 안내하는지 검증함
Public Sub Test_PO_RightColumnBusy()
    Dim ws As Worksheet, r As Object
    Set ws = PrepSheet()
    ws.Range("C5").Value2 = "keep"
    Set r = modFilterRun.RunFilter(ws.Range("A2:A9"), ws.Range("A1:B9"), 1, PASTE, False, False, False, _
                                   bValueCorrection:=True, bPasteOrder:=True)
    LogShim.AssertEq "po_busy_ok", True, r("Ok")
    LogShim.AssertEq "po_busy_order_untouched", EXPECT_ORIGINAL, VisibleOrig(ws)
    LogShim.AssertEq "po_busy_data_kept", "keep", CStr(ws.Range("C5").Value2)
    LogShim.AssertEq "po_busy_warned", True, InStr(r("WarningMessage"), "오른쪽 열") > 0
    LogShim.AssertEq "po_busy_no_sort_status", 0, InStr(r("StatusMessage"), "목록 순서로 정렬")
    DropSheet
End Sub

' @desc 표(ListObject)에서 정렬 후 임시 열이 제거되어 열 수가 원상인지 검증함
Public Sub Test_PO_Table()
    Dim ws As Worksheet, lo As ListObject, r As Object
    Set ws = PrepSheet()
    Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("A1:B9"), , xlYes)
    Set r = modFilterRun.RunFilter(lo.DataBodyRange.Columns(1), lo.Range, 1, PASTE, False, False, False, _
                                   bValueCorrection:=True, bPasteOrder:=True)
    LogShim.AssertEq "po_table_ok", True, r("Ok")
    LogShim.AssertEq "po_table_order", EXPECT_SORTED, VisibleOrig(ws)
    LogShim.AssertEq "po_table_cols", 2, lo.ListColumns.Count
    LogShim.AssertEq "po_table_range", "$A$1:$B$9", lo.Range.Address
    LogShim.AssertEq "po_table_no_warning", "", CStr(r("WarningMessage"))
    LogShim.AssertEq "po_table_helper_clear", 0, Application.WorksheetFunction.CountA(ws.Columns(3))
    DropSheet
End Sub

' @desc 표 오른쪽 열이 차 있으면 열 추가 경로로 대체해 데이터를 지키고, 합계 행이 있어도 정렬되는지 검증함
Public Sub Test_PO_TableBusyAndTotals()
    Dim ws As Worksheet, lo As ListObject, r As Object
    Set ws = PrepSheet()
    ws.Range("C5").Value2 = "keep"            ' 표 생성 뒤에 쓰면 표가 자동 확장되므로 먼저 쓴다
    Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("A1:B9"), , xlYes)
    Set r = modFilterRun.RunFilter(lo.DataBodyRange.Columns(1), lo.Range, 1, PASTE, False, False, False, _
                                   bValueCorrection:=True, bPasteOrder:=True)
    LogShim.AssertEq "po_tbusy_order", EXPECT_SORTED, VisibleOrig(ws)
    LogShim.AssertEq "po_tbusy_data_kept", "keep", CStr(ws.Range("C5").Value2)
    LogShim.AssertEq "po_tbusy_cols", 2, lo.ListColumns.Count
    LogShim.AssertEq "po_tbusy_no_warning", "", CStr(r("WarningMessage"))

    ws.Range("C5").ClearContents
    lo.AutoFilter.ShowAllData
    lo.Sort.SortFields.Clear
    lo.Sort.SortFields.Add Key:=lo.ListColumns(2).DataBodyRange, Order:=xlAscending
    lo.Sort.Apply
    lo.Sort.SortFields.Clear
    lo.ShowTotals = True
    lo.ListColumns(2).TotalsCalculation = xlTotalsCalculationSum
    Set r = modFilterRun.RunFilter(lo.DataBodyRange.Columns(1), lo.Range, 1, PASTE, False, False, False, _
                                   bValueCorrection:=True, bPasteOrder:=True)
    LogShim.AssertEq "po_totals_ok", True, r("Ok")
    LogShim.AssertEq "po_totals_order", EXPECT_SORTED, VisibleOrig(ws)
    LogShim.AssertEq "po_totals_range", "$A$1:$B$10", lo.Range.Address
    LogShim.AssertEq "po_totals_sum", 23, ws.Range("B10").Value2   ' SUBTOTAL: 가시 3+6+2+4+7+1
    LogShim.AssertEq "po_totals_helper_clear", 0, Application.WorksheetFunction.CountA(ws.Columns(3))
    LogShim.AssertEq "po_totals_no_warning", "", CStr(r("WarningMessage"))
    DropSheet
End Sub

' @desc 제외/부분일치는 옵션이 켜져도 정렬하지 않고, 키는 창의 순서 정렬 설정을 읽지 않는지 검증함
Public Sub Test_PO_ModesAndQuick()
    Dim ws As Worksheet, r As Object, priorOrder As Boolean
    Set ws = PrepSheet()
    Set r = modFilterRun.RunFilter(ws.Range("A2:A9"), ws.Range("A1:B9"), 1, "d" & vbLf & "e", True, False, False, _
                                   bPasteOrder:=True)
    LogShim.AssertEq "po_exclude_untouched", EXPECT_ORIGINAL, VisibleOrig(ws)
    Set r = modFilterRun.RunFilter(ws.Range("A2:A9"), ws.Range("A1:B9"), 1, "b" & vbLf & "a" & vbLf & "c", _
                                   False, False, True, bPasteOrder:=True)
    LogShim.AssertEq "po_partial_untouched", "1,2,3,4,6", VisibleOrig(ws)

    ' 키의 뜻은 누른 키만으로 정한다: 창에서 켠 순서 정렬을 따르지 않는다(격리)
    priorOrder = modUnivFilter.G_PasteOrder
    modUnivFilter.G_PasteOrder = True
    ws.AutoFilterMode = False
    ClipboardAPI.SetClipboardText "b" & vbLf & "a" & vbLf & "c"
    Set r = modShortcuts.KeyFilter(ws.Range("A2"), False, False)
    modUnivFilter.G_PasteOrder = priorOrder
    LogShim.AssertEq "po_quick_ok", True, r("Ok")
    LogShim.AssertEq "po_quick_order", "1,2,3,4,6", VisibleOrig(ws)
    LogShim.AssertEq "po_quick_no_sort_status", 0, InStr(r("StatusMessage"), "정렬")
    DropSheet
End Sub

Private Function VisibleOrig(ByVal ws As Worksheet) As String
    Dim i As Long, s As String
    For i = 2 To 9
        If Not ws.Rows(i).Hidden Then
            If Len(s) > 0 Then s = s & ","
            s = s & CStr(ws.Cells(i, 2).Value2)
        End If
    Next i
    VisibleOrig = s
End Function

Private Function PrepSheet() As Worksheet
    Dim ws As Worksheet, keys As Variant, i As Long
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(SHEET_NAME)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add( _
            After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = SHEET_NAME
    End If
    ws.AutoFilterMode = False
    ws.Cells.Clear
    modCache.ClearCache
    ws.Range("A1:B1").Value2 = Array("K", "N")
    keys = Array("c", "a", "b", "a", "d", "b", 1000, "e")
    ws.Range("A8").NumberFormat = "#,##0"
    For i = 0 To 7
        ws.Cells(i + 2, 1).Value2 = keys(i)
        ws.Cells(i + 2, 2).Value2 = i + 1
    Next i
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
