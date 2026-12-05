Attribute VB_Name = "Test_Apply"
' SPDX-License-Identifier: MIT
' Copyright (c) 2026 JM - see LICENSE
' @desc modApply 적용 계약과 스캔-매칭-적용 e2e 테스트 담당
' @depends modApply, modColumnScan, modMatch, clsColAsset, LogShim
Option Explicit

' 2026-07 재설계 스펙: xlFilterValues 단일 Tier 적용을 실기 시트로 고정한다.

Private Const SHEET_NAME As String = "UF_ApplyTest"

' @desc 포함 모드 배열 적용과 가시 행수를 검증함
Public Sub Test_AP_IncludeArray()
    Dim ws As Worksheet
    Set ws = PrepSheet()
    PutTextCol ws, Array("Apple", "Banana", "Cherry")

    Dim sel As Object

    Set sel = CreateObject("Scripting.Dictionary")
    sel("Apple") = Empty
    sel("Cherry") = Empty

    Dim info As Object
    Set info = modApply.ApplyDisplays(ws.Range("A1:A4"), 1, sel, False, False)

    LogShim.AssertEq "ap_inc_mode", "array", CStr(info("Mode"))
    LogShim.AssertEq "ap_inc_visible", CLng(2), modApply.CountVisibleRows(ws.Range("A1:A4"))

    DropSheet
End Sub

' @desc 제외 여집합 + 빈칸 유지 적용을 검증함
Public Sub Test_AP_ExcludeWithBlanks()
    Dim ws As Worksheet
    Set ws = PrepSheet()
    ws.Range("A1").Value = "H"
    ws.Range("A2").Value = "AA"
    ' A3 빈칸
    ws.Range("A4").Value = "BB"

    ' "AA" 제외 -> 여집합 {BB} + 빈칸
    Dim comp As Object
    Set comp = CreateObject("Scripting.Dictionary")
    comp("BB") = Empty

    Dim info As Object
    Set info = modApply.ApplyDisplays(ws.Range("A1:A4"), 1, comp, True, False)

    LogShim.AssertEq "ap_exc_visible", CLng(2), modApply.CountVisibleRows(ws.Range("A1:A4"))
    LogShim.AssertEq "ap_exc_blank_shown", False, ws.Rows(3).Hidden
    LogShim.AssertEq "ap_exc_aa_hidden", True, ws.Rows(2).Hidden

    DropSheet
End Sub

' @desc 모든 행이 숨으면 가시 행수 0, 조건을 풀면 다시 세는지 검증함
Public Sub Test_AP_HideAllAndClear()
    Dim ws As Worksheet
    Set ws = PrepSheet()
    PutTextCol ws, Array("Apple", "Banana")

    ' 엔진은 모든 행을 숨기는 조건을 걸지 않는다(B1) - 손으로 건 조건으로 센다
    ws.Range("A1:A3").AutoFilter Field:=1, Criteria1:="=zzz"
    LogShim.AssertEq "ap_hideall", CLng(0), modApply.CountVisibleRows(ws.Range("A1:A3"))

    modApply.ResetFilters ws.Range("A1:A3")
    LogShim.AssertEq "ap_clear", CLng(2), modApply.CountVisibleRows(ws.Range("A1:A3"))

    DropSheet
End Sub

' @desc 스택 모드의 타 열 AND 결합을 검증함
Public Sub Test_AP_Stack()
    Dim ws As Worksheet
    Set ws = PrepSheet()
    ws.Range("A1").Value = "H1": ws.Range("B1").Value = "H2"
    ws.Range("A2").Value = "X": ws.Range("B2").Value = "P"
    ws.Range("A3").Value = "X": ws.Range("B3").Value = "Q"
    ws.Range("A4").Value = "Y": ws.Range("B4").Value = "P"

    Dim rng As Range
    Set rng = ws.Range("A1:B4")

    Dim s1 As Object

    Set s1 = CreateObject("Scripting.Dictionary")
    s1("X") = Empty
    modApply.ApplyDisplays rng, 1, s1, False, False

    Dim s2 As Object

    Set s2 = CreateObject("Scripting.Dictionary")
    s2("P") = Empty
    modApply.ApplyDisplays rng, 2, s2, False, True   ' Stack: 1열 필터 유지

    LogShim.AssertEq "ap_stack_and", CLng(1), modApply.CountVisibleRows(rng)
    LogShim.AssertEq "ap_stack_row2", False, ws.Rows(2).Hidden

    ' Reset: 두 필드 모두 해제 후 재적용
    modApply.ApplyDisplays rng, 2, s2, False, False
    LogShim.AssertEq "ap_reset_clears", CLng(2), modApply.CountVisibleRows(rng)

    DropSheet
End Sub

' @desc 255자 초과 항목의 등호 스칼라 경로를 검증함
Public Sub Test_AP_LongItem()
    Dim ws As Worksheet
    Set ws = PrepSheet()
    Dim longVal As String
    longVal = String$(300, "A")
    ws.Range("A1").Value = "H"
    ws.Range("A2").NumberFormat = "@"
    ws.Range("A2").Value = longVal
    ws.Range("A3").Value = "BB"

    Dim sel As Object

    Set sel = CreateObject("Scripting.Dictionary")
    sel(longVal) = Empty

    Dim info As Object
    Set info = modApply.ApplyDisplays(ws.Range("A1:A3"), 1, sel, False, False)

    LogShim.AssertEq "ap_long_mode", "scalar", CStr(info("Mode"))
    LogShim.AssertEq "ap_long_visible", CLng(1), modApply.CountVisibleRows(ws.Range("A1:A3"))

    ' 2건 스칼라는 유지, 3건부터는 기존 필터를 보존하며 명시적으로 거부.
    sel(String$(300, "B")) = Empty
    Set info = modApply.ApplyDisplays(ws.Range("A1:A3"), 1, sel, False, False)
    LogShim.AssertEq "ap_long_pair_mode", "scalar", CStr(info("Mode"))
    ws.Range("A1:A3").AutoFilter Field:=1, Criteria1:="BB"
    Dim oldCriteria As String
    oldCriteria = CStr(ws.AutoFilter.Filters(1).Criteria1)
    sel(String$(300, "C")) = Empty
    Dim errNum As Long
    On Error Resume Next
    modApply.ApplyDisplays ws.Range("A1:A3"), 1, sel, False, False
    errNum = Err.Number
    On Error GoTo 0
    LogShim.AssertEq "ap_long_rejected", CLng(vbObjectError + 2101), errNum
    LogShim.AssertEq "ap_long_preserved", oldCriteria, CStr(ws.AutoFilter.Filters(1).Criteria1)
    LogShim.AssertEq "ap_long_old_row_visible", False, ws.Rows(3).Hidden

    sel.RemoveAll
    Set info = modApply.ApplyDisplays(ws.Range("A1:A3"), 1, sel, False, False)
    LogShim.AssertEq "ap_empty_preserved", oldCriteria, CStr(ws.AutoFilter.Filters(1).Criteria1)

    ws.AutoFilterMode = False
    PutTextCol ws, Array(longVal & "*", longVal & "tail", longVal & "?", longVal & "~?", longVal & "Z")
    sel(longVal & "*") = Empty
    Set info = modApply.ApplyDisplays(ws.Range("A1:A6"), 1, sel, False, False)
    LogShim.AssertEq "ap_long_star_literal", CLng(1), modApply.CountVisibleRows(ws.Range("A1:A6"))
    LogShim.AssertEq "ap_long_star_selected", False, ws.Rows(2).Hidden
    sel(longVal & "~?") = Empty
    Set info = modApply.ApplyDisplays(ws.Range("A1:A6"), 1, sel, False, False)
    LogShim.AssertEq "ap_long_pair_literal", CLng(2), modApply.CountVisibleRows(ws.Range("A1:A6"))
    LogShim.AssertEq "ap_long_tilde_selected", False, ws.Rows(5).Hidden
    LogShim.AssertEq "ap_long_question_hidden", True, ws.Rows(4).Hidden
    sel.RemoveAll
    sel(longVal & "?") = Empty
    Set info = modApply.ApplyDisplays(ws.Range("A1:A6"), 1, sel, False, False)
    LogShim.AssertEq "ap_long_question_literal", CLng(1), modApply.CountVisibleRows(ws.Range("A1:A6"))
    LogShim.AssertEq "ap_long_question_selected", False, ws.Rows(4).Hidden

    DropSheet
End Sub

' @desc 제외 모드 긴 값 탈락 거부와 스칼라 경로 유지를 검증함
Public Sub Test_AP_ExcludeLongRefused()
    Dim ws As Worksheet
    Set ws = PrepSheet()
    Dim longVal As String
    longVal = String$(300, "A")
    ws.Range("A1").Value = "H"
    ws.Range("A2").NumberFormat = "@"
    ws.Range("A2").Value = longVal
    ws.Range("A3").Value = "a"
    ws.Range("A4").Value = "b"

    ws.Range("A1:A4").AutoFilter Field:=1, Criteria1:="b"
    Dim oldCriteria As String
    oldCriteria = CStr(ws.AutoFilter.Filters(1).Criteria1)

    Dim comp As Object

    Set comp = CreateObject("Scripting.Dictionary")
    comp(longVal) = Empty
    comp("b") = Empty
    Dim errNum As Long
    On Error Resume Next
    modApply.ApplyDisplays ws.Range("A1:A4"), 1, comp, False, False, bNoDrop:=True
    errNum = Err.Number
    On Error GoTo 0
    LogShim.AssertEq "ap_exlong_rejected", CLng(vbObjectError + 2102), errNum
    LogShim.AssertEq "ap_exlong_preserved", oldCriteria, CStr(ws.AutoFilter.Filters(1).Criteria1)
    LogShim.AssertEq "ap_exlong_long_hidden", True, ws.Rows(2).Hidden
    LogShim.AssertEq "ap_exlong_b_visible", False, ws.Rows(4).Hidden

    ' 긴 값만 남기는 경우는 등호 스칼라라 정확하므로 그대로 적용한다.
    comp.RemoveAll
    comp(longVal) = Empty
    Dim info As Object
    Set info = modApply.ApplyDisplays(ws.Range("A1:A4"), 1, comp, False, False, bNoDrop:=True)
    LogShim.AssertEq "ap_exlong_scalar_mode", "scalar", CStr(info("Mode"))
    LogShim.AssertEq "ap_exlong_scalar_visible", CLng(1), modApply.CountVisibleRows(ws.Range("A1:A4"))
    LogShim.AssertEq "ap_exlong_scalar_row", False, ws.Rows(2).Hidden

    DropSheet
End Sub

' @desc 와일드카드/물결표 문자를 담은 값의 배열/스칼라 리터럴 적용을 검증함(P15/P15c)
Public Sub Test_AP_WildcardLiteral()
    Dim ws As Worksheet
    Set ws = PrepSheet()
    ws.Range("A:A").NumberFormat = "@"
    ' 행: 2=a*b 3=axb 4=a~b 5=a?c 6=abc 7=a~xb
    PutTextCol ws, Array("a*b", "axb", "a~b", "a?c", "abc", "a~xb")
    Dim area As Range
    Set area = ws.Range("A1:A7")

    Dim sel As Object

    Set sel = CreateObject("Scripting.Dictionary")
    sel("a*b") = Empty
    modApply.ApplyDisplays area, 1, sel, False, False
    LogShim.AssertEq "ap_wc_star_only", CLng(1), modApply.CountVisibleRows(area)
    LogShim.AssertEq "ap_wc_star_row", False, ws.Rows(2).Hidden

    sel.RemoveAll
    sel("a?c") = Empty
    modApply.ApplyDisplays area, 1, sel, False, False
    LogShim.AssertEq "ap_wc_question_only", CLng(1), modApply.CountVisibleRows(area)
    LogShim.AssertEq "ap_wc_question_row", False, ws.Rows(5).Hidden

    ' 와일드카드 없는 ~ 는 이스케이프하지 않아야 매칭된다(P15c)
    sel.RemoveAll
    sel("a~b") = Empty
    modApply.ApplyDisplays area, 1, sel, False, False
    LogShim.AssertEq "ap_wc_tilde_only", CLng(1), modApply.CountVisibleRows(area)
    LogShim.AssertEq "ap_wc_tilde_row", False, ws.Rows(4).Hidden

    ' 2항목 배열도 패턴 해석 경계(P15d) - a*b가 axb/a~b/a~xb를 끌어오면 안 된다
    sel.RemoveAll
    sel("a*b") = Empty
    sel("abc") = Empty
    modApply.ApplyDisplays area, 1, sel, False, False
    LogShim.AssertEq "ap_wc_pair_visible", CLng(2), modApply.CountVisibleRows(area)

    ' 제외 여집합(3항목 이상 = 리터럴 값 목록): "axb"만 제외되어야 한다
    Dim comp As Object
    Set comp = CreateObject("Scripting.Dictionary")
    comp("a*b") = Empty
    comp("a~b") = Empty
    comp("a?c") = Empty
    comp("abc") = Empty
    comp("a~xb") = Empty
    modApply.ApplyDisplays area, 1, comp, False, False
    LogShim.AssertEq "ap_wc_exclude_visible", CLng(5), modApply.CountVisibleRows(area)
    LogShim.AssertEq "ap_wc_exclude_axb_hidden", True, ws.Rows(3).Hidden

    ' 긴 값 등호 스칼라: 와일드카드 없는 ~ 포함 값
    ws.AutoFilterMode = False
    Dim longVal As String
    longVal = String$(300, "A") & "~Z"
    PutTextCol ws, Array(longVal, "BB")
    sel.RemoveAll
    sel(longVal) = Empty
    Dim info As Object
    Set info = modApply.ApplyDisplays(ws.Range("A1:A3"), 1, sel, False, False)
    LogShim.AssertEq "ap_wc_long_tilde_mode", "scalar", CStr(info("Mode"))
    LogShim.AssertEq "ap_wc_long_tilde_visible", CLng(1), modApply.CountVisibleRows(ws.Range("A1:A3"))

    DropSheet
End Sub

' @desc 연산자로 시작하는 텍스트 값의 배열 리터럴 적용을 검증함(P19)
Public Sub Test_AP_OperatorText()
    Dim ws As Worksheet
    Set ws = PrepSheet()
    ws.Range("A:A").NumberFormat = "@"
    ' 행: 2=>10 3=<5 4==x 5=x 6=a
    PutTextCol ws, Array(">10", "<5", "'=x", "x", "a")
    Dim area As Range
    Set area = ws.Range("A1:A6")

    Dim sel As Object

    Set sel = CreateObject("Scripting.Dictionary")
    sel(">10") = Empty
    modApply.ApplyDisplays area, 1, sel, False, False
    LogShim.AssertEq "ap_op_gt_visible", CLng(1), modApply.CountVisibleRows(area)
    LogShim.AssertEq "ap_op_gt_row", False, ws.Rows(2).Hidden

    ' = 로 시작하는 값이 x 행을 끌어오면 안 된다
    sel.RemoveAll
    sel("=x") = Empty
    modApply.ApplyDisplays area, 1, sel, False, False
    LogShim.AssertEq "ap_op_eq_visible", CLng(1), modApply.CountVisibleRows(area)
    LogShim.AssertEq "ap_op_eq_row", False, ws.Rows(4).Hidden

    sel.RemoveAll
    sel("<5") = Empty
    sel("a") = Empty
    modApply.ApplyDisplays area, 1, sel, False, False
    LogShim.AssertEq "ap_op_pair_visible", CLng(2), modApply.CountVisibleRows(area)

    ' 제외 여집합: 연산자 값이 섞여도 "a"만 숨긴다
    Dim comp As Object
    Set comp = CreateObject("Scripting.Dictionary")
    comp(">10") = Empty
    comp("<5") = Empty
    comp("=x") = Empty
    comp("x") = Empty
    modApply.ApplyDisplays area, 1, comp, False, False
    LogShim.AssertEq "ap_op_exclude_visible", CLng(4), modApply.CountVisibleRows(area)
    LogShim.AssertEq "ap_op_exclude_a_hidden", True, ws.Rows(6).Hidden

    DropSheet
End Sub

' @desc 회계 열 스캔-값브리지-적용 e2e를 검증함 (실측 P6 확정 경로)
Public Sub Test_AP_AccountingE2E()
    Dim ws As Worksheet
    Set ws = PrepSheet()
    ws.Range("A1").Value = "H"
    ws.Range("A2:A3").NumberFormat = "_-$* #,##0_-;-$* #,##0_-;_-$* ""-""_-;_-@_-"
    ws.Range("A2").Value = 1234
    ws.Range("A3").Value = 5678

    Dim asset As clsColAsset
    Set asset = modColumnScan.BuildAsset(ws.Range("A2:A3"), "T")

    ' 사용자는 화면 요지("1,234")를 입력 -> 값 레인이 접힌 키로 브리지
    Dim r As Object
    Set r = modMatch.Execute(Array("1,234"), asset, False, True)
    LogShim.AssertEq "ap_acc_matched", CLng(1), r("Matched").Count
    LogShim.AssertEq "ap_acc_corrected", True, r("Corrections").exists("1,234")

    modApply.ApplyDisplays ws.Range("A1:A3"), 1, r("Matched"), False, False
    LogShim.AssertEq "ap_acc_visible", CLng(1), modApply.CountVisibleRows(ws.Range("A1:A3"))
    LogShim.AssertEq "ap_acc_row2", False, ws.Rows(2).Hidden

    DropSheet
End Sub

' @desc 날짜 열 표시 레인 적용 e2e와 자가검증 일치를 검증함
Public Sub Test_AP_DateE2E()
    Dim ws As Worksheet
    Set ws = PrepSheet()
    ws.Range("A1").Value = "H"
    ws.Range("A2").NumberFormat = "yyyy-mm-dd"
    ws.Range("A2").Value = DateSerial(2024, 1, 3)
    ws.Range("A3").NumberFormat = "@"
    ws.Range("A3").Value = "2024-01-03"
    ws.Range("A4").NumberFormat = "yyyy-mm-dd"
    ws.Range("A4").Value = DateSerial(2024, 1, 5)

    Dim asset As clsColAsset
    Set asset = modColumnScan.BuildAsset(ws.Range("A2:A4"), "T")

    Dim r As Object
    Set r = modMatch.Execute(Array("2024-01-03"), asset, False)

    modApply.ApplyDisplays ws.Range("A1:A4"), 1, r("Matched"), False, False

    ' 표시 쌍둥이(실제 날짜 + 텍스트) 2행 -> 자가검증 기대값과 실측 일치
    Dim expected As Long
    expected = asset.ExpectedRows(r("Matched"), False)
    LogShim.AssertEq "ap_date_expected", CLng(2), expected
    LogShim.AssertEq "ap_date_visible", expected, modApply.CountVisibleRows(ws.Range("A1:A4"))

    DropSheet
End Sub

' 헤더+텍스트 열을 만든다.
Private Sub PutTextCol(ByVal ws As Worksheet, ByVal vals As Variant)
    ws.Range("A1").Value = "H"
    Dim i As Long
    For i = LBound(vals) To UBound(vals)
        ws.Cells(i + 2, 1).Value = vals(i)
    Next i
End Sub

Private Function PrepSheet() As Worksheet
    Dim ws As Worksheet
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

' @desc 조건 65,536개 한도에서 초과만 적용 전에 거부함을 검증함
Public Sub Test_AP_ItemCap()
    Dim ws As Worksheet
    Set ws = PrepSheet()
    PutTextCol ws, Array("k1", "k2", "k65537")
    ws.Range("A1:A4").AutoFilter Field:=1, Criteria1:="k2"

    Dim sel As Object, i As Long
    Set sel = CreateObject("Scripting.Dictionary")
    For i = 1 To 65537
        sel("k" & i) = Empty
    Next i

    ' 65,537개: Excel은 오류 없이 첫 1개(k1)만 적용한다 - 걸기 전에 막고 기존 필터를 둔다
    Dim errNum As Long
    On Error Resume Next
    modApply.ApplyDisplays ws.Range("A1:A4"), 1, sel, False, False
    errNum = Err.Number
    On Error GoTo 0
    LogShim.AssertEq "ap_cap_rejected", CLng(vbObjectError + 2103), errNum
    LogShim.AssertEq "ap_cap_preserved", False, ws.Rows(3).Hidden
    LogShim.AssertEq "ap_cap_preserved_hidden", True, ws.Rows(2).Hidden

    ' 빈칸 항목도 개수에 든다: 65,536개 + 빈칸은 거부
    sel.Remove "k65537"
    On Error Resume Next
    modApply.ApplyDisplays ws.Range("A1:A4"), 1, sel, True, False
    errNum = Err.Number
    On Error GoTo 0
    LogShim.AssertEq "ap_cap_blank_counts", CLng(vbObjectError + 2103), errNum

    ' 65,536개는 온전히 적용된다
    Dim info As Object
    Set info = modApply.ApplyDisplays(ws.Range("A1:A4"), 1, sel, False, False)
    LogShim.AssertEq "ap_cap_ok_applied", CLng(65536), CLng(info("Applied"))
    LogShim.AssertEq "ap_cap_ok_visible", CLng(2), modApply.CountVisibleRows(ws.Range("A1:A4"))

    DropSheet
End Sub
