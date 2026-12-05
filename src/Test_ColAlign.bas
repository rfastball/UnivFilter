Attribute VB_Name = "Test_ColAlign"
' SPDX-License-Identifier: MIT
' Copyright (c) 2026 JM - see LICENSE
' @desc 열 맞춤의 계획/이동/되돌리기/복사 복원 계약 테스트 담당
' @depends modColAlign, modUnivFilter, modCopySource, modReport, ClipboardAPI, Utilities, LogShim
Option Explicit

Private Const SHEET_NAME As String = "UF_ColAlignTest"
Private Const ORIG_HEADS As String = "name|dept|pay|memo|calc"

' @desc 일반 범위에서 목록 순서로 앞에 모으고 수식/너비/범위 밖 셀이 지켜지며 되돌려지는지 검증함
Public Sub Test_CA_PlainOrder()
    Dim ws As Worksheet, area As Range, plan As Object, msg As String
    Set ws = Prep("plain")
    Set area = ws.Range("A1:E6")
    Set plan = modColAlign.PlanAlign(area, L("memo", " PAY ", "zzz", "name", "memo"))
    LogShim.AssertEq "ca_plain_count", "3", CStr(plan("Count"))
    LogShim.AssertEq "ca_plain_hide", "2", CStr(plan("Hide"))
    LogShim.AssertEq "ca_plain_missing", "zzz", Join1(plan("Missing"))
    LogShim.AssertEq "ca_plain_shown", "memo|pay|name", Join1(plan("Shown"))
    LogShim.AssertEq "ca_plain_needmove", True, CBool(plan("NeedMove"))
    LogShim.AssertEq "ca_plain_clears", False, CBool(plan("ClearsFilter"))

    LogShim.AssertEq "ca_plain_ok", True, modColAlign.ApplyAlign(area, plan, False, msg)
    LogShim.AssertEq "ca_plain_msg", "열 맞춤: 3개 열 표시, 2개 숨김, 없는 머리글 1개", msg
    LogShim.AssertEq "ca_plain_heads", "memo|pay|name|dept|calc", Heads(ws)
    LogShim.AssertEq "ca_plain_hidden", "...HH", Hid(ws)
    LogShim.AssertEq "ca_plain_row", "m2|200|n2", CStr(ws.Range("A2").Value2) & "|" & CStr(ws.Range("B2").Value2) & "|" & CStr(ws.Range("C2").Value2)
    LogShim.AssertEq "ca_plain_outside_ref", "=B2", ws.Range("H1").Formula
    LogShim.AssertEq "ca_plain_below", "below", CStr(ws.Range("C10").Value2)
    LogShim.AssertEq "ca_plain_width", "25", CStr(ws.Columns(2).ColumnWidth)
    LogShim.AssertEq "ca_plain_nofilter", False, ws.AutoFilterMode

    LogShim.AssertEq "ca_plain_undo", True, modColAlign.UndoCore(msg)
    LogShim.AssertEq "ca_plain_undo_heads", ORIG_HEADS, Heads(ws)
    LogShim.AssertEq "ca_plain_undo_hidden", ".....", Hid(ws)
    LogShim.AssertEq "ca_plain_undo_ref", "=C2", ws.Range("H1").Formula
    LogShim.AssertEq "ca_plain_undo_width", "25", CStr(ws.Columns(3).ColumnWidth)
    msg = ""
    LogShim.AssertEq "ca_plain_undo_once", False, modColAlign.UndoCore(msg)
    DropSheet
End Sub

' @desc 마지막 열을 맨 앞으로 옮기고 되돌리는지 검증함
Public Sub Test_CA_LastToFront()
    Dim ws As Worksheet, area As Range, msg As String
    Set ws = Prep("plain")
    Set area = ws.Range("A1:E6")
    LogShim.AssertEq "ca_last_ok", True, Align(area, L("calc", "memo"))
    LogShim.AssertEq "ca_last_heads", "calc|memo|name|dept|pay", Heads(ws)
    LogShim.AssertEq "ca_last_undo", True, modColAlign.UndoCore(msg)
    LogShim.AssertEq "ca_last_undo_heads", ORIG_HEADS, Heads(ws)
    DropSheet
End Sub

' @desc 자동 필터 범위가 밀리지 않고, 옮길 때만 조건이 풀리며, 숨김만이면 조건이 남는지 검증함
Public Sub Test_CA_SheetFilter()
    Dim ws As Worksheet, area As Range, plan As Object, msg As String
    ' 조건 없이 켜져만 있음: 범위 유지
    Set ws = Prep("filter")
    Set area = ws.AutoFilter.Range
    LogShim.AssertEq "ca_af_plain_ok", True, Align(area, L("memo", "pay"))
    LogShim.AssertEq "ca_af_plain_range", "$A$1:$E$6", ws.AutoFilter.Range.Address
    LogShim.AssertEq "ca_af_plain_undo", True, modColAlign.UndoCore(msg)
    LogShim.AssertEq "ca_af_plain_undo_range", "$A$1:$E$6", ws.AutoFilter.Range.Address

    ' 조건 + 이동: 조건은 풀리고 필터는 같은 범위에 켜진 채
    Set ws = Prep("filter")
    ws.Range("A1:E6").AutoFilter Field:=2, Criteria1:="sales"
    Set area = ws.AutoFilter.Range
    Set plan = modColAlign.PlanAlign(area, L("pay", "name"))
    LogShim.AssertEq "ca_af_crit_clears", True, CBool(plan("ClearsFilter"))
    LogShim.AssertEq "ca_af_crit_ok", True, modColAlign.ApplyAlign(area, plan, False, msg)
    LogShim.AssertEq "ca_af_crit_heads", "pay|name|dept|memo|calc", Heads(ws)
    LogShim.AssertEq "ca_af_crit_hidden", "..HHH", Hid(ws)
    LogShim.AssertEq "ca_af_crit_range", "$A$1:$E$6", ws.AutoFilter.Range.Address
    LogShim.AssertEq "ca_af_crit_released", False, ws.FilterMode
    LogShim.AssertEq "ca_af_crit_undo", True, modColAlign.UndoCore(msg)
    LogShim.AssertEq "ca_af_crit_undo_heads", ORIG_HEADS, Heads(ws)

    ' 조건 + 숨김만: 조건을 건드리지 않고, 같은 목록으로 다시 하면 바꿀 것이 없다
    Set ws = Prep("filter")
    ws.Range("A1:E6").AutoFilter Field:=2, Criteria1:="sales"
    Set area = ws.AutoFilter.Range
    Set plan = modColAlign.PlanAlign(area, L("name", "dept"))
    LogShim.AssertEq "ca_af_hide_needmove", False, CBool(plan("NeedMove"))
    LogShim.AssertEq "ca_af_hide_clears", False, CBool(plan("ClearsFilter"))
    LogShim.AssertEq "ca_af_hide_aligned", False, CBool(plan("Aligned"))
    LogShim.AssertEq "ca_af_hide_ok", True, modColAlign.ApplyAlign(area, plan, False, msg)
    LogShim.AssertEq "ca_af_hide_hidden", "..HHH", Hid(ws)
    LogShim.AssertEq "ca_af_hide_kept", True, ws.FilterMode
    LogShim.AssertEq "ca_af_hide_row", True, ws.Rows(3).Hidden
    LogShim.AssertEq "ca_af_hide_again", True, _
        CBool(modColAlign.PlanAlign(ws.AutoFilter.Range, L("name", "dept"))("Aligned"))
    DropSheet
End Sub

' @desc 조건이 걸리고 합계 행이 있는 표에서 옮기고 되돌리는지 검증함
Public Sub Test_CA_Table()
    Dim ws As Worksheet, lo As ListObject, area As Range, plan As Object, msg As String, turnOn As Boolean
    Set ws = Prep("table")
    Set lo = ws.ListObjects(1)
    lo.ShowTotals = True
    lo.Range.AutoFilter Field:=2, Criteria1:="sales"
    Set area = modColAlign.TargetArea(ws.Range("B2"), turnOn, msg)
    LogShim.AssertEq "ca_tbl_area", "$A$1:$E$7", area.Address
    LogShim.AssertEq "ca_tbl_turnon", False, turnOn
    Set plan = modColAlign.PlanAlign(area, L("calc", "memo"))
    LogShim.AssertEq "ca_tbl_clears", True, CBool(plan("ClearsFilter"))
    LogShim.AssertEq "ca_tbl_ok", True, modColAlign.ApplyAlign(area, plan, turnOn, msg)
    LogShim.AssertEq "ca_tbl_heads", "calc|memo|name|dept|pay", Heads(ws)
    LogShim.AssertEq "ca_tbl_hidden", "..HHH", Hid(ws)
    LogShim.AssertEq "ca_tbl_range", "$A$1:$E$7", lo.Range.Address
    LogShim.AssertEq "ca_tbl_released", False, lo.AutoFilter.FilterMode
    LogShim.AssertEq "ca_tbl_undo", True, modColAlign.UndoCore(msg)
    LogShim.AssertEq "ca_tbl_undo_heads", ORIG_HEADS, Heads(ws)
    LogShim.AssertEq "ca_tbl_undo_range", "$A$1:$E$7", lo.Range.Address
    DropSheet
End Sub

' @desc 머리글만 있는 빈 표도 대상이 되어 맞춰지는지 검증함
Public Sub Test_CA_EmptyTable()
    Dim ws As Worksheet, area As Range, msg As String, turnOn As Boolean
    Set ws = Prep("plain")
    ws.Range("J1:L1").Value = Array("a", "b", "c")
    ws.ListObjects.Add xlSrcRange, ws.Range("J1:L1"), , xlYes
    Set area = modColAlign.TargetArea(ws.Range("K1"), turnOn, msg)
    LogShim.AssertEq "ca_empty_target", False, area Is Nothing
    LogShim.AssertEq "ca_empty_ok", True, Align(area, L("c", "a"))
    LogShim.AssertEq "ca_empty_heads", "c|a|b", Heads(ws, "J1:L1")
    LogShim.AssertEq "ca_empty_hidden", "..H", Hid(ws, "J1:L1")
    DropSheet
End Sub

' @desc 필터 없는 일반 범위는 성공한 뒤에만 필터가 켜지고 되돌리면 꺼지는지 검증함
Public Sub Test_CA_TurnOnFilter()
    Dim ws As Worksheet, area As Range, msg As String, turnOn As Boolean
    Set ws = Prep("plain")
    Set area = modColAlign.TargetArea(ws.Range("B3"), turnOn, msg)
    LogShim.AssertEq "ca_on_area", "$A$1:$E$6", area.Address
    LogShim.AssertEq "ca_on_flag", True, turnOn
    LogShim.AssertEq "ca_on_not_yet", False, ws.AutoFilterMode
    LogShim.AssertEq "ca_on_nomatch", "0", CStr(modColAlign.PlanAlign(area, L("zzz"))("Count"))
    LogShim.AssertEq "ca_on_nomatch_off", False, ws.AutoFilterMode
    LogShim.AssertEq "ca_on_ok", True, Align(area, L("pay"), turnOn)
    LogShim.AssertEq "ca_on_filter", True, ws.AutoFilterMode
    LogShim.AssertEq "ca_on_range", "$A$1:$E$6", ws.AutoFilter.Range.Address
    LogShim.AssertEq "ca_on_undo", True, modColAlign.UndoCore(msg)
    LogShim.AssertEq "ca_on_undo_off", False, ws.AutoFilterMode
    LogShim.AssertEq "ca_on_undo_heads", ORIG_HEADS, Heads(ws)

    ' 홀로 있는 셀과 보호된 시트는 대상이 아니다
    LogShim.AssertEq "ca_on_single", True, modColAlign.TargetArea(ws.Range("M20"), turnOn, msg) Is Nothing
    ws.Protect
    LogShim.AssertEq "ca_on_protected", True, modColAlign.TargetArea(ws.Range("B3"), turnOn, msg) Is Nothing
    LogShim.AssertEq "ca_on_protected_msg", True, InStr(msg, "보호") > 0
    ws.Unprotect
    DropSheet
End Sub

' @desc 미리 숨긴 열이 다시 보이고, 같은 이름 머리글이 원래 순서로 함께 오는지 검증함
Public Sub Test_CA_HiddenAndDuplicates()
    Dim ws As Worksheet, area As Range, msg As String
    Set ws = Prep("plain")
    Set area = ws.Range("A1:E6")
    ws.Columns(4).Hidden = True
    LogShim.AssertEq "ca_prehid_ok", True, Align(area, L("memo"))
    LogShim.AssertEq "ca_prehid_hidden", ".HHHH", Hid(ws)
    LogShim.AssertEq "ca_prehid_undo", True, modColAlign.UndoCore(msg)
    LogShim.AssertEq "ca_prehid_undo_hidden", "...H.", Hid(ws)

    Set ws = Prep("plain")
    Set area = ws.Range("A1:E6")
    ws.Range("D1").Value2 = "Pay"
    LogShim.AssertEq "ca_dup_ok", True, Align(area, L("pay"))
    LogShim.AssertEq "ca_dup_heads", "pay|Pay|name|dept|calc", Heads(ws)
    LogShim.AssertEq "ca_dup_row", "200|m2", CStr(ws.Range("A2").Value2) & "|" & CStr(ws.Range("B2").Value2)
    LogShim.AssertEq "ca_dup_hidden", "..HHH", Hid(ws)
    DropSheet
End Sub

' @desc 옮기다 실패하면 앞의 이동까지 되돌리고 설정이 복원되는지 검증함
Public Sub Test_CA_FailRollback()
    Dim ws As Worksheet, msg As String, plan As Object
    Dim key As XlEnableCancelKey, calc As XlCalculation, scr As Boolean
    Set ws = Prep("plain")
    ' 두 열에 걸친 배열 수식: 한쪽 열만 떼어 옮기면 1004다
    ws.Range("C6:D6").FormulaArray = "=A6:B6"
    ws.Columns(5).Hidden = True
    key = Application.EnableCancelKey
    calc = Application.Calculation
    scr = Application.ScreenUpdating
    ' 수식 거절을 건너뛰어 중간 실패를 만든다: dept는 옮겨지고 pay에서 실패한다
    Set plan = modColAlign.PlanAlign(ws.Range("A1:E6"), L("dept", "pay"))
    plan("Formula") = False
    LogShim.AssertEq "ca_fail_result", False, modColAlign.ApplyAlign(ws.Range("A1:E6"), plan, False, msg)
    LogShim.AssertEq "ca_fail_msg", True, InStr(msg, "원래대로") > 0
    LogShim.AssertEq "ca_fail_heads", ORIG_HEADS, Heads(ws)
    LogShim.AssertEq "ca_fail_row", "n2|sales", CStr(ws.Range("A2").Value2) & "|" & CStr(ws.Range("B2").Value2)
    LogShim.AssertEq "ca_fail_hidden", "....H", Hid(ws)
    LogShim.AssertEq "ca_fail_cancelkey", CLng(key), CLng(Application.EnableCancelKey)
    LogShim.AssertEq "ca_fail_calc", CLng(calc), CLng(Application.Calculation)
    LogShim.AssertEq "ca_fail_screen", scr, Application.ScreenUpdating
    msg = ""
    LogShim.AssertEq "ca_fail_no_undo", False, modColAlign.UndoCore(msg)
    DropSheet
End Sub

' @desc 본문에 수식이 있으면 옮기기를 거절하고 숨김만이거나 요약 행 수식뿐이면 맞추는지 검증함
Public Sub Test_CA_FormulaRefused()
    Dim ws As Worksheet, lo As ListObject, plan As Object, msg As String
    Set ws = Prep("plain")
    ws.Range("E3").Formula = "=C3*2"
    Set plan = modColAlign.PlanAlign(ws.Range("A1:E6"), L("calc", "pay"))
    LogShim.AssertEq "ca_formula_plan", True, CBool(plan("Formula"))
    LogShim.AssertEq "ca_formula_result", False, modColAlign.ApplyAlign(ws.Range("A1:E6"), plan, False, msg)
    LogShim.AssertEq "ca_formula_msg", True, InStr(msg, "수식") > 0
    LogShim.AssertEq "ca_formula_heads", ORIG_HEADS, Heads(ws)
    LogShim.AssertEq "ca_formula_hidden", ".....", Hid(ws)
    LogShim.AssertEq "ca_formula_kept", "=C3*2", ws.Range("E3").Formula

    ' 옮길 것이 없으면 수식에 영향이 없으므로 맞춘다
    Set plan = modColAlign.PlanAlign(ws.Range("A1:E6"), L("name", "dept"))
    LogShim.AssertEq "ca_formula_hide_plan", False, CBool(plan("Formula"))
    LogShim.AssertEq "ca_formula_hide_ok", True, modColAlign.ApplyAlign(ws.Range("A1:E6"), plan, False, msg)
    LogShim.AssertEq "ca_formula_hide_hidden", "..HHH", Hid(ws)

    ' 한 칸과 보호된 시트는 다른 경로로 본다
    LogShim.AssertEq "ca_formula_one_cell", True, Utilities.AnyFormula(ws.Range("E3"))
    LogShim.AssertEq "ca_formula_one_value", False, Utilities.AnyFormula(ws.Range("E4"))
    LogShim.AssertEq "ca_formula_values", False, Utilities.AnyFormula(ws.Range("A2:D6"))
    ws.Protect
    LogShim.AssertEq "ca_formula_protected", True, Utilities.AnyFormula(ws.Range("A2:E6"))
    LogShim.AssertEq "ca_formula_protected_values", False, Utilities.AnyFormula(ws.Range("A2:D6"))
    ws.Unprotect

    ' 표 밖 수식(H1)과 표의 요약 행 수식은 거절 사유가 아니다
    Set ws = Prep("table")
    Set lo = ws.ListObjects(1)
    lo.ShowTotals = True
    lo.ListColumns(5).TotalsCalculation = xlTotalsCalculationSum
    LogShim.AssertEq "ca_formula_totals_has", True, CBool(ws.Range("E7").HasFormula)
    Set plan = modColAlign.PlanAlign(lo.Range, L("calc", "pay"))
    LogShim.AssertEq "ca_formula_totals_plan", False, CBool(plan("Formula"))
    LogShim.AssertEq "ca_formula_totals_ok", True, modColAlign.ApplyAlign(lo.Range, plan, False, msg)
    LogShim.AssertEq "ca_formula_totals_heads", "calc|pay|name|dept|memo", Heads(ws)
    DropSheet
End Sub

' @desc 병합이 있는 범위는 옮기지 않고 거절하며 숨김만이면 맞춰지는지 검증함
Public Sub Test_CA_MergedRefused()
    Dim ws As Worksheet, plan As Object, msg As String
    Set ws = Prep("plain")
    ws.Range("B1").ClearContents
    ws.Range("A1:B1").Merge
    ' memo를 병합 칸 사이에 끼워 넣으면 오류 없이 병합이 풀린다 - 시작하지 않는다
    Set plan = modColAlign.PlanAlign(ws.Range("A1:E6"), L("name", "memo"))
    LogShim.AssertEq "ca_merge_plan", True, CBool(plan("Merged"))
    LogShim.AssertEq "ca_merge_result", False, modColAlign.ApplyAlign(ws.Range("A1:E6"), plan, False, msg)
    LogShim.AssertEq "ca_merge_msg", True, InStr(msg, "병합") > 0
    LogShim.AssertEq "ca_merge_heads", "name||pay|memo|calc", Heads(ws)
    LogShim.AssertEq "ca_merge_hidden", ".....", Hid(ws)
    LogShim.AssertEq "ca_merge_kept", "$A$1:$B$1", ws.Range("A1").MergeArea.Address

    ' 옮길 것이 없으면 병합을 건드리지 않으므로 맞춘다
    Set plan = modColAlign.PlanAlign(ws.Range("A1:E6"), L("name"))
    LogShim.AssertEq "ca_merge_hide_plan", False, CBool(plan("Merged"))
    LogShim.AssertEq "ca_merge_hide_ok", True, modColAlign.ApplyAlign(ws.Range("A1:E6"), plan, False, msg)
    LogShim.AssertEq "ca_merge_hide_hidden", ".HHHH", Hid(ws)
    LogShim.AssertEq "ca_merge_hide_kept", "$A$1:$B$1", ws.Range("A1").MergeArea.Address
    DropSheet
End Sub

' @desc 텍스트 목록의 모양별 해석과, 숨긴 열로 시작한 복사를 원본에서 읽는지 검증함
Public Sub Test_CA_HeaderNames()
    Dim ws As Worksheet
    LogShim.AssertEq "ca_names_vertical", "a|b|c", _
        Join1(modColAlign.HeaderNames(Nothing, "a" & vbCrLf & "b" & vbCrLf & vbCrLf & "c" & vbCrLf))
    LogShim.AssertEq "ca_names_firstline", "a|b", _
        Join1(modColAlign.HeaderNames(Nothing, "a" & vbTab & "b" & vbCrLf & "x" & vbTab & "y" & vbCrLf))
    LogShim.AssertEq "ca_names_leadblank", "h2|h3", _
        Join1(modColAlign.HeaderNames(Nothing, vbTab & "h2" & vbTab & "h3" & vbCrLf))
    LogShim.AssertEq "ca_names_blankline", "h1|h2", _
        Join1(modColAlign.HeaderNames(Nothing, vbCrLf & "h1" & vbTab & "h2" & vbCrLf & "x" & vbTab & "y" & vbCrLf))
    LogShim.AssertEq "ca_names_empty", "0", CStr(modColAlign.HeaderNames(Nothing, "").Count)

    ' 숨긴 첫 열로 시작하는 여러 행 복사: 텍스트는 한 줄로 뭉치지만 원본의 첫 보이는 행만 읽는다
    Set ws = Prep("plain")
    ws.Columns(1).Hidden = True
    ws.Range("A1:D3").Copy
    LogShim.AssertEq "ca_names_source", "dept|pay|memo", _
        Join1(modColAlign.HeaderNames(modCopySource.LinkSource(), ClipboardAPI.GetClipboardText()))
    ' 세로 목록 원본
    ws.Range("B1:B3").Copy
    LogShim.AssertEq "ca_names_source_col", "dept|sales|dev", _
        Join1(modColAlign.HeaderNames(modCopySource.LinkSource(), ClipboardAPI.GetClipboardText()))
    DropSheet
End Sub

' @desc 숨긴 날짜 머리글이 보이는 글자와 실제 값 양쪽으로 맞는지 검증함
Public Sub Test_CA_DateHeader()
    Dim ws As Worksheet, area As Range, plan As Object
    Set ws = Prep("plain")
    Set area = ws.Range("A1:E6")
    ws.Range("C1").Value2 = CDbl(DateSerial(2024, 1, 1))
    ws.Range("C1").NumberFormat = "yyyy-mm"
    ws.Columns(3).Hidden = True
    Set plan = modColAlign.PlanAlign(area, L("2024-01"))
    LogShim.AssertEq "ca_date_display", "1", CStr(plan("Count"))
    LogShim.AssertEq "ca_date_label", "2024-01", Join1(plan("Shown"))
    LogShim.AssertEq "ca_date_value", "1", _
        CStr(modColAlign.PlanAlign(area, L(CStr(CDbl(DateSerial(2024, 1, 1)))))("Count"))
    ' 표시 문자열 경로도 매칭 키: 전각 숫자로 온 목록이 맞는다
    LogShim.AssertEq "ca_date_wide", "1", CStr(modColAlign.PlanAlign(area, L(ChrW(&HFF12) & ChrW(&HFF10) & _
        ChrW(&HFF12) & ChrW(&HFF14) & "-" & ChrW(&HFF10) & ChrW(&HFF11)))("Count"))
    ' 확인 창에 적는 이름은 보이는 글자 그대로다(대소문자를 접지 않는다)
    ws.Range("D1").Value2 = 5
    ws.Range("D1").NumberFormat = """Q""0"
    LogShim.AssertEq "ca_date_label_case", "Q5", Join1(modColAlign.PlanAlign(area, L("q5"))("Shown"))
    DropSheet
End Sub

' 실측 16쌍(docs/reference/2026-12-05_stack_probe_findings.md "머리글의 같음 판정"): 이름, 머리글, 목록, 맞는 열 수
' @desc 머리글과 목록 이름의 같음 판정이 매칭 키의 실측 16쌍과 같은지 검증함
Public Sub Test_CA_PairTable()
    Dim ws As Worksheet, pairs As Variant, i As Long
    Set ws = Prep("plain")
    pairs = Array( _
        "paren", "금액(원)", "금액" & ChrW(&HFF08) & "원" & ChrW(&HFF09), 1, _
        "alpha", "ABC코드", ChrW(&HFF21) & ChrW(&HFF22) & ChrW(&HFF23) & "코드", 1, _
        "paren_alpha", "수량(EA)", "수량" & ChrW(&HFF08) & ChrW(&HFF25) & ChrW(&HFF21) & ChrW(&HFF09), 1, _
        "kana", ChrW(&HFF76) & ChrW(&HFF85), ChrW(&H30AB) & ChrW(&H30CA), 1, _
        "unit", ChrW(&H338F), "kg", 1, _
        "won", "단가" & ChrW(&H20A9), "단가\", 1, _
        "lf_space", "단가" & vbLf & "(원)", "단가 (원)", 1, _
        "edge_space", " 고객명 ", "고객명", 1, _
        "edge_wide_space", ChrW(&H3000) & "고객명", "고객명", 1, _
        "case", "Code", "code", 1, _
        "lf_glued", "단가" & vbLf & "(원)", "단가(원)", 0, _
        "nbsp", "고객명" & ChrW(&HA0), "고객명", 0, _
        "inner_space", "고객 명", "고객명", 0, _
        "circled", ChrW(&H2460) & "번", "1번", 0, _
        "zwsp", "고객명" & ChrW(&H200B), "고객명", 0, _
        "crlf", "비고" & vbCrLf & "(선택)", "비고 (선택)", 0)
    For i = 0 To UBound(pairs) Step 4
        ws.Range("J1").Value2 = pairs(i + 1)
        LogShim.AssertEq "ca_pair_" & pairs(i), CStr(pairs(i + 3)), _
            CStr(modColAlign.PlanAlign(ws.Range("J1"), L(pairs(i + 2)))("Count"))
    Next i
    DropSheet
End Sub

' @desc 폭만 다른 머리글이 맞춰지고, 둘이면 둘 다 오며, 되돌리기가 폭만 다른 머리글 편집을 막지 않는지 검증함
Public Sub Test_CA_WidthVariants()
    Dim ws As Worksheet, plan As Object, msg As String
    Set ws = Prep("plain")
    ws.Range("C1").Value2 = "금액(원)"
    LogShim.AssertEq "ca_wide_ok", True, Align(ws.Range("A1:E6"), L("금액" & ChrW(&HFF08) & "원" & ChrW(&HFF09)))
    LogShim.AssertEq "ca_wide_heads", "금액(원)|name|dept|memo|calc", Heads(ws)
    LogShim.AssertEq "ca_wide_hidden", ".HHHH", Hid(ws)
    ' 되돌리기 가드도 같은 판정이다: 폭만 바꾼 머리글은 같은 열로 보고 되돌린다(값은 그대로)
    ws.Range("A1").Value2 = "금액" & ChrW(&HFF08) & "원" & ChrW(&HFF09)
    LogShim.AssertEq "ca_wide_undo", True, modColAlign.UndoCore(msg)
    LogShim.AssertEq "ca_wide_undo_heads", "name|dept|금액" & ChrW(&HFF08) & "원" & ChrW(&HFF09) & "|memo|calc", Heads(ws)
    LogShim.AssertEq "ca_wide_undo_hidden", ".....", Hid(ws)

    ' 폭만 다른 같은 이름의 머리글 두 열은 둘 다 딸려 온다
    Set ws = Prep("plain")
    ws.Range("D1").Value2 = ChrW(&HFF30) & ChrW(&HFF21) & ChrW(&HFF39)
    Set plan = modColAlign.PlanAlign(ws.Range("A1:E6"), L("pay"))
    LogShim.AssertEq "ca_wide_dup_count", "2", CStr(plan("Count"))
    LogShim.AssertEq "ca_wide_dup_line", "pay(2열)", Join1(plan("Dups"))
    LogShim.AssertEq "ca_wide_dup_ok", True, modColAlign.ApplyAlign(ws.Range("A1:E6"), plan, False, msg)
    LogShim.AssertEq "ca_wide_dup_heads", "pay|" & ChrW(&HFF30) & ChrW(&HFF21) & ChrW(&HFF39) & "|name|dept|calc", Heads(ws)
    DropSheet
End Sub

' @desc 맞춘 뒤 표가 바뀌면 되돌리지 않고 그대로 두는지 검증함
Public Sub Test_CA_UndoRefusesChanged()
    Dim ws As Worksheet, area As Range, msg As String
    Set ws = Prep("plain")
    Set area = ws.Range("A1:E6")
    LogShim.AssertEq "ca_refuse_ok", True, Align(area, L("pay"))
    ws.Range("B1").Value2 = "changed"
    LogShim.AssertEq "ca_refuse_result", False, modColAlign.UndoCore(msg)
    LogShim.AssertEq "ca_refuse_msg", True, InStr(msg, "바뀌어") > 0
    LogShim.AssertEq "ca_refuse_heads", "pay|changed|dept|memo|calc", Heads(ws)
    LogShim.AssertEq "ca_refuse_hidden", ".HHHH", Hid(ws)
    DropSheet
End Sub

' @desc 확인 창 문구와 긴 목록 줄임을 검증함
Public Sub Test_CA_ConfirmText()
    Dim ws As Worksheet, area As Range, plan As Object
    Set ws = Prep("filter")
    ws.Range("A1:E6").AutoFilter Field:=2, Criteria1:="sales"
    Set area = ws.AutoFilter.Range
    Set plan = modColAlign.PlanAlign(area, L("pay", "name", "zzz", "yyy"))
    LogShim.AssertEq "ca_confirm_text", "복사한 머리글대로 열을 맞춥니다." & vbCrLf & vbCrLf & _
        "  맞는 열: 2개 (pay, name)" & vbCrLf & "  숨길 열: 3개" & vbCrLf & _
        "  이 표에 없는 머리글: zzz, yyy" & vbCrLf & "  필터 조건이 해제됩니다.", modColAlign.ConfirmText(plan)

    Set plan = modColAlign.PlanAlign(area, L("name", "u1", "u2", "u3", "u4", "u5", "u6", "u7"))
    LogShim.AssertEq "ca_confirm_preview", "복사한 머리글대로 열을 맞춥니다." & vbCrLf & vbCrLf & _
        "  맞는 열: 1개 (name)" & vbCrLf & "  숨길 열: 4개" & vbCrLf & _
        "  이 표에 없는 머리글: u1, u2, u3, u4, u5 외 2개", modColAlign.ConfirmText(plan)

    ' 같은 이름의 머리글이 둘 이상 맞으면 숨길 열 아래에 이름(첫 열의 머리글)과 열 수, 여럿이면 한 줄에 잇는다
    Set ws = Prep("plain")
    ws.Range("D1").Value2 = "Pay"
    Set plan = modColAlign.PlanAlign(ws.Range("A1:E6"), L("pay"))
    LogShim.AssertEq "ca_confirm_dup", "복사한 머리글대로 열을 맞춥니다." & vbCrLf & vbCrLf & _
        "  맞는 열: 2개 (pay, Pay)" & vbCrLf & "  숨길 열: 3개" & vbCrLf & _
        "  같은 이름의 머리글: pay(2열)", modColAlign.ConfirmText(plan)
    ws.Range("E1").Value2 = "NAME"
    Set plan = modColAlign.PlanAlign(ws.Range("A1:E6"), L("pay", "name", "zzz"))
    LogShim.AssertEq "ca_confirm_dups", "복사한 머리글대로 열을 맞춥니다." & vbCrLf & vbCrLf & _
        "  맞는 열: 4개 (pay, Pay, name, NAME)" & vbCrLf & "  숨길 열: 1개" & vbCrLf & _
        "  같은 이름의 머리글: pay(2열), name(2열)" & vbCrLf & _
        "  이 표에 없는 머리글: zzz", modColAlign.ConfirmText(plan)
    DropSheet
End Sub

' @desc 열을 옮긴 뒤 복사 상태가 원본 재복사 또는 텍스트로 되살아나는지 검증함
Public Sub Test_CA_RestoreCopy()
    Dim ws As Worksheet, area As Range, src As Range, mode As Long, clip As String

    ' 표 밖 원본: 다시 복사해 복사 모드까지 되살린다
    Set ws = Prep("plain")
    Set area = ws.Range("A1:E6")
    ws.Range("J1").Value2 = "pay"
    ws.Range("J1").Copy
    mode = Application.CutCopyMode
    Set src = modCopySource.LinkSource()
    clip = ClipboardAPI.GetClipboardText()
    LogShim.AssertEq "ca_copy_src", "$J$1", src.Address
    LogShim.AssertEq "ca_copy_align", True, Align(area, L("pay"))
    LogShim.AssertEq "ca_copy_wiped", "0", CStr(CLng(Application.CutCopyMode))
    LogShim.AssertEq "ca_copy_outside", "$J$1", modCopySource.OutsideSource(src, ws.Range("A1:E6")).Address
    modCopySource.RestoreCopy src, mode, clip
    LogShim.AssertEq "ca_copy_mode", True, (Application.CutCopyMode <> 0)
    LogShim.AssertEq "ca_copy_text", clip, ClipboardAPI.GetClipboardText()
    Application.CutCopyMode = False

    ' 표 안 원본: 그 주소는 이제 다른 열이라 텍스트만 되살린다
    Set ws = Prep("plain")
    Set area = ws.Range("A1:E6")
    ws.Range("C1:D1").Copy
    mode = Application.CutCopyMode
    Set src = modCopySource.LinkSource()
    clip = ClipboardAPI.GetClipboardText()
    Set src = modCopySource.OutsideSource(src, area)
    LogShim.AssertEq "ca_copy_in_dropped", True, src Is Nothing
    LogShim.AssertEq "ca_copy_in_align", True, Align(area, L("pay", "memo"))
    modCopySource.RestoreCopy src, mode, clip
    LogShim.AssertEq "ca_copy_in_mode", "0", CStr(CLng(Application.CutCopyMode))
    LogShim.AssertEq "ca_copy_in_text", clip, ClipboardAPI.GetClipboardText()

    ' 텍스트만 있던 클립보드(다른 프로그램, 보이는 칸 복사)
    Set ws = Prep("plain")
    Set area = ws.Range("A1:E6")
    clip = "memo" & vbCrLf
    ClipboardAPI.SetClipboardText clip
    LogShim.AssertEq "ca_copy_txt_align", True, Align(area, L("memo"))
    modCopySource.RestoreCopy Nothing, 0, clip
    LogShim.AssertEq "ca_copy_txt_text", clip, ClipboardAPI.GetClipboardText()
    DropSheet
End Sub

' @desc 단축키 진입점이 바꿀 것이 없으면 창 없이 상태 표시줄만 쓰고 설정과 클립보드를 두는지 검증함
Public Sub Test_CA_Handler()
    Dim ws As Worksheet, clip As String, key As XlEnableCancelKey
    Set ws = Prep("plain")
    LogShim.AssertEq "ca_handler_prep", True, Align(ws.Range("A1:E6"), L("name", "dept"))
    clip = "name" & vbTab & "dept" & vbCrLf
    ClipboardAPI.SetClipboardText clip
    ws.Activate
    ws.Range("A2").Select
    key = Application.EnableCancelKey
    modColAlign.ColAlign
    LogShim.AssertEq "ca_handler_status", True, InStr(CStr(Application.StatusBar), "이미") > 0
    LogShim.AssertEq "ca_handler_cancelkey", CLng(key), CLng(Application.EnableCancelKey)
    LogShim.AssertEq "ca_handler_clip", clip, ClipboardAPI.GetClipboardText()
    LogShim.AssertEq "ca_handler_nofilter", False, ws.AutoFilterMode
    modReport.ClearStatusBar ' 예약된 상태바 소거를 지운다 - 남으면 테스트 뒤 닫힌 통합 문서를 Excel이 다시 연다
    DropSheet
End Sub

' 열린 행 거르기 설정 창은 머리글 셀 Range를 쥐고 실행 때 대상을 다시 해석한다(frmFilter01.RunCurrentFilter).
' @desc 쥐고 있던 머리글 셀 Range가 옮겨진 열을 따라가는지 검증함
Public Sub Test_CA_RangeFollowsMove()
    Dim ws As Worksheet, hdr As Range
    Set ws = Prep("filter")
    Set hdr = ws.Range("C1")
    LogShim.AssertEq "ca_follow_ok", True, Align(ws.AutoFilter.Range, L("pay"))
    LogShim.AssertEq "ca_follow_addr", "$A$1", hdr.Address
    LogShim.AssertEq "ca_follow_value", "pay", CStr(hdr.Value2)
    DropSheet
End Sub

' @desc 100행 x 200열에서 20개 열 맞춤과 되돌리기 시간을 로그로 남김
Public Sub ProbeColAlign200()
    Dim ws As Worksheet, v() As Variant, r As Long, c As Long, names As New Collection, msg As String, t As Double
    DropSheet
    Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    ws.Name = SHEET_NAME
    ReDim v(1 To 101, 1 To 200)
    For c = 1 To 200
        v(1, c) = "h" & c
        For r = 2 To 101
            v(r, c) = r * c
        Next r
    Next c
    ws.Range("A1").Resize(101, 200).Value2 = v
    For c = 200 To 10 Step -10
        names.Add "h" & c
    Next c
    t = Timer
    LogShim.AssertEq "ca_probe_ok", True, Align(ws.Range("A1").Resize(101, 200), names)
    LogShim.LogEvent "ca_probe", Array("align_ms"), Array(CLng((Timer - t) * 1000))
    t = Timer
    LogShim.AssertEq "ca_probe_undo", True, modColAlign.UndoCore(msg)
    LogShim.LogEvent "ca_probe", Array("undo_ms"), Array(CLng((Timer - t) * 1000))
    DropSheet
End Sub

' @desc 표 전체를 가리키는 범위 참조가 맞춘 뒤와 되돌린 뒤에 그대로인지 검증함
Public Sub Test_CA_FullRangeRefs()
    Dim ws As Worksheet, mode As Variant, msg As String
    For Each mode In Array("plain", "table")
        Set ws = Prep(CStr(mode))
        ws.Range("J2").Formula = "=SUM(A2:E2)"
        ws.Range("K2").Formula = "=VLOOKUP(""n2"",$A$2:$E$6,3,FALSE)"
        ' 마지막 열을 맨 앞으로, 가운데 열을 둘째로: 맞출 때 첫 열 자리, 되돌릴 때 마지막 열 자리를 지난다
        LogShim.AssertEq "ca_ref_" & mode & "_ok", True, Align(ws.Range("A1:E6"), L("calc", "pay"))
        LogShim.AssertEq "ca_ref_" & mode & "_heads", "calc|pay|name|dept|memo", Heads(ws)
        LogShim.AssertEq "ca_ref_" & mode & "_sum", "=SUM(A2:E2)", ws.Range("J2").Formula
        LogShim.AssertEq "ca_ref_" & mode & "_lookup", "=VLOOKUP(""n2"",$A$2:$E$6,3,FALSE)", ws.Range("K2").Formula
        LogShim.AssertEq "ca_ref_" & mode & "_undo", True, modColAlign.UndoCore(msg)
        LogShim.AssertEq "ca_ref_" & mode & "_undo_heads", ORIG_HEADS, Heads(ws)
        LogShim.AssertEq "ca_ref_" & mode & "_undo_sum", "=SUM(A2:E2)", ws.Range("J2").Formula
        LogShim.AssertEq "ca_ref_" & mode & "_undo_lookup", "=VLOOKUP(""n2"",$A$2:$E$6,3,FALSE)", ws.Range("K2").Formula
    Next mode

    ' 둘째 열을 맨 앞으로(한 번 이동), 첫 열을 맨 뒤로 되돌리는 경우
    Set ws = Prep("plain")
    ws.Range("J2").Formula = "=SUM(A2:E2)"
    LogShim.AssertEq "ca_ref_swap_ok", True, Align(ws.Range("A1:E6"), L("dept", "calc"))
    LogShim.AssertEq "ca_ref_swap_heads", "dept|calc|name|pay|memo", Heads(ws)
    LogShim.AssertEq "ca_ref_swap_sum", "=SUM(A2:E2)", ws.Range("J2").Formula
    LogShim.AssertEq "ca_ref_swap_undo", True, modColAlign.UndoCore(msg)
    LogShim.AssertEq "ca_ref_swap_undo_heads", ORIG_HEADS, Heads(ws)
    LogShim.AssertEq "ca_ref_swap_undo_sum", "=SUM(A2:E2)", ws.Range("J2").Formula
    DropSheet
End Sub

' A1:E6 = name|dept|pay|memo|calc, calc는 pay의 두 배 값(본문에 수식이 있으면 옮기기를 거절하므로 값으로 둔다).
' 범위 밖 H1 수식, 범위 아래 C10 표식, pay 너비 25
Private Function Prep(ByVal mode As String) As Worksheet
    Dim ws As Worksheet, r As Long
    DropSheet
    Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    ws.Name = SHEET_NAME
    ws.Range("A1:E1").Value = Split(ORIG_HEADS, "|")
    For r = 2 To 6
        ws.Cells(r, 1).Value2 = "n" & r
        ws.Cells(r, 2).Value2 = IIf(r Mod 2 = 0, "sales", "dev")
        ws.Cells(r, 3).Value2 = r * 100
        ws.Cells(r, 4).Value2 = "m" & r
        ws.Cells(r, 5).Value2 = r * 200
    Next r
    ws.Range("H1").Formula = "=C2"
    ws.Range("C10").Value2 = "below"
    ws.Columns(3).ColumnWidth = 25
    Select Case mode
        Case "filter"
            ws.Range("A1:E6").AutoFilter
        Case "table"
            ws.ListObjects.Add xlSrcRange, ws.Range("A1:E6"), , xlYes
    End Select
    Set Prep = ws
End Function

Private Sub DropSheet()
    Dim prev As Boolean
    prev = Application.DisplayAlerts
    Application.DisplayAlerts = False
    On Error Resume Next
    ThisWorkbook.Worksheets(SHEET_NAME).Delete
    On Error GoTo 0
    Application.DisplayAlerts = prev
    Application.CutCopyMode = False
End Sub

Private Function Align(ByVal area As Range, ByVal names As Collection, Optional ByVal turnOn As Boolean = False, _
                       Optional ByRef msg As String) As Boolean
    Align = modColAlign.ApplyAlign(area, modColAlign.PlanAlign(area, names), turnOn, msg)
End Function

Private Function L(ParamArray items() As Variant) As Collection
    Dim c As New Collection, it As Variant
    For Each it In items
        c.Add it
    Next it
    Set L = c
End Function

Private Function Join1(ByVal items As Collection) As String
    Dim it As Variant, s As String
    For Each it In items
        s = s & "|" & CStr(it)
    Next it
    Join1 = Mid$(s, 2)
End Function

' Range 변수는 옮겨진 셀을 따라가며 모양이 바뀐다 - 결과는 주소로 다시 읽는다
Private Function Heads(ByVal ws As Worksheet, Optional ByVal addr As String = "A1:E1") As String
    Dim cell As Range, s As String
    For Each cell In ws.Range(addr).Cells
        s = s & "|" & CStr(cell.Value2)
    Next cell
    Heads = Mid$(s, 2)
End Function

Private Function Hid(ByVal ws As Worksheet, Optional ByVal addr As String = "A1:E1") As String
    Dim cell As Range
    For Each cell In ws.Range(addr).Cells
        Hid = Hid & IIf(cell.EntireColumn.Hidden, "H", ".")
    Next cell
End Function
