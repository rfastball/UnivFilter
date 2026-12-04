Attribute VB_Name = "Test_Pipeline"
' SPDX-License-Identifier: MIT
' Copyright (c) 2026 JM - see LICENSE
' @desc modFilterRun 파이프라인 e2e 계약 테스트 담당
' @depends modFilterRun, modCache, modApply, modUnivFilter, modReport, frmFilter01, Utilities, ClipboardAPI, LogShim
Option Explicit

Private Declare PtrSafe Function GetClipboardOwner Lib "user32" () As LongPtr

' 2026-07 재설계 스펙: 폼/퀵 공용 진입점의 결과 계약을 실기 시트로 고정한다.

Private Const SHEET_NAME As String = "UF_PipeTest"

' @desc 포함 모드 기본 흐름(매칭-적용-상태 메시지)을 검증함
Public Sub Test_PL_IncludeBasic()
    Dim ws As Worksheet
    Set ws = PrepSheet()
    PutNumberCol ws

    Dim r As Object
    Set r = modFilterRun.RunFilter(Body(ws), Area(ws), 1, "1,000", False, False, False)

    LogShim.AssertEq "pl_inc_ok", True, r("Ok")
    LogShim.AssertEq "pl_inc_matched", CLng(1), CLng(r("MatchedCount"))
    LogShim.AssertEq "pl_inc_visible", CLng(1), modApply.CountVisibleRows(Area(ws))
    LogShim.AssertEq "pl_inc_selfcheck_quiet", "", CStr(r("SelfCheckNote"))
    ' 소규모 열은 스캔이 빨라 안내 없음
    LogShim.AssertEq "pl_inc_scannote_quiet", "", CStr(r("ScanNote"))

    DropSheet
End Sub

' @desc 합계 행을 유지하면서 본문 행수만 검증하고 잘못된 경고를 내지 않는지 확인함
Public Sub Test_PL_TotalsRows()
    Dim ws As Worksheet, lo As ListObject, bodyRange As Range, filterRange As Range
    Dim field As Long, header As String, scenario As Long, raw As String
    Dim excludeMode As Boolean, expected As Long, r As Object, filterAddress As String
    Set ws = PrepSheet()
    On Error GoTo Fail
    PutNumberCol ws
    Set lo = ws.ListObjects.Add(xlSrcRange, Area(ws), , xlYes)
    For scenario = 0 To 5
        lo.ShowTotals = (scenario > 0)
        If lo.ShowTotals Then lo.ListColumns(1).TotalsCalculation = xlTotalsCalculationSum
        modApply.ResetFilters lo.Range
        If scenario = 4 Then
            lo.ListRows(3).Delete
            lo.ListRows(2).Delete
        End If
        raw = "1,000"
        excludeMode = (scenario = 2 Or scenario = 3 Or scenario = 5)
        expected = 1
        If scenario = 2 Then expected = 2
        If scenario = 3 Then raw = "1,000" & vbLf & "2,000" & vbLf & "3,000"
        If scenario = 3 Or scenario = 5 Then expected = 0
        If Not modUnivFilter.ResolveFilterTarget(lo.HeaderRowRange.Cells(1, 1), _
                bodyRange, filterRange, field, header) Then Err.Raise 5
        filterAddress = filterRange.Address
        Set r = modFilterRun.RunFilter(bodyRange, filterRange, field, raw, excludeMode, False, False)
        LogShim.AssertEq "pl_totals_ok_" & scenario, True, r("Ok")
        LogShim.AssertEq "pl_totals_rows_" & scenario, expected, modApply.CountVisibleRows(filterRange)
        LogShim.AssertEq "pl_totals_quiet_" & scenario, "", CStr(r("SelfCheckNote"))
        LogShim.AssertEq "pl_totals_range_" & scenario, filterAddress, lo.AutoFilter.Range.Address
        If lo.ShowTotals Then LogShim.AssertEq "pl_totals_kept_" & scenario, False, lo.TotalsRowRange.EntireRow.Hidden
    Next scenario
Cleanup:
    DropSheet
    Exit Sub
Fail:
    LogShim.AssertEq "pl_totals_error", "", Err.Description
    Resume Cleanup
End Sub

' @desc 값 브리지 자동보정과 누락 분리를 검증함
Public Sub Test_PL_CorrectionAndMissing()
    Dim ws As Worksheet
    Set ws = PrepSheet()
    PutNumberCol ws

    Dim priorCorrection As Boolean, frm As frmFilter01
    priorCorrection = modUnivFilter.G_ValueCorrection
    On Error GoTo Fail
    modUnivFilter.G_ValueCorrection = False
    Set frm = New frmFilter01
    Dim panel As MSForms.Frame, box As MSForms.Label, compactHeight As Single, inputTop As Single
    Set panel = frm.Controls("fraOptions")
    Set box = panel.Controls("lblCorrectionSwitch")
    LogShim.AssertEq "pl_corr_ui_default", "", box.Caption
    LogShim.AssertEq "pl_corr_options_collapsed", False, panel.Visible
    compactHeight = frm.Height
    inputTop = frm.txtFilterValues.Top
    frm.ToggleOptions
    LogShim.AssertEq "pl_corr_options_expanded", True, panel.Visible
    LogShim.AssertEq "pl_corr_options_room", True, frm.lblApply.Top >= panel.Top + panel.Height
    frm.ToggleOptions
    LogShim.AssertEq "pl_corr_options_height_restored", compactHeight, frm.Height
    LogShim.AssertEq "pl_corr_input_stable", inputTop, frm.txtFilterValues.Top
    ' 기본 OFF: 퀵 필터는 무적용, 폼 파이프라인은 누락으로 판정한다.
    Dim offResult As Object
    Set offResult = modFilterRun.RunQuickFilter(Body(ws), Area(ws), 1, "1000")
    LogShim.AssertEq "pl_corr_quick_off", True, offResult("QuickNoMatch")
    Set offResult = modFilterRun.RunFilter(Body(ws), Area(ws), 1, "1000", False, False, False)
    LogShim.AssertEq "pl_corr_form_off", CLng(0), offResult("MatchedCount")
    LogShim.AssertEq "pl_corr_off_report", "", CStr(offResult("CorrectionInline"))
    frm.ToggleValueCorrection
    LogShim.AssertEq "pl_corr_ui_checked", ChrW(&H2714), box.Caption
    LogShim.AssertEq "pl_corr_ui_shared", True, modUnivFilter.G_ValueCorrection
    Set offResult = modFilterRun.RunQuickFilter(Body(ws), Area(ws), 1, "1000")
    LogShim.AssertEq "pl_corr_quick_on", CLng(1), offResult("MatchedCount")

    ' 숫자 보정과 함께 누락된 일반 값과 여러 줄 셀을 다시 복사한다.
    Dim r As Object
    Dim missingText As String
    missingText = "9999" & vbCrLf & Chr$(34) & "없는" & vbLf & "값" & Chr$(34)
    Set r = modFilterRun.RunFilter(Body(ws), Area(ws), 1, _
                                   "1000" & vbCrLf & missingText, False, False, False, bValueCorrection:=True)

    LogShim.AssertEq "pl_corr_ok", True, r("Ok")
    LogShim.AssertEq "pl_corr_inline", True, InStr(modReport.StatusLine(r), "1000 -> 1,000") > 0
    LogShim.AssertEq "pl_corr_clipboard_text", missingText, ClipboardAPI.GetClipboardText()
    LogShim.AssertEq "pl_corr_clipboard_owner", True, GetClipboardOwner() = CLngPtr(Application.hwnd)
    LogShim.AssertEq "pl_corr_missing_copied", True, InStr(r("MissingMessage"), "복사되었습니다") > 0
    LogShim.AssertEq "pl_corr_empty_copy", True, ClipboardAPI.SetClipboardText("")
    LogShim.AssertEq "pl_corr_empty_read", "", ClipboardAPI.GetClipboardText()
    LogShim.AssertEq "pl_corr_visible", CLng(1), modApply.CountVisibleRows(Area(ws))
Cleanup:
    Set box = Nothing: Set panel = Nothing
    If Not frm Is Nothing Then Unload frm
    Set frm = Nothing
    modUnivFilter.G_ValueCorrection = priorCorrection
    DropSheet
    Exit Sub
Fail:
    LogShim.AssertEq "pl_corr_error", "", Err.Description
    Resume Cleanup
End Sub

' @desc 제외 모드(여집합+빈칸 유지)를 검증함
Public Sub Test_PL_Exclude()
    Dim ws As Worksheet
    Set ws = PrepSheet()
    ws.Range("A1").Value = "H"
    ws.Range("A2").Value = "AA"
    ' A3 빈칸
    ws.Range("A4").Value = "BB"

    Dim r As Object
    Set r = modFilterRun.RunFilter(ws.Range("A2:A4"), ws.Range("A1:A4"), 1, _
                                   "AA", True, False, False)

    LogShim.AssertEq "pl_exc_ok", True, r("Ok")
    LogShim.AssertEq "pl_exc_visible", CLng(2), modApply.CountVisibleRows(ws.Range("A1:A4"))
    LogShim.AssertEq "pl_exc_blank_kept", False, ws.Rows(3).Hidden

    DropSheet
End Sub

' @desc 퀵 모드 0건 무적용(초기 상태 보존)을 검증함
Public Sub Test_PL_QuickZeroNoop()
    Dim ws As Worksheet
    Set ws = PrepSheet()
    PutNumberCol ws

    Dim r As Object
    Set r = modFilterRun.RunQuickFilter(Body(ws), Area(ws), 1, "zzz_nothing")

    LogShim.AssertEq "pl_quick_ok", True, r("Ok")
    LogShim.AssertEq "pl_quick_nomatch", True, r("QuickNoMatch")
    ' 필터 미적용: 전 행 가시
    LogShim.AssertEq "pl_quick_untouched", CLng(3), modApply.CountVisibleRows(Area(ws))
    LogShim.AssertEq "pl_quick_no_automode", False, ws.AutoFilterMode
    LogShim.AssertEq "pl_quick_no_copy_claim", False, InStr(r("MissingMessage"), "복사되었습니다") > 0

    DropSheet
End Sub

' @desc 필터 없는 일반 범위에서만 자동 필터를 켜는지 검증함
Public Sub Test_PL_EnsureAutoFilter()
    Dim ws As Worksheet
    Dim body As Range, area As Range, field As Long, header As String
    Set ws = PrepSheet()
    On Error GoTo Fail
    PutNumberCol ws

    ' 필터 없음: 현재 영역에 켜고 대상 해석이 이어진다
    LogShim.AssertEq "pl_auto_on", True, modUnivFilter.EnsureAutoFilter(ws.Range("A3"))
    LogShim.AssertEq "pl_auto_range", "$A$1:$A$4", ws.AutoFilter.Range.Address
    LogShim.AssertEq "pl_auto_resolve", True, _
        modUnivFilter.ResolveFilterTarget(ws.Range("A3"), body, area, field, header)
    ' 이미 켜져 있으면 다시 켜지 않는다
    LogShim.AssertEq "pl_auto_again", False, modUnivFilter.EnsureAutoFilter(ws.Range("A3"))

    ' 복사 중에 끄고 켜도 복사 상태와 클립보드가 남는다
    Dim clip As String
    ws.Range("A2").Copy
    clip = ClipboardAPI.GetClipboardText()
    modUnivFilter.SetAutoFilter ws.Range("A3"), False
    LogShim.AssertEq "pl_auto_copy_off", True, (Application.CutCopyMode <> 0)
    LogShim.AssertEq "pl_auto_copy_on", True, modUnivFilter.EnsureAutoFilter(ws.Range("A3"))
    LogShim.AssertEq "pl_auto_copy_kept", True, (Application.CutCopyMode <> 0)
    LogShim.AssertEq "pl_auto_copy_clip", clip, ClipboardAPI.GetClipboardText()
    Application.CutCopyMode = False

    ' 다른 범위에 필터가 있으면 기존 필터를 지키고 켜지 않는다
    ws.Range("C1").Value2 = "K"
    ws.Range("C2").Value2 = "x"
    ws.Range("A1:A4").AutoFilter Field:=1, Criteria1:="2,000"
    LogShim.AssertEq "pl_auto_other_kept", False, modUnivFilter.EnsureAutoFilter(ws.Range("C2"))
    LogShim.AssertEq "pl_auto_other_range", "$A$1:$A$4", ws.AutoFilter.Range.Address
    LogShim.AssertEq "pl_auto_other_criteria", "=2,000", CStr(ws.AutoFilter.Filters(1).Criteria1)
    ws.AutoFilterMode = False

    ' 홀로 있는 셀(1행 영역)은 켜지 않는다
    LogShim.AssertEq "pl_auto_single", False, modUnivFilter.EnsureAutoFilter(ws.Range("F10"))
    LogShim.AssertEq "pl_auto_single_mode", False, ws.AutoFilterMode

    ' 보호된 시트는 CurrentRegion이 1004를 낸다 - 오류 없이 켜지 않고 원인을 안내한다
    ws.Protect
    LogShim.AssertEq "pl_auto_protected", False, modUnivFilter.EnsureAutoFilter(ws.Range("A3"))
    LogShim.AssertEq "pl_auto_protected_mode", False, ws.AutoFilterMode
    LogShim.AssertEq "pl_auto_protected_msg", True, _
        InStr(modUnivFilter.NoTargetMessage(ws.Range("A3")), "보호") > 0
    ws.Unprotect
    LogShim.AssertEq "pl_auto_plain_msg", False, _
        InStr(modUnivFilter.NoTargetMessage(ws.Range("F10")), "보호") > 0

    ' 표 안은 표 필터를 쓴다
    ws.ListObjects.Add xlSrcRange, ws.Range("A1:A4"), , xlYes
    LogShim.AssertEq "pl_auto_table", False, modUnivFilter.EnsureAutoFilter(ws.Range("A3"))
    LogShim.AssertEq "pl_auto_table_mode", False, ws.AutoFilterMode

    ' 머리글을 끈 표는 대상이 아니다 - 원인을 안내한다
    ws.ListObjects(1).ShowHeaders = False
    LogShim.AssertEq "pl_headerless_target", False, _
        modUnivFilter.ResolveFilterTarget(ws.Range("A3"), body, area, field, header)
    LogShim.AssertEq "pl_headerless_form", True, modUnivFilter.GetFilterForm(ws.Range("A3")) Is Nothing
    LogShim.AssertEq "pl_headerless_msg", True, _
        InStr(modUnivFilter.NoTargetMessage(ws.Range("A3")), "머리글") > 0

    DropSheet
    Exit Sub
Fail:
    LogShim.AssertEq "pl_auto_error", "", Err.Description
    DropSheet
End Sub

' @desc 필터 범위의 숨긴 열 때문에 가시 행수 검증이 잘못 경고하지 않는지 확인함
Public Sub Test_PL_HiddenColumns()
    Dim ws As Worksheet, r As Object
    Set ws = PrepSheet()
    On Error GoTo Fail
    PutNumberCol ws
    ws.Range("B1").Value = "K"
    ws.Range("B2").Value = "x"
    ws.Range("B3").Value = "y"
    ws.Range("B4").Value = "x"

    ' 첫 열 숨김: 보이는 열로 세어 경고 없음
    ws.Columns(1).Hidden = True
    Set r = modFilterRun.RunFilter(ws.Range("B2:B4"), ws.Range("A1:B4"), 2, "x", False, False, False)
    LogShim.AssertEq "pl_hidcol_ok", True, r("Ok")
    LogShim.AssertEq "pl_hidcol_visible", CLng(2), modApply.CountVisibleRows(ws.Range("A1:B4"))
    LogShim.AssertEq "pl_hidcol_selfcheck_quiet", "", CStr(r("SelfCheckNote"))

    ' 모든 열 숨김: 셀 수 없으므로 -1, 검증을 건너뛴다
    ws.Columns(2).Hidden = True
    Set r = modFilterRun.RunFilter(ws.Range("B2:B4"), ws.Range("A1:B4"), 2, "y", False, False, False)
    LogShim.AssertEq "pl_hidall_ok", True, r("Ok")
    LogShim.AssertEq "pl_hidall_unknown", CLng(-1), modApply.CountVisibleRows(ws.Range("A1:B4"))
    LogShim.AssertEq "pl_hidall_selfcheck_quiet", "", CStr(r("SelfCheckNote"))
    LogShim.AssertEq "pl_hidall_row_shown", False, ws.Rows(3).Hidden
    LogShim.AssertEq "pl_hidall_row_hidden", True, ws.Rows(2).Hidden

    DropSheet
    Exit Sub
Fail:
    LogShim.AssertEq "pl_hidcol_error", "", Err.Description
    DropSheet
End Sub

' @desc 퀵 모드 정상 매칭 즉시 적용을 검증함
Public Sub Test_PL_QuickHit()
    Dim ws As Worksheet
    Dim frm As frmFilter01
    Set ws = PrepSheet()
    On Error GoTo Fail
    PutNumberCol ws
    Area(ws).AutoFilter
    ws.Range("A3").Value2 = "첫 줄" & vbLf & "둘째 줄"
    ws.Range("A4").Value2 = "둘째 줄"
    ws.Range("A3").Copy
    Dim raw As String: raw = ClipboardAPI.GetClipboardText()
    Application.CutCopyMode = False

    Dim r As Object
    Set frm = New frmFilter01
    Set frm.InjectBodyRange = Body(ws)
    Set frm.InjectFilterArea = Area(ws)
    ' 셀 안 줄바꿈은 옵션 없이 기본으로 한 값이다
    Set r = frm.RunCurrentFilter(raw)
    LogShim.AssertEq "pl_cellbreak_form_hit", CLng(1), CLng(r("MatchedCount"))
    Set r = modFilterRun.RunQuickFilter(Body(ws), Area(ws), 1, raw)

    LogShim.AssertEq "pl_quickhit_ok", True, r("Ok")
    LogShim.AssertEq "pl_quickhit_nomatch_false", False, r("QuickNoMatch")
    LogShim.AssertEq "pl_quickhit_visible", CLng(1), modApply.CountVisibleRows(Area(ws))
    LogShim.AssertEq "pl_quickhit_multiline_row", False, ws.Rows(3).Hidden
    LogShim.AssertEq "pl_quickhit_no_split", True, ws.Rows(4).Hidden
Cleanup:
    If Not frm Is Nothing Then Unload frm
    DropSheet
    Exit Sub
Fail:
    LogShim.AssertEq "pl_quickhit_error", "", Err.Description
    Resume Cleanup
End Sub

' @desc 빈 입력의 실패 계약을 검증함
Public Sub Test_PL_EmptyInput()
    Dim ws As Worksheet
    Set ws = PrepSheet()
    PutNumberCol ws

    Dim r As Object
    Set r = modFilterRun.RunFilter(Body(ws), Area(ws), 1, "  ", False, False, False)

    LogShim.AssertEq "pl_empty_not_ok", False, r("Ok")
    LogShim.AssertEq "pl_empty_errmsg", True, Len(r("ErrMsg")) > 0

    DropSheet
End Sub

' @desc 퀵 경로의 긴 값 거부와 부분 적용 경고를 검증함
Public Sub Test_PL_QuickLongValues()
    Dim ws As Worksheet
    Set ws = PrepSheet()
    On Error GoTo Fail
    ws.Range("A1").Value = "H"
    ws.Range("A2").Value = String$(300, "A")
    ws.Range("A3").Value = String$(300, "B")
    ws.Range("A4").Value = String$(300, "C")
    ws.Range("A5").Value = "keep"
    ws.Range("A1:A5").AutoFilter Field:=1, Criteria1:="keep"
    Dim oldCriteria As String
    oldCriteria = CStr(ws.AutoFilter.Filters(1).Criteria1)

    Dim r As Object, raw As String
    raw = ws.Range("A2").Value & vbLf & ws.Range("A3").Value & vbLf & ws.Range("A4").Value
    Set r = modFilterRun.RunQuickFilter(ws.Range("A2:A5"), ws.Range("A1:A5"), 1, raw)
    LogShim.AssertEq "pl_long_not_ok", False, r("Ok")
    LogShim.AssertEq "pl_long_reason", True, InStr(r("ErrMsg"), "기존 필터를 유지") > 0
    LogShim.AssertEq "pl_long_filter_preserved", oldCriteria, CStr(ws.AutoFilter.Filters(1).Criteria1)

    Set r = modFilterRun.RunQuickFilter(ws.Range("A2:A5"), ws.Range("A1:A5"), 1, _
                                       "keep" & vbLf & ws.Range("A2").Value)
    LogShim.AssertEq "pl_long_partial_ok", True, r("Ok")
    LogShim.AssertEq "pl_long_warning", True, Len(r("WarningMessage")) > 0
    LogShim.AssertEq "pl_long_selfcheck", True, Len(r("SelfCheckNote")) > 0
    LogShim.AssertEq "pl_long_partial_visible", CLng(1), modApply.CountVisibleRows(ws.Range("A1:A5"))
Cleanup:
    DropSheet
    Exit Sub
Fail:
    LogShim.AssertEq "pl_long_error", "", Err.Description
    Resume Cleanup
End Sub

' @desc 제외 모드에서 긴 값이 탈락하면 거부하고 기존 필터 유지함을 검증함
Public Sub Test_PL_ExcludeLongRefused()
    Dim ws As Worksheet
    Set ws = PrepSheet()
    On Error GoTo Fail
    ws.Range("A1").Value = "H"
    ws.Range("A2").Value = String$(300, "A")
    ws.Range("A3").Value = "a"
    ws.Range("A4").Value = "b"
    ws.Range("A1:A4").AutoFilter Field:=1, Criteria1:="b"
    Dim oldCriteria As String
    oldCriteria = CStr(ws.AutoFilter.Filters(1).Criteria1)

    Dim r As Object
    Set r = modFilterRun.RunFilter(ws.Range("A2:A4"), ws.Range("A1:A4"), 1, "a", True, False, False)
    LogShim.AssertEq "pl_exlong_not_ok", False, r("Ok")
    LogShim.AssertEq "pl_exlong_reason", True, InStr(r("ErrMsg"), "255자") > 0
    LogShim.AssertEq "pl_exlong_filter_preserved", oldCriteria, CStr(ws.AutoFilter.Filters(1).Criteria1)
    LogShim.AssertEq "pl_exlong_visible", CLng(1), modApply.CountVisibleRows(ws.Range("A1:A4"))
    LogShim.AssertEq "pl_exlong_b_visible", False, ws.Rows(4).Hidden
Cleanup:
    DropSheet
    Exit Sub
Fail:
    LogShim.AssertEq "pl_exlong_error", "", Err.Description
    Resume Cleanup
End Sub

' @desc 텍스트 섹션 키와 앞뒤 공백 동치가 실제 필터 결과와 일치함을 검증함
Public Sub Test_PL_DisplayKeyNormalize()
    Dim ws As Worksheet
    Set ws = PrepSheet()
    On Error GoTo Fail
    Dim r As Object

    ' 텍스트 섹션: 보이는 대로 "ID-abc"를 입력하면 2행, 원문 "abc"는 누락
    ws.Range("A1").Value = "H"
    ws.Range("A2:A4").NumberFormat = "@"
    ws.Range("A2").Value = "abc"
    ws.Range("A3").Value = "abc"
    ws.Range("A4").Value = "zzz"
    ws.Range("A2:A3").NumberFormat = """ID-""@"
    ws.Range("A1:A4").AutoFilter
    Set r = modFilterRun.RunFilter(ws.Range("A2:A4"), ws.Range("A1:A4"), 1, "ID-abc", False, False, False)
    LogShim.AssertEq "pl_norm_ts_visible", CLng(2), modApply.CountVisibleRows(ws.Range("A1:A4"))
    LogShim.AssertEq "pl_norm_ts_selfcheck", "", CStr(r("SelfCheckNote"))
    Set r = modFilterRun.RunFilter(ws.Range("A2:A4"), ws.Range("A1:A4"), 1, "abc", False, False, False)
    LogShim.AssertEq "pl_norm_ts_raw_unmatched", CLng(0), CLng(r("MatchedCount"))

    ' 패딩 숫자 서식: 화면 "1,234 "에 "1,234" 입력
    ws.AutoFilterMode = False
    ws.Range("A2:A4").Clear
    ws.Range("A2:A4").NumberFormat = "#,##0_)"
    ws.Range("A2").Value = 1234
    ws.Range("A3").Value = 5678
    ws.Range("A4").Value = 9
    ws.Range("A1:A4").AutoFilter
    Set r = modFilterRun.RunFilter(ws.Range("A2:A4"), ws.Range("A1:A4"), 1, "1,234", False, False, False)
    LogShim.AssertEq "pl_norm_npad_visible", CLng(1), modApply.CountVisibleRows(ws.Range("A1:A4"))
    LogShim.AssertEq "pl_norm_npad_selfcheck", "", CStr(r("SelfCheckNote"))

    ' 앞뒤 공백: "a", "a ", " a", "b" 에서 a 포함 3행 / 제외 1행
    ws.AutoFilterMode = False
    ws.Range("A2:A5").Clear
    ws.Range("A2:A5").NumberFormat = "@"
    ws.Range("A2").Value = "a"
    ws.Range("A3").Value = "a "
    ws.Range("A4").Value = " a"
    ws.Range("A5").Value = "b"
    ws.Range("A1:A5").AutoFilter
    Set r = modFilterRun.RunFilter(ws.Range("A2:A5"), ws.Range("A1:A5"), 1, "a", False, False, False)
    LogShim.AssertEq "pl_norm_sp_include", CLng(3), modApply.CountVisibleRows(ws.Range("A1:A5"))
    LogShim.AssertEq "pl_norm_sp_include_selfcheck", "", CStr(r("SelfCheckNote"))
    Set r = modFilterRun.RunFilter(ws.Range("A2:A5"), ws.Range("A1:A5"), 1, "a", True, False, False)
    LogShim.AssertEq "pl_norm_sp_exclude", CLng(1), modApply.CountVisibleRows(ws.Range("A1:A5"))
    LogShim.AssertEq "pl_norm_sp_exclude_selfcheck", "", CStr(r("SelfCheckNote"))
Cleanup:
    DropSheet
    Exit Sub
Fail:
    LogShim.AssertEq "pl_norm_error", "", Err.Description
    Resume Cleanup
End Sub

' @desc 세로 표/통합문서별 폼 분리와 같은 대상 재사용을 검증함
Public Sub Test_PL_TargetForms()
    Dim ws As Worksheet, wb As Workbook, other As Worksheet
    Dim topForm As frmFilter01, bottomForm As frmFilter01
    Dim otherForm As frmFilter01, again As frmFilter01
    Dim priorExclude As Boolean, priorStack As Boolean
    priorExclude = modUnivFilter.G_LastExcludeMode: priorStack = modUnivFilter.G_LastStackMode
    modUnivFilter.G_LastExcludeMode = False: modUnivFilter.G_LastStackMode = False
    Set ws = PrepSheet()
    On Error GoTo Fail
    ws.Range("A1").Value = "Top": ws.Range("A2").Value = "a"
    ws.Range("A5").Value = "Bottom": ws.Range("A6").Value = "b"
    Dim lo As ListObject
    Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("A1:A2"), , xlYes)
    Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("A5:A6"), , xlYes)
    Dim priorForms As Long
    If Not modUnivFilter.G_OpenForms Is Nothing Then priorForms = modUnivFilter.G_OpenForms.Count
    Set topForm = modUnivFilter.GetFilterForm(ws.Range("A1"))
    Set bottomForm = modUnivFilter.GetFilterForm(ws.Range("A5"))
    LogShim.AssertEq "pl_target_top", "$A$2", topForm.InjectBodyRange.Address
    LogShim.AssertEq "pl_target_bottom", "$A$6", bottomForm.InjectBodyRange.Address
    LogShim.AssertEq "pl_target_distinct_tables", False, topForm Is bottomForm
    Set again = modUnivFilter.GetFilterForm(ws.Range("A6"))
    LogShim.AssertEq "pl_target_reuse", True, again Is bottomForm
    lo.Resize ws.Range("A5:A7")
    ws.Range("A7").Value = "new"
    Dim r As Object
    Set r = bottomForm.RunCurrentFilter("new")
    LogShim.AssertEq "pl_target_open_resize_ok", True, r("Ok")
    LogShim.AssertEq "pl_target_open_resize_match", CLng(1), r("MatchedCount")
    LogShim.AssertEq "pl_target_open_resize_check", "", CStr(r("SelfCheckNote"))
    LogShim.AssertEq "pl_target_open_resize_new_row", False, ws.Rows(7).Hidden
    Set again = modUnivFilter.GetFilterForm(ws.Range("A5"))
    LogShim.AssertEq "pl_target_resize_reuse", True, again Is bottomForm
    LogShim.AssertEq "pl_target_resize_body", "$A$6:$A$7", again.InjectBodyRange.Address

    Set wb = Application.Workbooks.Add(xlWBATWorksheet)
    Set other = wb.Worksheets(1)
    other.Name = ws.Name
    other.Range("A1").Value = "Other": other.Range("A2").Value = "c"
    other.Range("A1:A2").AutoFilter
    Set otherForm = modUnivFilter.GetFilterForm(other.Range("A1"))
    LogShim.AssertEq "pl_target_distinct_books", False, topForm Is otherForm
    LogShim.AssertEq "pl_target_book", wb.Name, otherForm.InjectBodyRange.Parent.Parent.Name
    Set again = modUnivFilter.GetFilterForm(other.Range("A10"))
    LogShim.AssertEq "pl_target_outside", True, again Is Nothing

    ' 다른 워크북을 활성화한 상태에서도 원래 열을 추적하고 삽입된 열을 건너뛴다.
    modApply.ResetFilters lo.Range
    lo.ListColumns.Add Position:=1
    Set r = bottomForm.RunCurrentFilter("new")
    LogShim.AssertEq "pl_target_insert_ok", True, r("Ok")
    LogShim.AssertEq "pl_target_insert_field", CLng(2), bottomForm.InjectRelativeCol
    LogShim.AssertEq "pl_target_insert_match", CLng(1), r("MatchedCount")
    LogShim.AssertEq "pl_target_insert_old_hidden", True, ws.Rows(6).Hidden
    LogShim.AssertEq "pl_target_insert_new_visible", False, ws.Rows(7).Hidden
    modApply.ResetFilters lo.Range
    lo.DataBodyRange.Delete
    Set r = bottomForm.RunCurrentFilter("new")
    LogShim.AssertEq "pl_target_empty_rejected", False, r("Ok")

    other.AutoFilterMode = False
    other.Range("A3").Value = "d"
    other.Range("A1:A3").AutoFilter
    Set r = otherForm.RunCurrentFilter("d")
    LogShim.AssertEq "pl_target_autofilter_resize", CLng(1), r("MatchedCount")
    LogShim.AssertEq "pl_target_autofilter_old_hidden", True, other.Rows(2).Hidden
    LogShim.AssertEq "pl_target_autofilter_new_visible", False, other.Rows(3).Hidden
    other.AutoFilterMode = False
    Set r = otherForm.RunCurrentFilter("d")
    LogShim.AssertEq "pl_target_removed_rejected", False, r("Ok")
Cleanup:
    On Error Resume Next
    If Not topForm Is Nothing Then Unload topForm
    If Not bottomForm Is Nothing Then Unload bottomForm
    If Not otherForm Is Nothing Then Unload otherForm
    Set again = Nothing
    Set topForm = Nothing: Set bottomForm = Nothing: Set otherForm = Nothing
    LogShim.AssertEq "pl_target_closed", priorForms, modUnivFilter.G_OpenForms.Count
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    modUnivFilter.G_LastExcludeMode = priorExclude: modUnivFilter.G_LastStackMode = priorStack
    On Error GoTo 0
    DropSheet
    Exit Sub
Fail:
    LogShim.AssertEq "pl_target_error", "", Err.Description
    Resume Cleanup
End Sub

' @desc 정상/실패 반환 시 원래 전역 설정과 중단 정책 보존을 검증함
Public Sub Test_PL_RestoresSettings()
    Dim ws As Worksheet, calc As XlCalculation, events As Boolean, screen As Boolean
    Dim cancel As XlEnableCancelKey, cursor As XlMousePointer, mode As Long, invalid As Long
    Dim r As Object, expectedCalc As XlCalculation, expectedEnabled As Boolean
    Set ws = PrepSheet()
    calc = Application.Calculation: events = Application.EnableEvents
    screen = Application.ScreenUpdating: cancel = Application.EnableCancelKey
    cursor = Application.Cursor
    On Error GoTo Fail
    PutNumberCol ws
    For mode = 0 To 1
        expectedEnabled = (mode = 0)
        If mode = 0 Then expectedCalc = xlCalculationAutomatic Else expectedCalc = xlCalculationManual
        For invalid = 0 To 1
            Application.Calculation = expectedCalc
            Application.EnableEvents = expectedEnabled
            Application.ScreenUpdating = expectedEnabled
            Application.EnableCancelKey = xlDisabled
            Application.Cursor = xlNorthwestArrow
            If invalid = 0 Then
                Set r = modFilterRun.RunFilter(Body(ws), Area(ws), 1, "1,000", False, False, False)
            Else
                Set r = modFilterRun.RunFilter(Nothing, Area(ws), 1, "1,000", False, False, False)
            End If
            LogShim.AssertEq "pl_restore_result", (invalid = 0), r("Ok")
            LogShim.AssertEq "pl_restore_calc", CLng(expectedCalc), CLng(Application.Calculation)
            LogShim.AssertEq "pl_restore_events", expectedEnabled, Application.EnableEvents
            LogShim.AssertEq "pl_restore_screen", expectedEnabled, Application.ScreenUpdating
            LogShim.AssertEq "pl_restore_cancel", CLng(xlDisabled), CLng(Application.EnableCancelKey)
            LogShim.AssertEq "pl_restore_cursor", CLng(xlNorthwestArrow), CLng(Application.Cursor)
        Next invalid
    Next mode
Cleanup:
    Application.EnableCancelKey = xlDisabled
    Utilities.OptimizedMode False
    Application.Calculation = calc
    Application.EnableEvents = events
    Application.ScreenUpdating = screen
    Application.Cursor = cursor
    Application.EnableCancelKey = cancel
    DropSheet
    Exit Sub
Fail:
    LogShim.AssertEq "pl_restore_error", "", Err.Description
    Resume Cleanup
End Sub

' @desc 전각/반각만 다른 검색어가 열의 실제 표기로 적용되어 행이 보이는지 검증함
Public Sub Test_PL_WidthVariants()
    Dim ws As Worksheet, r As Object
    Set ws = PrepSheet()
    On Error GoTo Fail
    ' AutoFilter는 전각/반각을 구분한다(실측) - 검색어를 그대로 조건에 넣으면 전각 행이 숨는다
    ws.Columns(1).NumberFormat = "@"
    ws.Range("A1").Value2 = "H"
    ws.Range("A2").Value2 = ChrW(&HFF08) & "주" & ChrW(&HFF09) & "가람"
    ws.Range("A3").Value2 = "other"
    ws.Range("A4").Value2 = "(주)가람"
    ws.Range("A5").Value2 = "x"

    ' 검색어 1개(StrComp 경로): 열에 두 표기가 다 있으면 둘 다 보인다
    Set r = modFilterRun.RunFilter(ws.Range("A2:A5"), ws.Range("A1:A5"), 1, "(주)가람", False, False, False)
    LogShim.AssertEq "pl_width_one_matched", CLng(1), CLng(r("MatchedCount"))
    LogShim.AssertEq "pl_width_one_rows", "2,4", VisibleRowList(ws)
    LogShim.AssertEq "pl_width_one_selfcheck", "", CStr(r("SelfCheckNote"))

    ' 검색어 여러 개(Dictionary 경로)
    Set r = modFilterRun.RunFilter(ws.Range("A2:A5"), ws.Range("A1:A5"), 1, _
                                   "(주)가람" & vbLf & "other", False, False, False)
    LogShim.AssertEq "pl_width_multi_matched", CLng(2), CLng(r("MatchedCount"))
    LogShim.AssertEq "pl_width_multi_rows", "2,3,4", VisibleRowList(ws)
    LogShim.AssertEq "pl_width_multi_selfcheck", "", CStr(r("SelfCheckNote"))

    ' 열에 전각 표기만 있어도 반각 검색어로 찾는다(퀵)
    ws.AutoFilterMode = False
    ws.Range("A4").Value2 = "y"
    Set r = modFilterRun.RunFilter(ws.Range("A2:A5"), ws.Range("A1:A5"), 1, "(주)가람", False, False, False, _
                                   bQuickZeroNoop:=True)
    LogShim.AssertEq "pl_width_quick_nomatch", False, r("QuickNoMatch")
    LogShim.AssertEq "pl_width_quick_rows", "2", VisibleRowList(ws)
    LogShim.AssertEq "pl_width_quick_selfcheck", "", CStr(r("SelfCheckNote"))
    DropSheet
    Exit Sub
Fail:
    LogShim.AssertEq "pl_width_error", "", Err.Description
    DropSheet
End Sub

' 2~5행 중 보이는 행 번호를 콤마로 잇는다.
Private Function VisibleRowList(ByVal ws As Worksheet) As String
    Dim i As Long, s As String
    For i = 2 To 5
        If Not ws.Rows(i).Hidden Then s = s & IIf(Len(s) > 0, ",", "") & i
    Next i
    VisibleRowList = s
End Function

' 헤더 + 숫자(#,##0) 3행 열을 만든다: 1,000 / 2,000 / 3,000
Private Sub PutNumberCol(ByVal ws As Worksheet)
    ws.Range("A1").Value = "H"
    ws.Range("A2:A4").NumberFormat = "#,##0"
    ws.Range("A2").Value = 1000
    ws.Range("A3").Value = 2000
    ws.Range("A4").Value = 3000
End Sub

Private Function Body(ByVal ws As Worksheet) As Range
    Set Body = ws.Range("A2:A4")
End Function

Private Function Area(ByVal ws As Worksheet) As Range
    Set Area = ws.Range("A1:A4")
End Function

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
    ' 시트 재생성 간 결정성 확보 (지문이 내용차를 잡지만 잔여 캐시 청소)
    modCache.ClearCache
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

' @desc 가장자리 전각 공백이 든 값을 엑셀처럼 다른 값으로 다루는지 검증함
Public Sub Test_PL_EdgeWideSpace()
    Dim ws As Worksheet, r As Object, fw As String
    Set ws = PrepSheet()
    On Error GoTo Fail
    fw = ChrW(&H3000)
    ' AutoFilter는 앞뒤 ASCII 공백만 무시한다. Trim$으로 키를 만들면 2, 4행이 "abc"로 합쳐져 숨는다(T6)
    ws.Columns(1).NumberFormat = "@"
    ws.Range("A1").Value2 = "H"
    ws.Range("A2").Value2 = fw & "abc"
    ws.Range("A3").Value2 = " abc "
    ws.Range("A4").Value2 = "abc" & fw
    ws.Range("A5").Value2 = fw

    Set r = modFilterRun.RunFilter(ws.Range("A2:A5"), ws.Range("A1:A5"), 1, "abc", False, False, False)
    LogShim.AssertEq "pl_fw_include_rows", "3", VisibleRowList(ws)
    LogShim.AssertEq "pl_fw_include_selfcheck", "", CStr(r("SelfCheckNote"))

    ' 검색어의 전각 공백도 지우지 않는다. 전각 공백만 든 셀은 빈칸이 아니라 값이다
    Set r = modFilterRun.RunFilter(ws.Range("A2:A5"), ws.Range("A1:A5"), 1, _
                                   " " & fw & "abc " & vbLf & fw, False, False, False)
    LogShim.AssertEq "pl_fw_token_rows", "2,5", VisibleRowList(ws)
    LogShim.AssertEq "pl_fw_token_selfcheck", "", CStr(r("SelfCheckNote"))

    Set r = modFilterRun.RunFilter(ws.Range("A2:A5"), ws.Range("A1:A5"), 1, "abc", True, False, False)
    LogShim.AssertEq "pl_fw_exclude_rows", "2,4,5", VisibleRowList(ws)
    LogShim.AssertEq "pl_fw_exclude_selfcheck", "", CStr(r("SelfCheckNote"))
    DropSheet
    Exit Sub
Fail:
    LogShim.AssertEq "pl_fw_error", "", Err.Description
    DropSheet
End Sub

' @desc 전각/반각 표기가 섞인 열의 제외와 부분일치가 고르지 않은 행을 숨기지 않는지 검증함
Public Sub Test_PL_MixedWidthIndex()
    Dim ws As Worksheet, r As Object, body As Range, area As Range
    Set ws = PrepSheet()
    On Error GoTo Fail
    ' 인덱스가 두 표기를 한 키로 합치면 조건 배열에 한쪽만 들어가 다른 쪽 행이 숨는다(T7)
    ws.Columns(1).NumberFormat = "@"
    ws.Range("A1").Value2 = "H"
    ws.Range("A2").Value2 = ChrW(&HFF08) & "주" & ChrW(&HFF09) & "가람"
    ws.Range("A3").Value2 = "(주)가람"
    ws.Range("A4").Value2 = "other"
    ws.Range("A5").Value2 = "xyz"
    ws.Range("A6").Value2 = ChrW(&HFF11) & ChrW(&HFF12) & ChrW(&HFF13)
    ws.Range("A7").Value2 = "123"
    Set body = ws.Range("A2:A7")
    Set area = ws.Range("A1:A7")

    Set r = modFilterRun.RunFilter(body, area, 1, "other", True, False, False)
    LogShim.AssertEq "pl_mixw_exclude_rows", "2,3,5,6,7", RowList(ws, 2, 7)
    LogShim.AssertEq "pl_mixw_exclude_selfcheck", "", CStr(r("SelfCheckNote"))

    ' 제외한 값은 두 표기가 함께 숨는다(포함이 두 표기를 함께 보이는 것과 같은 규칙)
    Set r = modFilterRun.RunFilter(body, area, 1, "123" & vbLf & "xyz", True, False, False)
    LogShim.AssertEq "pl_mixw_exclude_both_rows", "2,3,4", RowList(ws, 2, 7)
    LogShim.AssertEq "pl_mixw_exclude_both_matched", CLng(2), CLng(r("MatchedCount"))
    LogShim.AssertEq "pl_mixw_exclude_both_selfcheck", "", CStr(r("SelfCheckNote"))

    Set r = modFilterRun.RunFilter(body, area, 1, "가람", False, False, True)
    LogShim.AssertEq "pl_mixw_partial_rows", "2,3", RowList(ws, 2, 7)
    LogShim.AssertEq "pl_mixw_partial_selfcheck", "", CStr(r("SelfCheckNote"))

    Set r = modFilterRun.RunFilter(body, area, 1, "xyz", True, False, True)
    LogShim.AssertEq "pl_mixw_partial_exclude_rows", "2,3,4,6,7", RowList(ws, 2, 7)
    LogShim.AssertEq "pl_mixw_partial_exclude_selfcheck", "", CStr(r("SelfCheckNote"))
    DropSheet
    Exit Sub
Fail:
    LogShim.AssertEq "pl_mixw_error", "", Err.Description
    DropSheet
End Sub

' firstRow~lastRow 중 보이는 행 번호를 콤마로 잇는다.
Private Function RowList(ByVal ws As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long) As String
    Dim i As Long, s As String
    For i = firstRow To lastRow
        If Not ws.Rows(i).Hidden Then s = s & IIf(Len(s) > 0, ",", "") & i
    Next i
    RowList = s
End Function
