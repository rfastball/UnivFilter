Attribute VB_Name = "Test_Pipeline"
' SPDX-License-Identifier: MIT
' Copyright (c) 2026 JM - see LICENSE
' @desc modFilterRun 파이프라인 e2e 계약 테스트 담당
' @depends modFilterRun, modCache, modApply, modUnivFilter, modReport, modShortcuts, modCopySource, frmFilter01, Utilities, ClipboardAPI, LogShim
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
        ' 3, 5: 열의 값을 모두 제외하면 남는 행이 없어 걸지 않는다(B1) - 루프 앞에서 푼 그대로다
        If scenario = 3 Then expected = 3
        If Not modUnivFilter.ResolveFilterTarget(lo.HeaderRowRange.Cells(1, 1), _
                bodyRange, filterRange, field, header) Then Err.Raise 5
        filterAddress = filterRange.Address
        Set r = modFilterRun.RunFilter(bodyRange, filterRange, field, raw, excludeMode, False, False)
        LogShim.AssertEq "pl_totals_ok_" & scenario, True, r("Ok")
        LogShim.AssertEq "pl_totals_noapply_" & scenario, (scenario = 3 Or scenario = 5), Len(r("NoApplyMessage")) > 0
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

    ' 자동보정은 사용자 레지스트리에 남는 설정이다 - 끝에서 저장값(없었으면 없음)으로 되돌린다
    Dim priorCorrection As String, frm As frmFilter01
    priorCorrection = GetSetting("UnivFilter", "Options", "ValueCorrection", "")
    On Error Resume Next
    DeleteSetting "UnivFilter", "Options", "ValueCorrection"
    On Error GoTo Fail
    LogShim.AssertEq "pl_corr_default_on", True, modUnivFilter.ValueCorrection
    modUnivFilter.ValueCorrection = False
    Set frm = New frmFilter01
    LogShim.AssertEq "pl_form_caption", "행 거르기 설정", frm.Caption
    LogShim.AssertEq "pl_form_partial_caption", "부분일치", frm.lblMatchText.Caption
    LogShim.AssertEq "pl_form_partial_tip", True, InStr(frm.lblMatchText.ControlTipText, "대한상사") > 0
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
    ' OFF: 키도 설정을 따라 맞는 값이 없고 아무것도 걸지 않는다.
    Dim offResult As Object
    ClipboardAPI.SetClipboardText "1000"
    Set offResult = modShortcuts.KeyFilter(ws.Range("A3"), False, False)
    LogShim.AssertEq "pl_corr_quick_off", True, Len(offResult("NoApplyMessage")) > 0
    LogShim.AssertEq "pl_corr_quick_off_nofilter", False, ws.AutoFilterMode
    LogShim.AssertEq "pl_corr_form_off", CLng(0), offResult("MatchedCount")
    LogShim.AssertEq "pl_corr_off_report", "", CStr(offResult("CorrectionInline"))
    frm.ToggleValueCorrection
    LogShim.AssertEq "pl_corr_ui_checked", ChrW(&H2714), box.Caption
    LogShim.AssertEq "pl_corr_ui_shared", True, modUnivFilter.ValueCorrection
    ' 옵션을 접었을 때의 표시는 옵션 이름 그대로다
    Dim priorOrder As Boolean
    priorOrder = modUnivFilter.G_PasteOrder
    modUnivFilter.G_PasteOrder = False
    frm.ToggleValueCorrection
    frm.ToggleValueCorrection
    LogShim.AssertEq "pl_corr_collapsed_name", "옵션 " & ChrW(&H25BE) & " (숫자·날짜 자동보정)", frm.Controls("lblOptions").Caption
    modUnivFilter.G_PasteOrder = True
    frm.ToggleValueCorrection
    LogShim.AssertEq "pl_order_collapsed_name", "옵션 " & ChrW(&H25BE) & " (목록 순서로 정렬)", frm.Controls("lblOptions").Caption
    frm.ToggleValueCorrection
    modUnivFilter.G_PasteOrder = priorOrder
    ClipboardAPI.SetClipboardText "1000"
    Set offResult = modShortcuts.KeyFilter(ws.Range("A3"), False, False)
    LogShim.AssertEq "pl_corr_quick_on", CLng(1), offResult("MatchedCount")
    LogShim.AssertEq "pl_corr_quick_on_status", "1건 찾음(1행), 자동보정 1건", CStr(offResult("StatusMessage"))

    ' 숫자 보정과 함께 없는 일반 값과 여러 줄 셀: 거르기는 알리기만 하고 클립보드는 그대로 둔다.
    Dim r As Object
    Dim missingText As String
    missingText = "9999" & vbCrLf & Chr$(34) & "없는" & vbLf & "값" & Chr$(34)
    LogShim.AssertEq "pl_corr_clip_prep", True, ClipboardAPI.SetClipboardText("before")
    Set r = modFilterRun.RunFilter(Body(ws), Area(ws), 1, _
                                   "1000" & vbCrLf & missingText, False, False, False, bValueCorrection:=True)

    LogShim.AssertEq "pl_corr_ok", True, r("Ok")
    LogShim.AssertEq "pl_corr_status", "행 거르기: 1건 찾음(1행), 없는 값 2건, 자동보정 1건 | 보정: 1000 -> 1,000", _
        modReport.StatusLine(r)
    LogShim.AssertEq "pl_corr_clipboard_kept", "before", ClipboardAPI.GetClipboardText()
    LogShim.AssertEq "pl_corr_missing_listed", True, InStr(r("MissingMessage"), "다음 2건은 이 열에 없습니다:") = 1
    LogShim.AssertEq "pl_corr_missing_no_copy", 0, InStr(r("MissingMessage"), "클립보드")
    ' 없는 값 복사(다음 단위의 키)가 쓸 부품: 여러 줄 값은 따옴표로 감싸 한 값으로 남긴다
    LogShim.AssertEq "pl_corr_copy_missing", True, modReport.CopyMissing(r("Missing"))
    LogShim.AssertEq "pl_corr_clipboard_text", missingText, ClipboardAPI.GetClipboardText()
    LogShim.AssertEq "pl_corr_clipboard_owner", True, GetClipboardOwner() = CLngPtr(Application.hwnd)
    LogShim.AssertEq "pl_corr_empty_copy", True, ClipboardAPI.SetClipboardText("")
    LogShim.AssertEq "pl_corr_empty_read", "", ClipboardAPI.GetClipboardText()
    LogShim.AssertEq "pl_corr_visible", CLng(1), modApply.CountVisibleRows(Area(ws))
Cleanup:
    Set box = Nothing: Set panel = Nothing
    If Not frm Is Nothing Then Unload frm
    Set frm = Nothing
    If Len(priorCorrection) > 0 Then
        SaveSetting "UnivFilter", "Options", "ValueCorrection", priorCorrection
    Else
        On Error Resume Next
        DeleteSetting "UnivFilter", "Options", "ValueCorrection"
        On Error GoTo 0
    End If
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

' @desc 0건이면 무적용(초기 상태 보존)인지 검증함
Public Sub Test_PL_QuickZeroNoop()
    Dim ws As Worksheet
    Set ws = PrepSheet()
    PutNumberCol ws

    Dim r As Object
    Set r = modFilterRun.RunFilter(Body(ws), Area(ws), 1, "zzz_nothing", False, False, False)

    LogShim.AssertEq "pl_quick_ok", True, r("Ok")
    LogShim.AssertEq "pl_quick_nomatch", "일치하는 값이 없어 필터를 적용하지 않았습니다.", CStr(r("NoApplyMessage"))
    ' 필터 미적용: 전 행 가시
    LogShim.AssertEq "pl_quick_untouched", CLng(3), modApply.CountVisibleRows(Area(ws))
    LogShim.AssertEq "pl_quick_no_automode", False, ws.AutoFilterMode
    LogShim.AssertEq "pl_quick_no_missing_popup", "", CStr(r("MissingMessage"))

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
    Set r = modFilterRun.RunFilter(Body(ws), Area(ws), 1, raw, False, False, False)

    LogShim.AssertEq "pl_quickhit_ok", True, r("Ok")
    LogShim.AssertEq "pl_quickhit_nomatch_false", "", CStr(r("NoApplyMessage"))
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
    Set r = modFilterRun.RunFilter(ws.Range("A2:A5"), ws.Range("A1:A5"), 1, raw, False, False, False)
    LogShim.AssertEq "pl_long_not_ok", False, r("Ok")
    ' 스스로 올린 오류는 번호 없이 설명만 보인다(W6)
    LogShim.AssertEq "pl_long_reason", "255자 초과 값만 3개 이상이어서 적용할 수 없습니다. 기존 필터를 유지합니다.", CStr(r("ErrMsg"))
    LogShim.AssertEq "pl_long_filter_preserved", oldCriteria, CStr(ws.AutoFilter.Filters(1).Criteria1)

    Set r = modFilterRun.RunFilter(ws.Range("A2:A5"), ws.Range("A1:A5"), 1, _
                                  "keep" & vbLf & ws.Range("A2").Value, False, False, False)
    LogShim.AssertEq "pl_long_partial_ok", True, r("Ok")
    LogShim.AssertEq "pl_long_warning", True, Len(r("WarningMessage")) > 0
    LogShim.AssertEq "pl_long_selfcheck", 1, InStr(r("SelfCheckNote"), "검증 경고: ")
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
    Set r = modFilterRun.RunFilter(ws.Range("A2:A5"), ws.Range("A1:A5"), 1, "(주)가람", False, False, False)
    LogShim.AssertEq "pl_width_quick_nomatch", "", CStr(r("NoApplyMessage"))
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

' @desc 가장자리 전각 공백이 든 값이 숨지 않고 공백 없는 검색어로 찾아지는지 검증함
Public Sub Test_PL_EdgeWideSpace()
    Dim ws As Worksheet, r As Object, fw As String
    Set ws = PrepSheet()
    On Error GoTo Fail
    fw = ChrW(&H3000)
    ' AutoFilter는 앞뒤 ASCII 공백만 무시한다. Trim$으로 키를 만들면 2, 4행이 "abc"로 합쳐져 숨는다(T6).
    ' 표기는 따로 두고(조건에 세 표기를 모두 넘긴다) 판정만 전각/반각처럼 같은 값으로 본다.
    ws.Columns(1).NumberFormat = "@"
    ws.Range("A1").Value2 = "H"
    ws.Range("A2").Value2 = fw & "abc"
    ws.Range("A3").Value2 = " abc "
    ws.Range("A4").Value2 = "abc" & fw
    ws.Range("A5").Value2 = fw

    Set r = modFilterRun.RunFilter(ws.Range("A2:A5"), ws.Range("A1:A5"), 1, "abc", False, False, False)
    LogShim.AssertEq "pl_fw_include_rows", "2,3,4", VisibleRowList(ws)
    LogShim.AssertEq "pl_fw_include_matched", CLng(1), CLng(r("MatchedCount"))
    LogShim.AssertEq "pl_fw_include_selfcheck", "", CStr(r("SelfCheckNote"))

    ' 전각 공백만 든 셀은 빈칸이 아니라 값이고, 전각 공백 검색어로 찾는다
    Set r = modFilterRun.RunFilter(ws.Range("A2:A5"), ws.Range("A1:A5"), 1, fw, False, False, False)
    LogShim.AssertEq "pl_fw_token_rows", "5", VisibleRowList(ws)
    LogShim.AssertEq "pl_fw_token_selfcheck", "", CStr(r("SelfCheckNote"))

    Set r = modFilterRun.RunFilter(ws.Range("A2:A5"), ws.Range("A1:A5"), 1, "abc", True, False, False)
    LogShim.AssertEq "pl_fw_exclude_rows", "5", VisibleRowList(ws)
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

' @desc 실무형 45쌍(T4)의 포함/제외 결과가 엑셀의 판정과 맞고 검증 경고가 없는지 검증함
' 쌍마다 셀 값 c와 검색어 q로 다섯 실행을 돈다(docs/reference/2026-12-04_text_equiv_survey.md 3.6).
'   e1: 열 [c, other], q, 퀵          e2: 같은 열, q + other, 퀵
'   m1: 열 [c, q, other], q           m2: 같은 열, q + other        mx: 같은 열, other 제외
' "찾는 쌍"은 엑셀이 같다고 보는 쌍과 전각/반각만 다른 쌍이다. 나머지는 다른 값이다.
Public Sub Test_PL_PairTable()
    Dim ws As Worksheet, r As Object, pairs As Collection, i As Long, c As String, q As String
    Dim found As Boolean, tag As String, body As Range, area As Range, warns As String
    Const FOUND_PAIRS As String = ",1,2,3,4,5,6,7,8,9,11,13,14,15,17,25,26,27,28,34,40,41,43,44,"
    Set ws = PrepSheet()
    On Error GoTo Fail
    Set pairs = PairTable()
    ws.Columns(1).NumberFormat = "@"
    ws.Range("A1").Value2 = "H"
    For i = 1 To pairs.Count
        c = pairs(i)(0)
        q = pairs(i)(1)
        found = (InStr(FOUND_PAIRS, "," & i & ",") > 0)
        tag = "pl_pair_" & Format$(i, "00")

        ws.AutoFilterMode = False
        ws.Range("A2:A4").ClearContents
        ws.Range("A2").Value2 = c
        ws.Range("A3").Value2 = "other"
        Set body = ws.Range("A2:A3")
        Set area = ws.Range("A1:A3")
        Set r = modFilterRun.RunFilter(body, area, 1, q, False, False, False)
        warns = CStr(r("SelfCheckNote"))
        If found Then
            LogShim.AssertEq tag & "_e1", "2", RowList(ws, 2, 3)
        Else
            LogShim.AssertEq tag & "_e1", True, Len(r("NoApplyMessage")) > 0
        End If
        ws.AutoFilterMode = False
        Set r = modFilterRun.RunFilter(body, area, 1, q & vbLf & "other", False, False, False)
        warns = warns & CStr(r("SelfCheckNote"))
        LogShim.AssertEq tag & "_e2", IIf(found, "2,3", "3"), RowList(ws, 2, 3)
        LogShim.AssertEq tag & "_e2_missing", CLng(IIf(found, 0, 1)), MissingCount(r)

        ws.AutoFilterMode = False
        ws.Range("A3").Value2 = q
        ws.Range("A4").Value2 = "other"
        Set body = ws.Range("A2:A4")
        Set area = ws.Range("A1:A4")
        Set r = modFilterRun.RunFilter(body, area, 1, q, False, False, False)
        warns = warns & CStr(r("SelfCheckNote"))
        LogShim.AssertEq tag & "_m1", IIf(found, "2,3", "3"), RowList(ws, 2, 4)
        Set r = modFilterRun.RunFilter(body, area, 1, q & vbLf & "other", False, False, False)
        warns = warns & CStr(r("SelfCheckNote"))
        LogShim.AssertEq tag & "_m2", IIf(found, "2,3,4", "3,4"), RowList(ws, 2, 4)
        Set r = modFilterRun.RunFilter(body, area, 1, "other", True, False, False)
        warns = warns & CStr(r("SelfCheckNote"))
        LogShim.AssertEq tag & "_mx", "2,3", RowList(ws, 2, 4)
        LogShim.AssertEq tag & "_selfcheck", "", warns
    Next i
    DropSheet
    Exit Sub
Fail:
    LogShim.AssertEq "pl_pair_error", "", tag & ": " & Err.Description
    DropSheet
End Sub

Private Function MissingCount(ByVal r As Object) As Long
    Dim v As Variant
    v = r("Missing")
    If IsArray(v) Then MissingCount = UBound(v) - LBound(v) + 1
End Function

Private Sub AddPair(ByVal pairs As Collection, ByVal c As String, ByVal q As String)
    pairs.Add Array(c, q)
End Sub

' T4의 45쌍 (셀 값, 검색어). 번호는 근거 문서의 쌍 번호와 같다.
Private Function PairTable() As Collection
    Dim p As New Collection, fw As String
    fw = ChrW(&H3000)
    AddPair p, "가람상사", "가람상사"                                                        ' 01 같은 값
    AddPair p, "Abc-01", "ABC-01"                                                            ' 02 대소문자
    AddPair p, ChrW(&HFF08) & "주" & ChrW(&HFF09) & "가람", "(주)가람"                       ' 03 전각 괄호
    AddPair p, ChrW(&HFF21) & ChrW(&HFF22) & ChrW(&HFF11) & ChrW(&HFF12), "AB12"             ' 04 전각 영숫자
    AddPair p, ChrW(&HFF76) & ChrW(&HFF85), ChrW(&H30AB) & ChrW(&H30CA)                      ' 05 반각 가나
    AddPair p, "가람" & fw & "상사", "가람 상사"                                             ' 06 안쪽 전각 공백
    AddPair p, "가람 ", "가람"                                                               ' 07 뒤 공백
    AddPair p, fw & "가람", "가람"                                                           ' 08 앞 전각 공백
    AddPair p, "가람" & fw, "가람"                                                           ' 09 뒤 전각 공백
    AddPair p, ChrW(160) & "가람", "가람"                                                    ' 10 앞 NBSP
    AddPair p, "가" & ChrW(&HAD) & "람", "가람"                                              ' 11 소프트 하이픈
    AddPair p, "가" & ChrW(&H200B) & "람", "가람"                                            ' 12 폭 없는 공백
    AddPair p, ChrW(&HFEFF) & "가람", "가람"                                                 ' 13 BOM
    AddPair p, "가람" & ChrW(&H200E), "가람"                                                 ' 14 LRM
    AddPair p, "가" & ChrW(&H200D) & "람", "가람"                                            ' 15 ZWJ
    AddPair p, ChrW(&H3231) & "가람", "(주)가람"                                             ' 16 (주) 기호
    AddPair p, "5" & ChrW(&H338F), "5kg"                                                     ' 17 kg 기호
    AddPair p, "84" & ChrW(&H33A1), "84m2"                                                   ' 18 m2 기호
    AddPair p, ChrW(&H2460) & "번", "1번"                                                    ' 19 원문자
    AddPair p, "m" & ChrW(&HB2), "m2"                                                        ' 20 위첨자 2
    AddPair p, ChrW(&H2116) & "1", "No1"                                                     ' 21 No 기호
    AddPair p, "25" & ChrW(&H2103), "25" & ChrW(&HB0) & "C"                                  ' 22 섭씨 기호
    AddPair p, ChrW(&H2161) & "급", "II급"                                                   ' 23 로마 숫자
    AddPair p, ChrW(&H1112) & ChrW(&H1161) & ChrW(&H11AB) & ChrW(&H1100) & ChrW(&H1173) & ChrW(&H11AF), "한글"   ' 24 풀어 쓴 한글
    AddPair p, "cafe" & ChrW(&H301), "caf" & ChrW(&HE9)                                      ' 25 풀어 쓴 악센트
    AddPair p, "\100", ChrW(&H20A9) & "100"                                                  ' 26 역슬래시와 원화
    AddPair p, ChrW(&HFFE6) & "100", ChrW(&H20A9) & "100"                                    ' 27 전각 원화
    AddPair p, "O" & ChrW(&H2019) & "Neil", "O'Neil"                                         ' 28 둥근 작은따옴표
    AddPair p, "A" & ChrW(&H2013) & "1", "A-1"                                               ' 29 en 대시
    AddPair p, "A" & ChrW(&H2010) & "1", "A-1"                                               ' 30 유니코드 하이픈
    AddPair p, "A" & ChrW(&H2212) & "1", "A-1"                                               ' 31 빼기 기호
    AddPair p, "가" & ChrW(&HB7) & "나", "가" & ChrW(&H318D) & "나"                          ' 32 가운뎃점과 아래아
    AddPair p, "가" & ChrW(&H30FB) & "나", "가" & ChrW(&HB7) & "나"                          ' 33 가타카나 가운뎃점
    AddPair p, "1" & ChrW(&HFF5E) & "2", "1~2"                                               ' 34 전각 물결
    AddPair p, "1" & ChrW(&H301C) & "2", "1~2"                                               ' 35 물결 대시
    AddPair p, "등" & ChrW(&H2026), "등..."                                                  ' 36 말줄임표
    AddPair p, ChrW(&H3042) & ChrW(&H3044), ChrW(&H30A2) & ChrW(&H30A4)                      ' 37 히라가나와 가타카나
    AddPair p, ChrW(&HF9E1) & "철수", ChrW(&H674E) & "철수"                                  ' 38 호환 한자 이
    AddPair p, ChrW(&HF90A) & "철수", ChrW(&H91D1) & "철수"                                  ' 39 호환 한자 김
    AddPair p, "Stra" & ChrW(&HDF) & "e", "Strasse"                                          ' 40 에스체트
    AddPair p, ChrW(&H260E) & ChrW(&HFE0F) & "02", ChrW(&H260E) & "02"                       ' 41 이모지 변형 선택자
    AddPair p, "가람" & ChrW(&H2122), "가람TM"                                               ' 42 상표 기호
    AddPair p, ChrW(&H3131) & "팀", ChrW(&HFFA1) & "팀"                                      ' 43 호환 낱자와 반각 낱자
    AddPair p, "A-" & ChrW(&HFF10) & ChrW(&HFF11), "A-01"                                    ' 44 전각 숫자 코드
    AddPair p, "가" & vbTab & "람", "가 람"                                                  ' 45 탭
    Set PairTable = p
End Function

' @desc 매칭 키 배열을 만든 뒤의 셀 편집이 다음 필터의 판정에 반영되는지 검증함
Public Sub Test_PL_KeyPatch()
    Dim ws As Worksheet, r As Object, body As Range, area As Range, a1 As clsColAsset
    Set ws = PrepSheet()
    On Error GoTo Fail
    ws.Columns(1).NumberFormat = "@"
    ws.Range("A1").Value2 = "H"
    ws.Range("A2").Value2 = "5" & ChrW(&H338F)       ' kg 기호: 엑셀은 5kg과 같은 값으로 본다
    ws.Range("A3").Value2 = "5kg"
    ws.Range("A4").Value2 = "other"
    ws.Range("A5").Value2 = "x"
    Set body = ws.Range("A2:A5")
    Set area = ws.Range("A1:A5")

    modCache.GetColumnAsset(body).WarmMatchKeys      ' 폼 프리웜이 하는 일
    Set r = modFilterRun.RunFilter(body, area, 1, "5kg", False, False, False)
    Set a1 = modCache.GetColumnAsset(body)
    LogShim.AssertEq "pl_kpatch_rows", "2,3", RowList(ws, 2, 5)
    LogShim.AssertEq "pl_kpatch_matched", CLng(1), CLng(r("MatchedCount"))

    ' 값만 바뀌면 자산은 증분 패치된다 - 키 배열도 바뀐 행만 다시 만들어야 한다
    ws.Range("A5").Value2 = "5KG"
    ws.Range("A2").Value2 = "5" & ChrW(&H33A1)       ' m2 기호: 다른 값
    Set r = modFilterRun.RunFilter(body, area, 1, "5kg", False, False, False)
    LogShim.AssertEq "pl_kpatch_same_asset", True, (a1 Is modCache.GetColumnAsset(body))
    LogShim.AssertEq "pl_kpatch_rows2", "3,5", RowList(ws, 2, 5)
    LogShim.AssertEq "pl_kpatch_selfcheck", "", CStr(r("SelfCheckNote"))

    ' 평범하지 않은 글자가 사라진 열은 다시 텍스트 비교로 판정한다
    ws.Range("A2").Value2 = "5 kg"
    Set r = modFilterRun.RunFilter(body, area, 1, "5kg" & vbLf & "X", False, False, False)
    LogShim.AssertEq "pl_kpatch_plain_again", True, modCache.GetColumnAsset(body).IsPlain
    LogShim.AssertEq "pl_kpatch_rows3", "3,5", RowList(ws, 2, 5)
    LogShim.AssertEq "pl_kpatch_selfcheck3", "", CStr(r("SelfCheckNote"))
    DropSheet
    Exit Sub
Fail:
    LogShim.AssertEq "pl_kpatch_error", "", Err.Description
    DropSheet
End Sub

' @desc 평범한 열에서 값 보정 후보에만 평범하지 않은 글자가 나와도 판정이 맞는지 검증함
Public Sub Test_PL_ValueLaneLookalike()
    Dim ws As Worksheet, r As Object, body As Range, area As Range, tri As String
    Set ws = PrepSheet()
    On Error GoTo Fail
    tri = ChrW(&H25B2)
    ' 음수 섹션에만 세모가 든 서식: 양수뿐인 열의 표시는 평범하고 "-5"의 후보는 세모가 붙는다
    ws.Range("A1").Value2 = "H"
    ws.Range("A2:A4").NumberFormat = "#,##0;""" & tri & """#,##0"
    ws.Range("A2").Value2 = 5
    ws.Range("A3").Value2 = 7
    ws.Range("A4").Value2 = 1234
    Set body = ws.Range("A2:A4")
    Set area = ws.Range("A1:A4")

    Set r = modFilterRun.RunFilter(body, area, 1, "-5" & vbLf & "1234", False, False, False, bValueCorrection:=True)
    LogShim.AssertEq "pl_vlook_plain_col", True, modCache.GetColumnAsset(body).IsPlain
    LogShim.AssertEq "pl_vlook_rows", "4", RowList(ws, 2, 4)
    LogShim.AssertEq "pl_vlook_missing", CLng(1), MissingCount(r)
    LogShim.AssertEq "pl_vlook_selfcheck", "", CStr(r("SelfCheckNote"))

    ws.Range("A3").Value2 = -5
    Set r = modFilterRun.RunFilter(body, area, 1, "-5" & vbLf & "1234", False, False, False, bValueCorrection:=True)
    LogShim.AssertEq "pl_vlook_rows2", "3,4", RowList(ws, 2, 4)
    LogShim.AssertEq "pl_vlook_missing2", CLng(0), MissingCount(r)
    LogShim.AssertEq "pl_vlook_selfcheck2", "", CStr(r("SelfCheckNote"))
    DropSheet
    Exit Sub
Fail:
    LogShim.AssertEq "pl_vlook_error", "", Err.Description
    DropSheet
End Sub

' @desc 엑셀이 같다고 보는 두 표기가 한 열에 있을 때 부분일치가 둘을 함께 고르는지 검증함
Public Sub Test_PL_PartialTwins()
    Dim ws As Worksheet, r As Object, body As Range, area As Range, i As Long, tag As String
    Dim a As Variant, b As Variant, q As Variant
    Set ws = PrepSheet()
    On Error GoTo Fail
    ' 한쪽 표기만 검색어를 글자로 품는다. 조건에 한쪽만 넘기면 엑셀이 다른 쪽 행도 보여 결과가 기대와 어긋난다.
    a = Array("5kg", "\100", "가" & ChrW(&HAD) & "람상사", "Stra" & ChrW(&HDF) & "e")
    b = Array("5" & ChrW(&H338F), ChrW(&H20A9) & "100", "가람상사", "Strasse")
    q = Array("kg", ChrW(&H20A9) & "1", "가람", "ss")
    ws.Columns(1).NumberFormat = "@"
    ws.Range("A1").Value2 = "H"
    ws.Range("A4").Value2 = "other"
    Set body = ws.Range("A2:A4")
    Set area = ws.Range("A1:A4")
    For i = 0 To UBound(a)
        tag = "pl_twin_" & i
        ws.AutoFilterMode = False
        ws.Range("A2").Value2 = a(i)
        ws.Range("A3").Value2 = b(i)
        Set r = modFilterRun.RunFilter(body, area, 1, CStr(q(i)), False, False, True)
        LogShim.AssertEq tag & "_include", "2,3", RowList(ws, 2, 4)
        LogShim.AssertEq tag & "_include_selfcheck", "", CStr(r("SelfCheckNote"))
        Set r = modFilterRun.RunFilter(body, area, 1, CStr(q(i)), True, False, True)
        LogShim.AssertEq tag & "_exclude", "4", RowList(ws, 2, 4)
        LogShim.AssertEq tag & "_exclude_selfcheck", "", CStr(r("SelfCheckNote"))
    Next i

    ' 엑셀이 다르다고 보는 표기는 끌려오지 않는다(원문자와 숫자)
    ws.AutoFilterMode = False
    ws.Range("A2").Value2 = ChrW(&H2460) & "번"
    ws.Range("A3").Value2 = "1번"
    Set r = modFilterRun.RunFilter(body, area, 1, "1", False, False, True)
    LogShim.AssertEq "pl_twin_circled", "3", RowList(ws, 2, 4)
    LogShim.AssertEq "pl_twin_circled_selfcheck", "", CStr(r("SelfCheckNote"))
    DropSheet
    Exit Sub
Fail:
    LogShim.AssertEq "pl_twin_error", "", tag & ": " & Err.Description
    DropSheet
End Sub

' @desc 남는 행이 없으면 키와 창 모두 다른 열의 조건까지 표를 그대로 두는지 검증함
Public Sub Test_PL_NoRowsLeft()
    Dim ws As Worksheet, r As Object, frm As frmFilter01, before As String, c As Long, stack As Long
    Dim priorExclude As Boolean, lists As Variant, excl As Variant, msgs As Variant, tag As String
    Const ZERO_MSG As String = "일치하는 값이 없어 필터를 적용하지 않았습니다."
    priorExclude = modUnivFilter.G_LastExcludeMode
    Set ws = PrepSheet()
    On Error GoTo Fail
    ws.Range("A1:B1").Value2 = Array("H", "K")
    ws.Range("A2:A5").Value2 = Application.Transpose(Array("a", "b", "c", "d"))
    ws.Range("B2:B5").Value2 = Application.Transpose(Array("x", "y", "x", "y"))
    ws.Range("A1:B5").AutoFilter Field:=2, Criteria1:="x"
    before = FilterState(ws)
    LogShim.AssertEq "pl_norows_prep", "-|=x|2,4", before
    ' 포함 0건, 제외 0건, 제외하면 남는 행 없음(열의 값을 모두 담은 목록, 빈칸 행 없음)
    lists = Array("zzz", "zzz", "a" & vbLf & "b" & vbLf & "c" & vbLf & "d")
    excl = Array(False, True, True)
    msgs = Array(ZERO_MSG, ZERO_MSG, "목록이 이 열의 값을 모두 담고 있습니다." & vbCrLf & _
                 "제외하면 남는 행이 없어 필터는 그대로 두었습니다.")
    For c = 0 To 2
        For stack = 0 To 1
            tag = "pl_norows_key" & c & "_" & stack
            ClipboardAPI.SetClipboardText CStr(lists(c))
            Set r = modShortcuts.KeyFilter(ws.Range("A2"), CBool(excl(c)), stack = 1)
            LogShim.AssertEq tag & "_msg", CStr(msgs(c)), CStr(r("NoApplyMessage"))
            LogShim.AssertEq tag & "_state", before, FilterState(ws)
            LogShim.AssertEq tag & "_clip", CStr(lists(c)), ClipboardAPI.GetClipboardText()
        Next stack
        tag = "pl_norows_form" & c
        modUnivFilter.G_LastExcludeMode = CBool(excl(c))
        Set frm = New frmFilter01
        Set frm.InjectBodyRange = ws.Range("A2:A5")
        Set frm.InjectFilterArea = ws.Range("A1:B5")
        Set r = frm.RunCurrentFilter(CStr(lists(c)))
        Unload frm
        Set frm = Nothing
        LogShim.AssertEq tag & "_msg", CStr(msgs(c)), CStr(r("NoApplyMessage"))
        LogShim.AssertEq tag & "_state", before, FilterState(ws)
    Next c
    ' 빈칸 행이 있으면 제외해도 남으므로 건다
    ws.Range("A5").ClearContents
    Set r = modFilterRun.RunFilter(ws.Range("A2:A5"), ws.Range("A1:B5"), 1, "a" & vbLf & "b" & vbLf & "c", True, False, False)
    LogShim.AssertEq "pl_norows_blank_applied", "", CStr(r("NoApplyMessage"))
    LogShim.AssertEq "pl_norows_blank_rows", "5", RowList(ws, 2, 5)
Cleanup:
    If Not frm Is Nothing Then Unload frm
    modUnivFilter.G_LastExcludeMode = priorExclude
    DropSheet
    Exit Sub
Fail:
    LogShim.AssertEq "pl_norows_error", "", tag & ": " & Err.Description
    Resume Cleanup
End Sub

' 필터 조건(걸렸으면 Criteria1, 아니면 -)과 2~5행 중 보이는 행
Private Function FilterState(ByVal ws As Worksheet) As String
    Dim f As Excel.Filter, s As String
    For Each f In ws.AutoFilter.Filters
        If f.On Then s = s & CStr(f.Criteria1) & "|" Else s = s & "-|"
    Next f
    FilterState = s & RowList(ws, 2, 5)
End Function

' @desc 행 거르기 키가 들어올 때의 복사 상태를 원본 종류마다 되살리는지 검증함
Public Sub Test_PL_KeyRestoresCopy()
    Dim ws As Worksheet, srcWs As Worksheet, r As Object, clip As String, src As Range
    Set ws = PrepSheet()
    On Error GoTo Fail
    ws.Range("A1:A6").Value2 = Application.Transpose(Array("H", "a", "b", "c", "d", "e"))
    Set srcWs = ThisWorkbook.Worksheets.Add(After:=ws)
    srcWs.Name = SHEET_NAME & "Src"

    ' 다른 시트 원본(없는 값 포함): 복사 모드와 텍스트가 그대로다
    srcWs.Range("A1:A3").Value2 = Application.Transpose(Array("b", "d", "zzz"))
    srcWs.Range("A1:A3").Copy
    clip = ClipboardAPI.GetClipboardText()
    Set r = modShortcuts.KeyFilter(ws.Range("A2"), False, False)
    LogShim.AssertEq "pl_kcopy_other_rows", "3,5", RowList(ws, 2, 6)
    LogShim.AssertEq "pl_kcopy_other_missing", CLng(1), MissingCount(r)
    LogShim.AssertEq "pl_kcopy_other_mode", True, (Application.CutCopyMode <> 0)
    LogShim.AssertEq "pl_kcopy_other_text", clip, ClipboardAPI.GetClipboardText()
    Set src = modCopySource.LinkSource()
    LogShim.AssertEq "pl_kcopy_other_link", srcWs.Name & "!$A$1:$A$3", src.Worksheet.Name & "!" & src.Address
    Application.CutCopyMode = False

    ' 같은 시트에서 대상과 행이 겹치는 원본: 다시 복사하면 숨은 3, 5행이 빠진다(K6) - 텍스트로 되살린다
    ws.AutoFilterMode = False
    ws.Range("D2:D6").Value2 = Application.Transpose(Array("e", "zz1", "c", "zz2", "a"))
    ws.Range("D2:D6").Copy
    clip = ClipboardAPI.GetClipboardText()
    Set r = modShortcuts.KeyFilter(ws.Range("A2"), False, False)
    LogShim.AssertEq "pl_kcopy_same_rows", "2,4,6", RowList(ws, 2, 6)
    LogShim.AssertEq "pl_kcopy_same_text", clip, ClipboardAPI.GetClipboardText()
    LogShim.AssertEq "pl_kcopy_same_mode", 0, CLng(Application.CutCopyMode)
    Application.CutCopyMode = False

    ' 텍스트만 있던 클립보드(다른 프로그램): 그대로 둔다
    ws.AutoFilterMode = False
    clip = "b" & vbCrLf & "zzz" & vbCrLf
    ClipboardAPI.SetClipboardText clip
    Set r = modShortcuts.KeyFilter(ws.Range("A2"), False, False)
    LogShim.AssertEq "pl_kcopy_text_rows", "3", RowList(ws, 2, 6)
    LogShim.AssertEq "pl_kcopy_text_text", clip, ClipboardAPI.GetClipboardText()
    LogShim.AssertEq "pl_kcopy_text_mode", 0, CLng(Application.CutCopyMode)

    ' 0건: 켰던 자동 필터를 끄고 복사 상태는 그대로다
    ws.AutoFilterMode = False
    srcWs.Range("B1:B2").Value2 = Application.Transpose(Array("nope1", "nope2"))
    srcWs.Range("B1:B2").Copy
    clip = ClipboardAPI.GetClipboardText()
    Set r = modShortcuts.KeyFilter(ws.Range("A2"), False, False)
    LogShim.AssertEq "pl_kcopy_zero_noapply", True, Len(r("NoApplyMessage")) > 0
    LogShim.AssertEq "pl_kcopy_zero_nofilter", False, ws.AutoFilterMode
    LogShim.AssertEq "pl_kcopy_zero_mode", True, (Application.CutCopyMode <> 0)
    LogShim.AssertEq "pl_kcopy_zero_text", clip, ClipboardAPI.GetClipboardText()
Cleanup:
    Application.CutCopyMode = False
    Dim prev As Boolean
    prev = Application.DisplayAlerts
    Application.DisplayAlerts = False
    On Error Resume Next
    If Not srcWs Is Nothing Then srcWs.Delete
    On Error GoTo 0
    Application.DisplayAlerts = prev
    DropSheet
    Exit Sub
Fail:
    LogShim.AssertEq "pl_kcopy_error", "", Err.Description
    Resume Cleanup
End Sub

' @desc 상태 표시줄이 찾은 수와 지금 보이는 행 수, 제외, 순서 정렬을 설계 문장대로 적는지 검증함
Public Sub Test_PL_StatusText()
    Dim ws As Worksheet, r As Object, body As Range, area As Range
    Const LIST4 As String = "A" & vbLf & "B" & vbLf & "D" & vbLf & "Z"
    Set ws = PrepSheet()
    On Error GoTo Fail
    ' 키가 겹친 표(B가 두 행): 찾은 수와 행 수가 다르다
    ws.Range("A1:B1").Value2 = Array("H", "K")
    ws.Range("A2:A6").Value2 = Application.Transpose(Array("A", "B", "B", "D", "E"))
    ws.Range("B2:B6").Value2 = Application.Transpose(Array("x", "x", "y", "x", "y"))
    Set body = ws.Range("A2:A6")
    Set area = ws.Range("A1:B6")
    Set r = modFilterRun.RunFilter(body, area, 1, LIST4, False, False, False)
    LogShim.AssertEq "pl_status_include", "행 거르기: 3건 찾음(4행), 없는 값 1건", modReport.StatusLine(r)
    LogShim.AssertEq "pl_status_missing_msg", "다음 1건은 이 열에 없습니다:" & vbCrLf & "- Z" & vbCrLf, CStr(r("MissingMessage"))
    Set r = modFilterRun.RunFilter(body, area, 1, LIST4, True, False, False)
    LogShim.AssertEq "pl_status_exclude", "행 거르기: 3건 제외, 없는 값 1건", modReport.StatusLine(r)
    ' 결과내: 다른 열의 조건까지 걸린 뒤 실제로 보이는 행 수
    modApply.ResetFilters area
    area.AutoFilter Field:=2, Criteria1:="x"
    Set r = modFilterRun.RunFilter(body, area, 1, "B" & vbLf & "D", False, True, False)
    LogShim.AssertEq "pl_status_stack", "행 거르기: 2건 찾음(2행)", modReport.StatusLine(r)
    LogShim.AssertEq "pl_status_stack_rows", "3,5", RowList(ws, 2, 6)
    ' 창의 순서 정렬을 했으면 적는다
    Set r = modFilterRun.RunFilter(body, area, 1, "D" & vbLf & "B" & vbLf & "A", False, False, False, bPasteOrder:=True)
    LogShim.AssertEq "pl_status_sorted", "행 거르기: 3건 찾음(4행), 목록 순서로 정렬", modReport.StatusLine(r)
    LogShim.AssertEq "pl_status_sorted_order", "D,B,B,A", VisibleKeys(ws)
Cleanup:
    DropSheet
    Exit Sub
Fail:
    LogShim.AssertEq "pl_status_error", "", Err.Description
    Resume Cleanup
End Sub

Private Function VisibleKeys(ByVal ws As Worksheet) As String
    Dim i As Long, s As String
    For i = 2 To 6
        If Not ws.Rows(i).Hidden Then s = s & IIf(Len(s) > 0, ",", "") & CStr(ws.Cells(i, 1).Value2)
    Next i
    VisibleKeys = s
End Function

' @desc 창이 켠 자동 필터를 거르지 않고 닫으면 끄고, 거른 뒤나 조건이 있거나 다른 창이 열려 있으면 남기는지 검증함
Public Sub Test_PL_FormAutoFilterOff()
    Dim ws As Worksheet, frm As frmFilter01, frm2 As frmFilter01, r As Object, clip As String, other As Worksheet
    Set ws = PrepSheet()
    On Error GoTo Fail
    PutNumberCol ws

    ' 거르지 않고 닫음: 끄고, 그 사이 복사한 상태는 SetAutoFilter가 되살린다
    Set frm = modUnivFilter.PrepareFilterForm(ws.Range("A3"))
    LogShim.AssertEq "pl_b2_on", True, ws.AutoFilterMode
    LogShim.AssertEq "pl_b2_owned", True, frm.AutoFilterOwned
    ws.Range("D1").Value2 = "memo"
    ws.Range("D1").Copy
    clip = ClipboardAPI.GetClipboardText()
    Unload frm: Set frm = Nothing
    LogShim.AssertEq "pl_b2_closed_off", False, ws.AutoFilterMode
    LogShim.AssertEq "pl_b2_closed_mode", True, (Application.CutCopyMode <> 0)
    LogShim.AssertEq "pl_b2_closed_text", clip, ClipboardAPI.GetClipboardText()
    Application.CutCopyMode = False

    ' 0건으로 아무것도 걸지 않고 닫음: 끈다
    Set frm = modUnivFilter.PrepareFilterForm(ws.Range("A3"))
    Set r = frm.RunCurrentFilter("zzz")
    Unload frm: Set frm = Nothing
    LogShim.AssertEq "pl_b2_zero_off", False, ws.AutoFilterMode

    ' 한 번 거름: 남는다
    Set frm = modUnivFilter.PrepareFilterForm(ws.Range("A3"))
    Set r = frm.RunCurrentFilter("2,000")
    Unload frm: Set frm = Nothing
    LogShim.AssertEq "pl_b2_filtered_on", True, ws.AutoFilterMode
    LogShim.AssertEq "pl_b2_filtered_rows", CLng(1), modApply.CountVisibleRows(Area(ws))
    ws.AutoFilterMode = False

    ' 창이 열린 동안 머리글 화살표로 건 조건: 남는다
    Set frm = modUnivFilter.PrepareFilterForm(ws.Range("A3"))
    Area(ws).AutoFilter Field:=1, Criteria1:="3,000"
    Unload frm: Set frm = Nothing
    LogShim.AssertEq "pl_b2_criteria_on", True, ws.AutoFilterMode
    ws.AutoFilterMode = False

    ' 같은 범위의 다른 열 창: 먼저 닫은 창은 남기고 끄는 일을 넘긴다
    ws.Range("B1:B4").Value2 = Application.Transpose(Array("K", "x", "y", "z"))
    Set frm = modUnivFilter.PrepareFilterForm(ws.Range("A3"))
    Set frm2 = modUnivFilter.PrepareFilterForm(ws.Range("B3"))
    LogShim.AssertEq "pl_b2_second_not_owner", False, frm2.AutoFilterOwned
    Unload frm: Set frm = Nothing
    LogShim.AssertEq "pl_b2_multi_kept", True, ws.AutoFilterMode
    LogShim.AssertEq "pl_b2_multi_handed", True, frm2.AutoFilterOwned
    Unload frm2: Set frm2 = Nothing
    LogShim.AssertEq "pl_b2_multi_off", False, ws.AutoFilterMode

    ' 시트가 지워진 다른 창은 건너뛰고 끈다
    Set other = ThisWorkbook.Worksheets.Add(After:=ws)
    other.Range("A1:A3").Value2 = Application.Transpose(Array("H", "p", "q"))
    Set frm2 = modUnivFilter.PrepareFilterForm(other.Range("A2"))
    Application.DisplayAlerts = False
    other.Delete
    Application.DisplayAlerts = True
    Set other = Nothing
    Set frm = modUnivFilter.PrepareFilterForm(ws.Range("A3"))
    Unload frm: Set frm = Nothing
    LogShim.AssertEq "pl_b2_dead_form_off", False, ws.AutoFilterMode
Cleanup:
    Application.CutCopyMode = False
    If Not frm Is Nothing Then Unload frm
    If Not frm2 Is Nothing Then Unload frm2
    Application.DisplayAlerts = False
    If Not other Is Nothing Then other.Delete
    Application.DisplayAlerts = True
    DropSheet
    Exit Sub
Fail:
    LogShim.AssertEq "pl_b2_error", "", Err.Description
    Resume Cleanup
End Sub

' @desc 창에서 거르면 포함 성공과 0건 모두 들어올 때의 복사 상태를 되살리는지 검증함
Public Sub Test_PL_FormRestoresCopy()
    Dim ws As Worksheet, frm As frmFilter01, r As Object, clip As String, q As Variant, tag As String
    Set ws = PrepSheet()
    On Error GoTo Fail
    PutNumberCol ws
    Area(ws).AutoFilter
    ws.Range("D10:D11").Value2 = Application.Transpose(Array("memo1", "memo2"))
    For Each q In Array("2,000", "zzz")
        tag = "pl_fcopy_" & IIf(q = "zzz", "zero", "hit")
        ws.Range("D10:D11").Copy
        clip = ClipboardAPI.GetClipboardText()
        Set frm = New frmFilter01
        Set frm.InjectBodyRange = Body(ws)
        Set frm.InjectFilterArea = Area(ws)
        Set r = frm.RunCurrentFilter(CStr(q))
        Unload frm: Set frm = Nothing
        LogShim.AssertEq tag & "_noapply", (q = "zzz"), Len(r("NoApplyMessage")) > 0
        LogShim.AssertEq tag & "_mode", True, (Application.CutCopyMode <> 0)
        LogShim.AssertEq tag & "_text", clip, ClipboardAPI.GetClipboardText()
        Application.CutCopyMode = False
    Next q
Cleanup:
    Application.CutCopyMode = False
    If Not frm Is Nothing Then Unload frm
    DropSheet
    Exit Sub
Fail:
    LogShim.AssertEq "pl_fcopy_error", "", tag & ": " & Err.Description
    Resume Cleanup
End Sub
