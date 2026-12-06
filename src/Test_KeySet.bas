Attribute VB_Name = "Test_KeySet"
' SPDX-License-Identifier: MIT
' Copyright (c) 2026 JM - see LICENSE
' @desc 거르기 키 넷과 행 순서 맞춤, 없는 값 복사의 격리/복사 상태/되돌리기 테스트 담당
' @depends modShortcuts, modFilterRun, modRowOrder, modUnivFilter, modReport, modCache, modCopySource, ClipboardAPI, LogShim
Option Explicit

Private Const SHEET_NAME As String = "UF_KeyTest"
Private Const NOT_VISIBLE As String = "목록의 값이 지금 보이는 행에는 없습니다."
Private Const NO_ROWS_LEFT As String = "목록이 이 열의 값을 모두 담고 있습니다." & vbCrLf & _
                                       "제외하면 남는 행이 없어 필터는 그대로 두었습니다."

' @desc 키 여섯 문장이 창의 모드와 순서 정렬 값을 뒤집어도 같고 그 값을 그대로 두며, 자동보정만 따르고 복사 상태를 지키는지 검증함
Public Sub Test_KS_IsolationAndCopy()
    Dim ws As Worksheet, src As Worksheet, b As Long, f As Long, vc As Long, sig(0 To 1, 0 To 1) As String
    Dim priorEx As Boolean, priorSt As Boolean, priorOrd As Boolean, priorVC As String, clip As String, tag As String
    Const LIST4 As String = "c" & vbCrLf & "1000" & vbCrLf & "b" & vbCrLf & "zz"
    priorEx = modUnivFilter.G_LastExcludeMode
    priorSt = modUnivFilter.G_LastStackMode
    priorOrd = modUnivFilter.G_PasteOrder
    priorVC = GetSetting("UnivFilter", "Options", "ValueCorrection", "")
    On Error GoTo Fail
    For b = 0 To 5
        For vc = 0 To 1
            modUnivFilter.ValueCorrection = (vc = 1)
            For f = 0 To 1
                tag = "ks_iso" & b & "_vc" & vc & "_f" & f
                Set ws = KeySheet()
                modUnivFilter.G_LastExcludeMode = (f = 1)
                modUnivFilter.G_LastStackMode = (f = 1)
                modUnivFilter.G_PasteOrder = (f = 1)
                ClipboardAPI.SetClipboardText LIST4
                sig(vc, f) = RunBody(b, ws)
                LogShim.AssertEq tag & "_globals", CStr(f = 1) & CStr(f = 1) & CStr(f = 1), _
                    CStr(modUnivFilter.G_LastExcludeMode) & CStr(modUnivFilter.G_LastStackMode) & CStr(modUnivFilter.G_PasteOrder)
                ' 없는 값 복사만 클립보드를 바꾼다
                If b = 5 Then clip = IIf(vc = 1, "zz", "1000" & vbCrLf & "zz") Else clip = LIST4
                LogShim.AssertEq tag & "_clip", clip, ClipText()
            Next f
            LogShim.AssertEq "ks_iso" & b & "_vc" & vc & "_same", sig(vc, 0), sig(vc, 1)
        Next vc
        LogShim.AssertEq "ks_iso" & b & "_vc_follows", True, (sig(0, 0) <> sig(1, 0))
    Next b

    ' 엑셀의 복사로 들어오면 같은 복사 모드와 텍스트로 나간다(없는 값 복사는 0건일 때)
    Set src = NewSheet("Src")
    src.Range("A1:A4").Value2 = Application.Transpose(Array("c", "1000", "b", "zz"))
    src.Range("B1:B2").Value2 = Application.Transpose(Array("b", "c"))
    For b = 0 To 5
        tag = "ks_copy" & b
        Set ws = KeySheet()
        ' 엑셀이 복사한 텍스트(복사 직후 읽기도 다툴 수 있어 적어 둔다)
        If b = 5 Then
            src.Range("B1:B2").Copy
            clip = "b" & vbCrLf & "c" & vbCrLf
        Else
            src.Range("A1:A4").Copy
            clip = LIST4 & vbCrLf
        End If
        RunBody b, ws
        LogShim.AssertEq tag & "_mode", True, (Application.CutCopyMode <> 0)
        LogShim.AssertEq tag & "_text", clip, ClipText()
        Application.CutCopyMode = False
    Next b
Cleanup:
    modUnivFilter.G_LastExcludeMode = priorEx
    modUnivFilter.G_LastStackMode = priorSt
    modUnivFilter.G_PasteOrder = priorOrd
    If Len(priorVC) > 0 Then
        SaveSetting "UnivFilter", "Options", "ValueCorrection", priorVC
    Else
        On Error Resume Next
        DeleteSetting "UnivFilter", "Options", "ValueCorrection"
        On Error GoTo 0
    End If
    DropAll
    Exit Sub
Fail:
    LogShim.AssertEq "ks_iso_error", "", tag & ": " & Err.Description
    Resume Cleanup
End Sub

' @desc 거른 뒤와 행 순서 맞춤 뒤의 없는 값 복사가 거르기가 알린 없는 값과 같고, 0건이면 클립보드를 그대로 두는지 검증함
Public Sub Test_KS_MissingSame()
    Dim ws As Worksheet, r As Object, list As String, expected As String
    On Error GoTo Fail
    Set ws = KeySheet()
    list = "zz1" & vbLf & "b" & vbLf & "zz2" & vbLf & "c"
    ClipboardAPI.SetClipboardText list
    LogShim.AssertEq "ks_miss_before_filter", "없는 값 복사: 4개 중 2건", modShortcuts.MissingCopy(ws.Range("A2"))
    LogShim.AssertEq "ks_miss_no_filter", False, ws.AutoFilterMode
    expected = ClipText()
    LogShim.AssertEq "ks_miss_list", "zz1" & vbCrLf & "zz2", expected

    ClipboardAPI.SetClipboardText list
    Set r = modShortcuts.KeyFilter(ws.Range("A2"), False, False)
    LogShim.AssertEq "ks_miss_filter_missing", expected, Join(r("Missing"), vbCrLf)
    LogShim.AssertEq "ks_miss_after_filter_msg", "없는 값 복사: 4개 중 2건", modShortcuts.MissingCopy(ws.Range("A2"))
    LogShim.AssertEq "ks_miss_after_filter", expected, ClipText()

    ClipboardAPI.SetClipboardText list
    Set r = modShortcuts.KeyFilter(ws.Range("A2"), False, False, True, True)
    LogShim.AssertEq "ks_miss_order_sorted", True, r("Sorted")
    LogShim.AssertEq "ks_miss_after_order_msg", "없는 값 복사: 4개 중 2건", modShortcuts.MissingCopy(ws.Range("A2"))
    LogShim.AssertEq "ks_miss_after_order", expected, ClipText()

    list = "b" & vbLf & "c"
    ClipboardAPI.SetClipboardText list
    LogShim.AssertEq "ks_miss_zero_msg", "없는 값 복사: 목록의 2개가 모두 이 열에 있습니다.", modShortcuts.MissingCopy(ws.Range("A2"))
    LogShim.AssertEq "ks_miss_zero_clip", list, ClipText()
Cleanup:
    DropAll
    Exit Sub
Fail:
    LogShim.AssertEq "ks_miss_error", "", Err.Description
    Resume Cleanup
End Sub

' @desc 새 흐름의 다섯 차례를 처리기 몸통으로 이어 누른 결과와 넷째 차례 없는 값 0건 변형을 검증함
Public Sub Test_KS_Flow()
    Dim rcv As Worksheet, gv As Worksheet, clip As String, r As Object
    On Error GoTo Fail
    Set rcv = NewSheet("R")
    rcv.Range("A1:A5").Value2 = Application.Transpose(Array("키", "A", "B", "C", "D"))
    rcv.Range("B1:B5").Value2 = Application.Transpose(Array("값", "", "", "", ""))
    Set gv = NewSheet("G")
    gv.Range("A1:A5").Value2 = Application.Transpose(Array("키", "B", "A", "D", "E"))
    gv.Range("B1:B5").Value2 = Application.Transpose(Array("값", 2, 1, 4, 5))

    rcv.Range("A2:A5").Copy
    clip = ClipText()
    Set r = modShortcuts.KeyFilter(gv.Range("A2"), False, False)
    LogShim.AssertEq "ks_flow_include", "B,A,D", Shown(gv, 5)
    LogShim.AssertEq "ks_flow_include_mode", True, (Application.CutCopyMode <> 0)
    LogShim.AssertEq "ks_flow_include_clip", clip, ClipText()
    Set r = modShortcuts.KeyFilter(gv.Range("A2"), False, False, True, True)
    LogShim.AssertEq "ks_flow_order", "A,B,D", Shown(gv, 5)
    LogShim.AssertEq "ks_flow_order_status", "행 순서 맞춤: 3건 찾음(3행), 없는 값 1건", modReport.StatusLine(r)
    LogShim.AssertEq "ks_flow_order_mode", True, (Application.CutCopyMode <> 0)
    LogShim.AssertEq "ks_flow_order_clip", clip, ClipText()
    LogShim.AssertEq "ks_flow_missing_msg", "없는 값 복사: 4개 중 1건", modShortcuts.MissingCopy(gv.Range("A2"))
    LogShim.AssertEq "ks_flow_missing_clip", "C", ClipText()
    Set r = modShortcuts.KeyFilter(rcv.Range("A2"), True, False)
    LogShim.AssertEq "ks_flow_exclude", "A,B,D", Shown(rcv, 5)

    ' 변형: 주는 표에 C도 있어 없는 값이 0건이면 클립보드가 그대로이고, 다섯째의 제외는 걸지 않고 알린다
    Application.CutCopyMode = False
    rcv.AutoFilterMode = False
    gv.AutoFilterMode = False
    gv.Range("A2:A6").Value2 = Application.Transpose(Array("B", "A", "D", "E", "C"))
    gv.Range("B2:B6").Value2 = Application.Transpose(Array(2, 1, 4, 5, 3))
    rcv.Range("A2:A5").Copy
    clip = ClipText()
    Set r = modShortcuts.KeyFilter(gv.Range("A2"), False, False)
    Set r = modShortcuts.KeyFilter(gv.Range("A2"), False, False, True, True)
    LogShim.AssertEq "ks_flow0_order", "A,B,C,D", Shown(gv, 6)
    LogShim.AssertEq "ks_flow0_missing_msg", "없는 값 복사: 목록의 4개가 모두 이 열에 있습니다.", _
        modShortcuts.MissingCopy(gv.Range("A2"))
    LogShim.AssertEq "ks_flow0_mode", True, (Application.CutCopyMode <> 0)
    LogShim.AssertEq "ks_flow0_clip", clip, ClipText()
    Set r = modShortcuts.KeyFilter(rcv.Range("A2"), True, False)
    LogShim.AssertEq "ks_flow0_exclude_msg", NO_ROWS_LEFT, CStr(r("NoApplyMessage"))
    LogShim.AssertEq "ks_flow0_exclude_rows", "A,B,C,D", Shown(rcv, 5)
    LogShim.AssertEq "ks_flow0_exclude_nofilter", False, rcv.AutoFilterMode
Cleanup:
    DropAll
    Exit Sub
Fail:
    LogShim.AssertEq "ks_flow_error", "", Err.Description
    Resume Cleanup
End Sub

' @desc 행 순서 맞춤이 범위와 표, 필터 유무에서 목록 순서로 놓고 필터를 켜지 않으며, 맞는 값이 없거나 수식이면 표와 복사 상태를 그대로 두는지 검증함
Public Sub Test_KS_RowOrder()
    Dim ws As Worksheet, src As Worksheet, lo As ListObject, r As Object, clip As String
    On Error GoTo Fail
    ' 필터 없는 일반 범위: 목록에 없는 행은 원래 순서로 뒤에, 필터는 꺼진 채
    Set ws = NewSheet("")
    ws.Range("A1:A7").Value2 = Application.Transpose(Array("K", "c", "a", "b", "a", "d", "x"))
    ws.Range("B1:B7").Value2 = Application.Transpose(Array("N", 1, 2, 3, 4, 5, 6))
    ClipboardAPI.SetClipboardText "b" & vbLf & "a" & vbLf & "zz"
    Set r = modShortcuts.KeyFilter(ws.Range("A2"), False, False, True, True)
    LogShim.AssertEq "ks_ro_plain_order", "b,a,a,c,d,x", Shown(ws, 7)
    LogShim.AssertEq "ks_ro_plain_rows_follow", "3,2,4,1,5,6", ColText(ws, 2, 7)
    LogShim.AssertEq "ks_ro_plain_status", "행 순서 맞춤: 2건 찾음(3행), 없는 값 1건, 목록에 없는 3행은 뒤에", modReport.StatusLine(r)
    LogShim.AssertEq "ks_ro_plain_filter_off", False, ws.AutoFilterMode
    LogShim.AssertEq "ks_ro_plain_helper_clear", 0, Application.WorksheetFunction.CountA(ws.Columns(3))

    ' 다른 열의 조건이 걸린 표, 키가 겹친 목록: 보이는 행끼리만 자리를 바꾼다
    ws.Range("A2:A7").Value2 = Application.Transpose(Array("c", "a", "b", "a", "d", "b"))
    ws.Range("B2:B7").Value2 = Application.Transpose(Array(1, 2, 3, 4, 5, 6))
    Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("A1:B7"), , xlYes)
    lo.Range.AutoFilter Field:=2, Criteria1:=Array("1", "2", "3", "4", "6"), Operator:=xlFilterValues
    ClipboardAPI.SetClipboardText "b" & vbLf & "a"
    Set r = modShortcuts.KeyFilter(ws.Range("A2"), False, False, True, True)
    LogShim.AssertEq "ks_ro_table_order", "b,b,a,a,c", Shown(ws, 7)
    LogShim.AssertEq "ks_ro_table_hidden_stays", "d", CStr(ws.Range("A6").Value2)
    LogShim.AssertEq "ks_ro_table_status", "행 순서 맞춤: 2건 찾음(4행), 목록에 없는 1행은 뒤에", modReport.StatusLine(r)
    LogShim.AssertEq "ks_ro_table_cols", 2, lo.ListColumns.Count
    LogShim.AssertEq "ks_ro_table_filter_kept", True, lo.AutoFilter.FilterMode

    ' 보이는 행에 맞는 값이 없으면 정렬하지 않고 알린다
    ClipboardAPI.SetClipboardText "d"
    Set r = modShortcuts.KeyFilter(ws.Range("A2"), False, False, True, True)
    LogShim.AssertEq "ks_ro_none_msg", NOT_VISIBLE, CStr(r("NoApplyMessage"))
    LogShim.AssertEq "ks_ro_none_sorted", False, r("Sorted")
    LogShim.AssertEq "ks_ro_none_order", "b,b,a,a,c", Shown(ws, 7)

    ' 다른 행을 읽는 수식: 정렬을 거절하고 표와 복사 상태가 그대로다
    lo.Unlist
    ws.AutoFilterMode = False
    ws.Rows.Hidden = False
    ws.Range("C1").Value2 = "F"
    ws.Range("C2").Value2 = 1
    ws.Range("C3:C7").Formula = "=C2+1"
    Set src = NewSheet("Src")
    src.Range("A1:A2").Value2 = Application.Transpose(Array("a", "c"))
    src.Range("A1:A2").Copy
    clip = ClipText()
    Set r = modShortcuts.KeyFilter(ws.Range("A2"), False, False, True, True)
    LogShim.AssertEq "ks_ro_formula_refused", True, InStr(CStr(r("NoApplyMessage")), "수식") > 0
    LogShim.AssertEq "ks_ro_formula_order", "b,b,a,a,d,c", Shown(ws, 7)
    LogShim.AssertEq "ks_ro_formula_mode", True, (Application.CutCopyMode <> 0)
    LogShim.AssertEq "ks_ro_formula_text", clip, ClipText()
Cleanup:
    DropAll
    Exit Sub
Fail:
    LogShim.AssertEq "ks_ro_error", "", Err.Description
    Resume Cleanup
End Sub

' @desc 필터 없는 범위의 첫 줄에 빈 칸이 있으면 행 순서 맞춤이 행을 옮기지 않고, 머리글 줄에 필터를 켜면 그 줄 아래만 놓는지 검증함
Public Sub Test_KS_RowOrderTitle()
    Dim ws As Worksheet, r As Object
    On Error GoTo Fail
    ' 병합된 제목 줄 아래 머리글: 병합으로 가려진 칸이 빈 칸이다
    Set ws = NewSheet("")
    ws.Range("A1").Value2 = "거래 내역"
    ws.Range("A1:B1").Merge
    ws.Range("A2:A7").Value2 = Application.Transpose(Array("K", "c", "a", "b", "a", "d"))
    ws.Range("B2:B7").Value2 = Application.Transpose(Array("N", 1, 2, 3, 4, 5))
    ClipboardAPI.SetClipboardText "b" & vbLf & "a"
    Set r = modShortcuts.KeyFilter(ws.Range("A3"), False, False, True, True)
    LogShim.AssertEq "ks_title_refused", True, r Is Nothing
    LogShim.AssertEq "ks_title_order", "K,c,a,b,a,d", Shown(ws, 7)
    LogShim.AssertEq "ks_title_filter_off", False, ws.AutoFilterMode

    ' 없는 값 복사는 행을 옮기지 않으므로 그대로 맞춰 본다
    Set r = modShortcuts.KeyFilter(ws.Range("A3"), False, False, True)
    LogShim.AssertEq "ks_title_missing_runs", False, r Is Nothing

    ' 안내대로 머리글 줄에 필터를 켜면 그 줄이 머리글이다
    ws.Range("A2:B2").AutoFilter
    LogShim.AssertEq "ks_title_filter_range", "$A$2:$B$7", ws.AutoFilter.Range.Address
    ClipboardAPI.SetClipboardText "b" & vbLf & "a"
    Set r = modShortcuts.KeyFilter(ws.Range("A3"), False, False, True, True)
    LogShim.AssertEq "ks_title_sorted", "K,b,a,a,c,d", Shown(ws, 7)
    LogShim.AssertEq "ks_title_kept", "거래 내역", CStr(ws.Range("A1").Value2)
Cleanup:
    DropAll
    Exit Sub
Fail:
    LogShim.AssertEq "ks_title_error", "", Err.Description
    Resume Cleanup
End Sub

' @desc 행 순서 맞춤과 창 옵션의 정렬을 되돌리면 숨은 행을 포함한 값/수식/색/숨김이 전과 같고, 표가 바뀐 뒤에는 되돌리지 않는지 검증함
Public Sub Test_KS_RowOrderUndo()
    Dim ws As Worksheet, lo As ListObject, r As Object, s0 As String, sMsg As String, mode As Long
    Const LIST3 As String = "감" & vbLf & "사과" & vbLf & "배"
    On Error GoTo Fail
    For mode = 0 To 2
        ' 0: 표 + 다른 열 조건 + 손으로 숨긴 행, 1: 필터 없는 범위 + 손으로 숨긴 행, 2: 자동 필터 범위
        Set ws = UndoSheet(mode = 0)
        If mode = 0 Then ws.ListObjects(1).Range.AutoFilter Field:=4, Criteria1:="서울"
        If mode = 2 Then ws.Range("A1:E13").AutoFilter Field:=4, Criteria1:="서울"
        If mode < 2 Then ws.Rows(5).Hidden = True
        s0 = Snap(ws)
        ClipboardAPI.SetClipboardText LIST3
        Set r = modShortcuts.KeyFilter(ws.Range("B2"), False, False, True, True)
        LogShim.AssertEq "ks_undo" & mode & "_sorted", True, r("Sorted")
        LogShim.AssertEq "ks_undo" & mode & "_moved", True, (Snap(ws) <> s0)
        LogShim.AssertEq "ks_undo" & mode & "_ok", True, modRowOrder.UndoRowOrderCore(sMsg)
        LogShim.AssertEq "ks_undo" & mode & "_msg", "행 순서 맞춤을 취소했습니다.", sMsg
        LogShim.AssertEq "ks_undo" & mode & "_same", s0, Snap(ws)
        ' 한 번 되돌리면 끝이다
        sMsg = ""
        LogShim.AssertEq "ks_undo" & mode & "_once", False, modRowOrder.UndoRowOrderCore(sMsg)
        LogShim.AssertEq "ks_undo" & mode & "_once_msg", "", sMsg
    Next mode

    ' 순서 맞춤 뒤 값이 바뀌거나 보이는 행이 바뀌면 되돌리지 않는다
    Set ws = UndoSheet(False)
    ClipboardAPI.SetClipboardText LIST3
    Set r = modShortcuts.KeyFilter(ws.Range("B2"), False, False, True, True)
    ws.Range("B2").Value2 = "수박"
    LogShim.AssertEq "ks_undo_edit_refused", False, modRowOrder.UndoRowOrderCore(sMsg)
    LogShim.AssertEq "ks_undo_edit_msg", "행 순서 맞춤 뒤에 표가 바뀌어 되돌리지 않았습니다.", sMsg
    Set ws = UndoSheet(False)
    ClipboardAPI.SetClipboardText LIST3
    Set r = modShortcuts.KeyFilter(ws.Range("B2"), False, False, True, True)
    ws.Rows(3).Hidden = True
    LogShim.AssertEq "ks_undo_hide_refused", False, modRowOrder.UndoRowOrderCore(sMsg)

    ' 창의 순서 정렬 옵션도 같은 되돌리기를 쓴다: 거른 상태로 돌아온다
    Set ws = UndoSheet(True)
    Set lo = ws.ListObjects(1)
    Set r = modFilterRun.RunFilter(lo.ListColumns(2).DataBodyRange, lo.Range, 2, LIST3, False, False, False)
    s0 = Snap(ws)
    Set r = modFilterRun.RunFilter(lo.ListColumns(2).DataBodyRange, lo.Range, 2, LIST3, False, False, False, _
                                   bPasteOrder:=True)
    LogShim.AssertEq "ks_undo_form_sorted", True, r("Sorted")
    LogShim.AssertEq "ks_undo_form_moved", True, (Snap(ws) <> s0)
    LogShim.AssertEq "ks_undo_form_ok", True, modRowOrder.UndoRowOrderCore(sMsg)
    LogShim.AssertEq "ks_undo_form_same", s0, Snap(ws)
Cleanup:
    DropAll
    Exit Sub
Fail:
    LogShim.AssertEq "ks_undo_error", "", "mode " & mode & ": " & Err.Description
    Resume Cleanup
End Sub

' @desc 숨긴 오른쪽 열에서도 정렬과 되돌리기가 되고, 거절된 정렬이 앞의 되돌리기를 남기며, 표가 커지거나 시트가 보호되면 그대로 두는지 검증함
Public Sub Test_KS_RowOrderGuards()
    Dim ws As Worksheet, a As Worksheet, lo As ListObject, r As Object, s0 As String, sMsg As String, mode As Long, tag As String
    Const LIST3 As String = "감" & vbLf & "사과" & vbLf & "배"
    On Error GoTo Fail
    ' 숨긴 오른쪽 열을 보조열로: 0 범위, 1 표(빈 열, 다른 열 조건), 2 표(값이 있는 열 - 열을 끼워 넣는 길)
    For mode = 0 To 2
        tag = "ks_guard_hidden" & mode
        Set ws = UndoSheet(mode > 0)
        If mode = 1 Then ws.ListObjects(1).Range.AutoFilter Field:=4, Criteria1:="서울"
        If mode = 2 Then ws.Range("F1").Value2 = "옆"
        ws.Columns(6).Hidden = True
        s0 = Snap(ws)
        ClipboardAPI.SetClipboardText LIST3
        Set r = modShortcuts.KeyFilter(ws.Range("B2"), False, False, True, True)
        LogShim.AssertEq tag & "_sorted", True, r("Sorted")
        LogShim.AssertEq tag & "_order", IIf(mode = 1, "감,사과,사과,배,배,귤,포도,포도", _
            "감,감,사과,사과,사과,배,배,귤,귤,포도,포도,망고"), Shown(ws, 13, 2)
        LogShim.AssertEq tag & "_right", IIf(mode = 2, 1, 0), Application.WorksheetFunction.CountA(ws.Columns(6))
        LogShim.AssertEq tag & "_still_hidden", True, ws.Columns(6).Hidden
        LogShim.AssertEq tag & "_undo", True, modRowOrder.UndoRowOrderCore(sMsg)
        LogShim.AssertEq tag & "_same", s0, Snap(ws)
    Next mode

    ' 수식으로 거절된 다른 시트의 정렬은 앞 시트의 되돌리기를 지우지 않는다
    Set a = UndoSheet(False)
    s0 = Snap(a)
    ClipboardAPI.SetClipboardText LIST3
    Set r = modShortcuts.KeyFilter(a.Range("B2"), False, False, True, True)
    Set ws = NewSheet("Src")
    ws.Range("A1:A4").Value2 = Application.Transpose(Array("K", "배", "사과", "감"))
    ws.Range("B1:B2").Value2 = Application.Transpose(Array("F", 1))
    ws.Range("B3:B4").Formula = "=B2+1"
    Set r = modShortcuts.KeyFilter(ws.Range("A2"), False, False, True, True)
    LogShim.AssertEq "ks_guard_refused", True, InStr(CStr(r("NoApplyMessage")), "수식") > 0
    LogShim.AssertEq "ks_guard_refused_keeps_undo", True, modRowOrder.UndoRowOrderCore(sMsg)
    LogShim.AssertEq "ks_guard_refused_undo_same", s0, Snap(a)

    ' 순서 맞춤 뒤 표에 행을 더하면 되돌리지 않고 표 크기도 그대로다
    Set ws = UndoSheet(True)
    Set lo = ws.ListObjects(1)
    ClipboardAPI.SetClipboardText LIST3
    Set r = modShortcuts.KeyFilter(ws.Range("B2"), False, False, True, True)
    lo.ListRows.Add
    LogShim.AssertEq "ks_guard_grow_refused", False, modRowOrder.UndoRowOrderCore(sMsg)
    LogShim.AssertEq "ks_guard_grow_msg", "행 순서 맞춤 뒤에 표가 바뀌어 되돌리지 않았습니다.", sMsg
    LogShim.AssertEq "ks_guard_grow_size", "$A$1:$E$14", lo.Range.Address

    ' 보호된 시트(필터 허용): 결과내는 엑셀의 보호 오류로, 순서 맞춤은 정렬 거절로 끝나고 표는 그대로다(전에는 보이는 행이 없다고 했다)
    Set ws = KeySheet()
    ws.Range("A1:B7").AutoFilter Field:=2, Criteria1:="<>3"
    ws.Protect AllowFiltering:=True
    ClipboardAPI.SetClipboardText "b" & vbLf & "a"
    Set r = modShortcuts.KeyFilter(ws.Range("A2"), False, True)
    LogShim.AssertEq "ks_guard_prot_stack_ok", False, r("Ok")
    LogShim.AssertEq "ks_guard_prot_stack_msg", True, InStr(CStr(r("ErrMsg")), "보호") > 0
    ' Excel이 낸 오류는 번호를 남긴다(스스로 올린 오류만 설명만 보인다)
    LogShim.AssertEq "ks_guard_prot_stack_num", 1, InStr(CStr(r("ErrMsg")), "오류 1004: ")
    LogShim.AssertEq "ks_guard_prot_stack_rows", "a,b,b,1000,d", Shown(ws, 7)
    Set r = modShortcuts.KeyFilter(ws.Range("A2"), False, False, True, True)
    LogShim.AssertEq "ks_guard_prot_order_sorted", False, r("Sorted")
    LogShim.AssertEq "ks_guard_prot_order_msg", True, InStr(CStr(r("NoApplyMessage")), "보호") > 0
    LogShim.AssertEq "ks_guard_prot_order_rows", "a,b,b,1000,d", Shown(ws, 7)
Cleanup:
    On Error Resume Next
    ThisWorkbook.Worksheets(SHEET_NAME).Unprotect
    On Error GoTo 0
    DropAll
    Exit Sub
Fail:
    LogShim.AssertEq "ks_guard_error", "", tag & ": " & Err.Description
    Resume Cleanup
End Sub

' 클립보드 읽기 실패는 헤드리스로 일으키지 못해 읽었는지(bRead)를 직접 넘긴다
' @desc 원래 텍스트를 읽지 못했어도 원본을 다시 복사해 복사 모드를 되살리고, 읽지 못한 텍스트로 덮어쓰지 않는지 검증함
Public Sub Test_KS_RestoreUnread()
    Dim src As Worksheet
    On Error GoTo Fail
    Set src = NewSheet("Src")
    src.Range("A1:A2").Value2 = Application.Transpose(Array("p", "q"))
    src.Range("A1:A2").Copy
    Application.CutCopyMode = False
    modCopySource.RestoreCopy src.Range("A1:A2"), xlCopy, "", False
    LogShim.AssertEq "ks_unread_mode", True, (Application.CutCopyMode <> 0)
    LogShim.AssertEq "ks_unread_text", "p" & vbCrLf & "q" & vbCrLf, ClipText()
    ' 원본을 모르고 원래 텍스트도 읽지 못했으면 클립보드를 그대로 둔다
    Application.CutCopyMode = False
    ClipboardAPI.SetClipboardText "keep"
    modCopySource.RestoreCopy Nothing, xlCopy, "", False
    LogShim.AssertEq "ks_unread_nosrc", "keep", ClipText()
Cleanup:
    DropAll
    Exit Sub
Fail:
    LogShim.AssertEq "ks_unread_error", "", Err.Description
    Resume Cleanup
End Sub

' 행 2..7: K a b c b 1000(#,##0) d, N 1..6. 필터 없는 일반 범위
Private Function KeySheet() As Worksheet
    Dim ws As Worksheet
    Set ws = NewSheet("")
    ws.Range("A1:A7").Value2 = Application.Transpose(Array("K", "a", "b", "c", "b", 1000, "d"))
    ws.Range("A6").NumberFormat = "#,##0"
    ws.Range("B1:B7").Value2 = Application.Transpose(Array("N", 1, 2, 3, 4, 5, 6))
    Set KeySheet = ws
End Function

' 순서 맞춤 되돌리기 실측(stack_probe_findings)의 표: id, 품목, 수량, 지역, 같은 행 수식, 칠한 칸
Private Function UndoSheet(ByVal bTable As Boolean) As Worksheet
    Dim ws As Worksheet, v As Variant, i As Long
    Set ws = NewSheet("")
    ws.Range("A1:E1").Value2 = Array("id", "품목", "수량", "지역", "두배")
    v = Array( _
        Array(1, "사과", 150, "부산"), Array(2, "사과", 200, "서울"), Array(3, "배", 50, "서울"), Array(4, "배", 150, "서울"), _
        Array(5, "감", 300, "부산"), Array(6, "감", 120, "서울"), Array(7, "귤", 200, "서울"), Array(8, "귤", 90, "부산"), _
        Array(9, "포도", 150, "서울"), Array(10, "포도", 70, "서울"), Array(11, "사과", 80, "서울"), Array(12, "망고", 500, "부산"))
    For i = 0 To 11
        ws.Range("A" & i + 2 & ":D" & i + 2).Value2 = v(i)
    Next i
    ws.Range("E2:E13").Formula = "=C2*2"
    ws.Range("B2,B4,B6,B8,B12").Interior.Color = vbYellow
    If bTable Then ws.ListObjects.Add(xlSrcRange, ws.Range("A1:E13"), , xlYes).TableStyle = ""
    Set UndoSheet = ws
End Function

' 모든 행(숨은 행 포함)의 값, 수식, 칠한 색, 숨김
Private Function Snap(ByVal ws As Worksheet) As String
    Dim r As Long, c As Long, s As String
    For r = 2 To 13
        For c = 1 To 5
            s = s & ws.Cells(r, c).Formula & "~" & ws.Cells(r, c).Value2 & "|"
        Next c
        s = s & ws.Cells(r, 2).Interior.Color & "|" & ws.Rows(r).Hidden & vbLf
    Next r
    Snap = s
End Function

' 키 여섯 문장의 몸통: 0~3 거르기(제외는 홀수, 결과내는 2와 3), 4 행 순서 맞춤, 5 없는 값 복사. 알림 문장과 보이는 값
Private Function RunBody(ByVal b As Long, ByVal ws As Worksheet) As String
    Dim r As Object
    Select Case b
    Case 0 To 3: Set r = modShortcuts.KeyFilter(ws.Range("A2"), (b Mod 2 = 1), (b >= 2))
    Case 4: Set r = modShortcuts.KeyFilter(ws.Range("A2"), False, False, True, True)
    Case 5: RunBody = modShortcuts.MissingCopy(ws.Range("A2"))
    End Select
    If Not r Is Nothing Then RunBody = r("Ok") & r("NoApplyMessage") & modReport.StatusLine(r)
    RunBody = RunBody & "|" & Shown(ws, 7) & "|" & ws.AutoFilterMode
End Function

' col열(기본 첫 열)의 2행부터 lastRow까지 보이는 값
Private Function Shown(ByVal ws As Worksheet, ByVal lastRow As Long, Optional ByVal col As Long = 1) As String
    Dim i As Long, s As String
    For i = 2 To lastRow
        If Not ws.Rows(i).Hidden Then s = s & IIf(Len(s) > 0, ",", "") & CStr(ws.Cells(i, col).Value2)
    Next i
    Shown = s
End Function

' 둘째 열의 값(숨은 행 포함)
Private Function ColText(ByVal ws As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long) As String
    Dim i As Long, s As String
    For i = firstRow To lastRow
        s = s & IIf(i > firstRow, ",", "") & CStr(ws.Cells(i, 2).Value2)
    Next i
    ColText = s
End Function

' 복사 중이면 텍스트가 있어야 한다 - 제품과 같은 읽기(형식이 없으면 잠깐 다시 읽는다)
Private Function ClipText() As String
    Dim s As String
    If ClipboardAPI.TryGetClipboardText(s, Application.CutCopyMode <> 0) Then ClipText = s
End Function

Private Function NewSheet(ByVal suffix As String) As Worksheet
    DropSheet suffix
    modCache.ClearCache
    Set NewSheet = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    NewSheet.Name = SHEET_NAME & suffix
End Function

Private Sub DropSheet(ByVal suffix As String)
    Dim prev As Boolean
    prev = Application.DisplayAlerts
    Application.DisplayAlerts = False
    On Error Resume Next
    ThisWorkbook.Worksheets(SHEET_NAME & suffix).Delete
    On Error GoTo 0
    Application.DisplayAlerts = prev
End Sub

Private Sub DropAll()
    Application.CutCopyMode = False
    DropSheet ""
    DropSheet "Src"
    DropSheet "R"
    DropSheet "G"
    modReport.ClearStatusBar
End Sub
