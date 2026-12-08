Attribute VB_Name = "Test_ContextMenu"
' SPDX-License-Identifier: MIT
' Copyright (c) 2026 JM - see LICENSE
' @desc 우클릭 메뉴 네 줄과 켬/끔, 단축키 표, 단축키 바꾸기의 계약 테스트 담당
' @depends modUnivFilter, modShortcuts, modReport, modCache, ClipboardAPI, Utilities, LogShim, frmKeys, frmFilter01
Option Explicit

Private Const MENU_TAG As String = "UniversalFilterContext"

' @desc 메뉴를 거듭 붙여도 메뉴마다 맨 위에 설계 글자의 네 줄만 남고 제거하면 없어지는지 검증함
Public Sub Test_CM_SetupIdempotent()
    Dim captions As Variant, procs As Variant, faces As Variant, i As Long, c As CommandBarControl
    captions = Array("행 거르기...", "행 순서 맞추기", "열 맞추기", "없는 값 복사")
    faces = Array(25, 210, 297, 19)
    procs = Array("modUnivFilter.CallFilterFromMenu", "modShortcuts.UnivFilter_RowOrderHandler", _
                  "modColAlign.ColAlign", "modShortcuts.UnivFilter_MissingCopyHandler")
    modUnivFilter.SetupContextMenu
    modUnivFilter.SetupContextMenu
    LogShim.AssertEq "cm_cell_once", 4, CountTagged("Cell")
    LogShim.AssertEq "cm_list_once", 4, CountTagged("List Range Popup")
    For i = 0 To 3
        Set c = Application.CommandBars("Cell").Controls(i + 1)
        LogShim.AssertEq "cm_cell_tag" & i, MENU_TAG, c.tag
        LogShim.AssertEq "cm_cell_caption" & i, captions(i), c.Caption
        LogShim.AssertEq "cm_cell_face" & i, faces(i), c.FaceId
        LogShim.AssertEq "cm_cell_action" & i, procs(i), Mid$(c.OnAction, InStrRev(c.OnAction, "!") + 1)
    Next i

    modUnivFilter.RemoveContextMenu
    LogShim.AssertEq "cm_cell_removed", 0, CountTagged("Cell")
    LogShim.AssertEq "cm_list_removed", 0, CountTagged("List Range Popup")

    modUnivFilter.SetupContextMenu ' 실행 중인 Excel의 메뉴 원상복구
End Sub

' @desc 설정 창의 메뉴 보이기 스위치로 끄면 두 메뉴에서 줄이 떨어지고 다시 켜면 붙는지 검증함
Public Sub Test_CM_MenuToggle()
    Dim prior As String, frm As frmFilter01, box As MSForms.Label
    prior = GetSetting("UnivFilter", "Options", "ContextMenu", "none")
    On Error GoTo Fail
    modUnivFilter.ContextMenuOn = True
    Set frm = New frmFilter01
    Set box = frm.Controls("fraOptions").Controls("lblMenuSwitch")
    LogShim.AssertEq "cm_toggle_ui_on", ChrW(&H2714), box.Caption
    frm.ToggleContextMenu
    LogShim.AssertEq "cm_toggle_ui_off", "", box.Caption
    LogShim.AssertEq "cm_toggle_saved_off", False, modUnivFilter.ContextMenuOn
    LogShim.AssertEq "cm_toggle_off_cell", 0, CountTagged("Cell")
    LogShim.AssertEq "cm_toggle_off_list", 0, CountTagged("List Range Popup")
    modUnivFilter.SetupContextMenu ' 통합 문서 활성화가 다시 부르는 경로
    LogShim.AssertEq "cm_toggle_off_stays", 0, CountTagged("Cell")
    modUnivFilter.ContextMenuOn = True
    LogShim.AssertEq "cm_toggle_on_cell", 4, CountTagged("Cell")
    LogShim.AssertEq "cm_toggle_on_list", 4, CountTagged("List Range Popup")
Cleanup:
    On Error Resume Next ' 저장값이 없었으면 지운다
    If Not frm Is Nothing Then Unload frm
    If prior = "none" Then DeleteSetting "UnivFilter", "Options", "ContextMenu" Else SaveSetting "UnivFilter", "Options", "ContextMenu", prior
    modUnivFilter.SetupContextMenu
    Exit Sub
Fail:
    LogShim.AssertEq "cm_toggle_error", "", Err.Description
    Resume Cleanup
End Sub

' @desc 메뉴/단축키에 거는 매크로 참조가 이 통합 문서의 프로시저로 실행되는지 검증함
Public Sub Test_CM_MacroRefRuns()
    modUnivFilter.SetupContextMenu
    ' Excel은 통합 문서 한정 OnAction을 전체 경로로 바꿔 저장한다(실측) - 이 파일로 고정됨
    LogShim.AssertEq "cm_onaction_ref", "'" & ThisWorkbook.FullName & "'!modUnivFilter.CallFilterFromMenu", _
        Application.CommandBars("Cell").Controls(1).OnAction

    ' 같은 형식의 참조를 Application.Run으로 실제 해석시킨다(부작용 없는 프로시저)
    Application.StatusBar = "cm_ref_probe"
    Application.Run Utilities.MacroRef("modReport.ClearStatusBar")
    LogShim.AssertEq "cm_ref_runs", False, (CStr(Application.StatusBar) = "cm_ref_probe")
End Sub

' @desc 메뉴의 행 순서 맞춤과 없는 값 복사 줄이 실제로 불려 표와 클립보드를 바꾸는지 검증함
Public Sub Test_CM_MenuActionsRun()
    Dim ws As Worksheet, prev As Boolean
    modUnivFilter.SetupContextMenu
    modCache.ClearCache
    Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    On Error GoTo Fail
    ws.Range("A1:A6").Value2 = Application.Transpose(Array("K", "c", "a", "b", "a", "d"))
    ws.Activate
    ws.Range("A2").Select
    ClipboardAPI.SetClipboardText "b" & vbLf & "a" & vbLf & "zz"
    Application.Run Application.CommandBars("Cell").Controls(2).OnAction
    ' 엑셀의 실행 취소 목록(실행 취소 단추의 펼침 목록)에 순서 맞춤 취소가 올라 있어야 Ctrl+Z가 닿는다
    LogShim.AssertEq "cm_run_order_undo", "행 순서 맞춤 취소", UndoTop()
    LogShim.AssertEq "cm_run_order", "b,a,a,c,d", ColumnText(ws)
    Application.Run Application.CommandBars("Cell").Controls(4).OnAction
    LogShim.AssertEq "cm_run_missing", "zz", ClipboardAPI.GetClipboardText()
Cleanup:
    modReport.ClearStatusBar
    prev = Application.DisplayAlerts
    Application.DisplayAlerts = False
    ws.Delete
    Application.DisplayAlerts = prev
    Exit Sub
Fail:
    LogShim.AssertEq "cm_run_error", "", Err.Description
    Resume Cleanup
End Sub

' @desc 기본 단축키 표가 열 키를 모두 담고 각 매크로가 이 통합 문서에 있는지 검증함
Public Sub Test_CM_KeyBindings()
    Dim b As Variant, keys As String, n As Long
    For Each b In modShortcuts.DefaultBindings
        keys = keys & b(0) & "=" & b(1) & " "
        ' 인자를 하나 더 주면 있는 매크로는 실행하지 않고 450, 없는 매크로는 1004다(실측) - 키 입력은 헤드리스로 누르지 못한다
        On Error Resume Next
        Application.Run Utilities.MacroRef(CStr(b(1))), 1
        n = Err.Number
        On Error GoTo 0
        LogShim.AssertEq "cm_key_macro_" & b(0), 450, n
    Next b
    LogShim.AssertEq "cm_key_set", "^+Q=modShortcuts.UnivFilter_QuickHandler ^+W=modShortcuts.UnivFilter_ExcludeHandler " & _
        "^%q=modShortcuts.UnivFilter_StackHandler ^%w=modShortcuts.UnivFilter_StackExcludeHandler " & _
        "^+A=modShortcuts.UnivFilter_RowOrderHandler ^+E=modShortcuts.UnivFilter_MissingCopyHandler " & _
        "^+U=modShortcuts.UnivFilter_UIHandler ^+C=modCompactCopy.CompactCopy ^+V=modVisiblePaste.VisiblePaste " & _
        "^+H=modColAlign.ColAlign ", keys
End Sub

' @desc 바꾼 키와 끈 키가 저장되어 표를 덮고, 겹치는 키는 거절되고, 기본값이면 저장값이 지워지는지 검증함
Public Sub Test_CM_KeyOverride()
    Const Q As String = "modShortcuts.UnivFilter_QuickHandler"
    Const W As String = "modShortcuts.UnivFilter_ExcludeHandler"
    Dim priorQ As String, priorW As String
    ' 저장값이 없으면 표식이 돌아온다 - 끈 키(빈 문자열)와 가른다
    priorQ = GetSetting("UnivFilter", "Keys", Q, "none")
    priorW = GetSetting("UnivFilter", "Keys", W, "none")
    On Error GoTo Fail
    modShortcuts.SetKey Q, "^+Q"
    modShortcuts.SetKey W, "^+W"

    LogShim.AssertEq "cm_ko_set", "", modShortcuts.SetKey(Q, "^{F9}")
    LogShim.AssertEq "cm_ko_table", "^{F9}", modShortcuts.KeyBindings()(0)(0)
    LogShim.AssertEq "cm_ko_default_kept", "^+Q", modShortcuts.DefaultBindings()(0)(0)
    LogShim.AssertEq "cm_ko_dup", "이미 '행 거르기 (포함, 새검색)'에 쓰는 키입니다: Ctrl+F9", modShortcuts.SetKey(W, "^{F9}")
    LogShim.AssertEq "cm_ko_dup_kept", "^+W", modShortcuts.KeyBindings()(1)(0)
    LogShim.AssertEq "cm_ko_off", "", modShortcuts.SetKey(W, "")
    LogShim.AssertEq "cm_ko_off_table", "", modShortcuts.KeyBindings()(1)(0)
    LogShim.AssertEq "cm_ko_off_stored", "", GetSetting("UnivFilter", "Keys", W, "none")
    ' 끈 키는 겹침으로 치지 않는다
    LogShim.AssertEq "cm_ko_off_twice", "", modShortcuts.SetKey(Q, "")
    LogShim.AssertEq "cm_ko_back", "", modShortcuts.SetKey(Q, "^+Q")
    LogShim.AssertEq "cm_ko_back_cleared", "none", GetSetting("UnivFilter", "Keys", Q, "none")
    ' 끈 키와 틀린 저장값이 있어도 걸고 풀기가 오류 없이 끝난다
    SaveSetting "UnivFilter", "Keys", Q, "{없는키}"
    modShortcuts.BindKeys True
    modShortcuts.BindKeys False

    LogShim.AssertEq "cm_ko_code_csq", "^+Q", modShortcuts.KeyFromCode(vbKeyQ, 3)
    LogShim.AssertEq "cm_ko_code_casw", "^%+W", modShortcuts.KeyFromCode(vbKeyW, 7)
    LogShim.AssertEq "cm_ko_code_cq", "^q", modShortcuts.KeyFromCode(vbKeyQ, 2)
    LogShim.AssertEq "cm_ko_code_a1", "%1", modShortcuts.KeyFromCode(vbKey1, 4)
    LogShim.AssertEq "cm_ko_code_f12", "^+{F12}", modShortcuts.KeyFromCode(vbKeyF12, 3)
    LogShim.AssertEq "cm_ko_code_plain", "", modShortcuts.KeyFromCode(vbKeyQ, 1)
    LogShim.AssertEq "cm_ko_code_modifier", "", modShortcuts.KeyFromCode(vbKeyControl, 2)
    LogShim.AssertEq "cm_ko_code_other", "", modShortcuts.KeyFromCode(vbKeyHome, 2)
    LogShim.AssertEq "cm_ko_label", "Ctrl+Alt+Shift+Q", modShortcuts.KeyLabel("^%+Q")
    LogShim.AssertEq "cm_ko_label_lower", "Ctrl+Q", modShortcuts.KeyLabel("^q")
    LogShim.AssertEq "cm_ko_label_f", "Ctrl+Shift+F12", modShortcuts.KeyLabel("^+{F12}")
    LogShim.AssertEq "cm_ko_label_off", "(끔)", modShortcuts.KeyLabel("")
Cleanup:
    RestoreKey Q, priorQ
    RestoreKey W, priorW
    modShortcuts.BindKeys True
    Exit Sub
Fail:
    LogShim.AssertEq "cm_ko_error", "", Err.Description
    Resume Cleanup
End Sub

' @desc 단축키 바꾸기 창이 기능 열 줄과 지금 키를 보이고 닫으면 키를 다시 거는지 검증함
Public Sub Test_CM_KeysForm()
    Dim frm As frmKeys, lst As Object
    Set frm = New frmKeys
    On Error GoTo Fail
    Set lst = frm.Controls("lstKeys")
    LogShim.AssertEq "cm_kf_rows", 10, lst.ListCount
    LogShim.AssertEq "cm_kf_name", "행 거르기 (포함, 새검색)", lst.List(0, 0)
    LogShim.AssertEq "cm_kf_key", modShortcuts.KeyLabel(modShortcuts.KeyBindings()(0)(0)), lst.List(0, 1)
    LogShim.AssertEq "cm_kf_selected", 0, lst.ListIndex
    LogShim.AssertEq "cm_kf_size", "240x136", lst.Width & "x" & lst.Height ' IntegralHeight를 글꼴 뒤에 끄면 72pt로 되돌아간다
Cleanup:
    Unload frm
    Exit Sub
Fail:
    LogShim.AssertEq "cm_kf_error", "", Err.Description
    Resume Cleanup
End Sub

Private Sub RestoreKey(ByVal sMacro As String, ByVal sPrior As String)
    On Error Resume Next ' 저장값이 없으면 DeleteSetting이 오류다
    If sPrior = "none" Then
        DeleteSetting "UnivFilter", "Keys", sMacro
    Else
        SaveSetting "UnivFilter", "Keys", sMacro, sPrior
    End If
End Sub

' @desc 거르기 키 넷의 처리기를 매크로로 불러 저마다 포함/제외와 새검색/결과내대로 거르는지 검증함
Public Sub Test_CM_FilterHandlersRun()
    Dim ws As Worksheet, prev As Boolean, procs As Variant, expected As Variant, i As Long
    procs = Array("UnivFilter_QuickHandler", "UnivFilter_ExcludeHandler", "UnivFilter_StackHandler", "UnivFilter_StackExcludeHandler")
    ' 둘째 열 조건(y)이 걸린 채로 누른다: 새검색은 그 조건을 풀고, 결과내는 그 안에서 거른다
    expected = Array("b,b,d", "e,c", "b,d", "e")
    modCache.ClearCache
    Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    On Error GoTo Fail
    ws.Range("A1:A6").Value2 = Application.Transpose(Array("K", "b", "b", "d", "e", "c"))
    ws.Range("B1:B6").Value2 = Application.Transpose(Array("G", "x", "y", "y", "y", "x"))
    ws.Activate
    ws.Range("A2").Select
    For i = 0 To 3
        If ws.FilterMode Then ws.ShowAllData
        ws.Range("A1:B6").AutoFilter Field:=2, Criteria1:="y"
        ClipboardAPI.SetClipboardText "b" & vbLf & "d"
        Application.Run Utilities.MacroRef("modShortcuts." & procs(i))
        LogShim.AssertEq "cm_handler_" & procs(i), expected(i), VisibleText(ws)
    Next i
Cleanup:
    modReport.ClearStatusBar
    prev = Application.DisplayAlerts
    Application.DisplayAlerts = False
    ws.Delete
    Application.DisplayAlerts = prev
    Exit Sub
Fail:
    LogShim.AssertEq "cm_handler_error", "", Err.Description
    Resume Cleanup
End Sub

Private Function VisibleText(ByVal ws As Worksheet) As String
    Dim i As Long, s As String
    For i = 2 To 6
        If Not ws.Rows(i).Hidden Then s = s & IIf(Len(s) > 0, ",", "") & CStr(ws.Cells(i, 1).Value2)
    Next i
    VisibleText = s
End Function

' 실행 취소 단추(ID 128)의 펼침 목록 맨 위 항목, 없으면 빈 문자열
Private Function UndoTop() As String
    Dim c As Object
    Set c = Application.CommandBars.FindControl(ID:=128)
    On Error Resume Next   ' 목록이 비면 ListCount부터 오류다(실측)
    If c.ListCount > 0 Then UndoTop = c.List(1)
End Function

Private Function ColumnText(ByVal ws As Worksheet) As String
    Dim i As Long, s As String
    For i = 2 To 6
        s = s & IIf(i > 2, ",", "") & CStr(ws.Cells(i, 1).Value2)
    Next i
    ColumnText = s
End Function

Private Function CountTagged(ByVal menuName As String) As Long
    Dim ctrl As CommandBarControl
    For Each ctrl In Application.CommandBars(menuName).Controls
        If ctrl.tag = MENU_TAG Then CountTagged = CountTagged + 1
    Next ctrl
End Function
