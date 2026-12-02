Attribute VB_Name = "Test_ContextMenu"
' SPDX-License-Identifier: MIT
' Copyright (c) 2026 JM - see LICENSE
' @desc 우클릭 메뉴 반복 추가의 중복 없음 계약 테스트 담당
' @depends modUnivFilter, Utilities, LogShim
Option Explicit

Private Const MENU_TAG As String = "UniversalFilterContext"

' @desc 메뉴를 거듭 붙여도 메뉴마다 맨 위에 단추 둘만 남고 제거하면 없어지는지 검증함
Public Sub Test_CM_SetupIdempotent()
    modUnivFilter.SetupContextMenu
    modUnivFilter.SetupContextMenu
    LogShim.AssertEq "cm_cell_once", 2, CountTagged("Cell")
    LogShim.AssertEq "cm_list_once", 2, CountTagged("List Range Popup")
    LogShim.AssertEq "cm_cell_first", MENU_TAG, Application.CommandBars("Cell").Controls(1).tag
    LogShim.AssertEq "cm_cell_second", "modColAlign.ColAlign", _
        Mid$(Application.CommandBars("Cell").Controls(2).OnAction, InStrRev(Application.CommandBars("Cell").Controls(2).OnAction, "!") + 1)

    modUnivFilter.RemoveContextMenu
    LogShim.AssertEq "cm_cell_removed", 0, CountTagged("Cell")
    LogShim.AssertEq "cm_list_removed", 0, CountTagged("List Range Popup")

    modUnivFilter.SetupContextMenu ' 실행 중인 Excel의 메뉴 원상복구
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

Private Function CountTagged(ByVal menuName As String) As Long
    Dim ctrl As CommandBarControl
    For Each ctrl In Application.CommandBars(menuName).Controls
        If ctrl.tag = MENU_TAG Then CountTagged = CountTagged + 1
    Next ctrl
End Function
