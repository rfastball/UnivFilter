Attribute VB_Name = "Test_ContextMenu"
' SPDX-License-Identifier: MIT
' Copyright (c) 2026 JM - see LICENSE
' @desc 우클릭 메뉴 반복 추가의 중복 없음 계약 테스트 담당
' @depends modUnivFilter, LogShim
Option Explicit

Private Const MENU_TAG As String = "UniversalFilterContext"

' @desc 메뉴를 거듭 붙여도 메뉴마다 맨 위에 하나만 남고 제거하면 없어지는지 검증함
Public Sub Test_CM_SetupIdempotent()
    modUnivFilter.SetupContextMenu
    modUnivFilter.SetupContextMenu
    LogShim.AssertEq "cm_cell_once", 1, CountTagged("Cell")
    LogShim.AssertEq "cm_list_once", 1, CountTagged("List Range Popup")
    LogShim.AssertEq "cm_cell_first", MENU_TAG, Application.CommandBars("Cell").Controls(1).tag

    modUnivFilter.RemoveContextMenu
    LogShim.AssertEq "cm_cell_removed", 0, CountTagged("Cell")
    LogShim.AssertEq "cm_list_removed", 0, CountTagged("List Range Popup")

    modUnivFilter.SetupContextMenu ' 실행 중인 Excel의 메뉴 원상복구
End Sub

Private Function CountTagged(ByVal menuName As String) As Long
    Dim ctrl As CommandBarControl
    For Each ctrl In Application.CommandBars(menuName).Controls
        If ctrl.tag = MENU_TAG Then CountTagged = CountTagged + 1
    Next ctrl
End Function
