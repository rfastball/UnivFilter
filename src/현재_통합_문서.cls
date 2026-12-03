VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "현재_통합_문서"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
' SPDX-License-Identifier: MIT
' Copyright (c) 2026 JM - see LICENSE
' ==========================================================
' [ThisWorkbook] UnivFilter 전역 감시 및 설정
' ==========================================================
' @desc 워크북 단축키/메뉴 바인딩 담당
' @depends modCache, modReport, modUnivFilter, Utilities
Option Explicit

' 캐시 무효화는 이벤트가 아니라 지문 관측이 담당한다(modCache). 앱 이벤트는 우클릭 메뉴 복구에만 쓴다.

' 열린 통합 문서를 모두 닫으면 Excel이 VBA로 붙인 우클릭 메뉴를 지운다(실측) - 통합 문서가 활성화될 때마다 다시 붙인다
Private WithEvents AppEvents As Application

Private Sub Workbook_Open()
    ' 단축키 바인딩
    Application.OnKey "^+Q", Utilities.MacroRef("modShortcuts.UnivFilter_QuickHandler")
    Application.OnKey "^+U", Utilities.MacroRef("modShortcuts.UnivFilter_UIHandler")
    Application.OnKey "^+C", Utilities.MacroRef("modCompactCopy.CompactCopy")
    Application.OnKey "^+V", Utilities.MacroRef("modVisiblePaste.VisiblePaste")
    Application.OnKey "^+H", Utilities.MacroRef("modColAlign.ColAlign")

    SetupContextMenu
    Set AppEvents = Application
End Sub

Private Sub AppEvents_WorkbookActivate(ByVal Wb As Workbook)
    On Error Resume Next ' 메뉴는 보조 수단 - 실패해도 사용자 작업을 막지 않는다
    SetupContextMenu
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    ' 1. 단축키 및 메뉴 해제
    Set AppEvents = Nothing
    Application.OnKey "^+Q"
    Application.OnKey "^+U"
    Application.OnKey "^+C"
    Application.OnKey "^+V"
    Application.OnKey "^+H"
    RemoveContextMenu
    modReport.ClearStatusBar ' 예약된 상태바 소거가 남으면 닫은 뒤 Excel이 이 통합 문서를 다시 연다

    ' 2. 메모리 정리
    modCache.ClearCache ' 종료 시 전체 청소
End Sub

Private Sub Workbook_AddinInstall()
    SetupContextMenu
End Sub

Private Sub Workbook_AddinUninstall()
    RemoveContextMenu
End Sub
