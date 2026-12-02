Attribute VB_Name = "Utilities"
' SPDX-License-Identifier: MIT
' Copyright (c) 2026 JM - see LICENSE
' @desc 앱 속성 일시 토글과 매크로 참조 조립 담당
Option Explicit

' 필터 파이프라인에 필요한 3속성만 저장-복원한다.
' 구판은 PrintCommunication + 전 시트 DisplayPageBreaks까지 토글해 왕복 47.7ms를
' 매 실행 지불했다(ProbeFixedOverheads 실측). 이 엔진은 읽기 + AutoFilter 적용만
' 하므로 나머지 속성은 무관하고, DisplayStatusBar 끄기는 상태바 리포트 UX와 상충.
Private originalCalcMode As XlCalculation
Private originalScreenUpdating As Boolean
Private originalEnableEvents As Boolean
Private isOptimized As Boolean

' @desc "모듈.프로시저" 받아 이 통합 문서로 한정한 매크로 참조 반환
' OnKey/OnAction/OnTime 문자열용: 다른 열린 통합 문서의 동명 매크로와 섞이지 않는다.
Public Function MacroRef(ByVal sModuleProc As String) As String
    MacroRef = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!" & sModuleProc
End Function

' @desc 화면갱신/이벤트/계산 3속성을 일시 최적화하거나 원상 복원함
Public Sub OptimizedMode(ByVal enable As Boolean)
    ' 이미 같은 상태면 중복 실행 방지
    If isOptimized = enable Then Exit Sub

    If enable Then
        originalCalcMode = Application.Calculation
        originalScreenUpdating = Application.ScreenUpdating
        originalEnableEvents = Application.EnableEvents

        ' 설정 변경 도중 중단되어도 이미 저장한 원래 값으로 복원한다.
        isOptimized = True
        Application.Calculation = xlCalculationManual
        Application.ScreenUpdating = False
        Application.EnableEvents = False
    Else
        Application.Calculation = originalCalcMode
        Application.ScreenUpdating = originalScreenUpdating
        Application.EnableEvents = originalEnableEvents
    End If

    isOptimized = enable
End Sub
