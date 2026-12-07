Attribute VB_Name = "Utilities"
' SPDX-License-Identifier: MIT
' Copyright (c) 2026 JM - see LICENSE
' @desc 앱 속성 일시 토글과 매크로 참조 조립 담당
Option Explicit

' 필터 파이프라인에 필요한 3속성만 저장-복원한다.
' 구판은 PrintCommunication + 전 시트 DisplayPageBreaks까지 토글해 왕복 47.7ms를
' 매 실행 지불했다(docs/tasks/2026-07-10_text_bypass_plan.md 실측). 이 엔진은 읽기 + AutoFilter 적용만
' 하므로 나머지 속성은 무관하고, DisplayStatusBar 끄기는 상태바 리포트 UX와 상충.
Private originalCalcMode As XlCalculation
Private originalScreenUpdating As Boolean
Private originalEnableEvents As Boolean
Private isOptimized As Boolean

' OnKey/OnAction/OnTime 문자열용: 다른 열린 통합 문서의 동명 매크로와 섞이지 않는다.
' @desc "모듈.프로시저" 받아 이 통합 문서로 한정한 매크로 참조 반환
Public Function MacroRef(ByVal sModuleProc As String) As String
    MacroRef = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!" & sModuleProc
End Function

' 열 맞춤은 본문에 수식이 하나라도 있으면 옮기지 않는다(modColAlign). 목록 순서 정렬은 보호된 시트와
' 기준 수식과 다른 칸에만 이 판정을 쓴다(modRowOrder.SortSafeFormulas)
' @desc 범위 받아 수식이 든 칸이 하나라도 있는지 반환, 범위가 없으면 False 반환
Public Function AnyFormula(ByVal rng As Range) As Boolean
    Dim v As Variant, f As Range
    If rng Is Nothing Then Exit Function
    ' SpecialCells는 10만 행 x 20열에서 14ms(HasFormula는 0.9초)이고 필터로 숨은 행도 본다(실측).
    ' 한 칸이면 시트 전체로 넓어지고 보호된 시트에서는 수식이 있어도 1004라 그 둘은 HasFormula로 본다.
    If rng.Cells.CountLarge > 1 And Not rng.Worksheet.ProtectContents Then
        On Error Resume Next
        Set f = rng.SpecialCells(xlCellTypeFormulas)
        On Error GoTo 0
        AnyFormula = Not f Is Nothing
        Exit Function
    End If
    ' 수식 칸과 값 칸이 섞여 있으면 Null이다
    v = rng.HasFormula
    If IsNull(v) Then AnyFormula = True Else AnyFormula = CBool(v)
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

' @desc 배열 받아 항목 수 반환, 배열이 아니거나 비었으면 0 반환
Public Function ArrCount(ByVal v As Variant) As Long
    If Not IsArray(v) Then Exit Function
    On Error Resume Next        ' 할당 전 배열은 UBound가 오류다
    ArrCount = UBound(v) - LBound(v) + 1
    On Error GoTo 0
    If ArrCount < 0 Then ArrCount = 0
End Function

' @desc Collection 받아 0-기반 배열 반환, 비었으면 빈 배열 반환
Public Function ToArray(ByVal col As Collection) As Variant
    Dim arr() As Variant, i As Long, v As Variant
    If col.Count = 0 Then ToArray = Array(): Exit Function
    ReDim arr(0 To col.Count - 1)
    ' 번호 접근은 앞에서부터 세어 개수의 제곱으로 느려진다(4만 건 2.2초 - 실측)
    For Each v In col
        arr(i) = v
        i = i + 1
    Next v
    ToArray = arr
End Function
