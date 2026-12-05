Attribute VB_Name = "ClipboardAPI"
' SPDX-License-Identifier: MIT
' Copyright (c) 2026 JM - see LICENSE
' @desc Win32 클립보드 텍스트/Link 읽기와 텍스트 쓰기 담당
Option Explicit

' ========================================================================================
' 모듈: ClipboardAPI
' 설명: Windows API를 사용하여 유니코드(Unicode) 텍스트를 클립보드에 읽고 쓰는 기능 제공
' ========================================================================================

' ----------------------------------------------------------------------------------------
' [1] Windows API 선언 (64비트/32비트 호환 PtrSafe 사용)
' ----------------------------------------------------------------------------------------

' 1.1 클립보드 제어 함수
Private Declare PtrSafe Function OpenClipboard Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function CloseClipboard Lib "user32" () As Long
Private Declare PtrSafe Function EmptyClipboard Lib "user32" () As Long
Private Declare PtrSafe Function GetClipboardData Lib "user32" (ByVal wFormat As Long) As LongPtr
Private Declare PtrSafe Function SetClipboardData Lib "user32" (ByVal wFormat As Long, ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Function RegisterClipboardFormatW Lib "user32" (ByVal lpName As LongPtr) As Long

' 1.2 메모리 관리 함수 (클립보드 데이터는 전역 메모리를 사용해야 함)
Private Declare PtrSafe Function GlobalLock Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalUnlock Lib "kernel32" (ByVal hMem As LongPtr) As Long
Private Declare PtrSafe Function GlobalAlloc Lib "kernel32" (ByVal wFlags As Long, ByVal dwBytes As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalFree Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalSize Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Sub RtlMoveMemory Lib "kernel32" (ByVal dst As LongPtr, ByVal src As LongPtr, ByVal n As LongPtr)

' 1.3 문자열 처리 함수 (유니코드/WideChar 전용)
Private Declare PtrSafe Function lstrcpyW Lib "kernel32" (ByVal lpString1 As LongPtr, ByVal lpString2 As LongPtr) As LongPtr
Private Declare PtrSafe Function lstrlenW Lib "kernel32" (ByVal lpString As LongPtr) As Long

' ----------------------------------------------------------------------------------------
' [2] 상수 선언
' ----------------------------------------------------------------------------------------
Private Const GMEM_ZEROINIT As Long = &H40   ' 빈 문자열과 종료 문자를 0으로 초기화
Private Const CF_UNICODETEXT As Long = 13     ' 유니코드 텍스트 포맷 ID
Private Const GMEM_MOVEABLE As Long = &H2     ' 이동 가능한 메모리 (Windows가 힙 내에서 위치 조정 가능)
Private Const OPEN_WAIT As Single = 2         ' 클립보드 열기 재시도 시간(초)


' ========================================================================================
' 함수명: SetClipboardText
' 설  명: 텍스트 문자열을 클립보드에 복사합니다. (유니코드 지원)
' 반  환: 성공 시 True, 실패 시 False
' ========================================================================================
' @desc 텍스트 받아 클립보드에 쓰고 성공 여부 반환, 열기 실패 시 False 반환
Public Function SetClipboardText(ByVal text As String) As Boolean
    Dim hMem As LongPtr, lpData As LongPtr
    Dim opened As Boolean
    On Error GoTo Cleanup

    ' 기존 클립보드를 비우기 전에 종료 문자를 포함한 데이터를 준비한다.
    hMem = GlobalAlloc(GMEM_MOVEABLE Or GMEM_ZEROINIT, LenB(text) + 2)
    If hMem = 0 Then Exit Function
    lpData = GlobalLock(hMem)
    If lpData = 0 Then GoTo Cleanup
    If LenB(text) > 0 Then
        If lstrcpyW(lpData, StrPtr(text)) = 0 Then GoTo Cleanup
    End If
    GlobalUnlock hMem
    lpData = 0

    opened = OpenClipboardRetry(Application.hwnd)
    If Not opened Then GoTo Cleanup
    If EmptyClipboard() = 0 Then GoTo Cleanup
    If SetClipboardData(CF_UNICODETEXT, hMem) <> 0 Then
        hMem = 0 ' 소유권이 시스템으로 넘어간 메모리는 해제하지 않는다.
        SetClipboardText = True
    End If
Cleanup:
    On Error Resume Next
    If lpData <> 0 Then GlobalUnlock hMem
    If hMem <> 0 Then GlobalFree hMem
    If opened Then CloseClipboard
End Function


' 복사 직후에는 감시 프로세스가 클립보드를 0.5초 넘게 잡거나 텍스트 형식이 아직 없을 때가 있다(복사 300회 중 7회 - 실측).
' 읽지 못한 것과 빈 텍스트를 가르려고 열기를 2초까지 다시 해 본다. bNeedText: 텍스트가 있어야 할 때(엑셀 복사 중)는 형식이 없어도 0.5초까지 다시 읽는다.
' @desc 받을 변수 받아 클립보드 텍스트 읽기 성공 여부 반환, 2초 안에 못 읽으면 False 반환
Public Function TryGetClipboardText(ByRef text As String, Optional ByVal bNeedText As Boolean = False) As Boolean
    Dim t0 As Single, tf As Single, hMem As LongPtr, lpData As LongPtr, n As Long
    t0 = Timer
    tf = -1
    Do
        text = ""
        If OpenClipboard(0) <> 0 Then
            hMem = GetClipboardData(CF_UNICODETEXT)
            If hMem <> 0 Then
                lpData = GlobalLock(hMem)
                If lpData <> 0 Then
                    n = lstrlenW(lpData)
                    text = String(n, vbNullChar)
                    If n > 0 Then lstrcpyW StrPtr(text), lpData
                    GlobalUnlock hMem
                    TryGetClipboardText = True
                End If
            ElseIf Not bNeedText Then
                TryGetClipboardText = True
            End If
            CloseClipboard
            If TryGetClipboardText Then Exit Function
            ' 텍스트 형식이 없는 채로 남으면 기다려도 돌아오지 않는다(실측) - 0.5초에서 그친다
            If tf < 0 Then tf = Timer
            If Abs(Timer - tf) > 0.5 Then Exit Function
        End If
        DoEvents
    Loop While Abs(Timer - t0) < OPEN_WAIT
End Function

' @desc 클립보드의 유니코드 텍스트 반환, 없거나 읽기 실패 시 빈 문자열 반환
Public Function GetClipboardText() As String
    Dim s As String
    If TryGetClipboardText(s) Then GetClipboardText = s
End Function


' Excel 복사의 Link 형식은 "Excel\0경로\[통합문서]시트\0R1C1참조\0\0" ANSI 문자열이다.
' @desc 클립보드 Link 형식 받아 널 구분 원문 반환, 없으면 빈 문자열 반환
Public Function GetClipboardLink() As String
    Dim h As LongPtr, p As LongPtr, n As Long, b() As Byte
    If Not OpenClipboardRetry(0) Then Exit Function
    h = GetClipboardData(RegisterClipboardFormatW(StrPtr("Link")))
    If h <> 0 Then
        n = CLng(GlobalSize(h))
        p = GlobalLock(h)
        If p <> 0 And n > 0 Then
            ReDim b(0 To n - 1)
            RtlMoveMemory VarPtr(b(0)), p, n
            GlobalUnlock h
            GetClipboardLink = StrConv(b, vbUnicode)
        End If
    End If
    CloseClipboard
End Function

' Excel은 Link를 ANSI로 써서 CP949에 없는 글자가 "?"가 된다(실측). 이름을 Link와 견주려면 같은 변환을 거친다.
' @desc 통합 문서/시트 이름 받아 Link 형식에 실리는 ANSI 왕복 이름 반환
Public Function LinkName(ByVal sName As String) As String
    ' StrConv는 비슷한 글자로 바꿔 넣지만(e 악센트 -> e) Excel은 그러지 않는다(실측) - 그대로 돌아오지 않는 글자는 "?"
    Dim i As Long, ch As String
    LinkName = sName
    For i = 1 To Len(sName)
        ch = Mid$(sName, i, 1)
        If StrConv(StrConv(ch, vbFromUnicode), vbUnicode) <> ch Then Mid$(LinkName, i, 1) = "?"
    Next i
End Function

' 클립보드 기록(Win+V) 같은 감시 프로세스가 변경 직후 클립보드를 잠깐 연다(0.5초를 넘길 때도 있다 - 실측). 2초까지 재시도한다.
Private Function OpenClipboardRetry(ByVal hwnd As LongPtr) As Boolean
    Dim t0 As Single
    t0 = Timer
    Do
        If OpenClipboard(hwnd) <> 0 Then OpenClipboardRetry = True: Exit Function
        DoEvents
    Loop While Abs(Timer - t0) < OPEN_WAIT
End Function
