Attribute VB_Name = "AutoCloseMsgAPI"
' SPDX-License-Identifier: MIT
' Copyright (c) 2026 JM - see LICENSE
' @desc 자동 닫힘 팝업 표시 담당
' ==============================================================================
' [외부 API 및 상수 선언]
' ==============================================================================
' 자동 종료 기능이 포함된 Windows 표준 메시지 박스 API. A판은 CP949 밖 글자(반각 가나, 간체자)를 ?로 바꿔 W판을 쓴다
Private Declare PtrSafe Function MessageBoxTimeout Lib "user32" Alias "MessageBoxTimeoutW" ( _
    ByVal hwnd As LongPtr, ByVal lpText As LongPtr, ByVal lpCaption As LongPtr, _
    ByVal wType As Long, ByVal wLanguageId As Integer, ByVal dwMilliseconds As Long) As Long
    
' 메시지 박스 스타일 상수
Private Const MB_ICONINFO As Long = 64
Private Const MB_TOPMOST As Long = &H40000
Private Const MB_SETFOREGROUND As Long = &H10000

    
' ------------------------------------------------------------------------------
' [Utility] 자동 닫힘 메시지 팝업
' ------------------------------------------------------------------------------
' 제목은 언제나 제품 이름 하나다 - 알림의 종류는 본문으로 가른다
' @desc 메시지를 지정한 초 뒤 저절로 닫히는 알림 창으로 띄움
Public Sub AutoCloseMsgBox_Popup(msg As String, Optional sec As Long = 1)
    MessageBoxTimeout 0, StrPtr(msg), StrPtr("UnivFilter"), MB_ICONINFO + MB_TOPMOST + MB_SETFOREGROUND, 0, sec * 1000
End Sub
    
