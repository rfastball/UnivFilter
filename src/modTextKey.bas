Attribute VB_Name = "modTextKey"
' SPDX-License-Identifier: MIT
' Copyright (c) 2026 JM - see LICENSE
' @desc 표시 키와 검색어의 가장자리 공백 다듬기 담당
Option Explicit

' @desc 문자열 받아 앞뒤 ASCII 공백만 지운 문자열 반환
' AutoFilter는 앞뒤 ASCII 공백(U+0020)만 무시한다(P16). VBA Trim$은 전각 공백(U+3000)도 지워
' 엑셀이 구분하는 값을 한 키로 합쳤다(docs/reference/2026-12-04_text_compare_probe_findings.md T6).
' Trim$ 결과가 틀릴 수 있는 것은 전각 공백이 든 문자열뿐이라 그때만 글자를 센다.
Public Function TrimSpaces(ByVal s As String) As String
    TrimSpaces = Trim$(s)
    If Len(TrimSpaces) = Len(s) Then Exit Function
    If InStr(1, s, ChrW$(&H3000), vbBinaryCompare) = 0 Then Exit Function
    Dim a As Long, b As Long
    a = 1
    b = Len(s)
    Do While a <= b
        If AscW(Mid$(s, a, 1)) <> 32 Then Exit Do
        a = a + 1
    Loop
    Do While b >= a
        If AscW(Mid$(s, b, 1)) <> 32 Then Exit Do
        b = b - 1
    Loop
    TrimSpaces = Mid$(s, a, b - a + 1)
End Function
