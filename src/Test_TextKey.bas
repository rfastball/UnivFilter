Attribute VB_Name = "Test_TextKey"
' SPDX-License-Identifier: MIT
' Copyright (c) 2026 JM - see LICENSE
' @desc modTextKey의 공백 다듬기/평범 판별/매칭 키 계약 테스트 담당
' @depends modTextKey, LogShim
Option Explicit

' @desc 앞뒤 ASCII 공백만 지우고 전각 공백은 남기는지 검증함
Public Sub Test_TK_TrimSpaces()
    Dim fw As String
    fw = ChrW(&H3000)
    LogShim.AssertEq "tk_trim_none", "abc", modTextKey.TrimSpaces("abc")
    LogShim.AssertEq "tk_trim_ascii", "a b", modTextKey.TrimSpaces("  a b ")
    LogShim.AssertEq "tk_trim_fw_kept", fw & "abc" & fw, modTextKey.TrimSpaces(fw & "abc" & fw)
    LogShim.AssertEq "tk_trim_mixed", fw & "abc" & fw, modTextKey.TrimSpaces(" " & fw & "abc" & fw & "  ")
    LogShim.AssertEq "tk_trim_fw_only", fw, modTextKey.TrimSpaces(" " & fw & " ")
    LogShim.AssertEq "tk_trim_spaces_only", "", modTextKey.TrimSpaces("   ")
    LogShim.AssertEq "tk_trim_inner_fw", "a" & fw & "b", modTextKey.TrimSpaces(" a" & fw & "b ")
End Sub

' @desc 평범 판별이 BMP 전 글자에서 ASCII 인쇄 문자와 한글 음절만 통과시키는지 검증함
Public Sub Test_TK_IsPlainRange()
    Dim cp As Long, bad As Long, firstBad As Long, want As Boolean
    For cp = 1 To &HFFFF&
        want = (cp >= 32 And cp <= 126) Or (cp >= &HAC00& And cp <= &HD7A3&)
        If modTextKey.IsPlain("a" & ChrW(cp) & "b") <> want Then
            bad = bad + 1
            If firstBad = 0 Then firstBad = cp
        End If
    Next cp
    LogShim.AssertEq "tk_plain_bmp_bad", CLng(0), bad
    LogShim.AssertEq "tk_plain_bmp_first", CLng(0), firstBad
    LogShim.AssertEq "tk_plain_empty", True, modTextKey.IsPlain("")
End Sub

' @desc 평범한 글자 안에서 매칭 키와 텍스트 Dictionary/StrComp의 판정이 같은지 검증함
' 평범한 열을 텍스트 비교로 스캔해도 되는 근거다. Windows 정렬 표가 바뀌어 어긋나면 여기서 잡힌다.
Public Sub Test_TK_PlainAgreesWithTextCompare()
    Dim byText As Object, byKey As Object, cp As Long, s As String, k As String
    Dim bad As Long, firstBad As Long, pos As Long
    For pos = 1 To 3
        Set byText = CreateObject("Scripting.Dictionary")
        byText.CompareMode = vbTextCompare
        Set byKey = CreateObject("Scripting.Dictionary")
        For cp = 33 To &HD7A3&
            If cp <= 126 Or cp >= &HAC00& Then
                ' 가장자리 공백은 엔진이 지운 뒤라 글자를 문자열 안쪽/앞/뒤에 둔다
                Select Case pos
                    Case 1: s = "x" & ChrW(cp) & "y"
                    Case 2: s = ChrW(cp) & "xy"
                    Case 3: s = "xy" & ChrW(cp)
                End Select
                k = modTextKey.MatchKey(s)
                If byText.exists(s) Then
                    ' 텍스트 비교가 같다고 본 것: 매칭 키도 같아야 하고 StrComp도 같아야 한다
                    If byText(s) <> k Then bad = bad + 1: If firstBad = 0 Then firstBad = cp
                Else
                    ' 텍스트 비교가 다르다고 본 것: 매칭 키도 처음 보는 키여야 한다
                    If byKey.exists(k) Then bad = bad + 1: If firstBad = 0 Then firstBad = cp
                    byText(s) = k
                    byKey(k) = s
                End If
                If StrComp(CStr(byKey(k)), s, vbTextCompare) <> 0 Then bad = bad + 1: If firstBad = 0 Then firstBad = cp
            End If
        Next cp
    Next pos
    LogShim.AssertEq "tk_agree_bad", CLng(0), bad
    LogShim.AssertEq "tk_agree_first", CLng(0), firstBad
End Sub

' @desc 매칭 키가 엑셀이 같다고 보는 표기와 전각/반각만 묶는지 검증함
Public Sub Test_TK_MatchKey()
    Dim fw As String
    fw = ChrW(&H3000)
    LogShim.AssertEq "tk_key_empty", "", modTextKey.MatchKey("")
    LogShim.AssertEq "tk_key_nonempty", True, LenB(modTextKey.MatchKey("a")) > 0
    LogShim.AssertEq "tk_key_case", True, SameKey("Abc-01", "ABC-01")
    LogShim.AssertEq "tk_key_diff", False, SameKey("가람", "가람상사")
    ' 엑셀이 같다고 보는 것(텍스트 Dictionary는 다르다고 본다)
    LogShim.AssertEq "tk_key_soft_hyphen", True, SameKey("가" & ChrW(&HAD) & "람", "가람")
    LogShim.AssertEq "tk_key_won", True, SameKey("\100", ChrW(&H20A9) & "100")
    LogShim.AssertEq "tk_key_kg", True, SameKey("5" & ChrW(&H338F), "5kg")
    LogShim.AssertEq "tk_key_eszett", True, SameKey("Stra" & ChrW(&HDF) & "e", "Strasse")
    ' 엑셀이 다르다고 보는 것(StrComp는 같다고 본다)
    LogShim.AssertEq "tk_key_circled", False, SameKey(ChrW(&H2460) & "번", "1번")
    LogShim.AssertEq "tk_key_superscript", False, SameKey("m" & ChrW(&HB2), "m2")
    LogShim.AssertEq "tk_key_kana", False, SameKey(ChrW(&H3042) & ChrW(&H3044), ChrW(&H30A2) & ChrW(&H30A4))
    ' 일부러 더 같게 보는 것: 전각/반각, 가장자리 공백(전각 포함)
    LogShim.AssertEq "tk_key_width", True, SameKey(ChrW(&HFF21) & ChrW(&HFF22) & ChrW(&HFF11) & ChrW(&HFF12), "ab12")
    LogShim.AssertEq "tk_key_width_kana", True, SameKey(ChrW(&HFF76) & ChrW(&HFF85), ChrW(&H30AB) & ChrW(&H30CA))
    LogShim.AssertEq "tk_key_edge_spaces", True, SameKey(" " & fw & "가람" & fw & " ", "가람")
    LogShim.AssertEq "tk_key_inner_space", False, SameKey("가 람", "가람")
    LogShim.AssertEq "tk_key_nbsp", False, SameKey(ChrW(160) & "가람", "가람")
    ' 버퍼보다 긴 문자열
    LogShim.AssertEq "tk_key_long", True, SameKey(String$(5000, "a") & "Z", String$(5000, "A") & "z")
    LogShim.AssertEq "tk_key_long_diff", False, SameKey(String$(5000, "a") & "Z", String$(5000, "a") & "Y")
    LogShim.AssertEq "tk_key_after_long", True, SameKey("abc", "ABC")

    ' 키는 바이트열이다: Dictionary가 0 글자가 든 키도 끝까지 견주어야 실패 대체 키가 서로 섞이지 않는다
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d(vbNullChar & "a") = 1
    d(vbNullChar & "b") = 2
    LogShim.AssertEq "tk_key_dict_nul", CLng(2), CLng(d.Count)
End Sub

Private Function SameKey(ByVal a As String, ByVal b As String) As Boolean
    SameKey = (modTextKey.MatchKey(a) = modTextKey.MatchKey(b))
End Function
