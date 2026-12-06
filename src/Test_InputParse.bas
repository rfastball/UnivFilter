Attribute VB_Name = "Test_InputParse"
' SPDX-License-Identifier: MIT
' Copyright (c) 2026 JM - see LICENSE
' @desc modInputParse 토큰화/값해석 계약 단위테스트 담당
' @depends modInputParse, LogShim
Option Explicit

' 2026-07 재설계 스펙: 실측(gap-probe-findings.md) 기반 신규 계약.

' @desc Tokenize의 구분자/트림/중복제거 계약을 검증함
Public Sub Test_IP_Tokenize()
    Dim arr As Variant

    arr = modInputParse.Tokenize("aa" & vbCrLf & "bb" & vbLf & "cc" & vbTab & "dd")
    LogShim.AssertEq "tok_mixed_sep_count", CLng(4), CLng(UBound(arr) - LBound(arr) + 1)
    LogShim.AssertEq "tok_first", "aa", CStr(arr(0))
    LogShim.AssertEq "tok_last", "dd", CStr(arr(3))

    arr = modInputParse.Tokenize("  x  " & vbCrLf & vbCrLf & "x" & vbCrLf & "X")
    LogShim.AssertEq "tok_trim_dedupe_ci", CLng(1), CLng(UBound(arr) - LBound(arr) + 1)
    LogShim.AssertEq "tok_first_form_kept", "x", CStr(arr(0))

    arr = modInputParse.Tokenize("")
    LogShim.AssertEq "tok_empty_input", CLng(0), CLng(UBound(arr) - LBound(arr) + 1)

    ' 콤마는 구분자가 아니다 ("1,234"는 하나의 토큰)
    arr = modInputParse.Tokenize("1,234")
    LogShim.AssertEq "tok_comma_not_sep", CLng(1), CLng(UBound(arr) - LBound(arr) + 1)

    Dim q As String: q = Chr$(34)
    Dim raw As String
    raw = "앞" & vbTab & q & "첫 줄" & vbCrLf & q & q & "둘째" & q & q & vbTab & "끝" & q & vbCr & "뒤"
    arr = modInputParse.Tokenize(raw)
    LogShim.AssertEq "tok_cell_boundaries", "앞|첫 줄" & vbLf & q & "둘째" & q & vbTab & "끝|뒤", Join(arr, "|")

    arr = modInputParse.Tokenize(q & "이름" & q & vbLf & q & "미완성" & vbLf & "다음")
    LogShim.AssertEq "tok_literal_quotes", q & "이름" & q & "|" & q & "미완성|다음", Join(arr, "|")

    ' 여러 줄 셀의 앞뒤 공백도 표시키처럼 지운다
    arr = modInputParse.Tokenize(q & " a" & vbLf & "b " & q & vbCrLf & "c")
    LogShim.AssertEq "tok_quoted_trim", "a" & vbLf & "b|c", Join(arr, "|")
End Sub

' @desc 줄바꿈 없이 탭으로 끝난 텍스트도 마지막 행을 잃지 않는지 검증함
Public Sub Test_IP_SplitGridTrailingTab()
    Dim g() As String, nC As Long, ragged As Boolean
    LogShim.AssertEq "grid_trailing_tab_rows", CLng(2), _
        modInputParse.SplitGrid("a" & vbTab & "b" & vbCrLf & "c" & vbTab, True, g, nC, ragged)
    LogShim.AssertEq "grid_trailing_tab_last", "c", g(2, 1)
    LogShim.AssertEq "grid_trailing_tab_ragged", True, ragged
    ' 줄바꿈으로 끝난 텍스트에는 빈 행이 덧붙지 않는다
    LogShim.AssertEq "grid_newline_end_rows", CLng(1), modInputParse.SplitGrid("a" & vbTab & vbCrLf, True, g, nC, ragged)
    LogShim.AssertEq "grid_newline_end_fields", CLng(2), nC
    LogShim.AssertEq "grid_newline_end_ragged", False, ragged
End Sub

' 따옴표가 없는 글은 Split으로, 있는 글은 필드마다 훑어 나눈다 - 두 길의 행/필드 규칙이 같아야 한다
' @desc 빈 줄, 모자란 필드, 끝의 탭과 줄바꿈, 감싼 셀에서 격자 모양과 두 길의 일치를 검증함
Public Sub Test_IP_SplitGridShapes()
    Dim q As String, t As Variant, g() As String, nC As Long, ragged As Boolean
    q = Chr$(34)
    LogShim.AssertEq "grid_empty_rows", CLng(0), modInputParse.SplitGrid("", True, g, nC, ragged)
    LogShim.AssertEq "grid_one_col", "a|b|c", GridDump("a" & vbCrLf & "b" & vbCrLf & "c" & vbCrLf, True)
    LogShim.AssertEq "grid_blank_line", "a>b|>|c>", GridDump("a" & vbTab & "b" & vbCrLf & vbCrLf & "c", True)
    LogShim.AssertEq "grid_only_newline", "", GridDump(vbCrLf, True)
    LogShim.AssertEq "grid_only_newline_rows", CLng(1), modInputParse.SplitGrid(vbCrLf, True, g, nC, ragged)
    LogShim.AssertEq "grid_wider_later", "a>>|b>c>d", GridDump("a" & vbCrLf & "b" & vbTab & "c" & vbTab & "d", True)
    LogShim.AssertEq "grid_wider_later_ragged", True, RaggedOf("a" & vbCrLf & "b" & vbTab & "c" & vbTab & "d")
    LogShim.AssertEq "grid_even_not_ragged", False, RaggedOf("a" & vbTab & "b" & vbCrLf & "c" & vbTab & "d" & vbCrLf)
    ' 감싼 셀: 셀 안 줄바꿈과 탭은 한 필드다
    LogShim.AssertEq "grid_quoted_unquote", "x" & vbLf & "y>z", GridDump(q & "x" & vbLf & "y" & q & vbTab & "z" & vbCrLf, True)
    LogShim.AssertEq "grid_quoted_raw", q & "x" & vbLf & "y" & q & ">z", _
        GridDump(q & "x" & vbLf & "y" & q & vbTab & "z" & vbCrLf, False)
    ' 같은 글의 끝 필드에 따옴표 한 글자를 넣어 훑는 길로 보내도 모양이 같다
    For Each t In Array("a" & vbTab & "b" & vbCrLf & vbCrLf & "c" & vbTab, "a" & vbCrLf & vbTab & vbTab & "b" & vbCrLf, _
                        vbTab, "a" & vbLf & "b" & vbTab & vbTab, vbCrLf & vbCrLf & "kk")
        LogShim.AssertEq "grid_paths_same_" & Len(t), GridDump(t & "z", True), _
            Replace(GridDump(t & "z" & q & "z", True), "z" & q & "z", "z")
        LogShim.AssertEq "grid_paths_same_end_" & Len(t), GridDump("pp" & vbCrLf & t, True), _
            Replace(GridDump("p" & q & "p" & vbCrLf & t, True), "p" & q & "p", "pp")
    Next t
End Sub

' 행은 |, 필드는 > 로 잇는다
Private Function GridDump(ByVal s As String, ByVal unquote As Boolean) As String
    Dim g() As String, nR As Long, nC As Long, i As Long, j As Long
    nR = modInputParse.SplitGrid(s, unquote, g, nC)
    For i = 1 To nR
        If i > 1 Then GridDump = GridDump & "|"
        For j = 1 To nC
            If j > 1 Then GridDump = GridDump & ">"
            GridDump = GridDump & g(i, j)
        Next j
    Next i
End Function

Private Function RaggedOf(ByVal s As String) As Boolean
    Dim g() As String, nC As Long, ragged As Boolean
    modInputParse.SplitGrid s, True, g, nC, ragged
    RaggedOf = ragged
End Function

' @desc 숫자 표기(쉼표/통화/음수 세 가지/원 접미)의 값 해석을 검증함
Public Sub Test_IP_ParseNumber()
    Dim won As String, tri As String
    won = ChrW(8361)
    tri = ChrW(&H25B3)
    LogShim.AssertEq "parse_plain", "1:1000", Notation("1000")
    LogShim.AssertEq "parse_comma", "1:1234567.89", Notation("1,234,567.89")
    LogShim.AssertEq "parse_decimal", "1:1.5", Notation("1.50")
    LogShim.AssertEq "parse_zero_point", "1:0.5", Notation("0.5")
    LogShim.AssertEq "parse_negative", "1:-500", Notation("-500")
    LogShim.AssertEq "parse_won", "1:1234", Notation(won & "1,234")
    LogShim.AssertEq "parse_won_space", "1:1234", Notation(won & " 1,234")
    LogShim.AssertEq "parse_won_wide", "1:100", Notation(ChrW(&HFFE6) & "100")
    LogShim.AssertEq "parse_dollar", "1:5678", Notation("$5,678")
    LogShim.AssertEq "parse_paren_neg", "1:-500", Notation("(500)")
    LogShim.AssertEq "parse_won_paren", "1:-1234", Notation("(" & won & "1,234)")
    LogShim.AssertEq "parse_minus_won", "1:-1235", Notation("-" & won & "1,235")
    LogShim.AssertEq "parse_triangle", "1:-1234", Notation(tri & "1,234")
    LogShim.AssertEq "parse_triangle_filled", "1:-5", Notation(ChrW(&H25B2) & "5")
    LogShim.AssertEq "parse_won_suffix", "1:1000", Notation("1,000원")
    LogShim.AssertEq "parse_won_suffix_space", "1:1000", Notation("1,000 원")
    LogShim.AssertEq "parse_won_suffix_short", "1:3", Notation("3원")
    LogShim.AssertEq "parse_won_suffix_neg", "1:-1235", Notation("-1,235원")
    ' 괄호 음수 서식은 원 접미를 괄호 안에 그린다
    LogShim.AssertEq "parse_won_suffix_paren", "1:-1000|1:-1000", Notation("(1,000원)") & "|" & Notation("(1,000)원")
End Sub

' @desc 표기 목록 밖의 모양이 값으로 읽히지 않는지 검증함
Public Sub Test_IP_ParseOutside()
    Dim t As Variant
    For Each t In Array("1D2", "1E3", "&H1F", "1D-3", "0123", "007", "01.5", "1,2", "1,2345", "1234,567", _
                        "10 20", "010 1234 5678", "5-", "1+", "+5", ".5", "5.", "- 500", "5 %", "1.5E+3", _
                        "1234567890123456", "12-01", "1/2", "31-12", "24-01-05", "12-25-2024", "2024-1", _
                        "2024년 1월", "8:9", "25:00", "1:60", "2024-02-30", "1,000  원", "50%원", "1000원원", _
                        "2024. 1 2. 5", "20 24. 12. 5", "2024년 12-5일", "2024.1-5", "2024. 1.  5", "$5%")
        LogShim.AssertEq "parse_outside_" & t, "0", Notation(CStr(t))
    Next t
    ' 통화 기호와 원 접미를 함께 쓰면 읽지 않는다
    LogShim.AssertEq "parse_outside_won_both", "0", Notation(ChrW(8361) & "1,000원")
    LogShim.AssertEq "parse_outside_won_percent", "0", Notation(ChrW(8361) & "50%")
    ' 전각 숫자는 어느 종류로도 읽지 않는다(실측 N1)
    LogShim.AssertEq "parse_outside_wide_digits", "0|0|0", Notation(ChrW(&HFF11) & "000") & "|" & _
        Notation(ChrW(&HFF12) & "024-03-05") & "|" & Notation(ChrW(&HFF10) & "8:09")
    ' 괄호 없는 요일은 띄어 쓴 것만 읽는다
    LogShim.AssertEq "parse_outside_weekday_glued", "0", Notation("2024-03-05화")
End Sub

' @desc 백분율 값 해석(1/100 스케일)을 검증함
Public Sub Test_IP_ParsePercent()
    LogShim.AssertEq "parse_pct_int", "1:0.5", Notation("50%")
    LogShim.AssertEq "parse_pct_dec", "1:0.125", Notation("12.5%")
End Sub

' @desc 날짜/요일 붙은 날짜/날짜와 시간/시간 표기의 해석을 검증함
Public Sub Test_IP_ParseDate()
    Dim d As String, dt As String
    d = "2:" & CDbl(DateSerial(2024, 3, 5))
    dt = "2:" & CDbl(DateSerial(2024, 3, 5) + TimeSerial(8, 9, 0))
    LogShim.AssertEq "parse_date_iso", d, Notation("2024-03-05")
    LogShim.AssertEq "parse_date_slash", d, Notation("2024/3/5")
    LogShim.AssertEq "parse_date_dot", d, Notation("2024. 3. 5.")
    LogShim.AssertEq "parse_date_dot_tight", d, Notation("2024.03.05")
    LogShim.AssertEq "parse_date_hangul", d, Notation("2024년 3월 5일")
    LogShim.AssertEq "parse_date_hangul_tight", d, Notation("2024년3월5일")
    LogShim.AssertEq "parse_date_dot_plain", d, Notation("2024.3.5")
    ' 엑셀 일련번호는 1900-02-29(60)를 세므로 그 앞은 VBA 날짜보다 하루 작다
    LogShim.AssertEq "parse_date_1900", "2:1|2:59|2:61", Notation("1900-01-01") & "|" & _
        Notation("1900/2/28") & "|" & Notation("1900-03-01")
    LogShim.AssertEq "parse_weekday", d, Notation("2024-03-05 화")
    LogShim.AssertEq "parse_weekday_paren", d, Notation("2024-03-05 (화)")
    LogShim.AssertEq "parse_weekday_full", d, Notation("2024-03-05 화요일")
    LogShim.AssertEq "parse_weekday_hangul", d, Notation("2024년 3월 5일 화요일")
    ' 요일이 날짜와 맞는지는 보지 않는다
    LogShim.AssertEq "parse_weekday_unchecked", d, Notation("2024-03-05 일")
    ' 구현할 때 잴 것: 괄호 요일은 붙여 써도 읽고, 요일 뒤의 시간도 날짜와 시간으로 읽는다
    LogShim.AssertEq "parse_weekday_paren_glued", d, Notation("2024-03-05(화)")
    LogShim.AssertEq "parse_datetime", dt, Notation("2024-03-05 08:09")
    LogShim.AssertEq "parse_datetime_weekday", dt, Notation("2024-03-05 화 08:09")
    LogShim.AssertEq "parse_datetime_pm", "2:" & CDbl(DateSerial(2024, 3, 5) + TimeSerial(15, 4, 0)), _
        Notation("2024-03-05 오후 3:04")
    LogShim.AssertEq "parse_time", "3:" & CDbl(TimeSerial(8, 9, 0)), Notation("08:09")
    LogShim.AssertEq "parse_time_pm", "3:" & CDbl(TimeSerial(15, 4, 5)), Notation("오후 3:04:05")
    LogShim.AssertEq "parse_time_am", "3:" & CDbl(TimeSerial(8, 9, 0)), Notation("AM 8:09")
    ' 서식 [$-412]h:mm AM/PM은 오전/오후를 뒤에 그린다
    LogShim.AssertEq "parse_time_pm_after", "3:" & CDbl(TimeSerial(15, 4, 0)), Notation("3:04 오후")
End Sub

' @desc 해석 불가 토큰이 종류 0을 반환하는지 검증함
Public Sub Test_IP_ParseNone()
    LogShim.AssertEq "parse_text_none", "0", Notation("Apple")
    LogShim.AssertEq "parse_empty_none", "0", Notation("")
End Sub

' 표기 종류와 값을 "종류:값"으로 돌려준다(목록 밖이면 "0").
Private Function Notation(ByVal sToken As String) As String
    Dim d As Double, k As Long
    k = modInputParse.ReadNotation(sToken, d)
    If k = 0 Then Notation = "0" Else Notation = k & ":" & CDbl(d)
End Function
