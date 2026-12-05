Attribute VB_Name = "Test_Match"
' SPDX-License-Identifier: MIT
' Copyright (c) 2026 JM - see LICENSE
' @desc modMatch 2레인 매칭 계약 단위테스트 담당
' @depends modMatch, modColumnScan, clsColAsset, LogShim
Option Explicit

Private Const SHEET_NAME As String = "UF_MatchTest"

' 표시 레인/부분일치는 인메모리 자산으로 시트 없이 고정한다: 표시 {"0.50","50%","1,000","Apple"}.
' 값 레인은 실제 경로(렌더 배열 + 블록 서식 후보)라 같은 표시를 시트로 만든다.

' @desc 표시 레인 완전일치(대소문자 무시 포함)를 검증함
Public Sub Test_MT_DisplayExact()
    Dim asset As clsColAsset
    Set asset = BuildTestAsset()

    Dim r As Object
    Set r = modMatch.Execute(Array("0.50"), asset, False)
    LogShim.AssertEq "mt_disp_matched", CLng(1), r("Matched").Count
    LogShim.AssertEq "mt_disp_no_corr", CLng(0), r("Corrections").Count
    LogShim.AssertEq "mt_disp_no_missing", CLng(0), MissingCount(r)

    Set r = modMatch.Execute(Array("apple"), asset, False)
    LogShim.AssertEq "mt_disp_ci_hit", CLng(1), r("Matched").Count
End Sub

' @desc 값 레인 브리지(값쌍둥이 전개 + 자동보정 기록)를 검증함
Public Sub Test_MT_ValueBridge()
    Dim ws As Worksheet
    Set ws = PrepSheet()
    ws.Range("A1").NumberFormat = "0.00"
    ws.Range("A1").Value = 0.5
    ws.Range("A2").NumberFormat = "0%"
    ws.Range("A2").Value = 0.5
    ws.Range("A3").NumberFormat = "#,##0"
    ws.Range("A3").Value = 1000
    ws.Range("A4").Value = "Apple"
    Dim asset As clsColAsset
    Set asset = modColumnScan.BuildAsset(ws.Range("A1:A4"), "T")
    LogShim.AssertEq "mt_bridge_rendered", True, asset.HasRendered

    ' "0.5"는 표시에 없음 -> 값 0.5의 표시쌍둥이 2개로 전개 (FACT 3 의미론)
    Dim r As Object
    Set r = modMatch.Execute(Array("0.5"), asset, False, True)
    LogShim.AssertEq "mt_bridge_twins", CLng(2), r("Matched").Count
    LogShim.AssertEq "mt_bridge_corr", True, r("Corrections").exists("0.5")

    ' "1000" -> "1,000" 자동보정
    Set r = modMatch.Execute(Array("1000"), asset, False, True)
    LogShim.AssertEq "mt_bridge_comma", True, r("Matched").exists("1,000")
    LogShim.AssertEq "mt_bridge_comma_corr", "1,000", CStr(r("Corrections")("1000"))

    Set r = modMatch.Execute(Array("1000", "0.5"), asset, False)
    LogShim.AssertEq "mt_bridge_default_off", CLng(0), r("Matched").Count
    LogShim.AssertEq "mt_bridge_off_missing", CLng(2), MissingCount(r)
    LogShim.AssertEq "mt_bridge_off_no_corr", CLng(0), r("Corrections").Count

    Set r = modMatch.Execute(Array("1000"), asset, True, True)
    LogShim.AssertEq "mt_partial_never_corrects", CLng(0), r("Matched").Count

    ' 표시 레인 적중 시 값 레인 미가동 (0.50은 보정 없이 그 표시만)
    Set r = modMatch.Execute(Array("0.50"), asset, False, True)
    LogShim.AssertEq "mt_display_wins", CLng(1), r("Matched").Count
    DropSheet
End Sub

' @desc 누락 판정과 혼합 입력 분류를 검증함
Public Sub Test_MT_Missing()
    Dim asset As clsColAsset
    Set asset = BuildTestAsset()

    Dim r As Object
    Set r = modMatch.Execute(Array("999", "Apple", "zzz"), asset, False)
    LogShim.AssertEq "mt_missing_count", CLng(2), MissingCount(r)
    LogShim.AssertEq "mt_missing_matched", CLng(1), r("Matched").Count
    LogShim.AssertEq "mt_missing_first", "999", CStr(r("Missing")(0))
End Sub

' @desc 부분일치 스캔(적용 키는 여전히 정확한 표시 키)을 검증함
Public Sub Test_MT_Partial()
    Dim asset As clsColAsset
    Set asset = BuildTestAsset()

    Dim r As Object
    Set r = modMatch.Execute(Array("app"), asset, True)
    LogShim.AssertEq "mt_partial_hit", CLng(1), r("Matched").Count
    LogShim.AssertEq "mt_partial_key", True, r("Matched").exists("Apple")

    ' "0"을 포함하는 표시: 0.50 / 50% / 1,000
    Set r = modMatch.Execute(Array("0"), asset, True)
    LogShim.AssertEq "mt_partial_multi", CLng(3), r("Matched").Count

    Set r = modMatch.Execute(Array("zzz"), asset, True)
    LogShim.AssertEq "mt_partial_missing", CLng(1), MissingCount(r)
End Sub

' @desc 혼합 부분일치의 겹침과 누락 순서 및 폴백을 검증함
Public Sub Test_MT_PartialHybrid()
    Dim displays As Object, asset As clsColAsset, actual As Object
    Dim expected As Object, keys As Variant, tokens() As Variant, hit() As Boolean
    Dim spec As Variant, specs As Variant, width As Long, n As Long, i As Long, j As Long
    Dim missing As String, actualMissing As Variant, specials As Variant, value As Variant
    specs = Array(Array(15, 9), Array(15, 10), Array(64, 19), Array(64, 20), _
                  Array(128, 49), Array(128, 50), Array(15, 11), Array(15, 12), Array(15, 13))
    specials = Array("ushers", "SHE", "aaaa", "ababa", "ABC", "한글ABC", _
                     ChrW(&HFF21) & "BC", "a" & vbNullChar & "b", "", "I", ChrW(&H130), ChrW(&H131))
    For Each spec In specs
        width = spec(0): n = spec(1)
        Set displays = CreateObject("Scripting.Dictionary")
        For i = 1 To 1025
            displays(String$(width - 6, "x") & Format$(i, "000000")) = Empty
        Next i
        For Each value In specials
            displays(value) = Empty
        Next value
        Set asset = New clsColAsset
        asset.Init displays, 0, displays.Count, "혼합 단위검증", Nothing
        ReDim tokens(1 To n)
        For i = 1 To n
            tokens(i) = "MISS" & CStr(i)
        Next i
        tokens(1) = "he": tokens(2) = "she": tokens(3) = "hers"
        tokens(4) = "a": tokens(5) = "aa": tokens(6) = "aba"
        tokens(7) = "ABC": tokens(8) = "abc": tokens(9) = "i"
        If n = 11 Then tokens(10) = "한글"
        If n = 12 Then tokens(10) = ""
        If n = 13 Then tokens(10) = String$(8193, "x")
        keys = displays.Keys
        ReDim hit(1 To n)
        Set expected = CreateObject("Scripting.Dictionary")
        For i = LBound(keys) To UBound(keys)
            For j = 1 To n
                If InStr(1, CStr(keys(i)), CStr(tokens(j)), vbTextCompare) > 0 Then
                    expected(keys(i)) = Empty
                    hit(j) = True
                End If
            Next j
        Next i
        missing = ""
        For j = 1 To n
            If Not hit(j) Then missing = missing & CStr(tokens(j)) & vbNullChar
        Next j
        Set actual = modMatch.Execute(tokens, asset, True)
        LogShim.AssertEq "mt_hybrid_count", expected.Count, actual("Matched").Count
        LogShim.AssertEq "mt_hybrid_keys", CLng(0), KeysNotIn(expected, actual("Matched"))
        actualMissing = actual("Missing")
        actualMissing = Join(actualMissing, vbNullChar)
        If Len(actualMissing) > 0 Then actualMissing = actualMissing & vbNullChar
        LogShim.AssertEq "mt_hybrid_missing_order", missing, CStr(actualMissing)
        LogShim.AssertEq "mt_hybrid_inputs", n, actual("InputCount")
        LogShim.AssertEq "mt_hybrid_rows", CLng(-1), actual("MatchedRows")
        LogShim.AssertEq "mt_hybrid_corrections", CLng(0), actual("Corrections").Count
    Next spec
    Set actual = modMatch.Execute(Array(), asset, True)
    LogShim.AssertEq "mt_hybrid_empty", CLng(0), actual("Matched").Count
End Sub

' @desc 제외 여집합의 재료(매칭 표기가 열의 표기 그대로임)를 검증함
Public Sub Test_MT_ExcludeComplement()
    Dim asset As clsColAsset
    Set asset = BuildTestAsset()

    ' 여집합은 modFilterRun이 "열의 표기 중 Matched에 없는 것"으로 만든다 - 검색어의 대소문자가 달라도
    ' Matched에는 열의 표기가 들어가야 그 표기가 여집합에서 빠진다.
    Dim r As Object
    Set r = modMatch.Execute(Array("APPLE"), asset, False)
    LogShim.AssertEq "mt_comp_excluded", True, r("Matched").exists("Apple")
    LogShim.AssertEq "mt_comp_count", CLng(3), KeysNotIn(asset.RowCountByKey, r("Matched"))
    LogShim.AssertEq "mt_comp_kept", False, r("Matched").exists("1,000")
End Sub

' 설계 "자동보정의 범위"의 "현재와 견준 결과" 표: 줄마다 단언 하나(실측 N3과 같은 열).
' @desc 표기 목록 밖의 보정은 사라지고 목록 안의 보정은 남는지 열 서식별로 검증함
Public Sub Test_MT_NotationList()
    Dim ws As Worksheet, won As String, yr As Long
    Set ws = PrepSheet()
    On Error GoTo Fail
    won = ChrW(8361)
    yr = Year(Date)
    ws.Range("B2:B9").NumberFormat = "@"
    ws.Range("C2:C9").NumberFormat = "0.0"
    ws.Range("D2:D9").NumberFormat = "yyyy-mm-dd"
    ws.Range("E2:E9").NumberFormat = "#,##0"
    ws.Range("F2:F9").NumberFormatLocal = "_-" & won & "* #,##0_-;-" & won & "* #,##0_-;_-" & won & "* ""-""_-;_-@_-"
    ws.Range("G2:G9").NumberFormat = "0%"
    ws.Range("H2:H9").NumberFormatLocal = "#,##0""원"""
    ws.Range("I2:I9").NumberFormat = "00000"
    ws.Range("J2:J9").NumberFormatLocal = "yyyy""년"" m""월"" d""일"""
    ws.Range("K2:K9").NumberFormat = "hh:mm"
    ws.Range("L2:L9").NumberFormatLocal = "yyyy-mm-dd (aaa)"
    ws.Range("A2:A9").Value = Application.Transpose(Array(1, 12, 123, 1000, -5, 0.03, 1.41, 45296))
    ws.Range("B2:B6").Value = Application.Transpose(Array("1", "001", "123", "1000", "1E3"))
    ws.Range("C2:C4").Value = Application.Transpose(Array(1.41, 2.55, 1000))
    ws.Range("D2:D4").Value = Application.Transpose(Array(DateSerial(2024, 1, 5), DateSerial(yr, 12, 1), DateSerial(yr, 1, 2)))
    ws.Range("E2:E6").Value = Application.Transpose(Array(1000, 12, 123, 45296, -1234))
    ws.Range("F2:F5").Value = Application.Transpose(Array(1000, -1234, 0, 123))
    ws.Range("G2:G4").Value = Application.Transpose(Array(0.5, 0.03, 1))
    ws.Range("H2:H3").Value = Application.Transpose(Array(1000, 123))
    ws.Range("I2:I3").Value = Application.Transpose(Array(123, 1))
    ws.Range("J2").Value = DateSerial(2024, 1, 5)
    ws.Range("K2").Value = TimeSerial(8, 9, 0)
    ws.Range("L2").Value = DateSerial(2024, 1, 5)

    ' 사라지는 보정 (보정이 없으면 빈 문자열)
    LogShim.AssertEq "nt_gone_leading_zero", "|||", Join(Array(Corrected(ws, 1, "0123"), Corrected(ws, 2, "0123"), _
        Corrected(ws, 5, "0123"), Corrected(ws, 6, "0123")), "|")
    LogShim.AssertEq "nt_gone_short_comma", "|", Join(Array(Corrected(ws, 1, "1,2"), Corrected(ws, 5, "1,2")), "|")
    LogShim.AssertEq "nt_gone_yearless", "|", Join(Array(Corrected(ws, 4, "12-01"), Corrected(ws, 4, "1/2")), "|")
    LogShim.AssertEq "nt_gone_date_on_number", "||", Join(Array(Corrected(ws, 1, "2024-1-5"), _
        Corrected(ws, 5, "2024/01/05"), Corrected(ws, 1, "2024년 1월 5일")), "|")
    LogShim.AssertEq "nt_gone_serial_on_date", "|", Join(Array(Corrected(ws, 4, "45296"), Corrected(ws, 10, "45296")), "|")
    LogShim.AssertEq "nt_gone_001_percent", "", Corrected(ws, 7, "001")
    LogShim.AssertEq "nt_gone_zero_fill", "||", Join(Array(Corrected(ws, 9, "1.44"), Corrected(ws, 9, "50%"), _
        Corrected(ws, 9, "0.5")), "|")
    LogShim.AssertEq "nt_gone_zero_fill_acct_zero", "|", Join(Array(Corrected(ws, 9, "123"), Corrected(ws, 6, "0")), "|")

    ' 남는 보정
    LogShim.AssertEq "nt_keep_grouped", "1,000|" & won & "1,000", Join(Array(Corrected(ws, 5, "1000"), _
        Corrected(ws, 6, "1000")), "|")
    LogShim.AssertEq "nt_keep_to_plain", "1000|1000|1000|1000", Join(Array(Corrected(ws, 1, "1,000"), _
        Corrected(ws, 1, won & "1,000"), Corrected(ws, 2, "1,000"), Corrected(ws, 2, won & "1,000")), "|")
    LogShim.AssertEq "nt_keep_dates", "2024-01-05|2024-01-05|2024년 1월 5일|2024년 1월 5일", _
        Join(Array(Corrected(ws, 4, "2024-1-5"), Corrected(ws, 4, "2024/01/05"), _
                   Corrected(ws, 10, "2024-1-5"), Corrected(ws, 10, "2024/01/05")), "|")
    LogShim.AssertEq "nt_keep_pct_paren", "0.03|50%|-5", Join(Array(Corrected(ws, 1, "3%"), _
        Corrected(ws, 7, "0.5"), Corrected(ws, 1, "(5)")), "|")
    LogShim.AssertEq "nt_keep_serial_grouped", "45,296", Corrected(ws, 5, "45296")
    LogShim.AssertEq "nt_keep_rounding", "1.4|1.4", Join(Array(Corrected(ws, 3, "1.44"), Corrected(ws, 3, "1.41")), "|")
    LogShim.AssertEq "nt_keep_time", "08:09", Corrected(ws, 11, "8:09")

    ' 확정하며 더한 표기와 새로 생기는 마침표 날짜
    LogShim.AssertEq "nt_won_suffix", "1,000원", Corrected(ws, 8, "1000")
    LogShim.AssertEq "nt_weekday", "2024-01-05 (금)|2024-01-05", Join(Array(Corrected(ws, 12, "2024-1-5"), _
        Corrected(ws, 4, "2024-01-05 (금)")), "|")
    LogShim.AssertEq "nt_dot_date", "2024-01-05", Corrected(ws, 4, "2024.1.5")
Cleanup:
    DropSheet
    Exit Sub
Fail:
    LogShim.AssertEq "nt_error", "", Err.Description
    Resume Cleanup
End Sub

' 열 c(2~9행)에 목록 값 하나를 자동보정으로 맞춰 보정된 표시를 돌려준다(보정이 없으면 빈 문자열).
Private Function Corrected(ByVal ws As Worksheet, ByVal c As Long, ByVal token As String) As String
    Dim r As Object
    Set r = modMatch.Execute(Array(token), _
        modColumnScan.BuildAsset(ws.Range(ws.Cells(2, c), ws.Cells(9, c)), "NT" & c), False, True)
    If r("Corrections").exists(token) Then Corrected = r("Corrections")(token)
End Function

' 공용 테스트 자산을 만든다.
Private Function BuildTestAsset() As clsColAsset
    Dim rbk As Object
    Set rbk = CreateObject("Scripting.Dictionary")
    rbk("0.50") = 1
    rbk("50%") = 1
    rbk("1,000") = 1
    rbk("Apple") = 1

    Dim asset As New clsColAsset
    asset.Init rbk, 1, 5, "TEST!A1", Nothing
    Set BuildTestAsset = asset
End Function

Private Function PrepSheet() As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(SHEET_NAME)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add( _
            After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = SHEET_NAME
    End If
    ws.AutoFilterMode = False
    ws.Cells.Clear
    Set PrepSheet = ws
End Function

Private Sub DropSheet()
    Dim prev As Boolean
    prev = Application.DisplayAlerts
    Application.DisplayAlerts = False
    On Error Resume Next
    ThisWorkbook.Worksheets(SHEET_NAME).Delete
    On Error GoTo 0
    Application.DisplayAlerts = prev
End Sub

Private Function MissingCount(ByVal r As Object) As Long
    Dim arr As Variant
    arr = r("Missing")
    MissingCount = UBound(arr) - LBound(arr) + 1
    If MissingCount < 0 Then MissingCount = 0
End Function

' a의 키 가운데 b에 없는 것의 수
Private Function KeysNotIn(ByVal a As Object, ByVal b As Object) As Long
    Dim k As Variant
    For Each k In a.Keys
        If Not b.exists(k) Then KeysNotIn = KeysNotIn + 1
    Next k
End Function
