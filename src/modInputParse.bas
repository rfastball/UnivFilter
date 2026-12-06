Attribute VB_Name = "modInputParse"
' SPDX-License-Identifier: MIT
' Copyright (c) 2026 JM - see LICENSE
' @desc 입력 원문 토큰화와 값 후보 해석 담당
' @depends modTextKey
Option Explicit

' @desc 멀티라인 원문 받아 고유 토큰 배열 반환, 빈 입력 시 빈 배열 반환
Public Function Tokenize(ByVal sRaw As String) As Variant
    Dim s As String
    s = Replace(sRaw, vbCrLf, vbLf)
    s = Replace(s, vbCr, vbLf)
    ' 구분자 위치만 같은 문자열을 따로 두어 셀 안의 탭은 원문에서 읽는다.
    Dim separators As String
    separators = Replace(s, vbTab, vbLf) & vbLf

    Dim seen As Object
    Set seen = CreateObject("Scripting.Dictionary")
    seen.CompareMode = vbTextCompare

    Dim first As Long, boundary As Long, closing As Long, t As String
    first = 1
    Do While first <= Len(s)
        boundary = InStr(first, separators, vbLf)
        closing = 0
        ' Excel이 복사한 셀 안 줄바꿈/탭은 따옴표로 감싼 한 값이다(짝이 맞는 셀만 해제)
        If Mid$(s, first, 1) = """" Then closing = ClosingCellQuote(s, first, separators)
        If closing > 0 Then
            ' 열의 표시키는 앞뒤 공백을 지운 값이다(P16) - 셀 안 값도 같은 규칙
            t = modTextKey.TrimSpaces(Replace(Mid$(s, first + 1, closing - first - 1), """""", """"))
            boundary = closing + 1
        Else
            t = modTextKey.TrimSpaces(Mid$(s, first, boundary - first))
        End If
        If Len(t) > 0 Then
            If Not seen.exists(t) Then
                seen(t) = True
            End If
        End If
        first = boundary + 1
    Loop

    Tokenize = seen.Keys
End Function

' 개행/탭 또는 이스케이프된 따옴표가 있는 셀만 해제한다. 일반 "이름"은 원문 그대로 둔다.
' @desc 셀 시작 따옴표 위치 받아 닫는 따옴표 위치 반환, 감싼 셀 아니면 0 반환
Public Function ClosingCellQuote(ByRef s As String, ByVal first As Long, ByRef separators As String) As Long
    Dim p As Long, escaped As Boolean
    p = InStr(first + 1, s, """")
    Do While p > 0
        If Mid$(s, p + 1, 1) <> """" Then
            If Mid$(separators, p + 1, 1) = vbLf Then
                If escaped Or InStr(first, separators, vbLf) < p Then ClosingCellQuote = p
            End If
            Exit Function
        End If
        escaped = True
        p = InStr(p + 2, s, """")
    Loop
End Function

' Excel 복사 텍스트를 행 x 필드 격자(첨자 1부터)로 나눈다. unquote가 False면 따옴표까지 원문 그대로 둔다.
' 필드가 모자란 행의 남는 칸은 빈 문자열이고 그때 ragged가 True다.
' 따옴표가 없는 글은 Split 두 번으로 나눈다(10만 행 x 3열 62 ms. 필드마다 훑어 Collection에 담으면 치우기까지 160 ms - 실측).
' shortcut: 따옴표가 한 글자라도 있으면 글 전체를 필드마다 훑는다, 따옴표 든 큰 표가 느리다는 말이 나오면 줄 단위로 가른다
' @desc 클립보드 텍스트 받아 행 x 필드 격자와 열 수 채우고 행 수 반환, 빈 텍스트 시 0 반환
Public Function SplitGrid(ByVal sRaw As String, ByVal unquote As Boolean, ByRef grid() As String, _
                          ByRef nC As Long, Optional ByRef ragged As Boolean) As Long
    Dim s As String, ln() As String, f() As String, nR As Long, i As Long, j As Long, n As Long, minC As Long
    nC = 0: ragged = False
    s = Replace(sRaw, vbCrLf, vbLf)
    If Len(s) = 0 Then Exit Function
    If InStr(s, """") > 0 Then
        SplitGrid = SplitQuoted(s, unquote, grid, nC, ragged)
        Exit Function
    End If

    ln = Split(s, vbLf)
    nR = UBound(ln) + 1
    If Right$(s, 1) = vbLf Then
        ' 줄바꿈으로 끝난 텍스트에는 빈 행이 덧붙지 않는다
        nR = nR - 1
    ElseIf Right$(s, 1) = vbTab Then
        ' 줄바꿈 없이 탭으로 끝나면 그 탭 뒤는 필드가 아니다(SplitQuoted와 같은 규칙)
        ln(nR - 1) = Left$(ln(nR - 1), Len(ln(nR - 1)) - 1)
    End If
    SplitGrid = nR
    If InStr(s, vbTab) = 0 Then
        nC = 1
        ReDim grid(1 To nR, 1 To 1)
        For i = 1 To nR
            grid(i, 1) = ln(i - 1)
        Next i
        Exit Function
    End If
    minC = 2147483647
    For i = 1 To nR
        f = Split(ln(i - 1), vbTab)
        n = UBound(f) + 1
        ' 빈 줄은 빈 필드 하나다(Split은 빈 배열을 준다)
        If n = 0 Then n = 1
        If n > nC Then
            nC = n
            ' 마지막 차원이라 넓힐 수 있다
            If i = 1 Then ReDim grid(1 To nR, 1 To nC) Else ReDim Preserve grid(1 To nR, 1 To nC)
        End If
        If n < minC Then minC = n
        For j = 0 To UBound(f)
            grid(i, j + 1) = f(j)
        Next j
    Next i
    ragged = (minC <> nC)
End Function

' 따옴표로 감싼 셀(셀 안 줄바꿈/탭)이 있을 수 있는 글을 필드마다 훑는다
Private Function SplitQuoted(ByRef s As String, ByVal unquote As Boolean, ByRef grid() As String, _
                             ByRef nC As Long, ByRef ragged As Boolean) As Long
    Dim separators As String
    separators = Replace(s, vbTab, vbLf) & vbLf

    Dim lines As New Collection, fields As New Collection
    Dim first As Long, boundary As Long, closing As Long
    first = 1
    Do While first <= Len(s)
        boundary = InStr(first, separators, vbLf)
        closing = 0
        If Mid$(s, first, 1) = """" Then closing = ClosingCellQuote(s, first, separators)
        If closing > 0 Then boundary = closing + 1
        If closing > 0 And unquote Then
            fields.Add Replace(Mid$(s, first + 1, closing - first - 1), """""", """")
        Else
            fields.Add Mid$(s, first, boundary - first)
        End If
        If Mid$(s, boundary, 1) <> vbTab Then
            lines.Add fields
            Set fields = New Collection
        End If
        first = boundary + 1
    Loop
    ' 줄바꿈 없이 탭으로 끝난 텍스트는 마지막 행이 아직 담기지 않았다
    If fields.Count > 0 Then lines.Add fields

    ' Collection 인덱스 접근은 앞에서부터 세므로 For Each로 돈다(2만 행에서 수 초 차이)
    Dim f As Collection, fld As Variant, i As Long, j As Long, minC As Long
    minC = 2147483647
    For Each f In lines
        If f.Count > nC Then nC = f.Count
        If f.Count < minC Then minC = f.Count
    Next f
    ReDim grid(1 To lines.Count, 1 To nC)
    For Each f In lines
        i = i + 1
        j = 0
        For Each fld In f
            j = j + 1
            grid(i, j) = fld
        Next fld
    Next f
    ragged = (minC <> nC)
    SplitQuoted = lines.Count
End Function

' 표기 목록(설계 2026-12-05_join_surface_design.md "자동보정의 범위")에 든 모양만 값으로 읽는다.
' 열의 표시를 되읽을 때도 같은 함수를 쓴다 - 서식 문자열은 해석하지 않는다.
' @desc 글자 받아 표기 종류(0 없음, 1 숫자, 2 날짜, 3 시간)와 값 반환, 목록 밖 표기 시 0 반환
Public Function ReadNotation(ByVal sToken As String, ByRef d As Double) As Long
    Dim t As String, p As Long, dd As Double, tt As Double
    t = modTextKey.TrimSpaces(sToken)
    If Len(t) = 0 Then Exit Function
    If ReadNumber(t, d) Then ReadNotation = 1: Exit Function
    If ReadDay(t, d) Then ReadNotation = 2: Exit Function
    If ReadTime(t, d) Then ReadNotation = 3: Exit Function
    ' 날짜 + 공백 + 시간
    p = InStr(t, " ")
    Do While p > 0
        If ReadDay(Left$(t, p - 1), dd) Then
            If ReadTime(Mid$(t, p + 1), tt) Then
                d = dd + tt
                ReadNotation = 2
                Exit Function
            End If
        End If
        p = InStr(p + 1, t, " ")
    Loop
End Function

' 숫자 표기: 맨숫자, 천 단위 쉼표, 소수, 음수(-, 괄호, 세모), 통화 기호, 백분율, 원 접미
Private Function ReadNumber(ByVal t As String, ByRef d As Double) As Boolean
    Dim s As String, neg As Boolean, pct As Boolean, won As Boolean, i As Long
    Dim ip As String, fp As String, dot As Long, g() As String
    s = t
    won = CutWon(s)
    If Len(s) > 2 Then
        If Left$(s, 1) = "(" And Right$(s, 1) = ")" Then
            neg = True
            s = Mid$(s, 2, Len(s) - 2)
            If Not won Then won = CutWon(s)     ' 괄호 음수 서식의 (1,000원)
        End If
    End If
    If Right$(s, 1) = "%" Then
        If won Then Exit Function
        pct = True
        s = Left$(s, Len(s) - 1)
    End If
    If InStr("-" & ChrW(&H25B3) & ChrW(&H25B2), Left$(s & " ", 1)) > 0 Then
        If neg Then Exit Function
        neg = True
        s = Mid$(s, 2)
    End If
    If Len(s) > 0 Then
        If InStr(ChrW(8361) & ChrW(65510) & "$", Left$(s, 1)) > 0 Then
            If won Or pct Then Exit Function
            s = LTrim$(Mid$(s, 2))     ' 회계 서식은 기호와 숫자 사이를 띄운다
            If Left$(s, 1) = "-" Then
                If neg Then Exit Function
                neg = True
                s = Mid$(s, 2)
            End If
        End If
    End If
    If Len(s) = 0 Then Exit Function
    If s Like "*[!0-9.,]*" Then Exit Function
    dot = InStr(s, ".")
    If dot > 0 Then
        ip = Left$(s, dot - 1)
        fp = Mid$(s, dot + 1)
        If Len(fp) = 0 Then Exit Function
        If fp Like "*[!0-9]*" Then Exit Function
    Else
        ip = s
    End If
    If Len(ip) = 0 Then Exit Function
    If InStr(ip, ",") > 0 Then
        g = Split(ip, ",")
        If Len(g(0)) < 1 Or Len(g(0)) > 3 Then Exit Function
        If Left$(g(0), 1) = "0" Then Exit Function
        For i = 1 To UBound(g)
            If Len(g(i)) <> 3 Then Exit Function
        Next i
        ip = Replace(ip, ",", "")
    ElseIf Len(ip) > 1 Then
        If Left$(ip, 1) = "0" Then Exit Function      ' 앞에 0이 붙은 것은 코드다
    End If
    If Len(ip) > 15 Then Exit Function                ' 15자리를 넘으면 값이 뭉개진다
    If dot > 0 Then d = Val(ip & "." & fp) Else d = Val(ip)
    If pct Then d = d / 100#
    If neg Then d = -d
    ReadNumber = True
End Function

' 끝의 원 접미(바로 붙거나 한 칸 띄운 것)를 떼고 뗐는지 돌려준다
Private Function CutWon(ByRef s As String) As Boolean
    If Right$(s, 1) <> "원" Then Exit Function
    s = Left$(s, Len(s) - 1)
    If Right$(s, 1) = " " Then s = Left$(s, Len(s) - 1)
    CutWon = True
End Function

' 날짜 표기 뒤에 한글 요일이 붙을 수 있다(한 글자, 요일까지, 괄호). 요일이 날짜와 맞는지는 보지 않는다.
Private Function ReadDay(ByVal t As String, ByRef d As Double) As Boolean
    Dim s As String
    If ReadDate(t, d) Then ReadDay = True: Exit Function
    s = t
    If Right$(s, 1) = ")" Then
        s = Left$(s, Len(s) - 1)
        If Right$(s, 2) = "요일" Then s = Left$(s, Len(s) - 2)
        If Not IsWeekday(Right$(s, 1)) Then Exit Function
        s = Left$(s, Len(s) - 1)
        If Right$(s, 1) <> "(" Then Exit Function
        s = Left$(s, Len(s) - 1)
        If Right$(s, 1) = " " Then s = Left$(s, Len(s) - 1)
    Else
        If Right$(s, 2) = "요일" Then s = Left$(s, Len(s) - 2)
        If Not IsWeekday(Right$(s, 1)) Then Exit Function
        s = Left$(s, Len(s) - 1)
        ' 괄호 없는 요일은 띄어 쓴 것만 - "2024년 1월 5일"의 끝 글자 일과 가르려고
        If Right$(s, 1) <> " " Then Exit Function
        s = Left$(s, Len(s) - 1)
    End If
    ReadDay = ReadDate(s, d)
End Function

Private Function IsWeekday(ByVal c As String) As Boolean
    If Len(c) = 1 Then IsWeekday = InStr("월화수목금토일", c) > 0
End Function

' 날짜 표기: 연도 네 자리가 있는 연-월-일. 구분은 -, /, 마침표, 년월일
Private Function ReadDate(ByVal t As String, ByRef d As Double) As Boolean
    Dim s As String, p() As String, y As Long, m As Long, dy As Long, dt As Date
    s = t
    ' 공백은 구분자 바로 뒤의 하나만 받는다
    If InStr(s, "년") > 0 Then
        s = Replace(Replace(s, "년 ", "년"), "월 ", "월")
        If Right$(s, 1) <> "일" Then Exit Function
        s = Left$(s, Len(s) - 1)
        If s Like "*[!0-9년월]*" Then Exit Function
        s = Replace(Replace(s, "년", "-", 1, 1), "월", "-", 1, 1)
    ElseIf InStr(s, ".") > 0 Then
        s = Replace(s, ". ", ".")
        If Right$(s, 1) = "." Then s = Left$(s, Len(s) - 1)
        If s Like "*[!0-9.]*" Then Exit Function
        s = Replace(s, ".", "-")
    ElseIf InStr(s, "/") > 0 Then
        If InStr(s, "-") > 0 Then Exit Function
        s = Replace(s, "/", "-")
    End If
    ' Like의 #는 전각 숫자에도 맞는다 - [0-9]만 쓴다
    If s Like "*[!0-9-]*" Then Exit Function
    p = Split(s, "-")
    If UBound(p) <> 2 Then Exit Function
    If Len(p(0)) <> 4 Or Len(p(1)) < 1 Or Len(p(1)) > 2 Or Len(p(2)) < 1 Or Len(p(2)) > 2 Then Exit Function
    y = CLng(p(0)): m = CLng(p(1)): dy = CLng(p(2))
    If y < 1900 Or m < 1 Or m > 12 Or dy < 1 Or dy > 31 Then Exit Function
    dt = DateSerial(y, m, dy)
    If Month(dt) <> m Then Exit Function
    d = CDbl(dt)
    ' 엑셀 일련번호는 없는 1900-02-29를 60으로 세어 그 앞 날짜가 VBA보다 하루 작다
    If d <= 60 Then d = d - 1
    ReadDate = True
End Function

' 시간 표기: 시:분, 시:분:초. 오전/오후, AM/PM은 앞이나 뒤에 붙는다
Private Function ReadTime(ByVal t As String, ByRef d As Double) As Boolean
    Dim s As String, ap As Long, p() As String, h As Long, mi As Long, sec As Long
    s = t
    If Left$(s, 3) = "오전 " Or UCase$(Left$(s, 3)) = "AM " Then
        ap = 1: s = Mid$(s, 4)
    ElseIf Left$(s, 3) = "오후 " Or UCase$(Left$(s, 3)) = "PM " Then
        ap = 2: s = Mid$(s, 4)
    ElseIf Right$(s, 3) = " 오전" Or UCase$(Right$(s, 3)) = " AM" Then
        ap = 1: s = Left$(s, Len(s) - 3)
    ElseIf Right$(s, 3) = " 오후" Or UCase$(Right$(s, 3)) = " PM" Then
        ap = 2: s = Left$(s, Len(s) - 3)
    End If
    If Not (s Like "[0-9]:[0-9][0-9]" Or s Like "[0-9][0-9]:[0-9][0-9]" Or _
            s Like "[0-9]:[0-9][0-9]:[0-9][0-9]" Or s Like "[0-9][0-9]:[0-9][0-9]:[0-9][0-9]") Then Exit Function
    p = Split(s, ":")
    h = CLng(p(0)): mi = CLng(p(1))
    If UBound(p) = 2 Then sec = CLng(p(2))
    If mi > 59 Or sec > 59 Then Exit Function
    If ap = 0 Then
        If h > 23 Then Exit Function
    Else
        If h < 1 Or h > 12 Then Exit Function
        If h = 12 Then h = 0
        If ap = 2 Then h = h + 12
    End If
    d = (h * 3600# + mi * 60# + sec) / 86400#
    ReadTime = True
End Function
