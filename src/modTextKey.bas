Attribute VB_Name = "modTextKey"
' SPDX-License-Identifier: MIT
' Copyright (c) 2026 JM - see LICENSE
' @desc 표시 키 공백 다듬기와 검색어-표기 판정 키 생성 담당
Option Explicit

' 같음의 정의는 둘이다(docs/reference/2026-12-04_text_equiv_survey.md).
'  - 표기: 글자 그대로 같음. 인덱스/조건 배열/행수는 표기 단위다.
'  - 판정: 검색어가 어느 표기를 가리키는지. 엑셀 필터의 판정을 따르되 전각/반각만 더 같게 본다.
' VBA의 두 텍스트 비교는 평범한 글자(ASCII 인쇄 문자, 한글 음절) 안에서만 엑셀과 같다. 그 밖에서는
' StrComp가 엑셀보다 느슨하고(원문자/첨자/가나 517자) 텍스트 Dictionary가 깐깐하다(소프트 하이픈, 원화 기호,
' 단위 기호 등 4,074자). 그래서 평범하지 않은 글자가 낀 판정은 매칭 키(Windows 정렬 키)로 한다.

Private Declare PtrSafe Function LCMapStringEx Lib "kernel32" (ByVal lpLocaleName As LongPtr, _
    ByVal dwMapFlags As Long, ByVal lpSrcStr As LongPtr, ByVal cchSrc As Long, _
    ByVal lpDestStr As LongPtr, ByVal cchDest As Long, ByVal lpVer As LongPtr, _
    ByVal lpReserved As LongPtr, ByVal sortHandle As LongPtr) As Long

Private Const LCMAP_SORTKEY As Long = &H400
Private Const LCMAP_HALFWIDTH As Long = &H400000
Private Const NORM_IGNORECASE As Long = &H1

' API 출력 버퍼(재사용). 행마다 할당하면 10만 건에 50 ms가 더 든다(실측).
Private mHw As String
Private mKey As String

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

' @desc 문자열 받아 평범한 글자(ASCII 인쇄 문자, 한글 음절)뿐인지 반환, 빈 문자열은 True
' 열 전체를 이어 붙여 한 번에 물으면 10만 행에 2 ms다(실측). 이 범위에서는 StrComp, 텍스트 Dictionary,
' 매칭 키의 판정이 같다(11,267자 모든 위치 대조 0건 차이).
Public Function IsPlain(ByRef s As String) As Boolean
    IsPlain = Not (s Like "*[! -~가-힣]*")
End Function

' @desc 문자열 받아 매칭 키(정렬 키 바이트열) 반환, 빈 문자열은 빈 문자열 반환
' 키 = 정렬 키(가장자리 공백 제거(반각 변환(s))), 사용자 로캘, 대소문자 무시. 키가 같으면 같은 값이다.
' 엑셀 필터의 판정과 같고(BMP 전수 대조) 전각/반각과 가장자리 전각 공백만 더 같게 본다.
' NORM_IGNOREWIDTH는 쓰지 않는다: 폭과 무관한 글자(첨자, 원문자)까지 합친다(T5).
Public Function MatchKey(ByVal s As String) As String
    MatchKey = KeyOf(s, True)
End Function

' @desc 표시키 배열 받아 같은 크기 배열에 행별 매칭 키를 채움
' 열에 반각 변환으로 바뀌는 글자가 없으면 변환을 건너뛴다(10만 행 216 -> 134 ms, 실측).
' dst는 호출부가 새로 잡은 배열이다(빈 표시키의 키는 빈 문자열로 남는다).
Public Sub FillMatchKeys(ByRef src() As String, ByRef dst() As String)
    Dim i As Long, doHalf As Boolean
    doHalf = NeedsHalf(src)
    For i = LBound(src) To UBound(src)
        If Len(src(i)) > 0 Then dst(i) = KeyOf(src(i), doHalf)
    Next i
End Sub

' doHalf = False는 "이 문자열에 반각 변환으로 바뀌는 글자가 없다"는 호출부의 보장이다. 그러면 전각 공백도
' 없고 ASCII 공백은 스캔이 이미 지웠으므로 원문에서 바로 정렬 키를 만든다.
Private Function KeyOf(ByRef s As String, ByVal doHalf As Boolean) As String
    Dim n As Long, m As Long, cch As Long, t As String, p As LongPtr
    cch = Len(s)
    If cch = 0 Then Exit Function
    If Len(mKey) = 0 Then mKey = String$(1024, vbNullChar)
    If doHalf Then
        ' 반각 변환으로 가장자리에 생길 수 있는 공백은 전각 공백뿐이라 Trim$을 먼저 해도 결과가 같다.
        ' 공백뿐인 값은 다듬지 않는다: 전각 공백만 든 셀은 빈칸이 아니라 값이다(빈 키는 미발견 표시).
        t = Trim$(s)
        If Len(t) = 0 Then t = s
        cch = Len(t)
        If Len(mHw) < cch * 2 Then mHw = String$(cch * 2 + 64, vbNullChar)
        n = LCMapStringEx(0, LCMAP_HALFWIDTH, StrPtr(t), cch, StrPtr(mHw), Len(mHw), 0, 0, 0)
        If n > 0 Then n = SortKeyBytes(StrPtr(mHw), n)
    Else
        p = StrPtr(s)
        n = SortKeyBytes(p, cch)
    End If
    If n = 0 Then
        ' API 실패: 필터는 계속 돌게 대소문자만 접은 원문을 키로 쓴다(정렬 키는 0 바이트로 시작하지 않는다)
        KeyOf = vbNullChar & LCase$(s)
        Exit Function
    End If
    m = n - 1                                 ' 끝의 0 바이트는 뺀다(홀수 길이면 그 0이 덧댐이 된다)
    KeyOf = LeftB$(mKey, m + (m And 1))
End Function

' 열 전체를 이어 붙여 반각 변환 한 번으로 바뀌는 글자가 있는지 본다.
Private Function NeedsHalf(ByRef src() As String) As Boolean
    Dim joined As String, buf As String, n As Long
    joined = Join(src, vbNullChar)
    If Len(joined) = 0 Then Exit Function
    buf = String$(Len(joined) * 2 + 4, vbNullChar)
    n = LCMapStringEx(0, LCMAP_HALFWIDTH, StrPtr(joined), Len(joined), StrPtr(buf), Len(buf), 0, 0, 0)
    If n <> Len(joined) Then
        NeedsHalf = True
    Else
        NeedsHalf = (StrComp(Left$(buf, n), joined, vbBinaryCompare) <> 0)
    End If
End Function

' mKey에 정렬 키를 쓰고 바이트 수를 돌려준다(끝의 0 포함, 실패 시 0). 버퍼가 모자라면 키운다.
Private Function SortKeyBytes(ByVal p As LongPtr, ByVal cch As Long) As Long
    Dim n As Long
    n = LCMapStringEx(0, LCMAP_SORTKEY Or NORM_IGNORECASE, p, cch, StrPtr(mKey), LenB(mKey), 0, 0, 0)
    If n = 0 Then
        n = LCMapStringEx(0, LCMAP_SORTKEY Or NORM_IGNORECASE, p, cch, 0, 0, 0, 0, 0)
        If n = 0 Then Exit Function
        mKey = String$(n, vbNullChar)
        n = LCMapStringEx(0, LCMAP_SORTKEY Or NORM_IGNORECASE, p, cch, StrPtr(mKey), LenB(mKey), 0, 0, 0)
    End If
    SortKeyBytes = n
End Function
