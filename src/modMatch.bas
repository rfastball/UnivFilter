Attribute VB_Name = "modMatch"
' SPDX-License-Identifier: MIT
' Copyright (c) 2026 JM - see LICENSE
' @desc 토큰과 열 자산의 2레인 매칭 판정 담당
' @depends modInputParse, modColumnScan, modTextKey, clsColAsset, clsColSig, Utilities
Option Explicit

' 완전일치는 매칭 행수를 부산물(MatchedRows)로 반환해 자가검증이 공짜로 얹힌다.
' 판정은 둘 중 하나다(ExecuteScan):
'  - 열과 검색어가 전부 평범한 글자(ASCII, 한글 음절): 인덱스 없이 자산 내부 렌더키 1패스
'    멤버십(ScanOne/ScanCount, 텍스트 비교, 실측 91k행 ~10ms). 이 범위에서는 매칭 키와 판정이 같다.
'  - 그 밖: 행별 매칭 키 배열 1패스 멤버십(clsColAsset.ScanKeys, 키 배열은 지연 구축). 텍스트 비교는
'    이 범위에서 엑셀보다 느슨하거나 깐깐하다(modTextKey 머리말). 렌더 배열이 없는 Init 자산
'    (빈 범위/테스트)은 인덱스의 표기마다 매칭 키를 만들어 견준다(IndexKeys).
' 값 레인은 "표기 목록으로 읽은 값이 블록 서식으로 렌더되면 우주에 어떤 키인가"(RenderValueKey) 후보의
' 멤버십 - 후보 표시도 표기 목록의 같은 종류여야 한다. 셀별 폴백도 같은 경로를 사용한다(렌더 자산 전용).
' 부분일치는 지연 인덱스 경로(구축 1회, MatchedRows=-1).
'
' Matched는 조건 배열에 그대로 넘길 표기의 집합(이진 Dictionary)이다. 판정(평범한 글자는 텍스트 비교, 그 밖은 매칭 키)이 같다고 본
' 열의 표기를 전부 담는다 - AutoFilter는 전각/반각을 구분해 검색어가 아니라 열의 표기를 넘겨야 한다(실측).
' MatchedCount는 적중한 검색어/후보의 수(표기가 여럿이어도 값 하나)이고, 인덱스 경로에서는 표기 수다.

' 결과 딕셔너리의 키(완전일치와 부분일치가 같은 꼴):
'  Matched(Dictionary): 조건에 넘길 열의 표기 집합(키만 쓴다)
'  MatchedCount(Long): 적중한 검색어/후보 수, 부분일치는 표기 수
'  MatchedRows(Long): 맞은 행 수, 부분일치는 -1(호출부가 clsColAsset.ExpectedRows로 센다)
'  Missing(Variant 배열): 양 레인 0건인 토큰(원문, 입력 순서)
'  Corrections(Dictionary): 값 레인으로만 맞은 토큰 -> 고른 표시(여럿이면 ", "로 이음)
'  KeyRank(Dictionary): 표기 -> 그 표기를 처음 맞춘 토큰의 순번(1부터), 부분일치는 빈 Dictionary
'  InputCount(Long): 토큰 수
' modFilterRun.RunFilter가 결과내에서 HiddenOnly(숨은 행에만 있는 값의 배열)를 덧붙인다.
' @desc 토큰 배열과 자산 받아 매칭/누락/보정 결과 반환, 토큰 없으면 빈 결과 반환
Public Function Execute(ByVal vTokens As Variant, ByVal asset As clsColAsset, _
                        ByVal bPartial As Boolean, _
                        Optional ByVal bValueCorrection As Boolean = False) As Object
    If Not bPartial Then
        If Not asset.HasRendered Then bValueCorrection = False   ' 수동 인덱스 자산은 표시 레인만
        Set Execute = ExecuteScan(vTokens, asset, bValueCorrection)
        Exit Function
    End If

    Dim result As Object
    Set result = CreateObject("Scripting.Dictionary")

    Dim matched As Object
    Set matched = CreateObject("Scripting.Dictionary")
    Dim corrections As Object
    Set corrections = CreateObject("Scripting.Dictionary")
    Dim missing As New Collection

    Dim i As Long, t As String, keys As Variant
    If IsArray(vTokens) Then
        ' 검색어마다 전체 키 배열을 복사하지 않고 실행 안에서 재사용한다.
        If Utilities.ArrCount(vTokens) > 0 Then
            keys = asset.RowCountByKey.Keys
            If TryPartialAho(keys, vTokens, matched, missing) Then GoTo Done
        End If
        For i = LBound(vTokens) To UBound(vTokens)
            t = CStr(vTokens(i))
            If Not MatchToken(t, matched, keys) Then
                missing.Add t
            End If
        Next i
    End If

Done:
    ' 평범한 열에는 엑셀이 같다고 보는데 표기가 다른 쌍이 없다(그런 쌍은 한쪽이 평범하지 않은 글자를 가진다)
    If matched.Count > 0 Then
        If Not asset.IsPlain Then asset.AddKeyTwins matched
    End If
    Set result("Matched") = matched
    Set result("Corrections") = corrections
    result("Missing") = Utilities.ToArray(missing)
    result("InputCount") = Utilities.ArrCount(vTokens)
    result("MatchedRows") = -1&              ' 인덱스 경로: 계수는 ExpectedRows가 담당
    result("MatchedCount") = matched.Count
    Set result("KeyRank") = CreateObject("Scripting.Dictionary")   ' 정렬은 렌더 자산 전용
    Set Execute = result
End Function

' 완전일치 매칭: 표시/값 레인을 판정한다.
' pass1 토큰 멤버십+행계수 -> 미스 토큰만 값 레인 후보 -> pass2 후보 멤버십+행계수.
' 후보는 토큰과 겹치지 않게 걸러 두 패스의 행계수가 서로소로 합산된다.
' 딕셔너리의 키는 판정 단위(JudgeKey)다: 평범한 열과 검색어면 원문(텍스트 비교), 아니면 매칭 키(이진).
Private Function ExecuteScan(ByVal vTokens As Variant, ByVal asset As clsColAsset, _
                             ByVal bValueCorrection As Boolean, _
                             Optional ByVal bForceKeys As Boolean = False) As Object
    Dim result As Object
    Set result = CreateObject("Scripting.Dictionary")

    Dim matched As Object
    Set matched = CreateObject("Scripting.Dictionary")
    Dim corrections As Object
    Set corrections = CreateObject("Scripting.Dictionary")
    Dim missing As New Collection
    Dim rows As Long
    ' 표기 -> 그 표기를 처음 매칭한 토큰의 목록 순번(1부터, 목록 순서 정렬용)
    Dim keyRank As Object
    Set keyRank = CreateObject("Scripting.Dictionary")
    ' 적중한 검색어/후보의 판정 단위 - 개수가 MatchedCount
    Dim hits As Object

    Dim nTok As Long
    nTok = Utilities.ArrCount(vTokens)
    If nTok = 0 Then
        Set hits = JudgeDict(True)
        GoTo Done
    End If

    Dim useKeys As Boolean
    useKeys = True
    If Not bForceKeys Then
        If asset.HasRendered Then
            If asset.IsPlain Then useKeys = Not modTextKey.IsPlain(Join(vTokens, vbNullString))
        End If
    End If
    Set hits = JudgeDict(useKeys)

    ' pass 1: 토큰 멤버십 + 매칭 행수 (실측 91k행 ~10ms)
    ' dict 값 = 열의 실제 표기(미발견이면 빈 문자열) - clsColAsset.ScanCount/ScanKeys 참조
    Dim tokDict As Object
    Set tokDict = JudgeDict(useKeys)
    Dim i As Long, t As String, jks() As String
    ReDim jks(LBound(vTokens) To UBound(vTokens))
    For i = LBound(vTokens) To UBound(vTokens)
        jks(i) = JudgeKey(CStr(vTokens(i)), useKeys)
        If Not tokDict.exists(jks(i)) Then tokDict(jks(i)) = vbNullString
    Next i
    rows = Membership(asset, tokDict, useKeys)

    ' 값 레인 후보: 미스 토큰의 파싱값 x 블록 서식 -> 우주 후보키
    ' (토큰과 겹치는 후보는 pass1이 이미 판정 - candDict에 넣지 않아 계수 중복 방지)
    Dim candDict As Object                    ' 후보의 판정 단위 -> 열의 실제 표기
    Set candDict = JudgeDict(useKeys)
    Dim candsByTok As Object                  ' 토큰 -> 후보키 vbNullChar 연결
    Set candsByTok = CreateObject("Scripting.Dictionary")

    Dim fmts As Collection, kind As Long, v As Double, dk As Double
    Dim f As Long, ck As String, jc As String, lst As String
    If bValueCorrection Then
        Set fmts = BlockFormats(asset)
        For i = LBound(vTokens) To UBound(vTokens)
            t = CStr(vTokens(i))
            If Len(tokDict(jks(i))) = 0 And Not candsByTok.exists(t) Then
                kind = modInputParse.ReadNotation(t, v)
                lst = ""
                If kind > 0 Then
                    For f = 1 To fmts.Count
                        ck = modColumnScan.RenderValueKey(v, CStr(fmts(f)))
                        ' 열의 표시도 표기 목록의 같은 종류일 때만 보정한다
                        If modInputParse.ReadNotation(ck, dk) <> kind Then ck = vbNullString
                        If Len(ck) > 0 Then
                            jc = JudgeKey(ck, useKeys)
                            If Not tokDict.exists(jc) Then
                                If Not candDict.exists(jc) Then candDict(jc) = vbNullString
                            End If
                            If InStr(1, vbNullChar & lst & vbNullChar, _
                                     vbNullChar & ck & vbNullChar) = 0 Then
                                If Len(lst) > 0 Then lst = lst & vbNullChar
                                lst = lst & ck
                            End If
                        End If
                    Next f
                End If
                If Len(lst) > 0 Then candsByTok(t) = lst
            End If
        Next i
    End If

    ' 후보는 열의 서식이 만든 글자라 열이 평범해도 평범하지 않을 수 있다 - 그러면 처음부터 매칭 키로 다시 한다
    If Not useKeys And candDict.Count > 0 Then
        If Not modTextKey.IsPlain(Join(candDict.Keys, vbNullString)) Then
            Set ExecuteScan = ExecuteScan(vTokens, asset, bValueCorrection, True)
            Exit Function
        End If
    End If

    ' pass 2: 후보키 멤버십 + 행수 합산 (실측 값 브리지 ~12ms, 후보 없으면 생략)
    If candDict.Count > 0 Then rows = rows + Membership(asset, candDict, useKeys)

    ' 취합: 원 토큰 순서대로 매칭/보정/누락 분류 (기존 계약과 동일)
    Dim parts() As String, d As Long, corr As String, anyHit As Boolean, sp As String
    For i = LBound(vTokens) To UBound(vTokens)
        t = CStr(vTokens(i))
        If Len(tokDict(jks(i))) > 0 Then
            AddSpellings matched, keyRank, tokDict(jks(i)), i - LBound(vTokens) + 1
            hits(jks(i)) = Empty
        ElseIf candsByTok.exists(t) Then
            parts = Split(candsByTok(t), vbNullChar)
            corr = ""
            anyHit = False
            For d = 0 To UBound(parts)
                ck = parts(d)
                jc = JudgeKey(ck, useKeys)
                If tokDict.exists(jc) Then
                    sp = tokDict(jc)          ' 토큰과 겹친 후보는 pass1 판정 재사용
                Else
                    sp = candDict(jc)
                End If
                If Len(sp) > 0 Then
                    AddSpellings matched, keyRank, sp, i - LBound(vTokens) + 1
                    hits(jc) = Empty
                    If Len(corr) > 0 Then corr = corr & ", "
                    corr = corr & ck
                    anyHit = True
                End If
            Next d
            If anyHit Then
                corrections(t) = corr
            Else
                missing.Add t
            End If
        Else
            missing.Add t
        End If
    Next i

Done:
    Set result("Matched") = matched
    Set result("Corrections") = corrections
    result("Missing") = Utilities.ToArray(missing)
    result("InputCount") = nTok
    result("MatchedRows") = rows
    result("MatchedCount") = hits.Count
    Set result("KeyRank") = keyRank
    Set ExecuteScan = result
End Function

' 판정 단위 키: 평범한 열과 검색어는 원문(텍스트 비교 Dictionary가 판정), 아니면 매칭 키(이진)
Private Function JudgeKey(ByVal s As String, ByVal useKeys As Boolean) As String
    If useKeys Then JudgeKey = modTextKey.MatchKey(s) Else JudgeKey = s
End Function

Private Function JudgeDict(ByVal useKeys As Boolean) As Object
    Set JudgeDict = CreateObject("Scripting.Dictionary")
    If Not useKeys Then JudgeDict.CompareMode = vbTextCompare
End Function

' 판정 단위 딕셔너리의 키마다 열의 표기를 값에 적고 매칭 행수를 돌려준다.
Private Function Membership(ByVal asset As clsColAsset, ByVal keyDict As Object, _
                            ByVal useKeys As Boolean) As Long
    Dim sp As String
    If useKeys Then
        If asset.HasRendered Then
            Membership = asset.ScanKeys(keyDict)
        Else
            Membership = IndexKeys(asset, keyDict)
        End If
    ElseIf keyDict.Count = 1 Then
        Membership = asset.ScanOne(CStr(keyDict.Keys()(0)), sp)      ' 토큰 1개: StrComp 직비교
        keyDict(keyDict.Keys()(0)) = sp
    Else
        Membership = asset.ScanCount(keyDict)
    End If
End Function

' 렌더 배열이 없는 자산(빈 범위/테스트)의 ScanKeys: 인덱스의 표기마다 매칭 키를 만들어 견준다.
Private Function IndexKeys(ByVal asset As clsColAsset, ByVal keyDict As Object) As Long
    Dim idx As Object, vKey As Variant, k As String
    Set idx = asset.RowCountByKey
    For Each vKey In idx.Keys
        If Len(vKey) > 0 Then
            k = modTextKey.MatchKey(CStr(vKey))
            If keyDict.exists(k) Then
                If Len(keyDict(k)) = 0 Then
                    keyDict(k) = CStr(vKey)
                Else
                    keyDict(k) = keyDict(k) & vbNullChar & vKey
                End If
                IndexKeys = IndexKeys + idx(vKey)
            End If
        End If
    Next vKey
End Function

' 스캔이 모은 열의 실제 표기(vbNullChar 구분)를 전부 적용 대상에 넣고, 처음 보는 표기에 순번을 적는다.
Private Sub AddSpellings(ByVal matched As Object, ByVal keyRank As Object, _
                         ByVal spellings As String, ByVal rank As Long)
    Dim parts() As String, i As Long
    parts = Split(spellings, vbNullChar)
    For i = 0 To UBound(parts)
        matched(parts(i)) = Empty
        If Not keyRank.exists(parts(i)) Then keyRank(parts(i)) = rank
    Next i
End Sub

' 자산 지문에서 블록 서식을 수집한다. 분할 실패 시 셀별 관측 서식을 사용한다.
Private Function BlockFormats(ByVal asset As clsColAsset) As Collection
    If Not asset.FallbackFormats Is Nothing Then
        Set BlockFormats = asset.FallbackFormats
        Exit Function
    End If
    Dim c As New Collection
    Dim sig As clsColSig
    Set sig = asset.Signature
    If sig.IsMixed Then
        Dim blk As Variant
        For Each blk In sig.Blocks
            c.Add CStr(blk(2))
        Next blk
    Else
        c.Add sig.FmtUniform
    End If
    Set BlockFormats = c
End Function

' 토큰 1개를 부분일치로 매칭한다. 성공 시 True.
' 표기 전수 스캔: 걸린 표기를 전부 모은다(적용은 여전히 정확한 표기 배열).
Private Function MatchToken(ByVal t As String, ByVal matched As Object, ByRef keys As Variant) As Boolean
    Dim k As Long
    For k = LBound(keys) To UBound(keys)
        If InStr(1, CStr(keys(k)), t, vbTextCompare) > 0 Then
            matched(keys(k)) = Empty
            MatchToken = True
        End If
    Next k
End Function

' shortcut: 합성 벤치의 보수적 기준. 실제 데이터에서 역전되면 기준만 재측정한다.
Private Function TryPartialAho(ByRef keys As Variant, ByRef tokens As Variant, _
                               ByVal matched As Object, ByVal missing As Collection) As Boolean
    Dim n As Long, count As Long, i As Long, total As Double, threshold As Long, cap As Long
    n = Utilities.ArrCount(tokens)
    If n < 10 Then Exit Function
    count = UBound(keys) - LBound(keys) + 1
    If count <= 1024 Then Exit Function
    For i = 0 To 31
        total = total + Len(CStr(keys(LBound(keys) + CLng(Fix(CDbl(i) * (count - 1) / 31)))))
    Next i
    If total <= 16 * 32 Then
        threshold = 10
    ElseIf total <= 64 * 32 Then
        threshold = 20
    Else
        threshold = 50
    End If
    If n < threshold Then Exit Function
    ' ASCII 대소문자 대응이 다른 로캘은 기존 텍스트 비교를 유지한다.
    If StrComp(LCase$("ABCDEFGHIJKLMNOPQRSTUVWXYZ"), "abcdefghijklmnopqrstuvwxyz", vbBinaryCompare) <> 0 Then Exit Function
    For i = LBound(tokens) To UBound(tokens)
        If Len(CStr(tokens(i))) = 0 Then Exit Function
        ' shortcut: 한글처럼 ASCII 밖 글자가 든 낱말은 낱말마다 표기를 훑는다(고유 5만 x 한글 낱말 10/50/200개 = 133/582/2,215 ms,
        ' ASCII 낱말 200개는 74 ms - 실측), 포함 검색에 한글 낱말 수십 개를 넣는 일이 생기면 전이표를 ASCII 밖으로 넓힌다
        ' (InStr vbTextCompare와 판정이 같은지 먼저 대조한다)
        If Not PartialAscii(CStr(tokens(i))) Then Exit Function
        ' 전이표 용량을 제한하고 큰 검색어 집합은 기존 경로로 보낸다.
        If Len(CStr(tokens(i))) > 8192 - cap Then Exit Function
        cap = cap + Len(CStr(tokens(i)))
    Next i
    PartialAho keys, tokens, matched, missing, cap
    TryPartialAho = True
End Function

Private Sub PartialAho(ByRef keys As Variant, ByRef tokens As Variant, _
                       ByVal result As Object, ByVal missing As Collection, ByVal cap As Long)
    Dim i As Long, j As Long, c As Long, s As Long, node As Long
    Dim n As Long, text As String, asciiKey As Boolean
    Dim goToState() As Long, fail() As Long, output() As Long, suffix() As Long
    Dim nextToken() As Long, queue() As Long, terminal As Long, v As Long, f As Long
    Dim head As Long, tail As Long, matched As Boolean, item As Long
    Dim tokenHit() As Boolean
    n = UBound(tokens) - LBound(tokens) + 1
    ReDim tokenHit(LBound(tokens) To UBound(tokens))
    ReDim goToState(0 To cap, 0 To 127)
    ReDim fail(0 To cap)
    ReDim output(0 To cap)
    ReDim suffix(0 To cap)
    ReDim nextToken(1 To n)
    ReDim queue(0 To cap)
    For i = LBound(tokens) To UBound(tokens)
        text = LCase$(CStr(tokens(i)))
        s = 0
        For j = 1 To Len(text)
            c = AscW(Mid$(text, j, 1))
            If goToState(s, c) = 0 Then
                node = node + 1
                goToState(s, c) = node
            End If
            s = goToState(s, c)
        Next j
        item = i - LBound(tokens) + 1
        nextToken(item) = output(s)
        output(s) = item
    Next i
    For c = 0 To 127
        If goToState(0, c) <> 0 Then
            queue(tail) = goToState(0, c)
            tail = tail + 1
        End If
    Next c
    Do While head < tail
        s = queue(head)
        head = head + 1
        For c = 0 To 127
            v = goToState(s, c)
            If v <> 0 Then
                f = goToState(fail(s), c)
                fail(v) = f
                If output(f) <> 0 Then
                    suffix(v) = f
                Else
                    suffix(v) = suffix(f)
                End If
                queue(tail) = v
                tail = tail + 1
            Else
                goToState(s, c) = goToState(fail(s), c)
            End If
        Next c
    Loop
    For i = LBound(keys) To UBound(keys)
        text = CStr(keys(i))
        matched = False
        asciiKey = PartialAscii(text)
        If asciiKey Then
            text = LCase$(text)
            s = 0
            For j = 1 To Len(text)
                c = AscW(Mid$(text, j, 1))
                s = goToState(s, c)
                terminal = s
                Do While terminal <> 0
                    item = output(terminal)
                    Do While item <> 0
                        tokenHit(item + LBound(tokens) - 1) = True
                        matched = True
                        item = nextToken(item)
                    Loop
                    terminal = suffix(terminal)
                Loop
            Next j
        Else
            For j = LBound(tokens) To UBound(tokens)
                If InStr(1, CStr(keys(i)), CStr(tokens(j)), vbTextCompare) > 0 Then
                    tokenHit(j) = True
                    matched = True
                End If
            Next j
        End If
        If matched Then result(keys(i)) = Empty
    Next i
    For i = LBound(tokens) To UBound(tokens)
        If Not tokenHit(i) Then missing.Add CStr(tokens(i))
    Next i
End Sub

Private Function PartialAscii(ByVal text As String) As Boolean
    Dim i As Long, c As Long
    For i = 1 To Len(text)
        c = AscW(Mid$(text, i, 1))
        If c < 32 Or c > 126 Then Exit Function
    Next i
    PartialAscii = True
End Function
