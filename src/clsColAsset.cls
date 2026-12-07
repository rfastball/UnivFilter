VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsColAsset"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' SPDX-License-Identifier: MIT
' Copyright (c) 2026 JM - see LICENSE
' @desc 열 렌더키 배열/표기별 행수 지도/지문 보관 담당
' @depends clsColSig, modTextKey
Option Explicit

' 지연 우주(docs/tasks/2026-07-10_lazy_universe_design.md): 우주의 원본은 행별
' 렌더키 배열(RenderedVec)이고, 지도는 그것에 대한 인덱스다. 인덱스를 요구하는
' 소비자(제외/부분일치/자가검증)가 처음 나타날 때 1회 지연 구축한다(고카디널 ~180ms).

' 행수 지도: 표기 -> 그 표기의 행수 (빈칸 제외). 키 목록이 곧 열에 있는 표기의 우주다.
' 이진 비교다: AutoFilter는 전각/반각을 구분하므로(실측) 표기를 합치면 제외/부분일치의
' 조건에서 한쪽 표기가 빠져 그 행이 숨는다. 대소문자만 다른 표기는 둘 다 넘겨도 결과가 같다.
Private mRowCountByKey As Object
Private mBlankCount As Long
Private mRowCount As Long
Private mID As String
' 취득 시점 지문. GetColumnAsset이 반환 전 현재 지문과 Matches로 대조(신선도 관측).
Private mSignature As clsColSig
' 행별 표시키 배열(1..RowCount, 빈칸 행은 ""). InitRendered 경로에서만 보유.
Private mRenderedVec() As String
Private mHasRendered As Boolean
Private mFallbackFormats As Collection
' 인덱스(행수 지도) 구축 완료 여부 - Init(주입)은 즉시 True, InitRendered는 지연.
Private mIndexesBuilt As Boolean
' 행별 매칭 키 배열(1..RowCount, modTextKey.MatchKey). 평범하지 않은 글자가 낀 완전일치가 처음
' 나타날 때 지연 구축하고(10만 행 약 115 ms), 편집 뒤에는 바뀐 행만 다시 만든다.
Private mMatchKeys() As String
Private mHasKeys As Boolean
' 매칭 키가 같은 표기 묶음: 표기 -> 같은 묶음의 표기 전부(vbNullChar 구분, 자기 포함). 표기가 둘 이상인 묶음만 담는다.
' 부분일치가 처음 쓸 때 만들고(Nothing = 미구축) 인덱스와 함께 버린다.
Private mTwins As Object
' 열의 표시키가 전부 평범한 글자인지: 0 미확인, 1 평범, 2 아님
Private mPlain As Long

' @desc 스캔 산출물 주입받아 자산을 초기화함
Public Sub Init(ByVal rowCountByKey As Object, _
                ByVal lBlankCount As Long, ByVal lRowCount As Long, _
                ByVal sID As String, ByVal sig As clsColSig)
    Set mRowCountByKey = rowCountByKey
    mBlankCount = lBlankCount
    mRowCount = lRowCount
    mID = sID
    Set mSignature = sig
    mHasRendered = False
    Set mFallbackFormats = Nothing
    mIndexesBuilt = True
    Set mTwins = Nothing
    mHasKeys = False
    Erase mMatchKeys
    mPlain = 0
End Sub

' @desc 행별 렌더키 배열 주입받아 자산 초기화함, 인덱스는 최초 접근 시 지연 구축
Public Sub InitRendered(ByRef renderedVec() As String, ByVal lBlankCount As Long, _
                        ByVal lRowCount As Long, ByVal sID As String, ByVal sig As clsColSig, _
                        Optional ByVal fallbackFormats As Collection = Nothing)
    mRenderedVec = renderedVec
    mBlankCount = lBlankCount
    mRowCount = lRowCount
    mID = sID
    Set mSignature = sig
    mHasRendered = True
    Set mFallbackFormats = fallbackFormats
    mIndexesBuilt = False
    Set mTwins = Nothing
    mHasKeys = False
    Erase mMatchKeys
    mPlain = 0
End Sub

' @desc 셀별 폴백이 관측한 서식 목록 반환, 벌크 자산이면 Nothing
Public Property Get FallbackFormats() As Collection
    Set FallbackFormats = mFallbackFormats
End Property

' @desc 행별 렌더키 배열 보유 여부 반환, Init 주입 자산이면 False
Public Property Get HasRendered() As Boolean
    HasRendered = mHasRendered
End Property

' 증분 재렌더(modColumnScan.TryPatchAsset) 전용. 키는 (값, 서식)의 순수 함수라
' (P11/P12) 무변경 행의 키 재사용은 관측의 재사용이다. InitRendered 자산 전용.
' @desc 변경 행 렌더키를 제자리 갱신하고 지문 교체함, 지연 인덱스는 무효화
Public Sub PatchRendered(ByRef rowsChanged() As Long, ByRef newKeys() As String, _
                         ByVal n As Long, ByVal blankDelta As Long, _
                         ByVal newSig As clsColSig)
    Dim j As Long
    For j = 1 To n
        mRenderedVec(rowsChanged(j)) = newKeys(j)
        If mHasKeys Then mMatchKeys(rowsChanged(j)) = modTextKey.MatchKey(newKeys(j))
    Next j
    mBlankCount = mBlankCount + blankDelta
    Set mSignature = newSig
    ' 지연 인덱스 무효화 - 다음 소비자 접근 시 RenderedVec에서 재구축
    mIndexesBuilt = False
    Set mTwins = Nothing
    Set mRowCountByKey = Nothing
    mPlain = 0                                ' 평범 여부는 다음 완전일치가 다시 본다(10만 행 2 ms)
End Sub


' 발견한 키는 keyDict(키)에 열의 실제 표기를 적는다(미발견은 빈 문자열 그대로, 표기가
' 여럿이면 vbNullChar로 잇는다). 텍스트 비교는 전각/반각을 같게 보지만 AutoFilter는
' 구분한다(실측) - 조건에는 검색어가 아니라 열의 표기를 넘겨야 한다. 배열 복사 없이 내부 배열을
' 직스캔(실측 91k행 dict 멤버십 ~55ms). InitRendered 자산 전용 - 인덱스를 구축하지 않는다.
' @desc 키 딕셔너리 받아 렌더키 1패스 멤버십 표시 후 매칭 행수 반환
Public Function ScanCount(ByVal keyDict As Object) As Long
    Dim n As Long, i As Long, k As String
    For i = 1 To mRowCount
        k = mRenderedVec(i)
        If Len(k) > 0 Then
            If keyDict.exists(k) Then
                If keyDict(k) <> k Then keyDict(k) = AddSpelling(keyDict(k), k)
                n = n + 1
            End If
        End If
    Next i
    ScanCount = n
End Function

' @desc 행 번호(1..RowCount) 받아 그 행의 렌더키 반환, 빈칸 행은 빈 문자열 반환
Public Function RowKey(ByVal i As Long) As String
    RowKey = mRenderedVec(i)
End Function

' 결과내가 보이는 행에서 다시 맞출 때 쓴다. 숨은 행은 빈 표기가 되어 어떤 검색어에도 맞지 않는다.
' @desc 행별 보임 여부 받아 숨은 행의 표기를 비운 새 자산 반환, 렌더 배열 없으면 자기 자신 반환
Public Function VisibleOnly(ByRef visible() As Boolean) As clsColAsset
    Dim a As clsColAsset, vec() As String, i As Long
    If Not mHasRendered Then
        Set VisibleOnly = Me
        Exit Function
    End If
    vec = mRenderedVec
    For i = 1 To mRowCount
        If Not visible(i) Then vec(i) = vbNullString
    Next i
    ' 자동보정 후보는 보이는 행이 걸친 블록의 서식으로만 만든다(보이는 표만 복사한 기준에는 숨은 행의 서식이 없다)
    ' shortcut: 셀별 폴백 열은 서식과 행의 짝이 없어 열 전체의 서식을 쓴다, 그런 열에서 틀림이 보고되면 폴백이 행별 서식을 남기게 올린다
    Dim fmts As Collection, blk As Variant, r As Long
    Set fmts = mFallbackFormats
    If fmts Is Nothing Then
        If mSignature.IsMixed Then
            Set fmts = New Collection
            For Each blk In mSignature.Blocks
                For r = CLng(blk(0)) To CLng(blk(1))
                    If visible(r) Then fmts.Add CStr(blk(2)): Exit For
                Next r
            Next blk
        End If
    End If
    Set a = New clsColAsset
    a.InitRendered vec, mBlankCount, mRowCount, mID, mSignature, fmts
    If mHasKeys Then a.MaskMatchKeys mMatchKeys, visible
    Set VisibleOnly = a
End Function

' 매칭 키 배열을 다시 만들지 않고 물려받는다(10만 행 약 115 ms를 아낀다)
Friend Sub MaskMatchKeys(ByRef keys() As String, ByRef visible() As Boolean)
    Dim i As Long
    mMatchKeys = keys
    For i = 1 To mRowCount
        If Not visible(i) Then mMatchKeys(i) = vbNullString
    Next i
    mHasKeys = True
End Sub

' dict 해싱 없는 StrComp 직비교(실측 91k행 ~10ms) - 행 거르기 키 지배 사례(토큰 1개) 전용.
' spellingsOut은 ScanCount의 keyDict 값과 같은 꼴(미발견이면 빈 문자열).
' @desc 단일 키의 렌더키 1패스 멤버십 행수 반환, 열의 실제 표기를 spellingsOut에 기록
Public Function ScanOne(ByVal key As String, ByRef spellingsOut As String) As Long
    Dim n As Long, i As Long, last As String
    spellingsOut = vbNullString
    For i = 1 To mRowCount
        If StrComp(mRenderedVec(i), key, vbTextCompare) = 0 Then
            n = n + 1
            If mRenderedVec(i) <> last Then
                last = mRenderedVec(i)
                spellingsOut = AddSpelling(spellingsOut, last)
            End If
        End If
    Next i
    ScanOne = n
End Function

' 평범한 열과 평범한 검색어는 ScanOne/ScanCount(텍스트 비교)의 판정이 매칭 키와 같다. 열마다 1회 검사(10만 행 2 ms).
' @desc 열의 표시키가 전부 평범한 글자(ASCII 인쇄 문자, 한글 음절)인지 반환, 렌더 배열 없으면 False
Public Property Get IsPlain() As Boolean
    If mPlain = 0 Then
        mPlain = 2
        If mHasRendered Then
            If modTextKey.IsPlain(Join(mRenderedVec, vbNullString)) Then mPlain = 1
        End If
    End If
    IsPlain = (mPlain = 1)
End Property

' 폼 프리웜용: 첫 완전일치가 낼 구축 비용(10만 행 약 115 ms)을 폼을 띄운 직후로 옮긴다. 평범한 열은 만들지 않는다.
' @desc 평범하지 않은 글자가 든 열의 매칭 키 배열을 미리 만듦
Public Sub WarmMatchKeys()
    If Not mHasRendered Then Exit Sub
    If Not Me.IsPlain Then EnsureMatchKeys
End Sub

Private Sub EnsureMatchKeys()
    If mHasKeys Then Exit Sub
    If mRowCount = 0 Then Exit Sub
    ReDim mMatchKeys(1 To mRowCount)
    modTextKey.FillMatchKeys mRenderedVec, mMatchKeys
    mHasKeys = True
End Sub

' 부분일치는 표기마다 따로 판정하므로 엑셀이 같다고 보는 두 표기(5kg과 kg 기호, 역슬래시와 원화 기호, 소프트 하이픈이
' 낀 값) 중 하나만 걸릴 수 있다. 그러면 조건에 한쪽만 들어가는데 엑셀은 그 조건으로 다른 쪽 행도 보여, 포함은 거짓
' 경고가 뜨고 제외는 제외한 행이 그대로 보였다(docs/tasks/2026-12-04_match_key_impl.md "부분일치" - 이 Sub가 그 수정이다).
' 묶음은 한 번 만들어 둔다. 대부분의 열은 묶음이 없어 이후 실행은 비용이 없다.
' @desc 표기 집합 받아 매칭 키가 같은 열의 다른 표기를 그 집합에 더함
Public Sub AddKeyTwins(ByVal matched As Object)
    Dim v As Variant, parts() As String, i As Long
    EnsureTwins
    For Each v In mTwins.Keys
        If matched.exists(v) Then
            parts = Split(mTwins(v), vbNullChar)
            For i = 0 To UBound(parts)
                matched(parts(i)) = Empty
            Next i
        End If
    Next v
End Sub

Private Sub EnsureTwins()
    If Not mTwins Is Nothing Then Exit Sub
    Dim keys As Variant, k As Long, src() As String, mk() As String
    Dim byKey As Object, multi As Object, v As Variant, parts() As String, tw As Object
    EnsureIndexes
    ' 다 채운 뒤에 mTwins로 넘긴다 - 도중에 멈추면 다음 실행이 다시 만든다
    Set tw = CreateObject("Scripting.Dictionary")
    If mRowCountByKey.Count < 2 Then Set mTwins = tw: Exit Sub
    keys = mRowCountByKey.Keys
    ReDim src(0 To UBound(keys))
    ReDim mk(0 To UBound(keys))
    For k = 0 To UBound(keys)
        src(k) = keys(k)
    Next k
    modTextKey.FillMatchKeys src, mk
    Set byKey = CreateObject("Scripting.Dictionary")      ' 매칭 키 -> 표기들
    Set multi = CreateObject("Scripting.Dictionary")     ' 표기가 둘 이상인 매칭 키
    For k = 0 To UBound(keys)
        If LenB(mk(k)) > 0 Then
            If byKey.exists(mk(k)) Then
                byKey(mk(k)) = byKey(mk(k)) & vbNullChar & src(k)
                multi(mk(k)) = Empty
            Else
                byKey(mk(k)) = src(k)
            End If
        End If
    Next k
    For Each v In multi.Keys
        parts = Split(byKey(v), vbNullChar)
        For k = 0 To UBound(parts)
            tw(parts(k)) = byKey(v)
        Next k
    Next v
    Set mTwins = tw
End Sub

' ScanCount의 매칭 키 판: keyDict의 키는 modTextKey.MatchKey 값이고, 발견한 키의 값에 열의 실제 표기를
' 적는다(미발견은 빈 문자열 그대로, 여럿이면 vbNullChar로 잇는다). 빈 키(빈칸, 표시가 빈 셀)는 건너뛴다.
' 키 하나는 Dictionary 없이 직비교한다(실측 10만 행 1 ms 미만, 여럿은 31 ms). InitRendered 자산 전용.
' @desc 매칭 키 딕셔너리 받아 키 배열 1패스 멤버십 표시 후 매칭 행수 반환
Public Function ScanKeys(ByVal keyDict As Object) As Long
    Dim n As Long, i As Long, k As String, one As String, sp As String, last As String
    EnsureMatchKeys
    If keyDict.Count = 1 Then
        one = keyDict.Keys()(0)
        If LenB(one) = 0 Then Exit Function
        For i = 1 To mRowCount
            If mMatchKeys(i) = one Then
                n = n + 1
                If mRenderedVec(i) <> last Then
                    last = mRenderedVec(i)
                    sp = AddSpelling(sp, last)
                End If
            End If
        Next i
        keyDict(one) = sp
    Else
        For i = 1 To mRowCount
            k = mMatchKeys(i)
            If LenB(k) > 0 Then
                If keyDict.exists(k) Then
                    If keyDict(k) <> mRenderedVec(i) Then keyDict(k) = AddSpelling(keyDict(k), mRenderedVec(i))
                    n = n + 1
                End If
            End If
        Next i
    End If
    ScanKeys = n
End Function

' 표기 목록(vbNullChar 구분)에 새 표기를 덧붙인다. 이미 있으면 그대로 돌려준다.
Private Function AddSpelling(ByVal list As String, ByVal k As String) As String
    If Len(list) = 0 Then
        AddSpelling = k
    ElseIf InStr(1, vbNullChar & list & vbNullChar, vbNullChar & k & vbNullChar, vbBinaryCompare) > 0 Then
        AddSpelling = list
    Else
        AddSpelling = list & vbNullChar & k
    End If
End Function

' @desc 표기별 행수 지도 반환, 미구축이면 지연 구축 후 반환
Public Property Get RowCountByKey() As Object
    EnsureIndexes
    Set RowCountByKey = mRowCountByKey
End Property

' @desc 빈칸 행 수 반환
Public Property Get BlankCount() As Long
    BlankCount = mBlankCount
End Property

' @desc 빈칸 행 존재 여부 반환
Public Property Get HasBlanks() As Boolean
    HasBlanks = (mBlankCount > 0)
End Property

' @desc 열의 전체 행 수 반환
Public Property Get RowCount() As Long
    RowCount = mRowCount
End Property

' @desc 자산을 만들 때 받은 식별 문자열 반환
Public Property Get ID() As String
    ID = mID
End Property

' @desc 취득 시점의 열 지문 반환
Public Property Get Signature() As clsColSig
    Set Signature = mSignature
End Property

' @desc 표기 딕셔너리 받아 기대 가시 행수 반환, 미지 표기는 0으로 집계
Public Function ExpectedRows(ByVal keys As Object, ByVal bWithBlanks As Boolean) As Long
    EnsureIndexes
    Dim n As Long, vKey As Variant
    For Each vKey In keys.Keys
        If mRowCountByKey.exists(vKey) Then n = n + mRowCountByKey(vKey)
    Next vKey
    If bWithBlanks Then n = n + mBlankCount
    ExpectedRows = n
End Function

' 지연 인덱스 구축: RenderedVec + 지문 ContentVec 1패스로 행수 지도 생성(빈칸 제외, 표기 그대로).
Private Sub EnsureIndexes()
    If mIndexesBuilt Then Exit Sub

    Dim rowByKey As Object
    Set rowByKey = CreateObject("Scripting.Dictionary")

    Dim v2 As Variant
    v2 = mSignature.ContentVec

    Dim i As Long, k As String
    For i = 1 To mRowCount
        If Not IsEmpty(v2(i, 1)) Then
            k = mRenderedVec(i)
            rowByKey(k) = rowByKey(k) + 1
        End If
    Next i

    Set mRowCountByKey = rowByKey
    mIndexesBuilt = True
End Sub
