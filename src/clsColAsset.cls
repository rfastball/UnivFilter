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
' @desc 열 표시키 집합/값 지도/지문 보관 담당
Option Explicit

' 지연 우주(docs/tasks/2026-07-10_lazy_universe_design.md): 우주의 원본은 행별
' 렌더키 배열(RenderedVec)이고, 집합/지도는 그것에 대한 인덱스다. 인덱스를 요구하는
' 소비자(제외/부분일치/자가검증)가 처음 나타날 때 1회 지연 구축한다(고카디널 ~180ms).

' 표시 키 집합: AutoFilter가 실제로 매칭하는 문자열의 우주 (빈칸 제외)
Private mDisplays As clsSet
' 값 지도: CStr(Value2) -> 그 값을 렌더링하는 표시 키들의 vbNullChar 연결 문자열
' (숫자/날짜 셀만. clsSet 대신 문자열인 이유 = 값당 객체 생성 비용, modColumnScan 참조)
Private mValueMap As Object
' 행수 지도: 표시 키 -> 해당 키의 행수 (적용 자가검증용)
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
' 인덱스(집합/지도) 구축 완료 여부 - Init(주입)은 즉시 True, InitRendered는 지연.
Private mIndexesBuilt As Boolean

' @desc 스캔 산출물 주입받아 자산을 초기화함
Public Sub Init(ByVal displaySet As clsSet, ByVal valueMap As Object, _
                ByVal rowCountByKey As Object, ByVal lBlankCount As Long, _
                ByVal lRowCount As Long, ByVal sID As String, ByVal sig As clsColSig)
    Set mDisplays = displaySet
    Set mValueMap = valueMap
    Set mRowCountByKey = rowCountByKey
    mBlankCount = lBlankCount
    mRowCount = lRowCount
    mID = sID
    Set mSignature = sig
    mHasRendered = False
    Set mFallbackFormats = Nothing
    mIndexesBuilt = True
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
End Sub

Public Property Get FallbackFormats() As Collection
    Set FallbackFormats = mFallbackFormats
End Property

Public Property Get HasRendered() As Boolean
    HasRendered = mHasRendered
End Property

' @desc 변경 행 렌더키를 제자리 갱신하고 지문 교체함, 지연 인덱스는 무효화
' 증분 재렌더(modColumnScan.TryPatchAsset) 전용. 키는 (값, 서식)의 순수 함수라
' (P11/P12) 무변경 행의 키 재사용은 관측의 재사용이다. InitRendered 자산 전용.
Public Sub PatchRendered(ByRef rowsChanged() As Long, ByRef newKeys() As String, _
                         ByVal n As Long, ByVal blankDelta As Long, _
                         ByVal newSig As clsColSig)
    Dim j As Long
    For j = 1 To n
        mRenderedVec(rowsChanged(j)) = newKeys(j)
    Next j
    mBlankCount = mBlankCount + blankDelta
    Set mSignature = newSig
    ' 지연 인덱스 무효화 - 다음 소비자 접근 시 RenderedVec에서 재구축
    mIndexesBuilt = False
    Set mDisplays = Nothing
    Set mValueMap = Nothing
    Set mRowCountByKey = Nothing
End Sub


' @desc 키 딕셔너리 받아 렌더키 1패스 멤버십 표시 후 매칭 행수 반환
' 발견한 키는 keyDict(키)=True로 마킹한다. 배열 복사 없이 내부 배열을 직스캔
' (실측 91k행 dict 멤버십 ~55ms). InitRendered 자산 전용 - 인덱스를 구축하지 않는다.
Public Function ScanCount(ByVal keyDict As Object) As Long
    Dim n As Long, i As Long, k As String
    For i = 1 To mRowCount
        k = mRenderedVec(i)
        If Len(k) > 0 Then
            If keyDict.exists(k) Then
                keyDict(k) = True
                n = n + 1
            End If
        End If
    Next i
    ScanCount = n
End Function

' @desc 단일 키의 렌더키 1패스 멤버십 행수 반환, foundOut에 발견 여부 기록
' dict 해싱 없는 StrComp 직비교(실측 91k행 ~10ms) - 퀵필터 지배 사례(토큰 1개) 전용.
' @desc 행 번호(1..RowCount) 받아 그 행의 렌더키 반환, 빈칸 행은 빈 문자열 반환
Public Function RowKey(ByVal i As Long) As String
    RowKey = mRenderedVec(i)
End Function

Public Function ScanOne(ByVal key As String, ByRef foundOut As Boolean) As Long
    Dim n As Long, i As Long
    For i = 1 To mRowCount
        If StrComp(mRenderedVec(i), key, vbTextCompare) = 0 Then n = n + 1
    Next i
    foundOut = (n > 0)
    ScanOne = n
End Function

Public Property Get Displays() As clsSet
    EnsureIndexes
    Set Displays = mDisplays
End Property

Public Property Get ValueMap() As Object
    EnsureIndexes
    Set ValueMap = mValueMap
End Property

Public Property Get RowCountByKey() As Object
    EnsureIndexes
    Set RowCountByKey = mRowCountByKey
End Property

Public Property Get BlankCount() As Long
    BlankCount = mBlankCount
End Property

Public Property Get HasBlanks() As Boolean
    HasBlanks = (mBlankCount > 0)
End Property

Public Property Get RowCount() As Long
    RowCount = mRowCount
End Property

Public Property Get ID() As String
    ID = mID
End Property

Public Property Get Signature() As clsColSig
    Set Signature = mSignature
End Property

' @desc 표시 키 집합 받아 기대 가시 행수 반환, 미지 키는 0으로 집계
Public Function ExpectedRows(ByVal keySet As clsSet, ByVal bWithBlanks As Boolean) As Long
    EnsureIndexes
    Dim n As Long, vKey As Variant
    For Each vKey In keySet.KeysArray
        If mRowCountByKey.exists(vKey) Then n = n + mRowCountByKey(vKey)
    Next vKey
    If bWithBlanks Then n = n + mBlankCount
    ExpectedRows = n
End Function

' 지연 인덱스 구축: RenderedVec + 지문 ContentVec 1패스로 집합/값지도/행수지도 생성.
' 누적 규칙은 구 렌더 경로와 동일(빈칸 제외, Double만 값지도, 대소문자 무시 키).
Private Sub EnsureIndexes()
    If mIndexesBuilt Then Exit Sub

    Dim rowByKey As Object
    Set rowByKey = CreateObject("Scripting.Dictionary")
    rowByKey.CompareMode = vbTextCompare
    Dim vm As Object
    Set vm = CreateObject("Scripting.Dictionary")

    Dim v2 As Variant
    v2 = mSignature.ContentVec

    Dim i As Long, k As String
    For i = 1 To mRowCount
        If Not IsEmpty(v2(i, 1)) Then
            k = mRenderedVec(i)
            rowByKey(k) = rowByKey(k) + 1
            If VarType(v2(i, 1)) = vbDouble Then AppendVm vm, CStr(v2(i, 1)), k
        End If
    Next i

    Dim displays As New clsSet
    displays.LoadFromArray rowByKey.Keys

    Set mDisplays = displays
    Set mValueMap = vm
    Set mRowCountByKey = rowByKey
    mIndexesBuilt = True
End Sub

' 값 지도에 표시 키를 vbNullChar로 이어붙인다.
Private Sub AppendVm(ByVal vm As Object, ByVal vk As String, ByVal key As String)
    If vm.exists(vk) Then
        If InStr(1, vbNullChar & vm(vk) & vbNullChar, vbNullChar & key & vbNullChar) = 0 Then
            vm(vk) = vm(vk) & vbNullChar & key
        End If
    Else
        vm(vk) = key
    End If
End Sub
