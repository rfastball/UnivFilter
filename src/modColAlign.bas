Attribute VB_Name = "modColAlign"
' SPDX-License-Identifier: MIT
' Copyright (c) 2026 JM - see LICENSE
' @desc 복사한 머리글 순서로 열을 앞에 모으고 나머지 숨기기 담당
' @depends modUnivFilter, modVisiblePaste, modInputParse, modColumnScan, modReport, ClipboardAPI, AutoCloseMsgAPI, Utilities
Option Explicit

' 정렬이 아니라 범위 부분의 열을 잘라내어 끼워 넣는다(docs/tasks/2026-12-03_col_align_design.md,
' 실측 docs/reference/2026-12-03_col_probe_findings.md P17~P19). 표에서도 되고 열 간 수식이 따라온다.
' 범위 부분만 옮기므로 표 밖의 셀은 움직이지 않는다. 너비와 숨김은 위치에 남아 직접 옮긴다.
' Range 변수는 옮겨진 셀을 따라가며 모양이 바뀐다(실측) - 옮긴 뒤에는 기억한 주소로 범위를 다시 잡는다.

Private Const PREVIEW_MAX As Long = 5
' 병합 칸 사이에 끼워 넣으면 오류 없이 병합이 풀리고 되돌려도 돌아오지 않는다(실측).
' 병합 칸의 열을 떼어 옮기면 1004다(P18). 옮길 것이 있고 범위에 병합이 있으면 시작하지 않는다
Private Const MERGED_MSG As String = "병합된 칸이 있는 표는 열을 옮길 수 없습니다. 병합을 푼 뒤 실행해 주세요."
Private Const FORMULA_MSG As String = "수식이 있는 표는 열을 옮길 수 없습니다. 수식을 값으로 바꾼 뒤 실행해 주세요."

' 마지막 열 맞춤의 실행 취소 상태
Private mHasUndo As Boolean
Private mWs As Worksheet
Private mAddr As String
Private mN As Long
Private mMoves() As Long, mMoveCount As Long
Private mHidden() As Boolean, mWidths() As Double
Private mFilterOn As Boolean    ' 이번 실행이 자동 필터를 켰는지
Private mHeadAfter As String    ' 맞춘 직후의 머리글 - 되돌리기 전에 표가 그대로인지 본다

' @desc 활성 셀의 표를 복사한 머리글대로 확인 후 맞춤
Public Sub ColAlign()
    Dim prevKey As XlEnableCancelKey, sMsg As String
    prevKey = Application.EnableCancelKey
    ' 계획은 머리글 한 줄만 읽고, 옮기기는 되거나 안 되거나 둘 중 하나여야 한다 - 처음부터 Esc를 막는다
    Application.EnableCancelKey = xlDisabled
    On Error GoTo Fail
    If TypeName(Selection) <> "Range" Then Notify "셀을 선택한 뒤 실행해 주세요.": GoTo Done

    Dim area As Range, turnOn As Boolean
    Set area = TargetArea(ActiveCell, turnOn, sMsg)
    If area Is Nothing Then Notify sMsg: GoTo Done

    Dim mode As Long, src As Range, sClip As String, names As Collection, plan As Object
    mode = Application.CutCopyMode
    If mode <> 0 Then Set src = modVisiblePaste.LinkSource()
    sClip = ClipboardAPI.GetClipboardText()
    Set names = HeaderNames(src, sClip)
    If names.Count = 0 Then Notify "머리글을 복사한 뒤 실행해 주세요.": GoTo Done
    Set plan = PlanAlign(area, names)
    If plan("Count") = 0 Then Notify "복사한 머리글과 이름이 같은 열이 없습니다.": GoTo Done
    If plan("Merged") Then Notify MERGED_MSG: GoTo Done
    If plan("Formula") Then Notify FORMULA_MSG: GoTo Done
    If plan("Aligned") Then
        modReport.ShowStatusBar "열 맞춤: 이미 복사한 머리글대로 맞춰져 있습니다."
        GoTo Done
    End If
    If MsgBox(ConfirmText(plan), vbOKCancel + vbDefaultButton1, "UnivFilter") <> vbOK Then GoTo Done

    Dim ok As Boolean
    Set src = OutsideSource(src, area)
    ok = ApplyAlign(area, plan, turnOn, sMsg)
    RestoreCopy src, mode, sClip
    If ok Then
        modReport.ShowStatusBar sMsg
        Application.OnUndo "열 맞춤 취소", Utilities.MacroRef("modColAlign.UndoAlign")
    Else
        AutoCloseMsgAPI.AutoCloseMsgBox_Popup sMsg, 3, "UnivFilter 알림"
    End If
Done:
    Application.EnableCancelKey = prevKey
    Exit Sub
Fail:
    AutoCloseMsgAPI.AutoCloseMsgBox_Popup "열 맞춤에 실패했습니다: " & Err.Description, 3, "오류"
    Resume Done
End Sub

' 표, 자동 필터 범위, 주변 데이터 영역 순. 표는 본문이 없어도(머리글만) 대상이다.
' 필터가 없는 일반 범위는 여기서 켜지 않는다 - turnOn을 받아 맞춤이 성공한 뒤에만 켠다(끌 일이 없다).
' @desc 대상 셀 받아 열 맞춤 대상 범위 반환, 대상 없으면 Nothing과 안내문 반환
Public Function TargetArea(ByVal cell As Range, ByRef turnOn As Boolean, ByRef sMsg As String) As Range
    Dim ws As Worksheet, lo As ListObject
    turnOn = False
    Set ws = cell.Worksheet
    If ws.ProtectContents Then
        sMsg = "보호된 시트라 열을 맞출 수 없습니다. 시트 보호를 해제한 뒤 실행해 주세요."
        Exit Function
    End If
    sMsg = "표 또는 머리글이 있는 데이터 범위 안에서 실행해 주세요."
    Set lo = cell.ListObject
    If Not lo Is Nothing Then
        If lo.ShowHeaders Then Set TargetArea = lo.Range
    ElseIf ws.AutoFilterMode Then
        If Not Intersect(cell, ws.AutoFilter.Range) Is Nothing Then Set TargetArea = ws.AutoFilter.Range
    Else
        Set TargetArea = modUnivFilter.AutoFilterCandidate(cell)
        turnOn = Not TargetArea Is Nothing
    End If
End Function

' 복사 중이면 Link 원본의 실제 값을 읽는다 - 숨긴 열로 시작하는 범위의 텍스트는 한 줄로 뭉쳐
' 첫 줄에 데이터가 섞인다(P15). 한 열짜리 세로 목록이면 그 목록, 아니면 첫 줄. 빈 칸은 버린다.
' @desc 복사 원본과 클립보드 텍스트 받아 머리글 이름 Collection 반환, 없으면 빈 Collection 반환
Public Function HeaderNames(ByVal src As Range, ByVal sClip As String) As Collection
    Dim out As New Collection, nR As Long, nC As Long, grid As Variant, i As Long
    If modVisiblePaste.SourceGrid(src, nR, nC, grid) Then
        If nC = 1 Then
            For i = 1 To nR
                AddName out, grid(i, 1)
            Next i
        Else
            For i = 1 To nC
                AddName out, grid(1, i)
            Next i
        End If
    Else
        Dim lines As Collection, f As Collection, fld As Variant, wide As Boolean
        Set lines = modInputParse.SplitGrid(sClip, True)
        For Each f In lines
            If f.Count > 1 Then wide = True
        Next f
        For Each f In lines
            For Each fld In f
                AddName out, fld
            Next fld
            ' 수동 숨김 행으로 시작한 복사는 앞에 빈 줄이 붙는다 - 이름이 나온 첫 줄까지 본다
            If wide Then
                If out.Count > 0 Then Exit For
            End If
        Next f
    End If
    Set HeaderNames = out
End Function

' 같은 이름의 머리글이 여럿이면 모두 가져오고 원래 순서를 지킨다. 비교는 앞뒤 공백/대소문자/줄바꿈 무시.
' @desc 대상 범위와 머리글 이름 받아 이동 계획 Dictionary 반환, 맞는 열 없으면 Count 0 반환
Public Function PlanAlign(ByVal area As Range, ByVal names As Collection) As Object
    Dim plan As Object, n As Long, c As Long, m As Long, k As Long, v As Variant
    Dim key1() As String, key2() As String, label() As String, taken() As Boolean, order() As Long
    Set plan = CreateObject("Scripting.Dictionary")
    n = area.Columns.Count
    ReDim key1(1 To n): ReDim key2(1 To n): ReDim label(1 To n): ReDim taken(1 To n): ReDim order(1 To n)
    For c = 1 To n
        v = area.Cells(1, c).Value2
        If Not IsError(v) Then
            label(c) = CStr(v)
            key1(c) = NormKey(v)
            ' 숫자/날짜 머리글은 보이는 글자로도 맞춘다(텍스트로 온 목록은 표시 문자열).
            ' 숨긴 열의 .Text는 빈 문자열이라(P5) 값과 서식으로 렌더한다
            If VarType(v) = vbDouble Then
                key2(c) = NormKey(modColumnScan.RenderValueKey(v, area.Cells(1, c).NumberFormatLocal))
                If Len(key2(c)) > 0 Then label(c) = key2(c)
            End If
        End If
    Next c

    Dim seen As Object, nm As Variant, key As String, hit As Boolean
    Dim shown As New Collection, missing As New Collection
    Set seen = CreateObject("Scripting.Dictionary")
    For Each nm In names
        key = NormKey(nm)
        If Len(key) > 0 And Not seen.Exists(key) Then
            seen(key) = True
            hit = False
            For c = 1 To n
                If Not taken(c) Then
                    If key1(c) = key Or key2(c) = key Then
                        m = m + 1
                        order(m) = c
                        taken(c) = True
                        hit = True
                        shown.Add label(c)
                    End If
                End If
            Next c
            If Not hit Then missing.Add CStr(nm)
        End If
    Next nm

    Dim needMove As Boolean, aligned As Boolean
    For k = 1 To m
        If order(k) <> k Then needMove = True
    Next k
    aligned = Not needMove
    If aligned Then
        For c = 1 To n
            If area.Columns(c).EntireColumn.Hidden <> (c > m) Then aligned = False
        Next c
    End If

    plan("Count") = m
    plan("Hide") = n - m
    plan("Order") = order
    Set plan("Shown") = shown
    Set plan("Missing") = missing
    plan("NeedMove") = needMove
    plan("Aligned") = aligned
    ' 숨김만으로 끝나면 조건을 건드리지 않는다
    plan("ClearsFilter") = False
    plan("Merged") = False
    plan("Formula") = False
    If needMove Then
        plan("ClearsFilter") = HasCriteria(area)
        plan("Merged") = HasMerge(area)
        plan("Formula") = Utilities.AnyFormula(BodyOf(area))
    End If
    Set PlanAlign = plan
End Function

' @desc 이동 계획 받아 확인 창 문구 반환
Public Function ConfirmText(ByVal plan As Object) As String
    Dim s As String
    s = "복사한 머리글대로 열을 맞춥니다." & vbCrLf & vbCrLf & _
        "  맞는 열: " & plan("Count") & "개 (" & Preview(plan("Shown")) & ")" & vbCrLf & _
        "  숨길 열: " & plan("Hide") & "개"
    If plan("Missing").Count > 0 Then s = s & vbCrLf & "  이 표에 없는 머리글: " & Preview(plan("Missing"))
    If plan("ClearsFilter") Then s = s & vbCrLf & "  필터 조건이 해제됩니다."
    ConfirmText = s
End Function

' @desc 대상 범위와 계획 받아 열을 옮기고 숨긴 뒤 성공 여부 반환, 실패 시 원래대로 되돌리고 False 반환
Public Function ApplyAlign(ByVal area As Range, ByVal plan As Object, ByVal turnOn As Boolean, _
                           ByRef sMsg As String) As Boolean
    Dim ws As Worksheet, addr As String, n As Long, m As Long, c As Long, k As Long, p As Long
    Dim order As Variant, cur() As Long, afAddr As String, errDesc As String, prevKey As XlEnableCancelKey
    Set ws = area.Worksheet
    addr = area.Address
    n = area.Columns.Count
    m = plan("Count")
    order = plan("Order")
    If plan("Merged") Then sMsg = MERGED_MSG: Exit Function
    If plan("Formula") Then sMsg = FORMULA_MSG: Exit Function
    prevKey = Application.EnableCancelKey
    ' 옮기는 도중에 끊기면 열이 반쯤 옮겨진 표가 남는다 - 끝까지 가거나 오류로 되돌리거나 둘 중 하나
    Application.EnableCancelKey = xlDisabled
    Utilities.OptimizedMode True
    On Error GoTo Fail

    mHasUndo = False
    Set mWs = ws
    mAddr = addr
    mN = n
    mMoveCount = 0
    mFilterOn = False
    ' 가장자리 자리는 두 번에 옮기므로 이동 기록은 열 수보다 많을 수 있다
    ReDim mMoves(1 To 2, 1 To 2 * n + 2): ReDim mHidden(1 To n): ReDim mWidths(1 To n)
    For c = 1 To n
        mHidden(c) = area.Columns(c).EntireColumn.Hidden
    Next c
    ' 필터로 숨은 행이 있으면 열 옮기기가 1004이고(P17), 시트 자동 필터를 켠 채 첫 열 자리에 끼워 넣으면
    ' 필터 범위가 오른쪽으로 밀린다(P18). 옮길 것이 있을 때만 조건을 풀고 시트 필터는 껐다 켠다
    If plan("NeedMove") Then afAddr = ReleaseFilter(area)
    area.EntireColumn.Hidden = False
    For c = 1 To n
        mWidths(c) = area.Columns(c).ColumnWidth
    Next c
    mHasUndo = True

    ' 목록 순서대로 k번째 맞는 열을 k번째 자리에 끼워 넣는다. cur(자리) = 원래 열 번호
    ReDim cur(1 To n)
    For c = 1 To n
        cur(c) = c
    Next c
    For k = 1 To m
        For p = k To n
            If cur(p) = order(k) Then Exit For
        Next p
        If p <> k Then
            MoveCol p, k, True
            For c = p To k + 1 Step -1
                cur(c) = cur(c - 1)
            Next c
            cur(k) = order(k)
        End If
    Next k
    Application.CutCopyMode = False

    For c = 1 To n
        If cur(c) <> c Then ws.Range(addr).Columns(c).ColumnWidth = mWidths(cur(c))
    Next c
    If m < n Then ws.Range(addr).Columns(m + 1).Resize(, n - m).EntireColumn.Hidden = True
    If Len(afAddr) > 0 Then
        ws.Range(afAddr).AutoFilter
    ElseIf turnOn Then
        ws.Range(addr).AutoFilter
        mFilterOn = True
    End If

    mHeadAfter = HeadKey(ws.Range(addr))
    sMsg = "열 맞춤: " & m & "개 열 표시, " & (n - m) & "개 숨김"
    If plan("Missing").Count > 0 Then sMsg = sMsg & ", 없는 머리글 " & plan("Missing").Count & "개"
    ApplyAlign = True
Done:
    Utilities.OptimizedMode False
    Application.EnableCancelKey = prevKey
    Exit Function
Fail:
    errDesc = Err.Description
    ' 처리기 안에서는 On Error가 듣지 않는다 - Resume으로 빠져나와 되돌리기 중 오류를 넘긴다
    Resume Recover
Recover:
    On Error Resume Next
    Application.CutCopyMode = False
    If mHasUndo Then Rollback
    mHasUndo = False
    If Len(afAddr) > 0 Then
        If Not ws.AutoFilterMode Then ws.Range(afAddr).AutoFilter
    End If
    sMsg = "열을 맞추지 못해 원래대로 두었습니다: " & errDesc
    If plan("ClearsFilter") Then sMsg = sMsg & vbCrLf & "필터 조건은 해제되었습니다."
    GoTo Done
End Function

' @desc 마지막 열 맞춤의 열 순서와 너비, 숨김을 되돌림
Public Sub UndoAlign()
    Dim sMsg As String
    If UndoCore(sMsg) Then
        modReport.ShowStatusBar sMsg
    ElseIf Len(sMsg) > 0 Then
        AutoCloseMsgAPI.AutoCloseMsgBox_Popup sMsg, 3, "UnivFilter 알림"
    End If
End Sub

' 풀린 필터 조건은 되돌리지 않는다(조건은 위치에 남아 잘못 옮기면 알아채기 어렵다 - P16).
' @desc 마지막 열 맞춤을 되돌리고 성공 여부 반환, 표가 바뀌었으면 되돌리지 않고 False 반환
Public Function UndoCore(ByRef sMsg As String) As Boolean
    Dim prevKey As XlEnableCancelKey
    If Not mHasUndo Then Exit Function
    mHasUndo = False
    prevKey = Application.EnableCancelKey
    Application.EnableCancelKey = xlDisabled
    On Error GoTo Fail
    ' 맞춘 뒤 열을 넣거나 지웠으면 기억한 자리가 다른 열이다 - 엉뚱한 열을 옮기지 않는다
    If HeadKey(mWs.Range(mAddr)) <> mHeadAfter Then
        sMsg = "열 맞춤 뒤에 표가 바뀌어 되돌리지 않았습니다."
        GoTo Done
    End If
    Utilities.OptimizedMode True
    Rollback
    If mFilterOn Then
        If mWs.AutoFilterMode Then
            If mWs.AutoFilter.Range.Address = mAddr Then mWs.AutoFilterMode = False
        End If
    End If
    sMsg = "열 맞춤을 취소했습니다."
    UndoCore = True
Done:
    Utilities.OptimizedMode False
    Application.EnableCancelKey = prevKey
    Exit Function
Fail:
    sMsg = "열 맞춤을 되돌리지 못했습니다: " & Err.Description
    Resume Done
End Function

' Range 변수는 옮겨진 셀을 따라가며 모양이 바뀐다(실측) - 대상 범위 안의 원본은 옮기기 전에 버린다.
' @desc 복사 원본과 대상 범위 받아 다시 복사할 수 있는 원본 반환, 대상 범위와 겹치면 Nothing 반환
Public Function OutsideSource(ByVal src As Range, ByVal area As Range) As Range
    If src Is Nothing Then Exit Function
    If src.Worksheet Is area.Worksheet Then
        If Not Intersect(src, area) Is Nothing Then Exit Function
    End If
    Set OutsideSource = src
End Function

' 열 옮기기와 필터 켜기는 복사 모드와 클립보드를 지운다(P17, P18). 원본을 다시 복사하고,
' 원본을 모르면(다른 프로그램의 텍스트, 대상 범위 안의 원본) 텍스트만 되살린다.
' @desc 복사 원본과 모드, 원래 텍스트 받아 복사 상태를 되살림
Public Sub RestoreCopy(ByVal src As Range, ByVal mode As Long, ByVal sClip As String)
    On Error Resume Next
    If ClipboardAPI.GetClipboardText() = sClip Then Exit Sub
    If Not src Is Nothing Then
        If mode = xlCut Then src.Cut Else src.Copy
    ElseIf Len(sClip) > 0 Then
        ClipboardAPI.SetClipboardText sClip
    End If
End Sub

Private Sub Notify(ByVal sMsg As String)
    AutoCloseMsgAPI.AutoCloseMsgBox_Popup sMsg, 2, "UnivFilter 알림"
End Sub

Private Sub AddName(ByVal out As Collection, ByVal v As Variant)
    If IsError(v) Then Exit Sub
    If Len(Trim$(CStr(v))) > 0 Then out.Add CStr(v)
End Sub

Private Function NormKey(ByVal v As Variant) As String
    If IsError(v) Then Exit Function
    NormKey = LCase$(Trim$(Replace(Replace(CStr(v), vbCr, " "), vbLf, " ")))
End Function

Private Function HeadKey(ByVal area As Range) As String
    Dim c As Long, s As String
    For c = 1 To area.Columns.Count
        s = s & vbTab & NormKey(area.Cells(1, c).Value2)
    Next c
    HeadKey = s
End Function

Private Function Preview(ByVal items As Collection) As String
    Dim it As Variant, i As Long, s As String
    For Each it In items
        i = i + 1
        If i > PREVIEW_MAX Then Exit For
        s = s & ", " & Replace(Replace(CStr(it), vbCr, " "), vbLf, " ")
    Next it
    Preview = Mid$(s, 3)
    If items.Count > PREVIEW_MAX Then Preview = Preview & " 외 " & (items.Count - PREVIEW_MAX) & "개"
End Function

' 머리글 아래의 본문. 여러 열에 걸친 범위 참조는 옮기면 글자가 바뀌어 되돌려도 안 돌아온다(실측) - 본문에 수식이 있으면 거절한다.
' 표의 요약 행은 구조적 참조라 열을 옮겨도 그대로여서 빼고 본다. 표 밖 수식은 보지 않는다.
Private Function BodyOf(ByVal area As Range) As Range
    If Not area.ListObject Is Nothing Then
        Set BodyOf = area.ListObject.DataBodyRange
    ElseIf area.Rows.Count > 1 Then
        Set BodyOf = area.Offset(1).Resize(area.Rows.Count - 1)
    End If
End Function

Private Function HasMerge(ByVal area As Range) As Boolean
    Dim v As Variant
    v = area.MergeCells
    If IsNull(v) Then HasMerge = True Else HasMerge = CBool(v)
End Function

' 대상이 표면 표 필터, 시트 자동 필터 범위면 그 필터. 다른 범위의 필터는 건드리지 않는다
Private Function AreaFilter(ByVal area As Range) As AutoFilter
    Dim ws As Worksheet
    If Not area.ListObject Is Nothing Then
        Set AreaFilter = area.ListObject.AutoFilter
    Else
        Set ws = area.Worksheet
        If ws.AutoFilterMode Then
            If ws.AutoFilter.Range.Address = area.Address Then Set AreaFilter = ws.AutoFilter
        End If
    End If
End Function

Private Function HasCriteria(ByVal area As Range) As Boolean
    Dim af As AutoFilter, f As Filter
    Set af = AreaFilter(area)
    If af Is Nothing Then Exit Function
    For Each f In af.Filters
        If f.On Then HasCriteria = True
    Next f
End Function

' 대상의 필터 조건을 푼다. 시트 자동 필터는 끄고 다시 켤 주소를 돌려준다(표 필터는 조건만 지우고 빈 문자열)
Private Function ReleaseFilter(ByVal area As Range) As String
    Dim af As AutoFilter
    Set af = AreaFilter(area)
    If af Is Nothing Then Exit Function
    If Not area.ListObject Is Nothing Then
        If af.FilterMode Then af.ShowAllData
    Else
        ReleaseFilter = af.Range.Address
        area.Worksheet.AutoFilterMode = False
    End If
End Function

' fromPos 자리의 열을 toPos 자리로 옮긴다. 범위의 바깥 가장자리(첫 열 앞, 마지막 열 뒤)에 끼워 넣은 열은
' 표 전체를 가리키던 범위 참조에서 빠진다(실측: =SUM(A2:E2)가 =SUM(C2:E2)로 줄고 되돌려도 안 돌아온다).
' 그래서 가장자리 자리는 바로 안쪽에 끼운 뒤 가장자리 열을 그 뒤로 넘긴다(두 번 이동, 참조 범위 유지).
' shortcut: 2열짜리 범위는 안쪽 자리가 없어 가장자리에 끼운다, 2열 표의 범위 참조까지 지켜야 하면 다른 방법이 필요
Private Sub MoveCol(ByVal fromPos As Long, ByVal toPos As Long, ByVal rec As Boolean)
    If fromPos = toPos Then Exit Sub
    If mN >= 3 Then
        If toPos = 1 Then
            If fromPos > 2 Then RawMove fromPos, 2, rec
            RawMove 1, 2, rec
            Exit Sub
        ElseIf toPos = mN Then
            If fromPos < mN - 1 Then RawMove fromPos, mN - 1, rec
            RawMove mN, mN - 1, rec
            Exit Sub
        End If
    End If
    RawMove fromPos, toPos, rec
End Sub

' 잘라내어 끼워 넣기 한 번. 실패 시 되돌릴 수 있게 한 번마다 기록한다
Private Sub RawMove(ByVal fromPos As Long, ByVal toPos As Long, ByVal rec As Boolean)
    mWs.Range(mAddr).Columns(fromPos).Cut
    mWs.Range(mAddr).Columns(IIf(toPos > fromPos, toPos + 1, toPos)).Insert Shift:=xlToRight
    If Not rec Then Exit Sub
    mMoveCount = mMoveCount + 1
    mMoves(1, mMoveCount) = fromPos
    mMoves(2, mMoveCount) = toPos
End Sub

' 이동 기록을 역순으로 되옮기고 너비와 숨김을 되돌린다
Private Sub Rollback()
    Dim i As Long, c As Long, afAddr As String
    If mMoveCount > 0 Then afAddr = ReleaseFilter(mWs.Range(mAddr))
    mWs.Range(mAddr).EntireColumn.Hidden = False
    For i = mMoveCount To 1 Step -1
        MoveCol mMoves(2, i), mMoves(1, i), False
    Next i
    Application.CutCopyMode = False
    For c = 1 To mN
        With mWs.Range(mAddr).Columns(c).EntireColumn
            If .ColumnWidth <> mWidths(c) Then .ColumnWidth = mWidths(c)
            If mHidden(c) Then .Hidden = True
        End With
    Next c
    If Len(afAddr) > 0 Then mWs.Range(afAddr).AutoFilter
End Sub
