Attribute VB_Name = "Test_Stack"
' SPDX-License-Identifier: MIT
' Copyright (c) 2026 JM - see LICENSE
' @desc 결과내(지금 보이는 표 안에서 거르기)의 결과와 알림 계약 테스트 담당
' @depends modFilterRun, modApply, modCache, modReport, modShortcuts, ClipboardAPI, LogShim
Option Explicit

' 설계: docs/tasks/2026-12-05_join_surface_design.md "결과내는 지금 보이는 표 안에서 거른다"
' 상황표: docs/reference/2026-12-05_stack_probe_findings.md (S, N, P, B 계열)

Private Const SH As String = "UF_StackTest"
Private Const SH2 As String = "UF_StackOracle"
Private Const MSG_NOT_VISIBLE As String = "목록의 값이 지금 보이는 행에는 없습니다." & vbCrLf & _
                                          "필터는 그대로 두었습니다."
Private Const MSG_NO_ROWS As String = "목록이 이 열의 값을 모두 담고 있습니다." & vbCrLf & _
                                      "제외하면 남는 행이 없어 필터는 그대로 두었습니다."

Private mTable As Boolean
Private mBlank As Boolean
Private mOdd As Boolean       ' 엑셀이 같게 보는 두 표기를 품목에 넣는다: id 11(서울)은 5kg, id 12(부산)는 킬로그램 기호, id 7(서울)은 1과 킬로그램 기호

' 기대: "=" 기준과 같고 경고 없음, "1" 보이는 행에 맞는 값 없음, "2" 제외하면 남는 행 없음,
' "손" 손으로 숨긴 행 경고, 그 밖은 경고에 적을 조건의 종류
' @desc 실측 상황표의 결과내가 보이는 표를 복사해 거른 결과와 같거나 경고한 행 수만큼만 더 보이는지 검증함
Public Sub Test_ST_Situations()
    Dim t As Variant
    On Error GoTo Fail
    For Each t In Array(False, True)
        mTable = t
        RunSituations
    Next t
Cleanup:
    mTable = False
    mBlank = False
    mOdd = False
    DropOne SH
    DropOne SH2
    modCache.ClearCache
    Exit Sub
Fail:
    LogShim.AssertEq "st_sit_error", "", Err.Description
    Resume Cleanup
End Sub

Private Sub RunSituations()
    Const L As String = vbLf
    mBlank = False
    Sc "n1_color", "color", 2, "감" & L & "귤", False, False, "색 필터"
    Sc "n2_color", "color", 2, "사과", False, False, "색 필터"
    Sc "n3_color_ex", "color", 2, "사과", True, False, "색 필터"
    Sc "n4_round", "round", 5, "100", False, False, "숫자 조건 필터"
    Sc "n5_icon_none", "icon", 6, "150" & L & "200", False, False, "1"
    Sc "n6_icon", "icon1", 6, "70" & L & "80" & L & "90", False, False, "="
    Sc "n7_top3", "top3", 3, "200", False, False, "="
    Sc "n8_top3", "top3", 3, "300" & L & "150", False, False, "="
    Sc "n9_cmp", "cmp", 3, "150", False, False, "="
    Sc "n10_list", "list", 2, "사과", False, False, "="
    Sc "n11_list_other", "list+other", 2, "사과" & L & "배", False, False, "="
    Sc "n12_color_other", "color+other", 2, "사과" & L & "감", False, False, "색 필터"
    Sc "n13_list_hand", "list+hide3", 2, "배", False, False, "손"
    Sc "n14_hand", "hide3", 2, "배", False, False, "손"
    Sc "n15_other_hand", "other+hide3", 2, "배" & L & "사과", False, False, "="
    Sc "n16_color_hand", "color+hide3", 2, "감" & L & "귤", False, False, "색 필터"
    Sc "n17_cmp_hand_ex", "cmp+hide4", 3, "150", True, False, "="
    Sc "n18_hidden_only", "color", 2, "망고", False, False, "1"
    Sc "n19_none_left", "list", 2, "사과" & L & "배" & L & "감", True, False, "2"
    Sc "n20_ex_not_visible", "list", 2, "망고", True, False, "1"
    Sc "k1_icon_hand", "icon1+hide4", 6, "150", False, False, "아이콘 필터"
    Sc "k2_top3_hand", "top3+hide2", 3, "200", False, False, "숫자 조건 필터"
    Sc "k3_avg_hand", "avg+hide2", 3, "200", False, False, "숫자 조건 필터"
    Sc "p1_partial", "list", 2, "과", False, True, "="
    Sc "p2_partial_ex", "other", 2, "도", True, True, "="
    Sc "p3_partial_color", "color", 2, "과", False, True, "색 필터"
    Sc "p4_partial_cmp", "cmp+other", 2, "과" & L & "배", False, True, "="
    mBlank = True
    Sc "n21_color_blank_ex", "color", 2, "사과", True, False, "색 필터"
    Sc "b1_blank_ex", "", 2, "사과", True, False, "="
    Sc "b2_listblank_ex", "listblank", 2, "배", True, False, "="
    Sc "b3_listblank", "listblank", 2, "사과", False, False, "="
    Sc "b5_other_ex", "other", 2, "사과" & L & "배", True, False, "="
    ' 평범하지 않은 글자가 든 열(매칭 키 경로): 숨은 행의 키가 보이는 쪽 다시 맞추기에 들면 빈 표기가 맞은 값이 되어 빈칸 행이 갈린다
    mOdd = True
    Sc "m1_odd_twin", "other", 2, "5kg", False, False, "="
    Sc "m2_odd_twin_ex", "other", 2, "5kg", True, False, "="
    Sc "m3_odd", "other", 2, "사과", False, False, "="
    Sc "m4_odd_ex", "other", 2, "사과", True, False, "="
    mOdd = False
    mBlank = False
    ' 자동보정을 켠 결과내: 100.4가 서식 0의 표시 100으로 보정된다
    Sc "v1_correction", "other", 5, "100.4", False, False, "=", True
End Sub

Private Sub Sc(ByVal tag As String, ByVal sPre As String, ByVal f As Long, ByVal sText As String, _
               ByVal bEx As Boolean, ByVal bPartial As Boolean, ByVal expect As String, _
               Optional ByVal bVC As Boolean = False)
    Dim ws As Worksheet, r As Object, before As String, after As String, oracle As String
    Dim others As String, n As Long, want As String
    tag = "st_" & IIf(mTable, "tbl_", "rng_") & tag
    Set ws = Build()
    Pre ws, sPre
    before = Ids(ws)
    others = OtherState(ws, f)
    Set r = modFilterRun.RunFilter(ws.Range(ws.Cells(2, f), ws.Cells(13, f)), ws.Range("A1:F13"), f, _
                                   sText, bEx, True, bPartial, bVC)
    after = Ids(ws)
    LogShim.AssertEq tag & "_err", "", CStr(r("ErrMsg"))
    LogShim.AssertEq tag & "_others", others, OtherState(ws, f)
    LogShim.AssertEq tag & "_selfcheck", "", CStr(r("SelfCheckNote"))
    If expect = "1" Or expect = "2" Then
        LogShim.AssertEq tag & "_noapply", IIf(expect = "1", MSG_NOT_VISIBLE, MSG_NO_ROWS), CStr(r("NoApplyMessage"))
        LogShim.AssertEq tag & "_unchanged", before, after
        Exit Sub
    End If
    LogShim.AssertEq tag & "_applied", "", CStr(r("NoApplyMessage"))
    Set ws = Build()
    Pre ws, sPre
    oracle = OracleIds(ws, f, sText, bEx, bPartial, bVC)
    ' 기준의 행은 모두 보이고, 더 보이는 행은 경고에 적은 수만큼이다
    LogShim.AssertEq tag & "_covers", "", Minus(oracle, after)
    n = CountIds(Minus(after, oracle))
    Select Case expect
    Case "="
        want = ""
        LogShim.AssertEq tag & "_same", oracle, after
    Case "손"
        want = "손으로 숨겨 둔 " & n & "행이 함께 보입니다."
    Case Else
        want = "이 열의 " & expect & "가 풀렸습니다." & vbCrLf & "한 열에 " & expect & _
               "와 값 필터를 함께 걸 수 없어, 숨어 있던 " & n & "행이 함께 보입니다."
    End Select
    If expect <> "=" Then LogShim.AssertEq tag & "_extra", True, n > 0
    LogShim.AssertEq tag & "_warn", want, CStr(r("WarningMessage"))
End Sub

' 기준: 지금 보이는 표만 새 시트에 복사해 새검색으로 거른 결과의 id
Private Function OracleIds(ByVal ws As Worksheet, ByVal f As Long, ByVal sText As String, _
                        ByVal bEx As Boolean, ByVal bPartial As Boolean, ByVal bVC As Boolean) As String
    Dim ws2 As Worksheet, n As Long
    DropOne SH2
    Set ws2 = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    ws2.Name = SH2
    ws.Range("A1:F13").SpecialCells(xlCellTypeVisible).Copy ws2.Range("A1")
    Application.CutCopyMode = False
    If ws2.ListObjects.Count > 0 Then ws2.ListObjects(1).Unlist
    n = ws2.Cells(ws2.Rows.Count, 1).End(xlUp).Row
    If n >= 2 Then
        ws2.Range("A1:F" & n).AutoFilter
        modFilterRun.RunFilter ws2.Range(ws2.Cells(2, f), ws2.Cells(n, f)), ws2.Range("A1:F" & n), f, _
                               sText, bEx, False, bPartial, bVC
        OracleIds = Ids(ws2, n)
    End If
    DropOne SH2
End Function

' 12행 x 6열(id, 품목, 수량, 지역, 반올림, 아이콘). 반올림 열은 서식 0에 100.4와 99.6이 섞여 표시가 같다.
' 품목의 id 1, 3, 5, 7, 11이 노란색이다(실측 문서의 표와 같다).
Private Function Build() As Worksheet
    Dim ws As Worksheet, v As Variant, i As Long, lo As ListObject
    DropOne SH
    modCache.ClearCache
    Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    ws.Name = SH
    ws.Range("A1:F1").Value = Array("id", "품목", "수량", "지역", "반올림", "아이콘")
    v = Array( _
        Array(1, "사과", 150, "부산", 100.4), Array(2, "사과", 200, "서울", 99.6), _
        Array(3, "배", 50, "서울", 100.4), Array(4, "배", 150, "서울", 99.6), _
        Array(5, "감", 300, "부산", 120), Array(6, "감", 120, "서울", 80), _
        Array(7, "귤", 200, "서울", 100.4), Array(8, "귤", 90, "부산", 99.6), _
        Array(9, "포도", 150, "서울", 130), Array(10, "포도", 70, "서울", 70), _
        Array(11, "사과", 80, "서울", 100.4), Array(12, "망고", 500, "부산", 99.6))
    For i = 0 To 11
        ws.Range("A" & i + 2 & ":E" & i + 2).Value = v(i)
        ws.Cells(i + 2, 6).Value = v(i)(2)
    Next i
    If mBlank Then ws.Range("B10:B11").ClearContents          ' id 9, 10의 품목을 비운다
    ws.Range("E2:E13").NumberFormat = "0"
    ws.Range("B2,B4,B6,B8,B12").Interior.Color = vbYellow
    If mOdd Then
        ws.Range("B8").Value = "1" & ChrW(&H338F)      ' 보이는 쪽에도 평범하지 않은 글자를 두어 다시 맞추기가 매칭 키를 쓰게 한다
        ws.Range("B12:B13").Value = Application.Transpose(Array("5kg", "5" & ChrW(&H338F)))
    End If
    If mBlank Then ws.Range("B10").Interior.Color = vbYellow  ' 빈칸 하나는 노랑(id 9), 하나는 색 없음(id 10)
    ws.Range("F2:F13").FormatConditions.AddIconSetCondition.IconSet = ThisWorkbook.IconSets(xl3Arrows)
    If mTable Then
        Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("A1:F13"), , xlYes)
        lo.TableStyle = ""
    Else
        ws.Range("A1:F13").AutoFilter
    End If
    Set Build = ws
End Function

Private Sub Pre(ByVal ws As Worksheet, ByVal sPre As String)
    Dim a As Range, p As Variant
    Set a = ws.Range("A1:F13")
    For Each p In Split(sPre, "+")
        Select Case p
        Case "list": a.AutoFilter Field:=2, Criteria1:=Array("사과", "배", "감"), Operator:=xlFilterValues
        Case "listblank": a.AutoFilter Field:=2, Criteria1:=Array("사과", "배", "="), Operator:=xlFilterValues
        Case "other": a.AutoFilter Field:=4, Criteria1:="서울"
        Case "cmp": a.AutoFilter Field:=3, Criteria1:=">100"
        Case "color": a.AutoFilter Field:=2, Criteria1:=vbYellow, Operator:=xlFilterCellColor
        Case "round": a.AutoFilter Field:=5, Criteria1:=">100"
        Case "icon": a.AutoFilter Field:=6, Criteria1:=ThisWorkbook.IconSets(xl3Arrows).Item(3), Operator:=xlFilterIcon
        Case "icon1": a.AutoFilter Field:=6, Criteria1:=ThisWorkbook.IconSets(xl3Arrows).Item(1), Operator:=xlFilterIcon
        Case "top3": a.AutoFilter Field:=3, Criteria1:="3", Operator:=xlTop10Items
        Case "avg": a.AutoFilter Field:=3, Criteria1:=xlFilterAboveAverage, Operator:=xlFilterDynamic
        Case "hide2": ws.Rows(3).Hidden = True
        Case "hide3": ws.Rows(4).Hidden = True
        Case "hide4": ws.Rows(5).Hidden = True
        End Select
    Next p
End Sub

Private Function Ids(ByVal ws As Worksheet, Optional ByVal lastRow As Long = 13) As String
    Dim r As Long, s As String
    For r = 2 To lastRow
        If Not ws.Rows(r).Hidden Then s = s & ws.Cells(r, 1).Value & " "
    Next r
    Ids = Trim$(s)
End Function

Private Function OtherState(ByVal ws As Worksheet, ByVal f As Long) As String
    Dim af As AutoFilter, i As Long, s As String
    If ws.ListObjects.Count > 0 Then Set af = ws.ListObjects(1).AutoFilter Else Set af = ws.AutoFilter
    For i = 1 To af.Filters.Count
        If i <> f Then
            If af.Filters(i).On Then s = s & i & ":" & af.Filters(i).Operator & " "
        End If
    Next i
    OtherState = s
End Function

' a에 있고 b에 없는 id
Private Function Minus(ByVal a As String, ByVal b As String) As String
    Dim v As Variant, s As String
    For Each v In Split(a, " ")
        If Len(v) > 0 Then
            If InStr(" " & b & " ", " " & v & " ") = 0 Then s = s & v & " "
        End If
    Next v
    Minus = Trim$(s)
End Function

Private Function CountIds(ByVal s As String) As Long
    If Len(s) > 0 Then CountIds = UBound(Split(s, " ")) + 1
End Function

Private Sub DropOne(ByVal sName As String)
    Dim prev As Boolean
    prev = Application.DisplayAlerts
    Application.DisplayAlerts = False
    On Error Resume Next
    ThisWorkbook.Worksheets(sName).Delete
    On Error GoTo 0
    Application.DisplayAlerts = prev
End Sub

' A열 a,b,c,d / B열 x,y,x,y 에 B=x를 건 표(보이는 행 a, c)
Private Function PrepXY() As Worksheet
    Dim ws As Worksheet
    DropOne SH
    modCache.ClearCache
    Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    ws.Name = SH
    Set PrepXY = ws
End Function

Private Function State(ByVal ws As Worksheet, ByVal lastRow As Long) As String
    Dim f As Excel.Filter, s As String, r As Long
    For Each f In ws.AutoFilter.Filters
        If f.On Then s = s & CStr(f.Criteria1) & "|" Else s = s & "-|"
    Next f
    For r = 2 To lastRow
        If Not ws.Rows(r).Hidden Then s = s & r & ","
    Next r
    State = s
End Function

' @desc 보이는 행에 맞는 값이 없는 포함과 남는 행이 없는 제외를 키가 걸지 않고 알리는지 검증함
Public Sub Test_ST_NoApplyRepro()
    Dim ws As Worksheet, r As Object, before As String
    Set ws = PrepXY()
    On Error GoTo Fail
    ws.Range("A1:B1").Value2 = Array("H", "K")
    ws.Range("A2:A5").Value2 = Application.Transpose(Array("a", "b", "c", "d"))
    ws.Range("B2:B5").Value2 = Application.Transpose(Array("x", "y", "x", "y"))
    ws.Range("A1:B5").AutoFilter Field:=2, Criteria1:="x"
    before = State(ws, 5)
    LogShim.AssertEq "st_repro_prep", "-|=x|2,4,", before
    ' 포함: b는 열에는 있지만 B=x로 숨은 행에만 있다
    ClipboardAPI.SetClipboardText "b"
    Set r = modShortcuts.KeyFilter(ws.Range("A2"), False, True)
    LogShim.AssertEq "st_repro_inc_msg", MSG_NOT_VISIBLE, CStr(r("NoApplyMessage"))
    LogShim.AssertEq "st_repro_inc_state", before, State(ws, 5)
    ' 제외: 보이는 a, c가 모두 목록에 있다
    ClipboardAPI.SetClipboardText "a" & vbCrLf & "c"
    Set r = modShortcuts.KeyFilter(ws.Range("A2"), True, True)
    LogShim.AssertEq "st_repro_ex_msg", MSG_NO_ROWS, CStr(r("NoApplyMessage"))
    LogShim.AssertEq "st_repro_ex_state", before, State(ws, 5)
    LogShim.AssertEq "st_repro_ex_clip", "a" & vbCrLf & "c", ClipboardAPI.GetClipboardText()
Cleanup:
    DropOne SH
    Exit Sub
Fail:
    LogShim.AssertEq "st_repro_error", "", Err.Description
    Resume Cleanup
End Sub

' @desc 숨은 행에만 있는 값과 없는 값을 따로 세어 상태 표시줄과 알림에 설계 문장대로 적고 클립보드는 그대로 두는지 검증함
Public Sub Test_ST_HiddenOnlyText()
    Dim ws As Worksheet, r As Object
    Const LIST3 As String = "사과" & vbCrLf & "감" & vbCrLf & "망고"
    Set ws = PrepXY()
    On Error GoTo Fail
    ws.Range("A1:B1").Value2 = Array("품목", "지역")
    ws.Range("A2:A4").Value2 = Application.Transpose(Array("사과", "감", "배"))
    ws.Range("B2:B4").Value2 = Application.Transpose(Array("서울", "부산", "서울"))
    ws.Range("A1:B4").AutoFilter Field:=2, Criteria1:="서울"
    ClipboardAPI.SetClipboardText LIST3
    Set r = modShortcuts.KeyFilter(ws.Range("A2"), False, True)
    LogShim.AssertEq "st_hidden_inc_status", "행 거르기: 1건 찾음(1행), 숨은 행에만 1건, 없는 값 1건", modReport.StatusLine(r)
    LogShim.AssertEq "st_hidden_inc_msg", "다음 1건은 지금 숨은 행에만 있습니다:" & vbCrLf & "- 감" & vbCrLf & _
                     "다음 1건은 이 열에 없습니다:" & vbCrLf & "- 망고" & vbCrLf, CStr(r("MissingMessage"))
    LogShim.AssertEq "st_hidden_inc_rows", "=사과|=서울|2,", State(ws, 4)
    LogShim.AssertEq "st_hidden_inc_clip", LIST3, ClipboardAPI.GetClipboardText()
    ' 제외·결과내도 같은 문구다(없는 값의 나열은 지금처럼 포함 전용)
    modApply.ResetFilters ws.Range("A1:B4")
    ws.Range("A1:B4").AutoFilter Field:=2, Criteria1:="서울"
    Set r = modShortcuts.KeyFilter(ws.Range("A2"), True, True)
    LogShim.AssertEq "st_hidden_ex_status", "행 거르기: 1건 제외, 숨은 행에만 1건, 없는 값 1건", modReport.StatusLine(r)
    LogShim.AssertEq "st_hidden_ex_msg", "다음 1건은 지금 숨은 행에만 있습니다:" & vbCrLf & "- 감" & vbCrLf, _
                     CStr(r("MissingMessage"))
    LogShim.AssertEq "st_hidden_ex_rows", "=배|=서울|4,", State(ws, 4)
    LogShim.AssertEq "st_hidden_ex_clip", LIST3, ClipboardAPI.GetClipboardText()
Cleanup:
    DropOne SH
    Exit Sub
Fail:
    LogShim.AssertEq "st_hidden_error", "", Err.Description
    Resume Cleanup
End Sub

' @desc 창의 목록 순서 정렬을 켠 결과내가 보이는 행에서 맞은 행만 목록 순서로 놓는지 검증함
Public Sub Test_ST_SortStack()
    Dim ws As Worksheet, r As Object, i As Long, s As String
    Set ws = PrepXY()
    On Error GoTo Fail
    ws.Range("A1:B1").Value2 = Array("H", "K")
    ws.Range("A2:A6").Value2 = Application.Transpose(Array("c", "a", "b", "d", "a"))
    ws.Range("B2:B6").Value2 = Application.Transpose(Array("x", "x", "y", "x", "y"))
    ws.Range("A1:B6").AutoFilter Field:=2, Criteria1:="x"
    Set r = modFilterRun.RunFilter(ws.Range("A2:A6"), ws.Range("A1:B6"), 1, "d" & vbLf & "b" & vbLf & "a", _
                                   False, True, False, bPasteOrder:=True)
    LogShim.AssertEq "st_sort_status", "행 거르기: 2건 찾음(2행), 숨은 행에만 1건, 목록 순서로 정렬", modReport.StatusLine(r)
    For i = 2 To 6
        If Not ws.Rows(i).Hidden Then s = s & ws.Cells(i, 1).Value2 & ","
    Next i
    LogShim.AssertEq "st_sort_order", "d,a,", s
    LogShim.AssertEq "st_sort_warn", "", CStr(r("WarningMessage"))
Cleanup:
    DropOne SH
    Exit Sub
Fail:
    LogShim.AssertEq "st_sort_error", "", Err.Description
    Resume Cleanup
End Sub

' @desc 255자 넘는 값과 65,536개 한도에서 결과내가 걸거나, 걸지 못하면 표를 그대로 두는지 검증함
Public Sub Test_ST_LongAndCap()
    Dim ws As Worksheet, r As Object, lng As String, before As String, v() As Variant, i As Long
    Const N_CAP As Long = 65538
    Set ws = PrepXY()
    On Error GoTo Fail
    lng = String$(300, "x")
    ws.Range("A1:B1").Value2 = Array("H", "K")
    ws.Range("A2:A5").Value2 = Application.Transpose(Array(lng, "a", "c", "b"))
    ws.Range("B2:B5").Value2 = Application.Transpose(Array("x", "x", "x", "y"))
    ws.Range("A1:B5").AutoFilter Field:=2, Criteria1:="x"
    before = State(ws, 5)
    ' 제외하고 남길 보이는 값에 긴 값과 짧은 값이 섞이면 정확히 걸 수 없어 그대로 둔다
    Set r = modFilterRun.RunFilter(ws.Range("A2:A5"), ws.Range("A1:B5"), 1, "c", True, True, False)
    LogShim.AssertEq "st_long_ex_refused", True, InStr(r("ErrMsg"), "255자를 넘는 값") > 0
    LogShim.AssertEq "st_long_ex_unchanged", before, State(ws, 5)
    ' 긴 값 하나만 남기면 등호 조건으로 건다
    Set r = modFilterRun.RunFilter(ws.Range("A2:A5"), ws.Range("A1:B5"), 1, lng, False, True, False)
    LogShim.AssertEq "st_long_inc_scalar", "2,", Mid$(State(ws, 5), InStrRev(State(ws, 5), "|") + 1)
    LogShim.AssertEq "st_long_inc_scalar_warn", "", CStr(r("WarningMessage"))
    ' 긴 값과 짧은 값을 함께 포함하면 긴 값이 빠지고 지금처럼 알린다(새검색과 같다)
    modApply.ResetFilters ws.Range("A1:B5")
    ws.Range("A1:B5").AutoFilter Field:=2, Criteria1:="x"
    Set r = modFilterRun.RunFilter(ws.Range("A2:A5"), ws.Range("A1:B5"), 1, lng & vbLf & "a", False, True, False)
    LogShim.AssertEq "st_long_inc_drop_warn", "255자를 초과하는 값 1건은 필터에 반영되지 못했습니다.", CStr(r("WarningMessage"))
    LogShim.AssertEq "st_long_inc_drop_rows", "3,", Mid$(State(ws, 5), InStrRev(State(ws, 5), "|") + 1)

    ' 65,536개 한도: 남길 표기는 열 전체가 아니라 보이는 표기라, 열은 한도를 넘어도 보이는 표기가 안이면 건다
    ws.AutoFilterMode = False
    ws.Cells.Clear
    modCache.ClearCache
    ReDim v(1 To N_CAP + 1, 1 To 2)
    v(1, 1) = "H": v(1, 2) = "K"
    For i = 1 To N_CAP
        v(i + 1, 1) = "k" & i
        v(i + 1, 2) = IIf(i = N_CAP, "y", "x")
    Next i
    ws.Range("A1").Resize(N_CAP + 1, 2).Value2 = v
    ws.Range("A1").Resize(N_CAP + 1, 2).AutoFilter Field:=2, Criteria1:="x"
    Set r = modFilterRun.RunFilter(ws.Range("A2").Resize(N_CAP), ws.Range("A1").Resize(N_CAP + 1, 2), 1, "k1", _
                                   True, True, False)
    LogShim.AssertEq "st_cap_visible_ok", "", CStr(r("ErrMsg"))
    LogShim.AssertEq "st_cap_visible_rows", CLng(N_CAP - 2), modApply.CountVisibleRows(ws.Range("A1").Resize(N_CAP + 1, 2))
    ' 보이는 표기가 한도를 넘으면 적용 전에 거부하고 표를 그대로 둔다
    modApply.ResetFilters ws.Range("A1").Resize(N_CAP + 1, 2)
    Set r = modFilterRun.RunFilter(ws.Range("A2").Resize(N_CAP), ws.Range("A1").Resize(N_CAP + 1, 2), 1, "k1", _
                                   True, True, False)
    LogShim.AssertEq "st_cap_refused", True, InStr(r("ErrMsg"), "65,536") > 0
    LogShim.AssertEq "st_cap_unchanged", CLng(N_CAP), modApply.CountVisibleRows(ws.Range("A1").Resize(N_CAP + 1, 2))
    LogShim.AssertEq "st_cap_no_condition", False, ws.AutoFilter.Filters(1).On
Cleanup:
    DropOne SH
    modCache.ClearCache
    Exit Sub
Fail:
    LogShim.AssertEq "st_long_error", "", Err.Description
    Resume Cleanup
End Sub

' @desc 긴 값 탈락, 열 숨김, 자동보정 서식, 한 행 표, 날짜 필터에서 결과내의 알림과 결과를 검증함
Public Sub Test_ST_Edges()
    Dim ws As Worksheet, r As Object, lng As String, before As String, lo As ListObject, sDate As String
    Set ws = PrepXY()
    On Error GoTo Fail
    ' 1) 255자 넘어 빠진 표기의 행은 기대에서 빠진다: 손으로 숨긴 a가 다시 보이면 경고한다
    lng = String$(300, "x")
    ws.Range("A1:B1").Value2 = Array("H", "K")
    ws.Range("A2:A5").Value2 = Application.Transpose(Array(lng, "a", "a", "c"))
    ws.Range("B2:B5").Value2 = Application.Transpose(Array("p", "q", "r", "s"))
    ws.Range("A1:B5").AutoFilter
    ws.Rows(4).Hidden = True
    Set r = modFilterRun.RunFilter(ws.Range("A2:A5"), ws.Range("A1:B5"), 1, lng & vbLf & "a", False, True, False)
    LogShim.AssertEq "st_edge_long_hand_warn", "255자를 초과하는 값 1건은 필터에 반영되지 못했습니다." & vbCrLf & _
                     "손으로 숨겨 둔 1행이 함께 보입니다.", CStr(r("WarningMessage"))

    ' 2) 필터 범위의 열이 모두 숨어도 행의 숨김으로 보이는 행을 가려 건다(보이는 행 수는 셀 수 없어 괄호를 생략한다)
    Set ws = PrepXY()
    ws.Range("A1:B1").Value2 = Array("H", "K")
    ws.Range("A2:A4").Value2 = Application.Transpose(Array("a", "c", "b"))
    ws.Range("B2:B4").Value2 = Application.Transpose(Array("x", "x", "y"))
    ws.Range("A1:B4").AutoFilter Field:=2, Criteria1:="x"
    ws.Columns("A:B").Hidden = True
    Set r = modFilterRun.RunFilter(ws.Range("A2:A4"), ws.Range("A1:B4"), 1, "a", False, True, False)
    LogShim.AssertEq "st_edge_cols_hidden_applied", "", CStr(r("NoApplyMessage"))
    LogShim.AssertEq "st_edge_cols_hidden_rows", "=a|=x|2,", State(ws, 4)
    LogShim.AssertEq "st_edge_cols_hidden_status", "행 거르기: 1건 찾음", modReport.StatusLine(r)
    LogShim.AssertEq "st_edge_cols_hidden_warn", "", CStr(r("WarningMessage"))

    ' 3) 자동보정은 숨은 행에만 있는 서식(#,##0)으로 맞추지 않는다
    Set ws = PrepXY()
    ws.Range("A1:B1").Value2 = Array("H", "K")
    ws.Range("A2:A4").Value2 = Application.Transpose(Array("x", "y", "x"))
    ws.Range("B2").NumberFormat = "@"
    ws.Range("B2").Value = "1,000"
    ws.Range("B3").NumberFormat = "#,##0"
    ws.Range("B3").Value = 1000
    ws.Range("B4").Value = "x"
    ws.Range("A1:B4").AutoFilter Field:=1, Criteria1:="x"
    before = State(ws, 4)
    Set r = modFilterRun.RunFilter(ws.Range("B2:B4"), ws.Range("A1:B4"), 2, "1000", False, True, False, True)
    LogShim.AssertEq "st_edge_vc_hidden_fmt", MSG_NOT_VISIBLE, CStr(r("NoApplyMessage"))
    LogShim.AssertEq "st_edge_vc_hidden_fmt_state", before, State(ws, 4)

    ' 4) 본문이 한 행인 표에서 그 행이 숨어 있으면 걸지 않는다
    Set ws = PrepXY()
    ws.Range("A1:B1").Value2 = Array("H", "K")
    ws.Range("A2:B2").Value2 = Array("a", "b")
    Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("A1:B2"), , xlYes)
    ws.Rows(2).Hidden = True
    Set r = modFilterRun.RunFilter(lo.ListColumns(1).DataBodyRange, lo.Range, 1, "a", False, True, False)
    LogShim.AssertEq "st_edge_one_row", MSG_NOT_VISIBLE, CStr(r("NoApplyMessage"))
    LogShim.AssertEq "st_edge_one_row_hidden", True, ws.Rows(2).Hidden

    ' 5) 동적 날짜 조건(올해)이 풀리면 날짜 필터로 적는다
    Set ws = PrepXY()
    ws.Range("A1:B1").Value2 = Array("D", "K")
    ws.Range("A2:A4").Value = Application.Transpose(Array(Date, Date, DateSerial(Year(Date) - 3, 1, 1)))
    ws.Range("A2:A4").NumberFormat = "yyyy-mm-dd"
    ws.Range("B2:B4").Value2 = Application.Transpose(Array("x", "y", "z"))
    ws.Range("A1:B4").AutoFilter Field:=1, Criteria1:=xlFilterThisYear, Operator:=xlFilterDynamic
    ws.Rows(3).Hidden = True
    sDate = Format$(Date, "yyyy-mm-dd")
    Set r = modFilterRun.RunFilter(ws.Range("A2:A4"), ws.Range("A1:B4"), 1, sDate, False, True, False)
    LogShim.AssertEq "st_edge_date_warn", "이 열의 날짜 필터가 풀렸습니다." & vbCrLf & _
                     "한 열에 날짜 필터와 값 필터를 함께 걸 수 없어, 숨어 있던 1행이 함께 보입니다.", _
                     CStr(r("WarningMessage"))
Cleanup:
    DropOne SH
    modCache.ClearCache
    Exit Sub
Fail:
    LogShim.AssertEq "st_edge_error", "", Err.Description
    Resume Cleanup
End Sub
