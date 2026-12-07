Attribute VB_Name = "Test_VisiblePaste"
' SPDX-License-Identifier: MIT
' Copyright (c) 2026 JM - see LICENSE
' @desc 보이는 칸 붙여넣기의 대상/원본/실행 취소 계약 테스트 담당
' @depends modVisiblePaste, modCopySource, modUnivFilter, modReport, ClipboardAPI, LogShim
Option Explicit

Private Const SHEET_NAME As String = "UF_VisPasteTest"
Private Const X4 As String = "x1" & vbCrLf & "x2" & vbCrLf & "x3" & vbCrLf & "x4" & vbCrLf

' @desc 필터/수동 숨김/표에서 블록이 보이는 행에만 들어가고 숨은 행은 그대로인지 검증함
Public Sub Test_VP_HiddenModes()
    Dim mode As Variant, ws As Worksheet, msg As String
    For Each mode In Array("filter", "hidden", "table")
        Set ws = PrepSheet(CStr(mode))
        LogShim.AssertEq "vp_" & mode & "_ok", True, modVisiblePaste.PasteVisible(ws.Range("C2"), X4, msg)
        LogShim.AssertEq "vp_" & mode & "_cells", "x1,_,x2,_,x3,_,x4,_", DumpC(ws)
        LogShim.AssertEq "vp_" & mode & "_msg", "보이는 칸 붙여넣기: 4행 x 1열", msg
    Next mode
    DropSheet
End Sub

' @desc 필터 범위의 남은 보이는 행보다 많으면 아무것도 쓰지 않는지 검증함
Public Sub Test_VP_Overflow()
    Dim ws As Worksheet, msg As String
    Set ws = PrepSheet("filter")
    LogShim.AssertEq "vp_over_ok", False, modVisiblePaste.PasteVisible(ws.Range("C4"), X4, msg)
    LogShim.AssertEq "vp_over_cells", "_,_,_,_,_,_,_,_", DumpC(ws)
    LogShim.AssertEq "vp_over_msg", True, InStr(msg, "보이는 행보다 많아") > 0
    DropSheet
End Sub

' 설계 D1: 키 A, B, C, B, D를 A, B, D로 거르면 보이는 행은 2(A), 3(B), 5(B), 6(D)이고 7~9행은 숨는다.
' @desc 붙인 뒤 필터 범위에 남은 보이는 행만 알리고 필터 범위 밖에서는 알리지 않는지 검증함
Public Sub Test_VP_RowsLeft()
    Dim ws As Worksheet, msg As String, mode As Variant
    Const V2 As String = "10" & vbCrLf & "20" & vbCrLf
    Const V3 As String = V2 & "40" & vbCrLf
    For Each mode In Array("filter", "table")
        Set ws = PrepSheet("none")
        ws.Range("A2:A9").Value2 = Application.Transpose(Array("A", "B", "C", "B", "D", "E", "F", "G"))
        If mode = "filter" Then
            ws.Range("A1:C9").AutoFilter Field:=1, Criteria1:=Array("A", "B", "D"), Operator:=xlFilterValues
        Else
            ws.ListObjects.Add(xlSrcRange, ws.Range("A1:C9"), , xlYes).Range.AutoFilter _
                Field:=1, Criteria1:=Array("A", "B", "D"), Operator:=xlFilterValues
        End If
        LogShim.AssertEq "vp_left_" & mode & "_d1", True, modVisiblePaste.PasteVisible(ws.Range("C2"), V3, msg)
        LogShim.AssertEq "vp_left_" & mode & "_d1_cells", "10,20,_,40,_,_,_,_", DumpC(ws)
        LogShim.AssertEq "vp_left_" & mode & "_d1_msg", "보이는 칸 붙여넣기: 3행 x 1열, 아래에 보이는 행 1개 남음", msg
        LogShim.AssertEq "vp_left_" & mode & "_fit", True, modVisiblePaste.PasteVisible(ws.Range("C2"), V3 & "50" & vbCrLf, msg)
        LogShim.AssertEq "vp_left_" & mode & "_fit_msg", "보이는 칸 붙여넣기: 4행 x 1열", msg
        LogShim.AssertEq "vp_left_" & mode & "_mid", True, modVisiblePaste.PasteVisible(ws.Range("C3"), V2, msg)
        LogShim.AssertEq "vp_left_" & mode & "_mid_msg", "보이는 칸 붙여넣기: 2행 x 1열, 아래에 보이는 행 1개 남음", msg
        LogShim.AssertEq "vp_left_" & mode & "_mid_fit", True, modVisiblePaste.PasteVisible(ws.Range("C5"), V2, msg)
        LogShim.AssertEq "vp_left_" & mode & "_mid_fit_msg", "보이는 칸 붙여넣기: 2행 x 1열", msg
    Next mode

    ' 보호된 시트(풀어 둔 칸에 한 값)는 보이는 칸으로 세지 못해 행마다 읽는다
    ws.Range("C:C").Locked = False
    ws.Protect
    LogShim.AssertEq "vp_left_protected", True, modVisiblePaste.PasteVisible(ws.Range("C2"), "7" & vbCrLf, msg)
    LogShim.AssertEq "vp_left_protected_msg", "보이는 칸 붙여넣기: 1행 x 1열, 아래에 보이는 행 3개 남음", msg
    ws.Unprotect

    ' 필터 범위 밖(같은 시트의 오른쪽 열, 손으로 숨긴 행만 있는 범위)은 시트 끝까지라 남은 행을 세지 않는다
    LogShim.AssertEq "vp_left_outside", True, modVisiblePaste.PasteVisible(ws.Range("E2"), V2, msg)
    LogShim.AssertEq "vp_left_outside_msg", "보이는 칸 붙여넣기: 2행 x 1열", msg
    Set ws = PrepSheet("hidden")
    LogShim.AssertEq "vp_left_hidden", True, modVisiblePaste.PasteVisible(ws.Range("C2"), V2, msg)
    LogShim.AssertEq "vp_left_hidden_msg", "보이는 칸 붙여넣기: 2행 x 1열", msg
    DropSheet
End Sub

' 키 s, s, h, s, s, s, h, s, s, s(2~11행)를 s로 거르면 보이는 행은 2~3, 5~7, 9~11이다(여러 행짜리 조각 셋).
' 표는 합계 행(12행)을 켠다 - 필터 범위의 끝은 본문 끝(11행)이다.
' @desc 남은 보이는 행을 조각이 아니라 행으로, 보이는 열에서, 필터 범위 끝까지만 세는지 검증함
Public Sub Test_VP_RowsLeftCount()
    Dim ws As Worksheet, msg As String, mode As Variant, lo As ListObject
    For Each mode In Array("filter", "table")
        Set ws = PrepSheet("none")
        ws.Range("D1").Value2 = "etc"
        ws.Range("A2:A11").Value2 = Application.Transpose(Array("s", "s", "h", "s", "s", "s", "h", "s", "s", "s"))
        If mode = "filter" Then
            ws.Range("A1:D11").AutoFilter Field:=1, Criteria1:="s"
        Else
            Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("A1:D11"), , xlYes)
            lo.ShowTotals = True
            lo.Range.AutoFilter Field:=1, Criteria1:="s"
        End If
        ' 남은 보이는 행 3, 5~7, 9~11: 조각 셋에 행 일곱
        LogShim.AssertEq "vp_count_" & mode & "_rows", True, modVisiblePaste.PasteVisible(ws.Range("C2"), "1" & vbCrLf, msg)
        LogShim.AssertEq "vp_count_" & mode & "_rows_msg", "보이는 칸 붙여넣기: 1행 x 1열, 아래에 보이는 행 7개 남음", msg
        ' 숨긴 열에서 시작하면 쓰는 열(D, E)에서 센다
        ws.Columns(3).Hidden = True
        LogShim.AssertEq "vp_count_" & mode & "_hidcol", True, modVisiblePaste.PasteVisible(ws.Range("C2"), _
            "p1" & vbTab & "q1" & vbCrLf & "p2" & vbTab & "q2" & vbCrLf, msg)
        LogShim.AssertEq "vp_count_" & mode & "_hidcol_cell", "q2", CStr(ws.Range("E3").Value2)
        LogShim.AssertEq "vp_count_" & mode & "_hidcol_msg", "보이는 칸 붙여넣기: 2행 x 2열, 아래에 보이는 행 6개 남음", msg
        ws.Columns(3).Hidden = False
        ' 필터 범위의 마지막 행(보이는 행)에 붙이면 남은 행이 없다 - 바로 아래 행(범위 밖, 합계 행)은 세지 않는다
        LogShim.AssertEq "vp_count_" & mode & "_last", True, modVisiblePaste.PasteVisible(ws.Range("C11"), "1" & vbCrLf, msg)
        LogShim.AssertEq "vp_count_" & mode & "_last_msg", "보이는 칸 붙여넣기: 1행 x 1열", msg
    Next mode
    DropSheet
End Sub

' @desc 숨긴 열은 건너뛰고 다음 보이는 열에 쓰는지 검증함
Public Sub Test_VP_HiddenColumn()
    Dim ws As Worksheet, msg As String
    Set ws = PrepSheet("none")
    ws.Columns(4).Hidden = True
    LogShim.AssertEq "vp_hcol_ok", True, modVisiblePaste.PasteVisible(ws.Range("C2"), "p1" & vbTab & "q1" & vbCrLf, msg)
    LogShim.AssertEq "vp_hcol_c", "p1", CStr(ws.Range("C2").Value2)
    LogShim.AssertEq "vp_hcol_d", "", CStr(ws.Range("D2").Value2)
    LogShim.AssertEq "vp_hcol_e", "q1", CStr(ws.Range("E2").Value2)
    DropSheet
End Sub

' @desc 텍스트 원본이 입력처럼 숫자/날짜로 바뀌고 텍스트 서식 셀과 셀 안 줄바꿈은 지켜지는지 검증함
Public Sub Test_VP_TextSource()
    Dim ws As Worksheet, msg As String
    Set ws = PrepSheet("none")
    ws.Range("C4").NumberFormat = "@"
    LogShim.AssertEq "vp_text_ok", True, modVisiblePaste.PasteVisible(ws.Range("C2"), _
        "1,000" & vbCrLf & "2024-01-03" & vbCrLf & "001" & vbCrLf & """x" & vbLf & "y""" & vbCrLf, msg)
    LogShim.AssertEq "vp_text_num", 1000#, ws.Range("C2").Value2
    LogShim.AssertEq "vp_text_date", CDbl(DateSerial(2024, 1, 3)), ws.Range("C3").Value2
    LogShim.AssertEq "vp_text_keep_text", "001", ws.Range("C4").Value2
    LogShim.AssertEq "vp_text_newline", "x" & vbLf & "y", ws.Range("C5").Value2
    DropSheet
End Sub

' @desc 같은 Excel의 필터된 원본은 표시 문자열이 아니라 실제 값으로 들어가는지 검증함
Public Sub Test_VP_ExactSource()
    Dim ws As Worksheet, msg As String
    Set ws = PrepSheet("filter")
    ws.Range("B2").Value2 = 1.41
    ws.Range("B2").NumberFormat = "0.0"
    ws.Range("B4").NumberFormat = "@"
    ws.Range("B4").Value2 = "001"
    ws.Range("B6").Value2 = "'=x"
    ws.Range("B2:B9").Copy
    LogShim.AssertEq "vp_exact_ok", True, modVisiblePaste.PasteVisible(ws.Range("C2"), ClipboardAPI.GetClipboardText(), msg)
    LogShim.AssertEq "vp_exact_num", 1.41, ws.Range("C2").Value2
    LogShim.AssertEq "vp_exact_text", "001", ws.Range("C4").Value2
    LogShim.AssertEq "vp_exact_formula_text", False, ws.Range("C6").HasFormula
    LogShim.AssertEq "vp_exact_cells", "1.41,_,001,_,=x,_,b8,_", DumpC(ws)
    LogShim.AssertEq "vp_exact_cutcopy", 0, CLng(Application.CutCopyMode)
    DropSheet
End Sub

' @desc 잘라내기 상태에서는 쓰지 않고 원본과 잘라내기 점선을 그대로 두는지 검증함
Public Sub Test_VP_CutRefused()
    Dim ws As Worksheet, msg As String
    Set ws = PrepSheet("filter")
    ws.Range("B2:B9").Cut
    LogShim.AssertEq "vp_cut_ok", False, modVisiblePaste.PasteVisible(ws.Range("C2"), ClipboardAPI.GetClipboardText(), msg)
    LogShim.AssertEq "vp_cut_msg", "잘라낸 칸은 붙여넣지 않습니다. 복사(Ctrl+C)한 뒤 실행해 주세요.", msg
    LogShim.AssertEq "vp_cut_target", "_,_,_,_,_,_,_,_", DumpC(ws)
    LogShim.AssertEq "vp_cut_source", "b2", CStr(ws.Range("B2").Value2)
    LogShim.AssertEq "vp_cut_mode", CLng(xlCut), CLng(Application.CutCopyMode)
    DropSheet
End Sub

' @desc 수동 숨김 행으로 시작하는 원본의 Excel 텍스트 앞 빈 줄 때문에 한 줄씩 밀리지 않는지 검증함
Public Sub Test_VP_SourceLeadingHidden()
    Dim ws As Worksheet, msg As String
    Set ws = PrepSheet("hidden")
    ws.Range("B3:B9").Copy
    LogShim.AssertEq "vp_lead_ok", True, modVisiblePaste.PasteVisible(ws.Range("C2"), ClipboardAPI.GetClipboardText(), msg)
    LogShim.AssertEq "vp_lead_cells", "b4,_,b6,_,b8,_,_,_", DumpC(ws)
    DropSheet
End Sub

' @desc 수동 숨김 열로 시작하는 원본이 한 줄로 밀리지 않고 원본 모양대로 들어가는지 검증함
Public Sub Test_VP_SourceLeadingHiddenCol()
    Dim ws As Worksheet, msg As String
    Set ws = PrepSheet("none")
    ws.Columns(1).Hidden = True
    ws.Range("A2:B4").Copy
    LogShim.AssertEq "vp_leadcol_ok", True, modVisiblePaste.PasteVisible(ws.Range("C2"), ClipboardAPI.GetClipboardText(), msg)
    LogShim.AssertEq "vp_leadcol_cells", "b2,b3,b4,_,_,_,_,_", DumpC(ws)
    LogShim.AssertEq "vp_leadcol_msg", "보이는 칸 붙여넣기: 3행 x 1열", msg
    DropSheet
End Sub

' @desc 열 전체를 복사한 원본이 사용 범위 끝까지만 실제 값으로 들어가는지 검증함
Public Sub Test_VP_SourceWholeColumn()
    Dim ws As Worksheet, msg As String
    Set ws = PrepSheet("none")
    ws.Range("B2").Value2 = 1.41
    ws.Range("B2").NumberFormat = "0.0"
    ws.Columns(2).Copy
    LogShim.AssertEq "vp_wholecol_ok", True, modVisiblePaste.PasteVisible(ws.Range("C1"), ClipboardAPI.GetClipboardText(), msg)
    LogShim.AssertEq "vp_wholecol_msg", "보이는 칸 붙여넣기: 9행 x 1열", msg
    LogShim.AssertEq "vp_wholecol_head", "val", CStr(ws.Range("C1").Value2)
    LogShim.AssertEq "vp_wholecol_cells", "1.41,b3,b4,b5,b6,b7,b8,b9", DumpC(ws)
    DropSheet
End Sub

' @desc 복사 모드가 없으면 텍스트(표시 문자열) 경로를 쓰는지 검증함
Public Sub Test_VP_NoCopyModeUsesText()
    Dim ws As Worksheet, msg As String, txt As String
    Set ws = PrepSheet("none")
    ws.Range("B2").Value2 = 1.41
    ws.Range("B2").NumberFormat = "0.0"
    ws.Range("B2").Copy
    txt = ClipboardAPI.GetClipboardText()
    Application.CutCopyMode = False
    LogShim.AssertEq "vp_nocm_ok", True, modVisiblePaste.PasteVisible(ws.Range("C2"), txt, msg)
    LogShim.AssertEq "vp_nocm_display", 1.4, ws.Range("C2").Value2
    DropSheet
End Sub

' @desc 실행 취소가 값/수식/표시 형식/텍스트 숫자를 원래대로 되돌리는지 검증함
Public Sub Test_VP_Undo()
    Dim ws As Worksheet, msg As String
    Set ws = PrepSheet("none")
    ws.Range("C2").Value2 = "keep2"
    ws.Range("C3").Formula = "=1+1"
    ws.Range("C4").Value2 = "'001"
    Dim calc As XlCalculation: calc = Application.Calculation
    LogShim.AssertEq "vp_undo_ok", True, modVisiblePaste.PasteVisible(ws.Range("C2"), _
        "2024-01-03" & vbCrLf & "y" & vbCrLf & "z" & vbCrLf, msg)
    LogShim.AssertEq "vp_undo_calc_restored", calc, Application.Calculation
    LogShim.AssertEq "vp_undo_written", "z", CStr(ws.Range("C4").Value2)
    Dim key As XlEnableCancelKey, scr As Boolean
    key = Application.EnableCancelKey
    scr = Application.ScreenUpdating
    modVisiblePaste.UndoVisiblePaste
    LogShim.AssertEq "vp_undo_calc_after", CLng(calc), CLng(Application.Calculation)
    LogShim.AssertEq "vp_undo_screen_after", scr, Application.ScreenUpdating
    LogShim.AssertEq "vp_undo_cancelkey_after", CLng(key), CLng(Application.EnableCancelKey)
    LogShim.AssertEq "vp_undo_val", "keep2", CStr(ws.Range("C2").Value2)
    LogShim.AssertEq "vp_undo_fmt", "General", ws.Range("C2").NumberFormat
    LogShim.AssertEq "vp_undo_formula", "=1+1", ws.Range("C3").Formula
    LogShim.AssertEq "vp_undo_textnum", "001", ws.Range("C4").Value2
    LogShim.AssertEq "vp_undo_status", "보이는 칸 붙여넣기를 취소했습니다.", CStr(Application.StatusBar)
    modReport.ClearStatusBar ' 예약된 상태바 소거를 지운다 - 남으면 테스트 뒤 닫힌 통합 문서를 Excel이 다시 연다
    DropSheet
End Sub

' 2~4행과 6~9행은 수식이 없고 형식이 하나라 묶음 단위로 찍힌다. 5행은 숨겨 묶음을 가른다
' @desc 묶음 단위로 찍은 스냅숏이 값 종류/표시 형식/접두 문자를 되돌리고 숨은 행을 건드리지 않는지 검증함
Public Sub Test_VP_UndoBlock()
    Dim ws As Worksheet, msg As String, before As String, d As String
    Set ws = PrepSheet("none")
    ws.Range("C2").Value2 = "keep"
    ws.Range("C3").Value2 = "'001"
    ws.Range("C4").Value2 = CVErr(xlErrNA)
    ws.Range("C5").Value2 = "hid"
    ws.Range("C6").Value2 = "'=x"
    ws.Range("C7").Value2 = True
    ws.Range("C8").Value2 = 12.5
    ws.Rows(5).Hidden = True
    before = SigC(ws)
    d = "2024-01-03" & vbCrLf
    LogShim.AssertEq "vp_undoblk_ok", True, modVisiblePaste.PasteVisible(ws.Range("C2"), d & d & d & d & d & d & d, msg)
    LogShim.AssertEq "vp_undoblk_written", "Double", TypeName(ws.Range("C9").Value2)
    LogShim.AssertEq "vp_undoblk_hidden_kept", "hid", CStr(ws.Range("C5").Value2)
    modVisiblePaste.UndoVisiblePaste
    LogShim.AssertEq "vp_undoblk_sig", before, SigC(ws)
    ' 붙인 뒤 형식이 섞인 묶음(2~4행)과 형식이 그대로인 묶음(6~9행)
    LogShim.AssertEq "vp_undoblk_ok_mixed", True, modVisiblePaste.PasteVisible(ws.Range("C2"), _
        "a" & vbCrLf & d & "b" & vbCrLf & "x" & vbCrLf & "y" & vbCrLf & "z" & vbCrLf & "w" & vbCrLf, msg)
    LogShim.AssertEq "vp_undoblk_mixed_fmt", True, IsNull(ws.Range("C2:C4").NumberFormat)
    modVisiblePaste.UndoVisiblePaste
    LogShim.AssertEq "vp_undoblk_sig_mixed", before, SigC(ws)
    modReport.ClearStatusBar ' 예약된 상태바 소거를 지운다 - 남으면 테스트 뒤 닫힌 통합 문서를 Excel이 다시 연다
    DropSheet
End Sub

' hidden 모드는 3, 5, 7, 9행을 손으로 숨긴다
' @desc 보이는 행 번호가 조각 읽기와 행마다 읽기(한 칸, 숨긴 열, 보호된 시트)에서 같은지 검증함
Public Sub Test_VP_VisibleRowNos()
    Dim ws As Worksheet
    Set ws = PrepSheet("filter")
    LogShim.AssertEq "vrn_filter", "2,4,6,8", RowNos(ws, 2, 9, 8)
    Set ws = PrepSheet("hidden")
    LogShim.AssertEq "vrn_all", "2,4,6,8", RowNos(ws, 2, 9, 8)
    LogShim.AssertEq "vrn_need", "2,4", RowNos(ws, 2, 9, 2)
    LogShim.AssertEq "vrn_from_hidden", "4,6,8", RowNos(ws, 3, 9, 8)
    LogShim.AssertEq "vrn_sheet_end", "8,10,11", RowNos(ws, 8, ws.Rows.Count, 3)
    LogShim.AssertEq "vrn_one_visible", "4", RowNos(ws, 4, 4, 1)
    LogShim.AssertEq "vrn_one_hidden", "", RowNos(ws, 3, 3, 1)
    ws.Rows(4).Hidden = True
    LogShim.AssertEq "vrn_none_visible", "", RowNos(ws, 3, 5, 3)
    ws.Rows(4).Hidden = False
    ws.Columns(3).Hidden = True
    LogShim.AssertEq "vrn_hidden_col", "2,4,6,8", RowNos(ws, 2, 9, 8)
    ws.Columns(3).Hidden = False
    ws.Protect
    LogShim.AssertEq "vrn_protected", "2,4,6,8", RowNos(ws, 2, 9, 8)
    ws.Unprotect
    DropSheet
End Sub

' C열로 물은 보이는 행 번호를 콤마로 잇는다
Private Function RowNos(ByVal ws As Worksheet, ByVal first As Long, ByVal last As Long, ByVal need As Long) As String
    Dim nos() As Long, n As Long, i As Long
    n = modCopySource.VisibleRowNos(ws, 3, first, last, need, nos)
    For i = 1 To n
        RowNos = RowNos & IIf(i > 1, ",", "") & nos(i)
    Next i
End Function

' C2:C9의 값 종류, 수식 원문, 표시 형식, 접두 문자
Private Function SigC(ByVal ws As Worksheet) As String
    Dim r As Long, c As Range
    For r = 2 To 9
        Set c = ws.Cells(r, 3)
        SigC = SigC & TypeName(c.Value2) & ":" & c.Formula & ":" & c.NumberFormat & ":" & c.PrefixCharacter & "|"
    Next r
End Function

' @desc CP949에 없는 글자가 든 시트 이름도 Link 원본을 찾고, 이름이 겹치면 찾지 않는지 검증함
Public Sub Test_VP_LossyLinkName()
    Dim ws As Worksheet, twin As Worksheet, msg As String, prev As Boolean
    Set ws = PrepSheet("none")
    ' Link는 ANSI라 간체(U+62A5, U+8BA2)와 e 악센트(U+00E9)가 원래 글자로 실리지 않는다
    ws.Name = "UF_" & ChrW(&HE9) & ChrW(&H62A5) & ChrW(&H8BA2)
    ws.Range("B2").Value2 = 1.41
    ws.Range("B2").NumberFormat = "0.0"
    ws.Range("B2:B3").Copy
    LogShim.AssertEq "vp_lossy_found", False, modCopySource.LinkSource() Is Nothing
    LogShim.AssertEq "vp_lossy_ok", True, modVisiblePaste.PasteVisible(ws.Range("C2"), ClipboardAPI.GetClipboardText(), msg)
    LogShim.AssertEq "vp_lossy_exact", 1.41, ws.Range("C2").Value2
    ' 글자 순서만 다른 시트는 Link에서 같은 이름이 된다 - 원본을 가릴 수 없으면 찾지 않는다(텍스트 경로)
    Set twin = ThisWorkbook.Worksheets.Add(After:=ws)
    twin.Name = "UF_" & ChrW(&HE9) & ChrW(&H8BA2) & ChrW(&H62A5)
    ws.Range("B2:B3").Copy
    LogShim.AssertEq "vp_lossy_ambiguous", True, modCopySource.LinkSource() Is Nothing
    ' 원본을 가릴 수 없어도 자동 필터를 켤 때 클립보드 텍스트는 남는다(행 거르기 키가 그 뒤에 읽는다)
    Dim clip As String
    clip = ClipboardAPI.GetClipboardText()
    modUnivFilter.SetAutoFilter ws.Range("A1:C9"), True
    LogShim.AssertEq "vp_lossy_filter_keeps_text", clip, ClipboardAPI.GetClipboardText()
    ws.AutoFilterMode = False
    prev = Application.DisplayAlerts
    Application.DisplayAlerts = False
    twin.Delete
    Application.DisplayAlerts = prev
    ws.Name = SHEET_NAME
    DropSheet
End Sub

' @desc 쓰다가 실패하면 먼저 쓴 묶음까지 되돌리고 중단 키/계산/화면 설정을 돌려놓는지 검증함
Public Sub Test_VP_FailRollback()
    Dim ws As Worksheet, msg As String
    Dim key As XlEnableCancelKey, calc As XlCalculation, scr As Boolean
    Set ws = PrepSheet("hidden")
    ws.Range("C2").Value2 = "keep2"
    ws.Range("C4").Value2 = "keep4"
    ' 첫 묶음(C2)은 써지고 둘째 묶음(C4, 잠김)에서 1004가 난다
    ws.Range("C2").Locked = False
    ws.Protect AllowFormattingCells:=True
    key = Application.EnableCancelKey
    calc = Application.Calculation
    scr = Application.ScreenUpdating
    LogShim.AssertEq "vp_fail_result", False, modVisiblePaste.PasteVisible(ws.Range("C2"), _
        "x1" & vbCrLf & "x2" & vbCrLf, msg)
    LogShim.AssertEq "vp_fail_msg", True, InStr(msg, "되돌렸") > 0
    LogShim.AssertEq "vp_fail_cancelkey", CLng(key), CLng(Application.EnableCancelKey)
    LogShim.AssertEq "vp_fail_calc", CLng(calc), CLng(Application.Calculation)
    LogShim.AssertEq "vp_fail_screen", scr, Application.ScreenUpdating
    ws.Unprotect
    LogShim.AssertEq "vp_fail_first_block", "keep2", CStr(ws.Range("C2").Value2)
    LogShim.AssertEq "vp_fail_second_block", "keep4", CStr(ws.Range("C4").Value2)
    DropSheet
End Sub

' @desc 단축키 진입점이 클립보드를 읽어 보이는 행에 쓰는지 검증함
Public Sub Test_VP_Handler()
    Dim ws As Worksheet
    Set ws = PrepSheet("filter")
    Dim key As XlEnableCancelKey: key = Application.EnableCancelKey
    ClipboardAPI.SetClipboardText "h1" & vbCrLf & "h2" & vbCrLf
    ws.Activate
    ws.Range("C2").Select
    modVisiblePaste.VisiblePaste
    LogShim.AssertEq "vp_handler_cancelkey", CLng(key), CLng(Application.EnableCancelKey)
    LogShim.AssertEq "vp_handler_cells", "h1,_,h2,_,_,_,_,_", DumpC(ws)
    LogShim.AssertEq "vp_handler_selection", "$C$2,$C$4", Selection.Address
    ' 엑셀의 실행 취소 목록(실행 취소 단추의 펼침 목록)에 올라 있어야 Ctrl+Z가 닿는다
    LogShim.AssertEq "vp_handler_undo", "보이는 칸 붙여넣기 취소", UndoTop()
    ClipboardAPI.SetClipboardText "s1" & vbCrLf
    ws.Range("C6").Select
    modVisiblePaste.VisiblePaste
    LogShim.AssertEq "vp_handler_single_selection", "$C$6", Selection.Address
    modReport.ClearStatusBar ' 예약된 상태바 소거를 지운다 - 남으면 테스트 뒤 닫힌 통합 문서를 Excel이 다시 연다
    DropSheet
End Sub

' 실행 취소 단추(ID 128)의 펼침 목록 맨 위 항목, 없으면 빈 문자열
Private Function UndoTop() As String
    Dim c As Object
    Set c = Application.CommandBars.FindControl(ID:=128)
    On Error Resume Next   ' 목록이 비면 ListCount부터 오류다(실측)
    If c.ListCount > 0 Then UndoTop = c.List(1)
End Function

' C2:C9 값을 콤마로 잇고 빈칸은 밑줄로 적는다
Private Function DumpC(ByVal ws As Worksheet) As String
    Dim r As Long, v As String, out As String
    For r = 2 To 9
        v = CStr(ws.Cells(r, 3).Value2)
        If Len(v) = 0 Then v = "_"
        out = out & IIf(r > 2, ",", "") & v
    Next r
    DumpC = out
End Function

' A1:C9 = key/val/tgt, A = s,h 반복, B = b2..b9. filter/table은 s만 보이고 hidden은 h행을 숨긴다
Private Function PrepSheet(ByVal mode As String) As Worksheet
    Dim ws As Worksheet, r As Long
    DropSheet
    Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    ws.Name = SHEET_NAME
    ws.Range("A1:C1").Value = Array("key", "val", "tgt")
    For r = 2 To 9
        ws.Cells(r, 1).Value2 = IIf(r Mod 2 = 0, "s", "h")
        ws.Cells(r, 2).Value2 = "b" & r
    Next r
    Select Case mode
        Case "filter"
            ws.Range("A1:C9").AutoFilter Field:=1, Criteria1:="s"
        Case "hidden"
            For r = 3 To 9 Step 2: ws.Rows(r).Hidden = True: Next r
        Case "table"
            ws.ListObjects.Add(xlSrcRange, ws.Range("A1:C9"), , xlYes).Range.AutoFilter Field:=1, Criteria1:="s"
    End Select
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
    Application.CutCopyMode = False
End Sub
