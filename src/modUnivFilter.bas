Attribute VB_Name = "modUnivFilter"
' SPDX-License-Identifier: MIT
' Copyright (c) 2026 JM - see LICENSE
' @desc 필터 대상 해석과 폼 기동, 우클릭 메뉴 담당
' @depends frmFilter01, modCache, clsColAsset, modCopySource, ClipboardAPI, AutoCloseMsgAPI, Utilities
Option Explicit

' ==============================================================================
' [API] Windows API 및 상수 선언 (좌표/DPI 계산용)
' ==============================================================================
Private Type POINTAPI
    x As Long
    Y As Long
End Type

Private Declare PtrSafe Function GetCursorPos Lib "user32" (lpPoint As POINTAPI) As Long
Private Declare PtrSafe Function GetDC Lib "user32" (ByVal hwnd As LongPtr) As LongPtr
Private Declare PtrSafe Function ReleaseDC Lib "user32" (ByVal hwnd As LongPtr, ByVal hdc As LongPtr) As Long
Private Declare PtrSafe Function GetDeviceCaps Lib "gdi32" (ByVal hdc As LongPtr, ByVal nIndex As Long) As Long

Private Const LOGPIXELSX As Long = 88
Private Const LOGPIXELSY As Long = 90

' ==============================================================================
' [Global] 전역 변수 및 상태 관리
' ==============================================================================
Public G_LastExcludeMode As Boolean     ' 마지막 제외 모드 상태
Public G_LastStackMode As Boolean       ' 마지막 누적 모드 상태
Public G_PasteOrder As Boolean          ' 폼의 목록 순서 정렬, 세션 기본 OFF (키는 읽지 않는다)
Public G_OpenForms As Collection        ' 폼 중복 실행 방지용 컬렉션

' 자동보정은 전역 변수 없이 쓸 때마다 읽는다 - 초기화 코드가 없고 VBE 재설정과 새 판 설치에도 남는다
' @desc 저장된 숫자·날짜 자동보정 설정 반환, 저장값 없으면 켬 반환
Public Property Get ValueCorrection() As Boolean
    ValueCorrection = (GetSetting("UnivFilter", "Options", "ValueCorrection", "1") <> "0")
End Property

' @desc 숫자·날짜 자동보정 설정을 사용자 레지스트리에 저장함
Public Property Let ValueCorrection(ByVal bOn As Boolean)
    SaveSetting "UnivFilter", "Options", "ValueCorrection", IIf(bOn, "1", "0")
End Property

' @desc 우클릭 메뉴 보이기 설정 반환, 저장값 없으면 켬
Public Property Get ContextMenuOn() As Boolean
    ContextMenuOn = (GetSetting("UnivFilter", "Options", "ContextMenu", "1") <> "0")
End Property

' @desc 우클릭 메뉴 보이기 설정을 저장하고 메뉴를 바로 붙이거나 뗌
Public Property Let ContextMenuOn(ByVal bOn As Boolean)
    SaveSetting "UnivFilter", "Options", "ContextMenu", IIf(bOn, "1", "0")
    SetupContextMenu
End Property

' ==============================================================================
' [Main] 유니버설 필터 진입점
' ==============================================================================
' @desc 대상 셀 받아 공용 폼을 표시함, 대상 없으면 알림
Public Sub OpenFilterForm(ByVal targetCell As Range, Optional ByVal atCursor As Boolean = False)
    Dim frm As frmFilter01
    Set frm = PrepareFilterForm(targetCell)
    If frm Is Nothing Then
        AutoCloseMsgAPI.AutoCloseMsgBox_Popup NoTargetMessage(targetCell), 2
        Exit Sub
    End If
    If atCursor Then
        MoveFormToCursor_API frm
    Else
        MoveFormToCell_API frm, targetCell
    End If
    frm.Show vbModeless
    ' 프리웜 중 Esc/Ctrl+Break는 오류 18로 받아 조용히 넘긴다(기본값은 VBA 중단 대화상자).
    ' 실행 시점에는 파이프라인이 지문을 다시 검증한다.
    Dim prevKey As XlEnableCancelKey
    prevKey = Application.EnableCancelKey
    On Error Resume Next
    Application.EnableCancelKey = xlErrorHandler
    frm.Controls("txtFilterValues").SetFocus
    modCache.GetColumnAsset(frm.InjectBodyRange).WarmMatchKeys
    Application.EnableCancelKey = prevKey
    On Error GoTo 0
End Sub

' 창을 띄우기 전까지의 준비: 이번에 켠 자동 필터는 그 창이 걸린 조건 없이 닫힐 때 끈다(B2).
' @desc 대상 셀 받아 자동 필터를 켜고 주입한 폼 반환, 대상 없으면 켠 필터를 끄고 Nothing 반환
Public Function PrepareFilterForm(ByVal targetCell As Range) As frmFilter01
    Dim bAuto As Boolean, frm As frmFilter01
    bAuto = EnsureAutoFilter(targetCell)
    Set frm = GetFilterForm(targetCell)
    If frm Is Nothing Then
        If bAuto Then SetAutoFilter targetCell, False
        Exit Function
    End If
    If bAuto Then frm.AutoFilterOwned = True
    Set PrepareFilterForm = frm
End Function

' @desc 대상 셀 받아 주입된 공용 폼 반환, 필터 대상 없으면 Nothing
Public Function GetFilterForm(ByVal targetCell As Range) As frmFilter01
    Dim body As Range, area As Range, field As Long, header As String
    If Not ResolveFilterTarget(targetCell, body, area, field, header) Then Exit Function

    ' 통합문서/시트/표의 헤더 위치/필드를 구분한다. 본문 행수 변경에도 키는 유지.
    Dim formKey As String
    formKey = area.Rows(1).Address(External:=True) & "!" & CStr(field)
    If G_OpenForms Is Nothing Then Set G_OpenForms = New Collection
    Dim frm As frmFilter01
    On Error Resume Next
    Set frm = G_OpenForms(formKey)
    On Error GoTo 0
    If frm Is Nothing Then
        Set frm = New frmFilter01
        frm.MyFormKey = formKey
        G_OpenForms.Add frm, formKey
    End If
    ' 재사용 시에도 현재 범위를 주입해 표 크기 변경을 반영한다.
    Set frm.InjectBodyRange = body
    Set frm.InjectFilterArea = area
    frm.InjectRelativeCol = field
    frm.InjectHeaderName = header
    Set GetFilterForm = frm
End Function

' 표 밖이고 시트에 자동 필터가 없을 때만 Ctrl+Shift+L처럼 현재 영역에 켠다.
' 시트당 자동 필터는 하나라 다른 범위에 이미 있으면 켜지 않는다(기존 조건 보존).
' @desc 대상 셀 받아 현재 영역에 자동 필터를 켰는지 반환, 켤 수 없으면 False
Public Function EnsureAutoFilter(ByVal targetCell As Range) As Boolean
    Dim rgn As Range
    Set rgn = AutoFilterCandidate(targetCell)
    If rgn Is Nothing Then Exit Function
    On Error Resume Next
    SetAutoFilter rgn, True
    If Err.Number = 0 Then EnsureAutoFilter = rgn.Worksheet.AutoFilterMode
    On Error GoTo 0
End Function

' 켜지는 않고 고르기만 한다 - 열 맞춤은 성공한 뒤에만 켠다(modColAlign).
' @desc 대상 셀 받아 자동 필터를 켤 현재 영역 반환, 켤 수 없으면 Nothing 반환
Public Function AutoFilterCandidate(ByVal targetCell As Range) As Range
    If targetCell Is Nothing Then Exit Function
    If Not targetCell.ListObject Is Nothing Then Exit Function
    Dim ws As Worksheet: Set ws = targetCell.Parent
    If ws.AutoFilterMode Then Exit Function
    ' 보호된 시트는 CurrentRegion부터 1004다(실측) - 호출부 안내로 넘긴다
    Dim rgn As Range, lo As ListObject
    On Error Resume Next
    Set rgn = targetCell.CurrentRegion
    On Error GoTo 0
    If rgn Is Nothing Then Exit Function
    If rgn.Rows.Count < 2 Then Exit Function
    ' 표와 겹친 영역에는 자동 필터를 켜지 못한다
    For Each lo In ws.ListObjects
        If Not Intersect(lo.Range, rgn) Is Nothing Then Exit Function
    Next lo
    Set AutoFilterCandidate = rgn
End Function

' @desc 대상 셀 받아 필터 대상 없음 안내문 반환, 필터 없는 보호 시트면 보호 안내 반환
Public Function NoTargetMessage(ByVal targetCell As Range) As String
    NoTargetMessage = "표(Table) 또는 자동 필터 범위 내에서 실행해 주세요."
    If targetCell Is Nothing Then Exit Function
    If Not targetCell.ListObject Is Nothing Then
        If Not targetCell.ListObject.ShowHeaders Then
            NoTargetMessage = "머리글 행이 꺼진 표입니다. 표 디자인에서 머리글 행을 켠 뒤 실행해 주세요."
        End If
        Exit Function
    End If
    If targetCell.Worksheet.AutoFilterMode Then Exit Function
    If targetCell.Worksheet.ProtectContents Then
        NoTargetMessage = "보호된 시트라 필터를 켤 수 없습니다. 시트 보호를 해제한 뒤 실행해 주세요."
    End If
End Function

' 자동 필터를 켜고 끄면 Excel이 복사 모드(점선)를 풀며 클립보드를 비운다 - 원본을 다시 복사해 되살리고,
' 원본을 못 찾으면 텍스트만 되살린다(modCopySource.RestoreCopy).
' @desc 범위와 켜기 여부 받아 자동 필터를 켜거나 끄되 복사 상태를 유지함
Public Sub SetAutoFilter(ByVal rng As Range, ByVal turnOn As Boolean)
    Dim mode As Long, src As Range, sClip As String, bRead As Boolean
    mode = Application.CutCopyMode
    If mode <> 0 Then
        Set src = modCopySource.LinkSource()
        bRead = ClipboardAPI.TryGetClipboardText(sClip, True)
    End If
    If turnOn Then rng.AutoFilter Else rng.Worksheet.AutoFilterMode = False
    If mode = 0 Then Exit Sub
    If Application.CutCopyMode <> 0 Then Exit Sub
    ' shortcut: Ctrl로 띄엄띄엄 고른 복사는 Link가 감싸는 사각형이라 사각형으로 다시 복사된다
    modCopySource.RestoreCopy src, mode, sClip, bRead
End Sub

' @desc 대상 셀 받아 본문/필터영역/필드/헤더 반환, 대상 없으면 False
Public Function ResolveFilterTarget(ByVal targetCell As Range, ByRef rngBody As Range, _
                                    ByRef rngArea As Range, ByRef lField As Long, _
                                    ByRef sHeader As String) As Boolean
    Set rngBody = Nothing
    Set rngArea = Nothing
    lField = 0
    sHeader = ""
    If targetCell Is Nothing Then Exit Function
    Dim ws As Worksheet: Set ws = targetCell.Parent
    Dim lo As ListObject: Set lo = targetCell.ListObject
    If Not lo Is Nothing Then
        ' 머리글을 끈 표: 필터를 걸면 Excel이 머리글 행을 다시 켜고, 폼은 본문 위 칸을 머리글로 잡는다(실측)
        If Not lo.ShowHeaders Then Exit Function
        If lo.DataBodyRange Is Nothing Then Exit Function
        Set rngArea = lo.Range
        lField = targetCell.Column - rngArea.Column + 1
        Set rngBody = lo.DataBodyRange.Columns(lField)
    Else
        If Not ws.AutoFilterMode Then Exit Function
        Set rngArea = ws.AutoFilter.Range
        If Intersect(targetCell, rngArea) Is Nothing Then
            Set rngArea = Nothing
            Exit Function
        End If
        If rngArea.Rows.Count < 2 Then Exit Function
        lField = targetCell.Column - rngArea.Column + 1
        Set rngBody = rngArea.Columns(lField).Offset(1, 0).Resize(rngArea.Rows.Count - 1, 1)
    End If
    sHeader = CStr(rngArea.Cells(1, lField).Value)
    ResolveFilterTarget = True
End Function

' ------------------------------------------------------------------------------
' [Utility] API 기반 폼 위치 이동 (표준 화면 이탈 방지 로직 적용)
' ------------------------------------------------------------------------------
' @desc 폼을 마우스 커서 옆으로 옮기되 엑셀 창 안에 가둠
Public Sub MoveFormToCursor_API(frm As Object)
    Dim curPos As POINTAPI
    Dim dc As LongPtr
    Dim pixelsPerPointX As Double, pixelsPerPointY As Double
    
    ' 1. 현재 마우스 커서 위치(Pixel) 가져오기
    GetCursorPos curPos
    
    ' 2. 화면 DPI 배율 계산 (픽셀 좌표를 폼의 Point 단위로 바꾸는 데 쓴다)
    dc = GetDC(0)
    pixelsPerPointX = GetDeviceCaps(dc, LOGPIXELSX) / 72
    pixelsPerPointY = GetDeviceCaps(dc, LOGPIXELSY) / 72
    ReleaseDC 0, dc
    
    ' 3. 폼 초기화 (수동 위치 모드)
    frm.StartUpPosition = 0 ' Manual
    
    ' --------------------------------------------------------------------------
    ' [표준 보정 알고리즘] Boundary Clamping & Flipping
    ' --------------------------------------------------------------------------
    Dim targetLeft As Double, targetTop As Double
    Dim appLeft As Double, appTop As Double, appRight As Double, appBottom As Double
    Dim margin As Double
    
    margin = 5 ' 창 가장자리와의 최소 여백 (Point 단위)
    
    ' A. 엑셀 애플리케이션의 표시 영역(ViewPort) 좌표 계산
    '    (폼이 엑셀 창 밖으로 나가지 않도록 가두는 범위)
    appLeft = Application.Left
    appTop = Application.Top
    appRight = Application.Left + Application.Width
    appBottom = Application.Top + Application.Height
    
    ' B. 목표 위치 계산 (Pixel -> Point 변환)
    '    기본 전략: 마우스 커서의 오른쪽 아래에 표시
    targetLeft = (curPos.x / pixelsPerPointX)
    targetTop = (curPos.Y / pixelsPerPointY) + 12 ' 커서보다 살짝 아래
    
    ' C. 가로(Horizontal) 보정: 오른쪽이 잘리면 왼쪽으로 이동
    If (targetLeft + frm.Width) > (appRight - margin) Then
        targetLeft = (appRight - margin) - frm.Width
    End If
    '    그래도 왼쪽이 잘리면(창이 너무 좁음), 왼쪽 벽에 붙임
    If targetLeft < (appLeft + margin) Then
        targetLeft = appLeft + margin
    End If
    
    ' D. 세로(Vertical) 보정: 아래가 잘리면 위로 뒤집기 (Flip)
    If (targetTop + frm.Height) > (appBottom - margin) Then
        ' 커서 위쪽에 배치 (아래 배치와 같은 12 간격)
        targetTop = (curPos.Y / pixelsPerPointY) - frm.Height - 12
    End If
    
    ' E. 상단 보정: 위로 뒤집었는데 제목 표시줄을 뚫고 나가면, 상단 벽에 붙임
    If targetTop < (appTop + margin) Then
        targetTop = appTop + margin
    End If
    
    ' 4. 최종 좌표 적용
    frm.Left = targetLeft
    frm.Top = targetTop
End Sub

' ------------------------------------------------------------------------------
' [Utility] 셀 위치 추적 이동 (정밀 보정 버전)
' 목적: Zoom 배율 및 틀 고정 상태에서도 정확하게 셀 아래에 폼을 부착
' ------------------------------------------------------------------------------
' @desc 폼을 대상 셀 바로 아래로 옮기되 엑셀 창 안에 가둠
Public Sub MoveFormToCell_API(frm As Object, targetCell As Range)
    Dim dc As LongPtr
    Dim pxPerPointX As Double, pxPerPointY As Double
    Dim cellLeftPx As Long, cellBottomPx As Long
    Dim currentPane As Pane
    
    ' 1. 시스템 DPI 배율 계산 (폼의 좌표계인 'Point' 단위 변환용)
    dc = GetDC(0)
    pxPerPointX = GetDeviceCaps(dc, LOGPIXELSX) / 72
    pxPerPointY = GetDeviceCaps(dc, LOGPIXELSY) / 72
    ReleaseDC 0, dc
    
    ' 2. [핵심] 현재 활성화된 '패널(Pane)' 기준 좌표 계산
    '    (ActiveWindow 대신 ActivePane을 써야 틀 고정/스크롤 상태가 정확히 반영됨)
    Set currentPane = ActiveWindow.ActivePane
    
    ' PointsToScreenPixels: 엑셀 내부 좌표(Point) -> 모니터 절대 좌표(Pixel) 변환
    ' 이 함수는 이미 엑셀의 Zoom 배율이 반영된 픽셀 값을 반환합니다.
    cellLeftPx = currentPane.PointsToScreenPixelsX(targetCell.Left)
    cellBottomPx = currentPane.PointsToScreenPixelsY(targetCell.Top + targetCell.Height)
    
    ' 3. 폼 위치 설정 (Pixel -> VBA Form Point 역변환)
    '    엑셀이 준 Pixel 좌표를 시스템 DPI 비율로 나누어 폼이 이해하는 Point로 변환
    frm.StartUpPosition = 0 ' Manual
    
    Dim targetLeft As Double, targetTop As Double
    
    ' 셀 바로 아래 배치 (+1 pixel 정도 미세 조정)
    targetLeft = (cellLeftPx / pxPerPointX)
    targetTop = (cellBottomPx / pxPerPointY) + 1
    
    ' --------------------------------------------------------------------------
    ' [화면 이탈 방지 보정]
    ' --------------------------------------------------------------------------
    Dim appRight As Double, appBottom As Double
    ' Application.Left/Width는 폼 좌표계와 동일하므로 그대로 사용 가능
    appRight = Application.Left + Application.Width
    appBottom = Application.Top + Application.Height
    
    ' A. 오른쪽 벽에 막히면 -> 셀 왼쪽 끝에 맞춰서 폼을 왼쪽으로 당김
    If (targetLeft + frm.Width) > appRight Then
        ' 셀의 오른쪽 끝이 아니라, 폼 전체가 화면에 들어오도록 조정
        targetLeft = appRight - frm.Width - 10
    End If
    
    ' B. 아래쪽 벽에 막히면 -> 셀 위쪽으로 뒤집기 (Flip)
    If (targetTop + frm.Height) > appBottom Then
        ' 셀 위쪽 좌표 다시 계산
        Dim cellTopPx As Long
        cellTopPx = currentPane.PointsToScreenPixelsY(targetCell.Top)
        targetTop = (cellTopPx / pxPerPointY) - frm.Height - 1
    End If
    
    ' 최종 적용
    frm.Left = targetLeft
    frm.Top = targetTop
End Sub

' ==============================================================================
' [Context Menu] 우클릭 메뉴 관리
' ==============================================================================
' 메뉴에 동작이 다 있고 창은 거르기의 설정을 다 가진다. 키는 지름길이다.
' @desc 셀/표 우클릭 메뉴에 기능 네 줄을 다시 붙임, 설정이 꺼져 있으면 떼기만 함
Public Sub SetupContextMenu()
    RemoveContextMenu
    If Not ContextMenuOn Then Exit Sub
    Dim cBar As CommandBar, menuName As Variant, items As Variant, i As Long
    ' (글자, 매크로, FaceId) - 글자는 기능 이름이다. 리본 그림(GetImageMso)은 투명이 빠지고 고배율에서 작게 그려져 FaceId를 쓴다(실측)
    items = Array( _
        Array("행 거르기...", "modUnivFilter.CallFilterFromMenu", 25), _
        Array("행 순서 맞추기", "modShortcuts.UnivFilter_RowOrderHandler", 210), _
        Array("열 맞추기", "modColAlign.ColAlign", 297), _
        Array("없는 값 복사", "modShortcuts.UnivFilter_MissingCopyHandler", 19))

    For Each menuName In Array("Cell", "List Range Popup")
        On Error Resume Next
        Set cBar = Application.CommandBars(menuName)
        On Error GoTo 0

        If Not cBar Is Nothing Then
            ' 맨 위에 끼워 넣으므로 아래 줄부터 넣는다. 창을 여는 줄과 바로 하는 줄 사이에 구분선
            For i = UBound(items) To 0 Step -1
                With cBar.Controls.Add(Type:=msoControlButton, Before:=1, Temporary:=True)
                    .Caption = items(i)(0)
                    .OnAction = Utilities.MacroRef(items(i)(1))
                    .tag = "UniversalFilterContext"
                    .BeginGroup = (i <= 1)
                    .FaceId = items(i)(2)
                End With
            Next i
        End If
    Next menuName
End Sub

' @desc 이 추가 기능이 붙인 우클릭 메뉴 버튼을 지움
Public Sub RemoveContextMenu()
    Dim ctrl As CommandBarControl, menuName As Variant
    On Error Resume Next
    For Each menuName In Array("Cell", "List Range Popup")
        For Each ctrl In Application.CommandBars(menuName).Controls
            If ctrl.tag = "UniversalFilterContext" Then ctrl.Delete
        Next ctrl
    Next menuName
    On Error GoTo 0
End Sub

' @desc 활성 셀의 필터 설정 폼을 커서 옆에 엶 (우클릭 메뉴 OnAction)
Public Sub CallFilterFromMenu()
    OpenFilterForm ActiveCell, True
End Sub
