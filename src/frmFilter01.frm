VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmFilter01
   Caption         =   "행 거르기 설정"
   ClientHeight    =   3536
   ClientLeft      =   88
   ClientTop       =   424
   ClientWidth     =   4056
   OleObjectBlob   =   "frmFilter01.frx":0000
   ShowModal       =   0   'False
   StartUpPosition =   1  '소유자 가운데
End
Attribute VB_Name = "frmFilter01"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' SPDX-License-Identifier: MIT
' Copyright (c) 2026 JM - see LICENSE
' @desc 필터 조건 입력 폼 UI와 위임 담당
' @depends modFilterRun, modReport, FocusAPI, AutoCloseMsgAPI, modUnivFilter, modLogger, frmKeys
Option Explicit

' ==============================================================================
' [내부 변수 선언]
' ==============================================================================
' 폼 상태 제어 플래그
Private pIsExcludeMode As Boolean   ' True: 제외(Exclude), False: 포함(Include)
Private pIsStackMode As Boolean     ' True: 누적(Stack), False: 초기화(Reset)
Private pIsPartialMatch As Boolean  ' True: 부분일치, False: 완전일치
Private WithEvents lblOptions As MSForms.Label
Private WithEvents lblCorrectionSwitch As MSForms.Label
Private WithEvents lblCorrectionText As MSForms.Label
Private WithEvents lblPasteOrderSwitch As MSForms.Label
Private WithEvents lblPasteOrderText As MSForms.Label
Private WithEvents lblMenuSwitch As MSForms.Label
Private WithEvents lblMenuText As MSForms.Label
Private WithEvents lblKeys As MSForms.Label
Private fraOptions As MSForms.Frame
Private mCollapsedHeight As Single
Private mFooterTop As Single

' 외부 호출부(Main)로부터 주입받는 변수
Public MyFormKey As String          ' 폼 인스턴스 관리를 위한 고유 식별자
Public InjectHeaderName As String   ' 선택된 열의 헤더 이름
Public InjectRelativeCol As Long    ' 필터 영역 내에서의 상대적 열 번호
Public AutoFilterOwned As Boolean   ' 이 창을 열며 자동 필터를 켰는지 - 걸린 조건 없이 닫으면 끈다(B2)

' 내부 데이터 처리 범위 (자산은 파이프라인이 실행 시점에 캐시에서 취득)
Private m_rngBody As Range           ' 데이터 본문 범위 (분석 대상)
Private m_rngFilterArea As Range     ' 필터가 실제로 적용될 영역
Private m_rngHeader As Range         ' 폼을 연 열의 헤더 위치, 적용 직전 범위 갱신 기준

' ==============================================================================
' [Data Injection] 외부 데이터 주입 프로퍼티
' ==============================================================================
' @desc 분석할 본문 범위를 주입하고 머리글 칸을 잡음
Public Property Set InjectBodyRange(ByVal rng As Range)
    Set m_rngBody = rng
    Set m_rngHeader = rng.Cells(1, 1).Offset(-1, 0)
    Log "Property Set InjectBodyRange: " & rng.Address(False, False), lvlDebug
End Property

' @desc 주입된 본문 범위 반환, 주입 전이면 Nothing
Public Property Get InjectBodyRange() As Range
    Set InjectBodyRange = m_rngBody
End Property

' @desc 필터를 걸 범위를 주입함
Public Property Set InjectFilterArea(ByVal rng As Range)
    Set m_rngFilterArea = rng
    Log "Property Set InjectFilterArea: " & rng.Address(False, False), lvlDebug
End Property

' @desc 주입된 필터 범위 반환, 주입 전이면 Nothing
Public Property Get InjectFilterArea() As Range
    Set InjectFilterArea = m_rngFilterArea
End Property

' ==============================================================================
' [Form Life-Cycle] 폼 생명주기 관리
' ==============================================================================
Private Sub UserForm_Initialize()
    Log "UserForm_Initialize: 폼 로드 시작", lvlInfo

    ' 버튼 레이아웃 초기화 (Default/Cancel 버튼 설정)
    btnApply.Visible = True: btnApply.Left = 9000: btnApply.Default = True
    btnCancel.Visible = True: btnCancel.Left = 9000: btnCancel.Cancel = True

    lblInfo.Caption = "대기 중..."
    txtFilterValues.text = ""

    ' 전역 변수에 기록된 사용자의 마지막 작업 상태 복원
    pIsExcludeMode = G_LastExcludeMode
    pIsStackMode = G_LastStackMode
    pIsPartialMatch = False ' 초기 매칭 모드는 완전일치로 고정
    ' 디자이너의 글자(텍스트 포함 검색)를 덮는다 - "포함"은 모드 하나만 가리킨다
    lblMatchText.Caption = "부분일치"
    lblMatchText.ControlTipText = "칸 안에 그 글자가 들어 있기만 해도 찾습니다(상사로 대한상사를 찾습니다). 끄면 완전일치입니다."
    lblMatchSwitch.ControlTipText = lblMatchText.ControlTipText

    Log "UserForm_Initialize: 상태 복원 (Exclude: " & pIsExcludeMode & ", Stack: " & pIsStackMode & ")", lvlDebug

    BuildOptions
    ResetHoverEffects
    UpdateUI
End Sub

Private Sub UserForm_Activate()
    UpdateUI
    ' 헤더 이름 표시
    If InjectHeaderName <> "" Then
        Dim displayHeader As String
        displayHeader = IIf(Len(InjectHeaderName) > 10, Left(InjectHeaderName, 8) & "...", InjectHeaderName)
        lblInfo.Caption = "[" & displayHeader & "]"
        lblInfo.ControlTipText = InjectHeaderName
    Else
        lblInfo.Caption = "로드 실패"
    End If
End Sub

' 창이 켠 자동 필터를 거르지 않고 닫으면 끈다. 화살표로 건 조건이 있거나 같은 시트에 열린 창이 있으면 남긴다.
Private Sub ReleaseAutoFilter()
    Dim ws As Worksheet, f As Excel.Filter, frm As Object, fws As Worksheet
    On Error GoTo Done
    Set ws = m_rngHeader.Worksheet
    If Not ws.AutoFilterMode Then Exit Sub
    For Each f In ws.AutoFilter.Filters
        If f.On Then Exit Sub
    Next f
    ' 다른 창의 대상이 사라지지 않게 끄는 일을 그 창에 넘긴다
    If Not G_OpenForms Is Nothing Then
        For Each frm In G_OpenForms
            ' 시트가 지워진 창은 대상을 잃을 일이 없다 - 건너뛴다
            Set fws = Nothing
            On Error Resume Next
            Set fws = frm.InjectFilterArea.Worksheet
            On Error GoTo Done
            If fws Is ws Then
                frm.AutoFilterOwned = True
                Exit Sub
            End If
        Next frm
    End If
    modUnivFilter.SetAutoFilter ws.AutoFilter.Range, False
Done:
End Sub

Private Sub UserForm_Terminate()
    Log "UserForm_Terminate: 폼 종료 프로세스 시작", lvlInfo

    ' 폼 종료 시 메모리 누수 방지를 위해 객체 변수 명시적 해제
    On Error Resume Next
    If Not G_OpenForms Is Nothing Then G_OpenForms.Remove MyFormKey
    If AutoFilterOwned Then ReleaseAutoFilter
    On Error GoTo 0

    Set m_rngBody = Nothing
    Set m_rngFilterArea = Nothing
    Set m_rngHeader = Nothing

    ' 폼이 닫힌 후 워크시트나 다른 폼으로 포커스 복원 (Focus API 활용)
    Dim frm As Object
    For Each frm In VBA.UserForms
        If Not frm Is Me Then
            If frm.Visible Then
                FocusAPI.FocusWindowByPartialTitle frm.Caption
                Exit For
            End If
        End If
    Next frm
End Sub

' ==============================================================================
' [Controller] 적용 버튼 -> 파이프라인 위임
' ==============================================================================
Private Sub btnApply_Click()
    Log "btnApply_Click: 적용 버튼 클릭됨", lvlInfo
    On Error GoTo ErrorHandler

    ' 1. 유효성 검사 (View Validation)
    If m_rngBody Is Nothing Or m_rngFilterArea Is Nothing Then
        Log "btnApply_Click: 필수 객체 누락", lvlError
        MsgBox "대상 정보를 찾지 못했습니다.", vbCritical, "UnivFilter": Unload Me: Exit Sub
    End If

    ' 2. 입력값 수집 (View -> Data)
    Dim sInputTxt As String: sInputTxt = Trim(txtFilterValues.text)

    If sInputTxt = "" Then
        AutoCloseMsgBox_Popup "검색할 내용을 입력해주세요!", 1
        txtFilterValues.SetFocus
        Exit Sub
    End If

    ' 3. UI 피드백: 전역 커서는 강제 중단 시 복원되지 않으므로 변경하지 않는다.
    Dim oldCaption As String: oldCaption = lblInfo.Caption
    lblInfo.Caption = "처리 중..."
    Me.Repaint

    ' 4. 파이프라인 실행 (위임)
    Dim result As Object
    Set result = RunCurrentFilter(sInputTxt)

    lblInfo.Caption = oldCaption

    ' 5. 결과 알림 (행 거르기 키와 공용). 오류 안내 뒤에는 폼을 남겨 다시 입력받는다.
    modReport.ShowResult result
    If result("Ok") Then
        Log "RunFilter 성공: " & result("StatusMessage"), lvlInfo
        Unload Me
    ElseIf Len(result("ErrMsg")) > 0 Then
        Log "RunFilter 실패: " & result("ErrMsg"), lvlWarning
        txtFilterValues.SetFocus
    Else
        Unload Me
    End If

    Exit Sub

ErrorHandler:
    MsgBox "행 거르기에 실패했습니다: " & Err.Description, vbCritical, "UnivFilter"
End Sub

' @desc 원래 대상 열의 현재 범위를 해석하고 폼 설정으로 필터를 실행함
Public Function RunCurrentFilter(ByVal inputText As String) As Object
    On Error GoTo InvalidTarget
    If Not modUnivFilter.ResolveFilterTarget(m_rngHeader, m_rngBody, m_rngFilterArea, _
                                             InjectRelativeCol, InjectHeaderName) Then GoTo InvalidTarget
    On Error GoTo 0
    Set RunCurrentFilter = modFilterRun.RunFilter(m_rngBody, m_rngFilterArea, InjectRelativeCol, _
        inputText, pIsExcludeMode, pIsStackMode, pIsPartialMatch, bValueCorrection:=modUnivFilter.ValueCorrection, _
        bPasteOrder:=G_PasteOrder)
    Exit Function
InvalidTarget:
    Dim result As Object
    Set result = CreateObject("Scripting.Dictionary")
    result("Ok") = False
    result("ErrMsg") = "대상 표가 없거나 비어 있습니다. 대상 열에서 행 거르기 설정 창을 다시 열어 주세요."
    Set RunCurrentFilter = result
End Function

Private Sub btnCancel_Click()
    Log "btnCancel_Click: 취소 버튼 클릭", lvlInfo
    Unload Me
End Sub

' ==============================================================================
' [UI Logic] 상태 업데이트 및 스타일 제어
' ==============================================================================
Private Sub UpdateUI()
    ' 스타일 상수 정의 (배경색, 텍스트색, 테두리)
    Const COL_BG_IDLE As Long = &HF3F3F3
    Const COL_TXT_IDLE As Long = &H808080
    Const COL_BORDER_IDLE As Long = &HD0D0D0

    Const COL_GREEN As Long = &H467321
    Const COL_RED As Long = &HC0
    Const COL_RESET As Long = &H947556
    Const COL_STACK As Long = &H503E2C

    ' 1. 모드 표시 업데이트 (포함/제외)
    If pIsExcludeMode Then
        SetLabelStyle lblModeIn, COL_BG_IDLE, COL_TXT_IDLE, False, COL_BORDER_IDLE
        SetLabelStyle lblModeOut, COL_RED, vbWhite, True, COL_RED
    Else
        SetLabelStyle lblModeIn, COL_GREEN, vbWhite, True, COL_GREEN
        SetLabelStyle lblModeOut, COL_BG_IDLE, COL_TXT_IDLE, False, COL_BORDER_IDLE
    End If

    ' 2. 필터 방식 표시 업데이트 (초기화/누적)
    If pIsStackMode Then
        SetLabelStyle lblReset, COL_BG_IDLE, COL_TXT_IDLE, False, COL_BORDER_IDLE
        SetLabelStyle lblStack, COL_STACK, vbWhite, True, COL_STACK
    Else
        SetLabelStyle lblReset, COL_RESET, vbWhite, True, COL_RESET
        SetLabelStyle lblStack, COL_BG_IDLE, COL_TXT_IDLE, False, COL_BORDER_IDLE
    End If

    ' Label의 표시만 바꾸므로 값 변경 이벤트가 재진입하지 않는다.
    SetCheckStyle lblMatchSwitch, lblMatchText, pIsPartialMatch, True
    SetCheckStyle lblCorrectionSwitch, lblCorrectionText, modUnivFilter.ValueCorrection, Not pIsPartialMatch
    SetCheckStyle lblPasteOrderSwitch, lblPasteOrderText, G_PasteOrder, Not pIsExcludeMode And Not pIsPartialMatch
    SetCheckStyle lblMenuSwitch, lblMenuText, modUnivFilter.ContextMenuOn, True
    If fraOptions.Visible Then
        lblOptions.Caption = "옵션 " & ChrW(&H25B4)
    Else
        lblOptions.Caption = "옵션 " & ChrW(&H25BE)
        ' 접힌 표시는 옵션 이름 그대로 쓴다
        Dim nOn As Long, onName As String
        If modUnivFilter.ValueCorrection Then nOn = nOn + 1: onName = lblCorrectionText.Caption
        If G_PasteOrder Then nOn = nOn + 1: onName = lblPasteOrderText.Caption
        If nOn > 1 Then
            lblOptions.Caption = lblOptions.Caption & " (" & nOn & "개 켜짐)"
        ElseIf nOn = 1 Then
            lblOptions.Caption = lblOptions.Caption & " (" & onName & ")"
        End If
    End If
End Sub

Private Sub SetCheckStyle(ByVal box As MSForms.Label, ByVal text As MSForms.Label, _
                          ByVal checked As Boolean, ByVal enabled As Boolean)
    If checked Then
        box.Caption = ChrW(&H2714)
        SetLabelStyle box, &H805000, vbWhite, True, &H805000
        text.ForeColor = vbBlack
    Else
        box.Caption = ""
        SetLabelStyle box, &HF3F3F3, &H808080, False, &HD0D0D0
        text.ForeColor = &H505050
    End If
    text.Font.Bold = checked
    box.Enabled = enabled
    text.Enabled = enabled
End Sub

Private Sub BuildOptions()
    mCollapsedHeight = Me.Height
    mFooterTop = lblApply.Top
    Set fraOptions = Me.Controls.Add("Forms.Frame.1", "fraOptions", False)
    With fraOptions
        .Caption = ""
        .BorderStyle = fmBorderStyleNone
        .SpecialEffect = fmSpecialEffectFlat
        .BackColor = Me.BackColor
        .Left = lblMatchSwitch.Left
        .Top = txtFilterValues.Top + txtFilterValues.Height + 8
        .Width = txtFilterValues.Left + txtFilterValues.Width - .Left
    End With
    Dim divider As MSForms.Label
    Set divider = AddOptionLabel("lblOptionsDivider", "", 0, 0, fraOptions.Width)
    divider.Height = 1
    divider.BackStyle = fmBackStyleOpaque
    divider.BackColor = &HD0D0D0
    Set lblCorrectionSwitch = AddOptionSwitch("lblCorrectionSwitch", 10)
    Dim textLeft As Single
    textLeft = lblMatchText.Left - lblMatchSwitch.Left
    Set lblCorrectionText = AddOptionLabel("lblCorrectionText", "숫자·날짜 자동보정", _
                                           textLeft, 10, fraOptions.Width - textLeft)
    lblCorrectionText.Top = lblCorrectionSwitch.Top + lblMatchText.Top - lblMatchSwitch.Top
    lblCorrectionText.ControlTipText = _
        "입력과 표시가 다르면 열의 서식으로 다시 찾습니다(1000 → 1,000). " & _
        "반올림으로 다른 값도 선택될 수 있습니다. 행 거르기 키에도 적용됩니다."
    lblCorrectionSwitch.ControlTipText = lblCorrectionText.ControlTipText
    Dim nextTop As Single
    nextTop = lblCorrectionSwitch.Top + lblCorrectionSwitch.Height + 6
    Set lblPasteOrderSwitch = AddOptionSwitch("lblPasteOrderSwitch", nextTop)
    Set lblPasteOrderText = AddOptionLabel("lblPasteOrderText", "목록 순서로 정렬", textLeft, _
        nextTop + lblMatchText.Top - lblMatchSwitch.Top, fraOptions.Width - textLeft)
    lblPasteOrderText.ControlTipText = "필터 결과 행을 목록 순서대로 정렬합니다. 행 순서가 실제로 바뀌며 " & _
        "Ctrl+Z로 되돌립니다. 정렬하면 값이 달라질 수 있는 수식이 있으면 정렬하지 않습니다. 포함·완전일치에서만 동작합니다."
    lblPasteOrderSwitch.ControlTipText = lblPasteOrderText.ControlTipText
    ' 접힌 옵션 줄의 요약은 거르기 옵션 둘만 센다 - 메뉴는 거르기 결과와 무관하다
    nextTop = lblPasteOrderSwitch.Top + lblPasteOrderSwitch.Height + 6
    Set lblMenuSwitch = AddOptionSwitch("lblMenuSwitch", nextTop)
    Set lblMenuText = AddOptionLabel("lblMenuText", "우클릭 메뉴 보이기", textLeft, _
        nextTop + lblMatchText.Top - lblMatchSwitch.Top, fraOptions.Width - textLeft)
    lblMenuText.ControlTipText = "셀 우클릭 메뉴에 이 추가 기능의 네 줄을 붙입니다. 끄면 키만 남습니다."
    lblMenuSwitch.ControlTipText = lblMenuText.ControlTipText
    Set lblKeys = AddOptionLabel("lblKeys", "단축키 바꾸기...", textLeft, _
        lblMenuText.Top + lblMenuSwitch.Height + 6, fraOptions.Width - textLeft)
    lblKeys.ForeColor = &H805000
    lblKeys.ControlTipText = "기능마다 누를 키를 바꾸거나 끕니다."
    fraOptions.Height = lblKeys.Top + lblKeys.Height + 4
    Set lblOptions = Me.Controls.Add("Forms.Label.1", "lblOptions", True)
    With lblOptions
        .Left = txtFilterValues.Left
        .Top = mFooterTop
        .Width = lblCancel.Left - .Left - 6
        .Height = lblApply.Height
        .Font.Name = lblMatchText.Font.Name
        .Font.Size = lblMatchText.Font.Size
        .Font.Bold = False
        .ForeColor = &H505050
        .BackStyle = fmBackStyleTransparent
        .ControlTipText = "옵션 펼치기/접기"
    End With
End Sub

Private Function AddOptionSwitch(ByVal name As String, ByVal top As Single) As MSForms.Label
    Dim box As MSForms.Label
    Set box = AddOptionLabel(name, "", 0, top, lblMatchSwitch.Width)
    With box
        .Height = lblMatchSwitch.Height
        .Font.Name = lblMatchSwitch.Font.Name
        .Font.Size = lblMatchSwitch.Font.Size
        .TextAlign = lblMatchSwitch.TextAlign
        .BackStyle = fmBackStyleOpaque
    End With
    Set AddOptionSwitch = box
End Function

Private Function AddOptionLabel(ByVal name As String, ByVal caption As String, _
                                ByVal left As Single, ByVal top As Single, ByVal width As Single) As MSForms.Label
    Dim label As MSForms.Label
    Set label = fraOptions.Controls.Add("Forms.Label.1", name, True)
    With label
        .Left = left: .Top = top: .Width = width
        .Font.Name = lblMatchText.Font.Name
        .Font.Size = lblMatchText.Font.Size
        .Font.Bold = False
        .ForeColor = &H505050
        .BackStyle = fmBackStyleTransparent
        .WordWrap = False
        .Caption = caption
        .AutoSize = False
        .Height = lblMatchText.Height
    End With
    Set AddOptionLabel = label
End Function

' @desc 하단 옵션 영역을 펼치거나 접고 폼 높이를 조정함
Public Sub ToggleOptions()
    fraOptions.Visible = Not fraOptions.Visible
    Dim extra As Single
    If fraOptions.Visible Then extra = fraOptions.Top + fraOptions.Height + 8 - mFooterTop
    lblApply.Top = mFooterTop + extra
    lblCancel.Top = lblApply.Top
    lblOptions.Top = lblApply.Top
    Me.Height = mCollapsedHeight + extra
    If Me.Visible And fraOptions.Visible Then
        If Me.Top + Me.Height > Application.Top + Application.Height - 10 Then
            Me.Top = Application.Top + Application.Height - Me.Height - 10
        End If
        If Me.Top < Application.Top + 10 Then Me.Top = Application.Top + 10
    End If
    UpdateUI
End Sub

' @desc 완전일치에서 자동보정 옵션을 전환하고 공통 설정에 반영함
Public Sub ToggleValueCorrection()
    If pIsPartialMatch Then Exit Sub
    modUnivFilter.ValueCorrection = Not modUnivFilter.ValueCorrection
    UpdateUI
End Sub

Private Sub lblOptions_Click(): ToggleOptions: End Sub
Private Sub lblCorrectionSwitch_Click(): ToggleValueCorrection: End Sub
Private Sub lblCorrectionText_Click(): ToggleValueCorrection: End Sub

' @desc 포함/완전일치에서 목록 순서 정렬 옵션을 전환하고 세션 설정에 반영함
Public Sub TogglePasteOrder()
    If pIsExcludeMode Or pIsPartialMatch Then Exit Sub
    G_PasteOrder = Not G_PasteOrder
    UpdateUI
End Sub

Private Sub lblPasteOrderSwitch_Click(): TogglePasteOrder: End Sub
Private Sub lblPasteOrderText_Click(): TogglePasteOrder: End Sub

' @desc 우클릭 메뉴 보이기를 전환해 메뉴를 바로 붙이거나 떼고 공통 설정에 반영함
Public Sub ToggleContextMenu()
    modUnivFilter.ContextMenuOn = Not modUnivFilter.ContextMenuOn
    UpdateUI
End Sub

Private Sub lblMenuSwitch_Click(): ToggleContextMenu: End Sub
Private Sub lblMenuText_Click(): ToggleContextMenu: End Sub

Private Sub lblKeys_Click(): frmKeys.Show: End Sub

' 공용 스타일 적용 헬퍼
Private Sub SetLabelStyle(lbl As MSForms.Label, bgCol As Long, fontCol As Long, isBold As Boolean, borderCol As Long)
    With lbl
        .BackColor = bgCol: .ForeColor = fontCol: .Font.Bold = isBold
        .BorderStyle = fmBorderStyleSingle: .BorderColor = borderCol
    End With
End Sub

' ==============================================================================
' [Event Handlers] 클릭 및 마우스 인터랙션
' ==============================================================================
Private Sub lblModeIn_Click():  pIsExcludeMode = False: G_LastExcludeMode = False: UpdateUI: Log "Mode Change: Include", lvlDebug: End Sub
Private Sub lblModeOut_Click(): pIsExcludeMode = True:  G_LastExcludeMode = True:  UpdateUI: Log "Mode Change: Exclude", lvlDebug: End Sub
Private Sub lblReset_Click():   pIsStackMode = False:   G_LastStackMode = False:   UpdateUI: Log "Mode Change: Reset", lvlDebug: End Sub
Private Sub lblStack_Click():   pIsStackMode = True:    G_LastStackMode = True:    UpdateUI: Log "Mode Change: Stack", lvlDebug: End Sub

' 매칭 모드 스위치 클릭
Private Sub lblMatchSwitch_Click()
    pIsPartialMatch = Not pIsPartialMatch
    UpdateUI
End Sub

' 매칭 모드 텍스트 라벨 클릭 (스위치와 동일 동작)
Private Sub lblMatchText_Click()
    lblMatchSwitch_Click
End Sub

' 적용/취소 가상 버튼 클릭 처리
Private Sub lblApply_Click(): Call btnApply_Click: End Sub
Private Sub lblCancel_Click(): Call btnCancel_Click: End Sub

' [UI 호버 효과] 마우스가 폼 위를 떠다닐 때 스타일 초기화
Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    ' MouseMove는 로그를 남기지 않음 (로그 폭주 방지)
    ResetHoverEffects
End Sub

' 모든 호버 스타일 초기화 (기본 상태로 복구)
Private Sub ResetHoverEffects()
    lblApply.BackColor = &H606060: lblApply.ForeColor = vbWhite
    lblCancel.BackColor = &H8000000F: lblCancel.ForeColor = &H505050
    UpdateUI
End Sub

' [개별 호버 이벤트] 마우스 오버 시 시각적 반응
Private Sub lblModeIn_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    If pIsExcludeMode Then lblModeIn.BackColor = &HE0E0E0
End Sub
Private Sub lblModeOut_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    If Not pIsExcludeMode Then lblModeOut.BackColor = &HE0E0E0
End Sub
Private Sub lblReset_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    If pIsStackMode Then lblReset.BackColor = &HE0E0E0
End Sub
Private Sub lblStack_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    If Not pIsStackMode Then lblStack.BackColor = &HE0E0E0
End Sub
Private Sub lblMatchSwitch_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    If Not pIsPartialMatch Then lblMatchSwitch.BackColor = &HE0E0E0
End Sub
Private Sub lblMatchText_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    If Not pIsPartialMatch Then lblMatchSwitch.BackColor = &HE0E0E0
End Sub
Private Sub lblApply_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    lblApply.BackColor = &H303030
End Sub
Private Sub lblCancel_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    lblCancel.BackColor = &HE0E0E0
End Sub

' ==============================================================================
' [Shared Logic] 단축키 공용 처리기 (리모컨)
' ==============================================================================
Private Sub RunGlobalShortcuts(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)

    ' -----------------------------------------------------------
    ' 1. [Tab] 부분일치 토글
    ' -----------------------------------------------------------
    If KeyCode = vbKeyTab Then
        lblMatchSwitch_Click
        KeyCode = 0 ' 포커스 이동 방지
        Exit Sub
    End If

    ' -----------------------------------------------------------
    ' 2. [F1 ~ F4] 필터 모드 변경 / [F5] 실행
    ' -----------------------------------------------------------
    Select Case KeyCode
        Case vbKeyF1: lblModeIn_Click: KeyCode = 0
        Case vbKeyF2: lblModeOut_Click: KeyCode = 0
        Case vbKeyF3: lblReset_Click: KeyCode = 0
        Case vbKeyF4: lblStack_Click: KeyCode = 0
        Case vbKeyF5: Call btnApply_Click:              KeyCode = 0
    End Select

End Sub

' 1. 텍스트 박스에서 키를 눌렀을 때
Private Sub txtFilterValues_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Call RunGlobalShortcuts(KeyCode, Shift)
End Sub

' 2. 폼 배경에서 키를 눌렀을 때
Private Sub UserForm_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Call RunGlobalShortcuts(KeyCode, Shift)
End Sub
