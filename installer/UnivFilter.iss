; UnivFilter 설치 파일 (Inno Setup 6)
; 빌드: release.ps1이 부른다 (iscc /DAppVersion=X /DSourceXlam=<xlam> /O<폴더> installer\UnivFilter.iss)
; 결과: <폴더>\UnivFilter_v<버전>_setup.exe (/O가 없으면 dist\)
; 관리자 권한 없이 현재 사용자에게만 설치한다: xlam은 %APPDATA%\Microsoft\AddIns, 등록은 HKCU의 OPEN 값.
; /DTEST 로 빌드하면 레지스트리와 폴더를 시험용 위치로 바꾼다(installer\test-installer.ps1 전용).

#ifndef AppVersion
  #error AppVersion을 지정하세요. 예: /DAppVersion=1.1.0
#endif
#ifndef SourceXlam
  #error SourceXlam을 지정하세요. 예: /DSourceXlam=..\dist\UnivFilter_v1.1.0.xlam
#endif

#ifdef TEST
  #define ExcelKey "Software\UnivFilterInstallerTest\Excel"
  #define AddinDir "{localappdata}\UnivFilterInstallerTest\AddIns"
  #define AppDir   "{localappdata}\UnivFilterInstallerTest\App"
  #define TheAppId "{{8C1F0B6E-3D2A-4E57-9B61-UNIVFILTERTEST}"
#else
  ; 16.0 = Excel 2016, 2019, 2021, Microsoft 365 공통
  #define ExcelKey "Software\Microsoft\Office\16.0\Excel"
  #define AddinDir "{userappdata}\Microsoft\AddIns"
  #define AppDir   "{localappdata}\UnivFilter"
  #define TheAppId "{{4F7A2C91-6B3E-4D8A-A5C2-9E1D7B3F6A40}"
#endif

; 파일 버전 정보는 숫자만 받는다 - 1.1.0-rc.1 같은 꼬리는 뗀다
#define DashPos Pos("-", AppVersion)
#if DashPos > 0
  #define NumVer Copy(AppVersion, 1, DashPos - 1)
#else
  #define NumVer AppVersion
#endif

[Setup]
AppId={#TheAppId}
AppName=UnivFilter
AppVersion={#AppVersion}
AppVerName=UnivFilter {#AppVersion}
AppPublisher=JM
AppPublisherURL=https://github.com/rfastball/UnivFilter
VersionInfoVersion={#NumVer}
VersionInfoProductTextVersion={#AppVersion}
VersionInfoDescription=UnivFilter Excel 추가 기능 설치
VersionInfoCopyright=Copyright (c) 2026 JM
DefaultDirName={#AppDir}
DisableDirPage=yes
DisableProgramGroupPage=yes
; 고를 것이 없으므로 준비 화면(설치 위치 요약 + 설치 버튼) 한 장 -> 완료 화면(Excel 열기)
PrivilegesRequired=lowest
; Excel 종료는 InitializeSetup이 직접 묻는다 - 재시작 관리자가 Excel을 닫지 않게 한다
CloseApplications=no
OutputDir=..\dist
OutputBaseFilename=UnivFilter_v{#AppVersion}_setup
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
WizardImageFile=assets\wizard-100.bmp,assets\wizard-150.bmp,assets\wizard-200.bmp
WizardSmallImageFile=assets\wizard-small-100.bmp,assets\wizard-small-150.bmp,assets\wizard-small-200.bmp
SetupIconFile=assets\UnivFilter.ico
UninstallDisplayIcon={app}\UnivFilter.ico
UninstallDisplayName=UnivFilter (Excel 추가 기능)

[Languages]
Name: "korean"; MessagesFile: "compiler:Languages\Korean.isl"

[Messages]
; 기본 문구는 조사가 어색하고, 이 설치 파일에 없는 [뒤로]를 언급한다
ReadyLabel1=UnivFilter를 설치할 준비가 되었습니다.
ReadyLabel2a=[설치]를 누르면 설치를 시작합니다.

[Run]
Filename: "excel.exe"; Description: "Excel 열기"; Flags: postinstall nowait shellexec skipifsilent; Check: ExcelInstalled

[InstallDelete]
; 예전 README대로 직접 넣은 버전 이름 사본 - 남겨 두면 추가 기능 목록에 UnivFilter가 두 번 보인다
Type: files; Name: "{#AddinDir}\UnivFilter_v*.xlam"

[Files]
Source: "{#SourceXlam}"; DestDir: "{#AddinDir}"; DestName: "UnivFilter.xlam"; Flags: ignoreversion
Source: "..\LICENSE"; DestDir: "{app}"; Flags: ignoreversion
Source: "assets\UnivFilter.ico"; DestDir: "{app}"; Flags: ignoreversion

[Code]
const
  OptionsKey = '{#ExcelKey}\Options';
  AddinMgrKey = '{#ExcelKey}\Add-in Manager';
  ExcelRunningMsg = 'Excel이 실행 중입니다. Excel 창을 모두 닫은 뒤 [다시 시도]를 누르세요.'#13#10#13#10 +
    '창이 보이지 않는데도 이 메시지가 계속 뜨면 작업 관리자에서 Microsoft Excel을 종료하세요.';

function ExcelRunning: Boolean;
begin
#ifdef TEST
  Result := FileExists(ExpandConstant('{localappdata}\UnivFilterInstallerTest\excel-running'));
#else
  // 숨겨진 Excel 창도 XLMAIN 클래스로 잡힌다
  Result := FindWindowByClassName('XLMAIN') <> 0;
#endif
end;

// Excel은 종료할 때 OPEN 값을 자기 목록으로 덮어쓰므로 Excel이 꺼져 있을 때만 진행한다
function WaitExcelClosed(Silent: Boolean): Boolean;
begin
  Result := True;
  while ExcelRunning do
  begin
    if Silent or (MsgBox(ExcelRunningMsg, mbError, MB_RETRYCANCEL) <> IDRETRY) then
    begin
      Log('Excel 실행 중 - 중단');
      Result := False;
      Exit;
    end;
  end;
end;

function ExcelInstalled: Boolean;
var
  S: String;
begin
  Result := RegQueryStringValue(HKLM, 'SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\excel.exe', '', S);
end;

function UpdateReadyMemo(Space, NewLine, MemoUserInfoInfo, MemoDirInfo, MemoTypeInfo,
  MemoComponentsInfo, MemoGroupInfo, MemoTasksInfo: String): String;
begin
  // 사용자 이름이 든 전체 경로 대신 설명서와 같은 표기를 보인다(시험용 빌드도 같은 화면)
  Result := '설치 위치:' + NewLine + Space + '%APPDATA%\Microsoft\AddIns\UnivFilter.xlam' + NewLine + NewLine +
    'Excel 추가 기능에 등록되어 Excel을 켤 때마다 자동으로 열립니다.';
end;

function InitializeSetup: Boolean;
begin
  Result := WaitExcelClosed(WizardSilent);
end;

function InitializeUninstall: Boolean;
begin
  Result := WaitExcelClosed(UninstallSilent);
end;

// OPEN 값이나 Add-in Manager 항목이 UnivFilter*.xlam(옛 버전 이름 포함)을 가리키는지
function IsUnivFilter(Value: String): Boolean;
var
  S: String;
begin
  S := Value;
  StringChangeEx(S, '"', '', True);
  S := Lowercase(Trim(ExtractFileName(S)));
  if Copy(S, 1, 3) = '/r ' then Delete(S, 1, 3);  // 읽기 전용 열기 스위치
  Result := (Copy(S, 1, 10) = 'univfilter') and (Copy(S, Length(S) - 4, 5) = '.xlam');
end;

function OpenName(I: Integer): String;
begin
  if I = 0 then Result := 'OPEN' else Result := 'OPEN' + IntToStr(I);
end;

// OPEN, OPEN1, ... 에서 UnivFilter 항목을 모두 빼고 번호를 다시 붙인다.
// NewValue가 있으면 첫 UnivFilter 자리(없으면 끝)에 넣는다. 번호가 비면 Excel이 그 뒤를 읽지 않을 수 있다.
procedure RewriteOpenValues(NewValue: String);
var
  Old, Kept: TArrayOfString;
  N, I, K, InsertAt: Integer;
  V: String;
begin
  N := 0;
  while RegQueryStringValue(HKCU, OptionsKey, OpenName(N), V) do
  begin
    SetArrayLength(Old, N + 1);
    Old[N] := V;
    N := N + 1;
  end;

  InsertAt := -1;
  K := 0;
  SetArrayLength(Kept, N + 1);
  for I := 0 to N - 1 do
  begin
    if IsUnivFilter(Old[I]) then
    begin
      if InsertAt < 0 then InsertAt := K;
    end
    else
    begin
      Kept[K] := Old[I];
      K := K + 1;
    end;
  end;

  if NewValue <> '' then
  begin
    if InsertAt < 0 then InsertAt := K;
    for I := K downto InsertAt + 1 do Kept[I] := Kept[I - 1];
    Kept[InsertAt] := NewValue;
    K := K + 1;
  end;

  for I := 0 to N - 1 do RegDeleteValue(HKCU, OptionsKey, OpenName(I));
  for I := 0 to K - 1 do
  begin
    RegWriteStringValue(HKCU, OptionsKey, OpenName(I), Kept[I]);
    Log(OpenName(I) + ' = ' + Kept[I]);
  end;
end;

// 체크 해제된 추가 기능 목록(Add-in Manager)에 남은 UnivFilter 항목을 지운다 - 목록에 두 번 보이지 않게
procedure RemoveFromAddinManager;
var
  Names: TArrayOfString;
  I: Integer;
begin
  if RegGetValueNames(HKCU, AddinMgrKey, Names) then
    for I := 0 to GetArrayLength(Names) - 1 do
      if IsUnivFilter(Names[I]) then
        RegDeleteValue(HKCU, AddinMgrKey, Names[I]);
end;

procedure CurStepChanged(CurStep: TSetupStep);
begin
  if CurStep = ssPostInstall then
  begin
    RemoveFromAddinManager;
    RewriteOpenValues('"' + ExpandConstant('{#AddinDir}\UnivFilter.xlam') + '"');
  end;
end;

procedure CurUninstallStepChanged(CurUninstallStep: TUninstallStep);
begin
  if CurUninstallStep = usUninstall then
  begin
    RemoveFromAddinManager;
    RewriteOpenValues('');
  end;
end;
