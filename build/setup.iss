; 쌤 데스크 (교사용 올인원 맞춤 데스크톱 독) 설치 파일 (Inno Setup)
; 포함 항목: 구글 캘린더 · Keep · Tasks · 아침활동 · 전국 학교 급식 · 노션 교무수첩 · 바탕화면 메모 · 수업 타이머 · 시간표/D-Day · 상용구 · 수업모드 · 교실 판서 · QR생성
#define AppName "쌤 데스크"
#define AppVersion "8.5.1"
#define ExeName "SsaemDesk.exe"

[Setup]
AppId={{8E4B6A54-4B2E-4E7E-9D2A-7F3C1B0A9C21}
AppName={#AppName}
AppVersion={#AppVersion}
AppVerName={#AppName} {#AppVersion}
AppPublisher=쌤 데스크
DefaultDirName={autopf}\SsaemDesk
DefaultGroupName={#AppName}
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=dialog
OutputDir=.
OutputBaseFilename=쌤데스크_설치
SetupIconFile=icon.ico
UninstallDisplayIcon={app}\{#ExeName}
Compression=lzma2/fast
SolidCompression=yes
WizardStyle=modern
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible

[Languages]
Name: "korean"; MessagesFile: "compiler:Languages\Korean.isl"

[Tasks]
Name: "desktopicon"; Description: "바탕화면에 바로가기 만들기"; GroupDescription: "추가 작업:"
Name: "startup"; Description: "윈도우 시작할 때 자동으로 실행하기"; GroupDescription: "추가 작업:"

[Files]
Source: "dist\SsaemDesk\{#ExeName}"; DestDir: "{app}"; Flags: ignoreversion
Source: "dist\SsaemDesk\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{group}\{#AppName}"; Filename: "{app}\{#ExeName}"
Name: "{group}\{#AppName} 제거"; Filename: "{uninstallexe}"
Name: "{autodesktop}\{#AppName}"; Filename: "{app}\{#ExeName}"; Tasks: desktopicon

[Registry]
Root: HKCU; Subkey: "Software\Microsoft\Windows\CurrentVersion\Run"; ValueType: string; \
  ValueName: "SsaemDesk"; ValueData: """{app}\{#ExeName}"""; Flags: uninsdeletevalue; Tasks: startup
Root: HKCU; Subkey: "Software\Microsoft\Windows\CurrentVersion\Run"; ValueName: "GoogleWidget"; Flags: deletevalue
Root: HKCU; Subkey: "Software\Microsoft\Windows\CurrentVersion\Run"; ValueName: "DoanNotionQuickNote"; Flags: deletevalue

[Run]
Filename: "{app}\{#ExeName}"; Description: "지금 {#AppName} 실행하기"; Flags: nowait postinstall

[UninstallRun]
Filename: "{cmd}"; Parameters: "/C taskkill /f /im {#ExeName}"; Flags: runhidden; RunOnceId: "KillApp"

[Code]
function InitializeSetup(): Boolean;
var
  ResultCode: Integer;
  Version: String;
begin
  Exec(ExpandConstant('{cmd}'), '/C taskkill /f /im {#ExeName}', '', SW_HIDE, ewWaitUntilTerminated, ResultCode);
  Exec(ExpandConstant('{cmd}'), '/C taskkill /f /im GoogleWidget.exe', '', SW_HIDE, ewWaitUntilTerminated, ResultCode);
  Exec('powershell.exe', '-NoProfile -WindowStyle Hidden -Command "Get-CimInstance Win32_Process | Where-Object { $_.Name -like ''python*'' -and ($_.CommandLine -like ''*google_widget.py*'' -or $_.CommandLine -like ''*meal_widget.pyw*'' -or $_.CommandLine -like ''*calendar_widget.pyw*'' -or $_.CommandLine -like ''*quick_note_app.pyw*'') } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }"', '', SW_HIDE, ewWaitUntilTerminated, ResultCode);

  if not (RegQueryStringValue(HKLM, 'SOFTWARE\WOW6432Node\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}', 'pv', Version)
       or RegQueryStringValue(HKCU, 'SOFTWARE\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}', 'pv', Version)) then
  begin
    if MsgBox('이 프로그램은 Microsoft Edge WebView2 런타임이 필요합니다.' + #13#10 +
              '이 컴퓨터에서 찾지 못했습니다. 그래도 설치를 계속할까요?',
              mbConfirmation, MB_YESNO) = IDNO then
    begin
      Result := False;
      Exit;
    end;
  end;
  Result := True;
end;

procedure CurUninstallStepChanged(CurUninstallStep: TUninstallStep);
var
  DataDir: String;
begin
  if (CurUninstallStep = usPostUninstall) and not UninstallSilent then
  begin
    DataDir := ExpandConstant('{userappdata}\GoogleWidget');
    if DirExists(DataDir) then
      if MsgBox('설정, 교무수첩 데이터, 구글 로그인 정보도 지울까요?' + #13#10 + DataDir,
                mbConfirmation, MB_YESNO) = IDYES then
        DelTree(DataDir, True, True, True);
  end;
end;
