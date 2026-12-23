; Inno Setup Script for QA Test Design Studio v2.1
; Automatically removes previous versions (v1 DecisionTableQA and older v2 QATestDesignStudio)
; while preserving user session.json.

#define MyAppName "QAFrame"
#define MyAppVersion "3.0.0"
#define MyAppPublisher "QAFrame"
#define MyAppExeName "QAFrame.exe"

[Setup]
AppId={{9A3E5F1B-72D4-4C80-B912-6E4F82A1C7D5}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher={#MyAppPublisher}
DefaultDirName={localappdata}\QAFrame
DefaultGroupName={#MyAppName}
PrivilegesRequired=lowest
OutputDir=..\dist_installer
OutputBaseFilename=QAFrame_Setup
SetupIconFile=..\assets\icon.ico
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
DisableWelcomePage=yes
DisableDirPage=yes
DisableProgramGroupPage=yes
DisableReadyPage=yes
DisableFinishedPage=yes
CloseApplications=yes
UninstallDisplayIcon={app}\{#MyAppExeName}

[Languages]
Name: "russian"; MessagesFile: "compiler:Languages\Russian.isl"

[Files]
Source: "..\dist\{#MyAppExeName}"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\assets\icon.ico"; DestDir: "{app}\assets"; Flags: ignoreversion

[Icons]
Name: "{group}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; IconFilename: "{app}\assets\icon.ico"
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; IconFilename: "{app}\assets\icon.ico"
Name: "{group}\Удалить {#MyAppName}"; Filename: "{uninstallexe}"

[Run]
Filename: "{app}\{#MyAppExeName}"; Description: "Запустить {#MyAppName}"; Flags: nowait postinstall

[Code]
procedure RunSilentUninstall(const AppIdKey: String);
var
  UninstallStr: String;
  ResultCode: Integer;
  RegPath: String;
begin
  RegPath := 'Software\Microsoft\Windows\CurrentVersion\Uninstall\' + AppIdKey;
  if RegQueryStringValue(HKCU, RegPath, 'UninstallString', UninstallStr) or
     RegQueryStringValue(HKLM, RegPath, 'UninstallString', UninstallStr) then
  begin
    UninstallStr := RemoveQuotes(UninstallStr);
    if FileExists(UninstallStr) then
      Exec(UninstallStr, '/VERYSILENT /NORESTART /SUPPRESSMSGBOXES', '', SW_HIDE, ewWaitUntilTerminated, ResultCode);
  end;
end;

procedure CleanupLegacyV1();
var
  ResultCode: Integer;
  OldDir, OldDesktopLnk, OldStartMenu: String;
begin
  { Stop running instances of v1 and v2 }
  Exec('taskkill.exe', '/F /IM DecisionTableQA.exe', '', SW_HIDE, ewWaitUntilTerminated, ResultCode);
  Exec('taskkill.exe', '/F /IM QATestDesignStudio.exe', '', SW_HIDE, ewWaitUntilTerminated, ResultCode);
  Exec('taskkill.exe', '/F /IM QAFrame.exe', '', SW_HIDE, ewWaitUntilTerminated, ResultCode);

  { Run registered uninstallers for v1 and previous v2 }
  RunSilentUninstall('{7E8C9F2A-3D4B-4E91-9A2F-81B64D19E3C1}_is1');
  RunSilentUninstall('{9A3E5F1B-72D4-4C80-B912-6E4F82A1C7D5}_is1');

  { Remove any leftover v1 folder and shortcuts }
  OldDir := ExpandConstant('{localappdata}\DecisionTableQA');
  if DirExists(OldDir) then
    DelTree(OldDir, True, True, True);

  OldDesktopLnk := ExpandConstant('{userdesktop}\QA Decision Table Studio.lnk');
  if FileExists(OldDesktopLnk) then
    DeleteFile(OldDesktopLnk);

  OldStartMenu := ExpandConstant('{userprograms}\QA Decision Table Studio');
  if DirExists(OldStartMenu) then
    DelTree(OldStartMenu, True, True, True);
end;

procedure CurStepChanged(CurStep: TSetupStep);
begin
  if CurStep = ssInstall then
  begin
    CleanupLegacyV1();
  end;
end;
