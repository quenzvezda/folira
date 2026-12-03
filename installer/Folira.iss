#ifndef BuildPayload
  #error BuildPayload must identify the staged Folira distribution
#endif
#ifndef BuildIcon
  #error BuildIcon must identify the branded Folira icon
#endif
#ifndef BuildVersion
  #error BuildVersion is required
#endif
#ifndef FoliraAppId
  #define FoliraAppId "Folira.MCP.Desktop"
#endif
#ifndef FoliraAppName
  #define FoliraAppName "Folira"
#endif
#ifndef FoliraDefaultFolder
  #define FoliraDefaultFolder "Folira"
#endif

[Setup]
AppId={#FoliraAppId}
AppName={#FoliraAppName}
AppPublisher=Folira contributors
AppVersion={#BuildVersion}
DefaultDirName={localappdata}\Programs\{#FoliraDefaultFolder}
DefaultGroupName={#FoliraAppName}
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
MinVersion=10.0.19041
UninstallDisplayIcon={app}\desktop\Folira.Desktop.exe
SetupIconFile={#BuildIcon}
LicenseFile={#BuildPayload}\LICENSE
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
UsePreviousTasks=no
RestartApplications=no
CloseApplications=yes
CloseApplicationsFilter=*.exe,*.dll

[Tasks]
Name: "claude"; Description: "Claude Code (user scope)"; GroupDescription: "Register Folira MCP with:"; Flags: unchecked
Name: "codex"; Description: "Codex (user scope)"; GroupDescription: "Register Folira MCP with:"; Flags: unchecked
Name: "antigravity"; Description: "Google Antigravity (user scope)"; GroupDescription: "Register Folira MCP with:"; Flags: unchecked

[Files]
; The payload is the portable distribution; folira-verify is a build and test tool and is never installed.
Source: "{#BuildPayload}\*"; DestDir: "{app}"; Excludes: "folira-verify.*"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{group}\{#FoliraAppName}"; Filename: "{app}\desktop\Folira.Desktop.exe"; WorkingDir: "{app}"

[Run]
Filename: "{app}\desktop\Folira.Desktop.exe"; Description: "Open Folira setup and diagnostics"; WorkingDir: "{app}"; Flags: nowait postinstall skipifsilent unchecked

[Code]
function ClientCommand(const Action, Client: String; var ResultCode: Integer): Boolean;
begin
  Result := Exec(ExpandConstant('{app}\folira.exe'), 'client-registration ' + Action + ' --client ' + Client,
    ExpandConstant('{app}'), SW_HIDE, ewWaitUntilTerminated, ResultCode);
end;

procedure RegisterOne(const Client: String; var Failed: String);
var
  Code: Integer;
begin
  if not WizardIsTaskSelected(Client) then exit;
  if (not ClientCommand('register', Client, Code)) or (Code <> 0) then
  begin
    Failed := Failed + ' ' + Client;
    Log('Folira registration requires attention for ' + Client);
  end;
end;

procedure CurStepChanged(CurStep: TSetupStep);
var
  Failed: String;
begin
  if CurStep = ssPostInstall then
  begin
    Failed := '';
    RegisterOne('claude', Failed);
    RegisterOne('codex', Failed);
    RegisterOne('antigravity', Failed);
    if (Failed <> '') and (not WizardSilent) then
      MsgBox('Folira was installed. Open Folira from the Start menu to review registration for:' + Failed,
        mbInformation, MB_OK);
  end;
end;

procedure RemoveOne(const Client: String; var Failed: String);
var
  Code: Integer;
begin
  if (not ClientCommand('remove', Client, Code)) or (Code <> 0) then
    Failed := Failed + ' ' + Client;
end;

procedure CurUninstallStepChanged(CurUninstallStep: TUninstallStep);
var
  Failed: String;
begin
  if CurUninstallStep = usUninstall then
  begin
    Failed := '';
    RemoveOne('claude', Failed);
    RemoveOne('codex', Failed);
    RemoveOne('antigravity', Failed);
    if Failed <> '' then
      RaiseException('Could not verify removal of Folira registration for:' + Failed + '. Close your client and retry.');
  end;
end;
