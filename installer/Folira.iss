; Folira Windows installer. Build it with scripts/build-installer.ps1, which checks the product
; build, stages the payload (product files plus desktop\) and passes these defines to ISCC.
#ifndef BuildPayload
  #error BuildPayload must identify the staged Folira payload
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
; Each version is installed in its own folder below {app}. MCP clients keep folira.exe running for
; a whole session, so an upgrade never overwrites a running engine: it adds a new folder, moves
; this user's client entries to it and removes older folders that are no longer in use.
#define VersionFolder "app-" + BuildVersion

[Setup]
AppId={#FoliraAppId}
AppName={#FoliraAppName}
AppVersion={#BuildVersion}
AppVerName={#FoliraAppName} {#BuildVersion}
AppPublisher=Folira contributors
; Per user ("Install for me only", no administrator rights, %LOCALAPPDATA%\Programs\Folira) by
; default; "Install for all users" (Program Files) needs an administrator. /CURRENTUSER and
; /ALLUSERS choose the mode on the command line. An upgrade keeps the mode of the installed copy.
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=dialog commandline
UsePreviousPrivileges=yes
DefaultDirName={autopf}\{#FoliraDefaultFolder}
DefaultGroupName={#FoliraAppName}
DisableProgramGroupPage=yes
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
MinVersion=10.0.19041
UninstallDisplayName={#FoliraAppName}
UninstallDisplayIcon={app}\{#VersionFolder}\desktop\Folira.Desktop.exe
SetupIconFile={#BuildIcon}
LicenseFile={#BuildPayload}\LICENSE
OutputBaseFilename=Folira-Setup-{#BuildVersion}-win-x64
Compression=lzma2
SolidCompression=yes
LZMAUseSeparateProcess=yes
WizardStyle=modern
UsePreviousTasks=no
; Running folira.exe processes belong to MCP clients; Setup never closes them. Files of a running
; version are never replaced because each version has its own folder.
CloseApplications=no
RestartApplications=no
SetupLogging=yes
UninstallLogging=yes

[Tasks]
Name: "claude"; Description: "Claude Code"; GroupDescription: "Enable Folira for your Windows account in (Folira Setup can change this later):"; Flags: unchecked
Name: "claudedesktop"; Description: "Claude desktop app"; GroupDescription: "Enable Folira for your Windows account in (Folira Setup can change this later):"; Flags: unchecked
Name: "codex"; Description: "Codex"; GroupDescription: "Enable Folira for your Windows account in (Folira Setup can change this later):"; Flags: unchecked
Name: "antigravity"; Description: "Google Antigravity"; GroupDescription: "Enable Folira for your Windows account in (Folira Setup can change this later):"; Flags: unchecked

[Files]
; The payload is the verified product build plus desktop\ (Folira Setup); installer-payload.json
; lists every file and where it came from. folira-verify is a build and test tool and never installed.
Source: "{#BuildPayload}\*"; DestDir: "{app}\{#VersionFolder}"; Excludes: "folira-verify*"; Check: IsNewVersionFolder; Flags: ignoreversion recursesubdirs createallsubdirs
; Reinstalling a version that is already present only restores missing files: existing files may
; belong to a running engine and are never replaced.
Source: "{#BuildPayload}\*"; DestDir: "{app}\{#VersionFolder}"; Excludes: "folira-verify*"; Check: IsExistingVersionFolder; Flags: onlyifdoesntexist recursesubdirs createallsubdirs

[Icons]
Name: "{group}\Folira Setup"; Filename: "{app}\{#VersionFolder}\desktop\Folira.Desktop.exe"; WorkingDir: "{app}\{#VersionFolder}"; Comment: "Enable or disable Folira for your MCP clients and check the installation"

[Run]
Filename: "{app}\{#VersionFolder}\desktop\Folira.Desktop.exe"; Description: "Open Folira Setup"; WorkingDir: "{app}\{#VersionFolder}"; Flags: nowait postinstall skipifsilent unchecked runasoriginaluser

[UninstallDelete]
; Version folders and folders an upgrade could not finish deleting; nothing else below {app}.
Type: filesandordirs; Name: "{app}\app-*"
Type: filesandordirs; Name: "{app}\.remove-*"

[Code]
const
  ClientCount = 4;
  UninstallKey = 'Software\Microsoft\Windows\CurrentVersion\Uninstall\{#FoliraAppId}_is1';

var
  VersionFolderExisted: Boolean;

function ClientId(Index: Integer): String;
begin
  case Index of
    0: Result := 'claude';
    1: Result := 'claude-desktop';
    2: Result := 'codex';
  else
    Result := 'antigravity';
  end;
end;

function ClientTask(Index: Integer): String;
begin
  case Index of
    0: Result := 'claude';
    1: Result := 'claudedesktop';
    2: Result := 'codex';
  else
    Result := 'antigravity';
  end;
end;

function ClientName(Index: Integer): String;
begin
  case Index of
    0: Result := 'Claude Code';
    1: Result := 'Claude desktop app';
    2: Result := 'Codex';
  else
    Result := 'Google Antigravity';
  end;
end;

function IsNewVersionFolder: Boolean;
begin
  Result := not VersionFolderExisted;
end;

function IsExistingVersionFolder: Boolean;
begin
  Result := VersionFolderExisted;
end;

function Engine: String;
begin
  Result := ExpandConstant('{app}\{#VersionFolder}\folira.exe');
end;

function FromInstallation: String;
begin
  Result := ' --from ' + AddQuotes(ExpandConstant('{app}'));
end;

// Runs folira.exe client-registration as the user who started Setup. Client settings belong to
// that user, and the engine refuses to change them from an elevated process. In administrative
// install mode Setup runs elevated, so the engine is started with ExecAsOriginalUser (its output
// is not captured); otherwise its JSON result goes to the log. Never called by an elevated
// uninstaller, where ExecAsOriginalUser is not available.
function RunEngine(const Params: String; var Code: Integer): Boolean;
begin
  Log('Running folira.exe ' + Params);
  try
    if IsAdminInstallMode then
      Result := ExecAsOriginalUser(Engine, Params, ExpandConstant('{app}'), SW_HIDE, ewWaitUntilTerminated, Code)
    else
      Result := ExecAndLogOutput(Engine, Params, ExpandConstant('{app}'), SW_SHOWNORMAL, ewWaitUntilTerminated, Code, nil);
  except
    Result := False;
    Code := -1;
    Log('folira.exe could not be started: ' + GetExceptionMessage);
  end;
  if Result then
    Log(Format('folira.exe exit code %d', [Code]))
  else
    Log('folira.exe did not run');
end;

function InitializeSetup: Boolean;
begin
  Result := True;
  // A per-user copy beside an all-users one is a second installation with its own engine.
  if (not IsAdminInstallMode) and RegKeyExists(HKEY_LOCAL_MACHINE_64, UninstallKey) then
  begin
    Log('Folira is also installed for all users on this computer.');
    if not WizardSilent then
      Result := MsgBox('Folira is already installed for all users on this computer. Installing it for you only creates a second, separate installation; '
        + 'each client entry starts the copy that enabled it.' + #13#10#13#10 + 'Continue?', mbConfirmation, MB_YESNO) = IDYES;
  end;
end;

// adopt moves this user's client entries that an earlier version of this installation registered
// to the new engine, with their arguments, and adds nothing. A selected task then runs adopt
// --register: it registers where there is no entry, keeps an entry of this installation as it is
// and never replaces another entry (no --replace); a conflict or failure is reported, not fatal.
// Returns whether every client is known to hold no entry that starts an older version folder.
function UpdateRegistrations(var Attention: String): Boolean;
var
  I, Code: Integer;
  Params: String;
begin
  Result := True;
  for I := 0 to ClientCount - 1 do
  begin
    Params := 'client-registration adopt --client ' + ClientId(I) + FromInstallation;
    if (not RunEngine(Params, Code)) or (Code <> 0) then
    begin
      Result := False;
      Log(ClientName(I) + ': entries of earlier versions were not confirmed as moved; older version folders are kept.');
    end;
    if WizardIsTaskSelected(ClientTask(I)) then
    begin
      if not RunEngine(Params + ' --register', Code) then
        Attention := Attention + #13#10 + '- ' + ClientName(I) + ': folira.exe could not be started.'
      else if Code = 2 then
        Attention := Attention + #13#10 + '- ' + ClientName(I) + ': it already has a folira entry that Folira did not write for this installation; it was left unchanged.'
      else if Code <> 0 then
        Attention := Attention + #13#10 + '- ' + ClientName(I) + ': registration did not complete (see the setup log).';
    end;
  end;
end;

// Older version folders of a per-user installation are removed when nothing runs from them:
// Windows refuses to rename a folder while a program inside it runs, so a version a client session
// still uses is left and removed by a later install. In administrative install mode other users'
// client entries can still start an older version, so those folders are kept until uninstall.
procedure RemoveOlderVersions(EntriesMoved: Boolean);
var
  FindRec: TFindRec;
  Base, Trash: String;
  Names: TStringList;
  I: Integer;
begin
  Base := ExpandConstant('{app}');
  Names := TStringList.Create;
  try
    if FindFirst(Base + '\.remove-*', FindRec) then
    try
      repeat
        if (FindRec.Attributes and FILE_ATTRIBUTE_DIRECTORY) <> 0 then
          Names.Add(FindRec.Name);
      until not FindNext(FindRec);
    finally
      FindClose(FindRec);
    end;
    for I := 0 to Names.Count - 1 do
      if not DelTree(Base + '\' + Names[I], True, True, True) then
        Log('Could not finish removing ' + Names[I] + '; a later install or the uninstaller removes it.');

    if IsAdminInstallMode then
    begin
      Log('All-users installation: older version folders are kept because other users'' client entries may still start them.');
      exit;
    end;
    if not EntriesMoved then
    begin
      Log('Older version folders are kept because some client entries could not be checked or moved.');
      exit;
    end;
    Names.Clear;
    if FindFirst(Base + '\app-*', FindRec) then
    try
      repeat
        if ((FindRec.Attributes and FILE_ATTRIBUTE_DIRECTORY) <> 0) and (CompareText(FindRec.Name, '{#VersionFolder}') <> 0) then
          Names.Add(FindRec.Name);
      until not FindNext(FindRec);
    finally
      FindClose(FindRec);
    end;
    for I := 0 to Names.Count - 1 do
    begin
      Trash := Base + '\.remove-' + Names[I] + '-' + GetDateTimeString('yyyymmddhhnnss', #0, #0);
      if RenameFile(Base + '\' + Names[I], Trash) then
      begin
        Log('Removing older version ' + Names[I]);
        if not DelTree(Trash, True, True, True) then
          Log('Could not finish removing ' + Names[I] + '; a later install or the uninstaller removes it.');
      end
      else
        Log('Older version ' + Names[I] + ' is in use and was left in place.');
    end;
  finally
    Names.Free;
  end;
end;

procedure CurStepChanged(CurStep: TSetupStep);
var
  Attention, Text: String;
  EntriesMoved: Boolean;
begin
  if CurStep = ssInstall then
    VersionFolderExisted := DirExists(ExpandConstant('{app}\{#VersionFolder}'))
  else if CurStep = ssPostInstall then
  begin
    Attention := '';
    EntriesMoved := UpdateRegistrations(Attention);
    RemoveOlderVersions(EntriesMoved);
    Text := '';
    if Attention <> '' then
    begin
      Log('Client registration needs attention:' + Attention);
      Text := 'Folira was installed, but these clients were not enabled:' + Attention + #13#10#13#10
        + 'Open Folira Setup from the Start menu to review them. It shows the existing entry and asks before replacing it.';
    end;
    if IsAdminInstallMode then
    begin
      if Text <> '' then Text := Text + #13#10#13#10;
      Text := Text + 'Folira was installed for all users. Client registration belongs to each Windows account: the clients selected here were enabled for your account only. '
        + 'Other users enable Folira themselves in Folira Setup.';
    end;
    if (Text <> '') and (not WizardSilent) then
      MsgBox(Text, mbInformation, MB_OK);
  end;
end;

function InitializeUninstall: Boolean;
begin
  Result := True;
  // An elevated uninstaller cannot change client settings: they belong to each user, the engine
  // refuses elevated changes and the uninstaller cannot start a program as the original user.
  if IsAdminInstallMode then
  begin
    Log('Uninstall runs with administrator rights; client entries are not changed.');
    if not UninstallSilent then
      Result := MsgBox('Uninstall runs with administrator rights and cannot change the client settings of each Windows account.' + #13#10#13#10
        + 'Every user who enabled Folira should first open Folira Setup and Disable it for each client. Otherwise their client entries keep pointing to the removed folira.exe.'
        + #13#10#13#10 + 'Continue uninstalling?', mbConfirmation, MB_YESNO) = IDYES;
  end;
end;

// Per-user uninstall: adopt first moves entries an earlier version of this installation still
// owns, then remove deletes the entries this installation owns. An entry Folira did not write or
// that changed is preserved (exit 2); neither that nor a failure stops the uninstall.
procedure RemoveRegistrations;
var
  I, Code: Integer;
  Kept, Failed: String;
begin
  Kept := '';
  Failed := '';
  for I := 0 to ClientCount - 1 do
  begin
    RunEngine('client-registration adopt --client ' + ClientId(I) + FromInstallation, Code);
    if not RunEngine('client-registration remove --client ' + ClientId(I), Code) then
      Failed := Failed + #13#10 + '- ' + ClientName(I)
    else if Code = 2 then
      Kept := Kept + #13#10 + '- ' + ClientName(I)
    else if Code <> 0 then
      Failed := Failed + #13#10 + '- ' + ClientName(I);
  end;
  if Kept <> '' then
    Log('Client entries left unchanged:' + Kept);
  if Failed <> '' then
    Log('Client entries not checked:' + Failed);
  if ((Kept <> '') or (Failed <> '')) and (not UninstallSilent) then
  begin
    if Kept <> '' then
      Kept := 'These clients have a folira entry that this installation did not write or that changed since, so it was left unchanged:' + Kept
        + #13#10 + 'Remove it in the client if you no longer need it.' + #13#10#13#10;
    if Failed <> '' then
      Failed := 'These clients could not be checked:' + Failed + #13#10
        + 'If their folira entry starts the removed folira.exe, remove it in the client.' + #13#10#13#10;
    MsgBox(Kept + Failed + 'The uninstall log lists the details.', mbInformation, MB_OK);
  end;
end;

procedure CurUninstallStepChanged(CurUninstallStep: TUninstallStep);
begin
  if (CurUninstallStep = usUninstall) and (not IsAdminInstallMode) then
    RemoveRegistrations;
end;

#ifdef SavePreprocessed
// build-installer.ps1 -Preprocessed: the script as ISCC compiles it, for review.
#expr SaveToFile(SavePreprocessed)
#endif
