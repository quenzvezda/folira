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
; Files a running folira.exe still holds are scheduled for removal after uninstall (see
; ScheduleLeftovers).
Type: filesandordirs; Name: "{app}\app-*"
Type: filesandordirs; Name: "{app}\.remove-*"

[Messages]
; Shown by the uninstaller when something could not be removed. Folira's own message before it
; says which folders were in use and when they are removed, so "remove them manually" is not used.
UninstalledMost=%1 uninstall complete.%n%nSome items could not be removed yet. The uninstall log lists them.

[Code]
const
  ClientCount = 4;
  UninstallKey = 'Software\Microsoft\Windows\CurrentVersion\Uninstall\{#FoliraAppId}_is1';
  // Per-user cleanup after an uninstall that left files in use: HKCU RunOnce values named
  // CleanupValue, CleanupValue + '2', ... Each value deletes named leftover folders of one
  // installation folder and then that folder itself if it is empty.
  RunOnceKey = 'Software\Microsoft\Windows\CurrentVersion\RunOnce';
  CleanupValue = 'FoliraUninstallCleanup';
  // Microsoft documents RunOnce data as "a command line no longer than 260 characters".
  RunOnceLimit = 259;
  PendingRenameKey = 'SYSTEM\CurrentControlSet\Control\Session Manager';
  ReparsePointAttribute = $400;
  // Characters a leftover folder name may contain to be named in the cleanup command. Version
  // folders and .remove-* folders created by Setup only use these.
  SafeNameChars = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789.+-_';

var
  VersionFolderExisted: Boolean;
  // Uninstall: whether every client's entries were removed (RemoveRegistrations) and whether
  // leftover files were queued for deletion at the next restart (administrative mode).
  EntriesAllRemoved: Boolean;
  CleanupNeedsRestart: Boolean;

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

// Adds the names of the folders directly below Base that match Pattern (app-*, .remove-*).
// Links (reparse points) are skipped and logged: Folira never installs them, and nothing below
// them is renamed or deleted.
procedure FindFolders(const Base, Pattern: String; Names: TStringList);
var
  FindRec: TFindRec;
begin
  if FindFirst(Base + '\' + Pattern, FindRec) then
  try
    repeat
      if (FindRec.Attributes and FILE_ATTRIBUTE_DIRECTORY) <> 0 then
      begin
        if (FindRec.Attributes and ReparsePointAttribute) <> 0 then
          Log('Skipping ' + FindRec.Name + ': it is a link, not a folder Folira created.')
        else
          Names.Add(FindRec.Name);
      end;
    until not FindNext(FindRec);
  finally
    FindClose(FindRec);
  end;
end;

function FolderList(Names: TStringList; const Prefix: String): String;
var
  I: Integer;
begin
  Result := '';
  for I := 0 to Names.Count - 1 do
    Result := Result + #13#10 + '- ' + Prefix + Names[I];
end;

// Windows refuses to rename a folder while a program inside it runs or a file in it is open
// without delete sharing; RemoveOlderVersions relies on the same rule. ProbeFolder renames
// Base\Name to a temporary name and immediately back. Returns 0 when the folder is not in use,
// 1 when the rename was refused (in use) and 2 when the folder was renamed but could not be
// renamed back: it then keeps all its files under the name in Probe, which is logged.
function ProbeFolder(const Base, Name: String; var Probe: String): Integer;
var
  I: Integer;
begin
  Probe := Base + '\.inuse-check-' + Name + '-' + GetDateTimeString('yyyymmddhhnnss', #0, #0);
  if not RenameFile(Base + '\' + Name, Probe) then
  begin
    Result := 1;
    exit;
  end;
  Result := 2;
  for I := 1 to 20 do
  begin
    if RenameFile(Probe, Base + '\' + Name) then
    begin
      Result := 0;
      exit;
    end;
    Sleep(250);
  end;
  Log('Could not rename ' + Probe + ' back to ' + Name + '. The folder and its files are kept under that name.');
end;

// Probes every version folder and .remove-* folder of the installation. InUse lists the folders in
// use; Stuck lists a folder the probe could not rename back (with its current path).
procedure ProbeVersionFolders(var InUse, Stuck: String);
var
  Base, Probe: String;
  Names: TStringList;
  I: Integer;
begin
  InUse := '';
  Stuck := '';
  Base := ExpandConstant('{app}');
  Names := TStringList.Create;
  try
    FindFolders(Base, 'app-*', Names);
    FindFolders(Base, '.remove-*', Names);
    for I := 0 to Names.Count - 1 do
      case ProbeFolder(Base, Names[I], Probe) of
        1: InUse := InUse + #13#10 + '- ' + Names[I];
        2: Stuck := Stuck + #13#10 + '- ' + Base + '\' + Names[I] + ' is now ' + Probe;
      end;
  finally
    Names.Free;
  end;
end;

// Removes the per-user cleanup values (HKCU RunOnce) that target the installation folder Base.
// Setup calls it before it copies files: a value left by an earlier uninstall names version
// folders, and one of them may be the version being installed now. Values for other folders
// are kept.
procedure RemoveCleanupValues(const Base: String);
var
  Names: TArrayOfString;
  Data, Target: String;
  I: Integer;
begin
  if not RegGetValueNames(HKEY_CURRENT_USER, RunOnceKey, Names) then
    exit;
  Target := Lowercase('rd "' + Base + '"');
  for I := 0 to GetArrayLength(Names) - 1 do
    if (CompareText(Copy(Names[I], 1, Length(CleanupValue)), CleanupValue) = 0)
      and RegQueryStringValue(HKEY_CURRENT_USER, RunOnceKey, Names[I], Data)
      and (Pos(Target, Lowercase(Data)) > 0) then
    begin
      if RegDeleteValue(HKEY_CURRENT_USER, RunOnceKey, Names[I]) then
        Log('Removed the pending cleanup ' + Names[I] + ' of an earlier uninstall: ' + Data)
      else
        Log('Could not remove the pending cleanup ' + Names[I] + ': ' + Data);
    end;
end;

function IsSafeName(const S: String): Boolean;
var
  I: Integer;
begin
  Result := S <> '';
  for I := 1 to Length(S) do
    if Pos(S[I], SafeNameChars) = 0 then
      Result := False;
end;

// The per-user cleanup commands for the leftover folders Names of Base, each at most
// RunOnceLimit characters:
//   "<system32>\cmd.exe" /d /v:off /c rd /s /q "<Base>\<name>"&rd /s /q "<Base>\<name>"&rd "<Base>"
// Every path is absolute and quoted, names are explicit (no wildcards) and the last command removes
// Base only when it is empty (rd without /s). The commands do not depend on each other or on the
// order they run in. A folder that does not fit or has an unexpected character goes to Manual.
procedure BuildCleanupCommands(const Base: String; Names, Commands, Manual: TStringList);
var
  Head, Tail, Part, Current: String;
  I: Integer;
begin
  Head := '"' + ExpandConstant('{sys}') + '\cmd.exe" /d /v:off /c ';
  Tail := 'rd "' + Base + '"';
  Current := '';
  for I := 0 to Names.Count - 1 do
  begin
    Part := 'rd /s /q "' + Base + '\' + Names[I] + '"&';
    // %, ^ and quotes are special to cmd.exe even inside a quoted path.
    if (Pos('%', Base) > 0) or (Pos('^', Base) > 0) or (Pos('"', Base) > 0) or (Length(Base) < 4)
      or (not IsSafeName(Names[I])) or (Length(Head + Part + Tail) > RunOnceLimit) then
      Manual.Add(Names[I])
    else
    begin
      if (Current <> '') and (Length(Head + Current + Part + Tail) > RunOnceLimit) then
      begin
        Commands.Add(Head + Current + Tail);
        Current := '';
      end;
      Current := Current + Part;
    end;
  end;
  if Current <> '' then
    Commands.Add(Head + Current + Tail);
end;

// Per-user uninstall: one HKCU RunOnce value per command, at the next sign-in of this user.
// Returns False when a value could not be written.
function ScheduleSignInCleanup(const Base: String; Names, Manual: TStringList): Boolean;
var
  Commands: TStringList;
  ValueName: String;
  I, N: Integer;
begin
  Result := True;
  Commands := TStringList.Create;
  try
    BuildCleanupCommands(Base, Names, Commands, Manual);
    RemoveCleanupValues(Base);
    N := 1;
    for I := 0 to Commands.Count - 1 do
    begin
      // A value of the same name for another installation folder is kept: use the next name.
      repeat
        ValueName := CleanupValue;
        if N > 1 then
          ValueName := ValueName + IntToStr(N);
        N := N + 1;
      until not RegValueExists(HKEY_CURRENT_USER, RunOnceKey, ValueName);
      if RegWriteStringValue(HKEY_CURRENT_USER, RunOnceKey, ValueName, Commands[I]) then
        Log(Format('Scheduled cleanup at next sign-in, HKCU\%s value %s (%d characters): %s', [RunOnceKey, ValueName, Length(Commands[I]), Commands[I]]))
      else
      begin
        Log('Could not write the cleanup value ' + ValueName + ': ' + Commands[I]);
        Result := False;
      end;
    end;
  finally
    Commands.Free;
  end;
end;

// Queues Path (a file, or a folder after everything below it) for deletion at the next restart.
// Windows deletes a queued folder at restart only if it is empty then.
function QueueRestartDelete(const Path: String): Boolean;
begin
  Result := True;
  try
    RestartReplace(Path, '');
  except
    Result := False;
    Log('Could not queue ' + Path + ' for deletion at restart: ' + GetExceptionMessage);
  end;
end;

function QueueTree(const Folder: String): Boolean;
var
  FindRec: TFindRec;
  Children: TStringList;
  I: Integer;
begin
  Result := True;
  Children := TStringList.Create;
  try
    if FindFirst(Folder + '\*', FindRec) then
    try
      repeat
        if (FindRec.Name <> '.') and (FindRec.Name <> '..') then
        begin
          if (FindRec.Attributes and ReparsePointAttribute) <> 0 then
          begin
            Log('Not queued (link): ' + Folder + '\' + FindRec.Name);
            Result := False;
          end
          else if (FindRec.Attributes and FILE_ATTRIBUTE_DIRECTORY) <> 0 then
            Children.Add(FindRec.Name)
          else if not QueueRestartDelete(Folder + '\' + FindRec.Name) then
            Result := False;
        end;
      until not FindNext(FindRec);
    finally
      FindClose(FindRec);
    end;
    for I := 0 to Children.Count - 1 do
      if not QueueTree(Folder + '\' + Children[I]) then
        Result := False;
  finally
    Children.Free;
  end;
  if not QueueRestartDelete(Folder) then
    Result := False;
end;

// Administrative uninstall: HKLM RunOnce would run as whichever user signs in next, so the files
// are queued with RestartReplace (MoveFileEx with MOVEFILE_DELAY_UNTIL_REBOOT, administrator
// rights) and the uninstaller asks to restart (UninstallNeedRestart).
procedure ScheduleRestartDelete(const Base: String; Names, Manual: TStringList);
var
  I: Integer;
begin
  for I := 0 to Names.Count - 1 do
    if QueueTree(Base + '\' + Names[I]) then
    begin
      CleanupNeedsRestart := True;
      Log('Queued for deletion at the next restart: ' + Base + '\' + Names[I]);
    end
    else
      Manual.Add(Names[I]);
  if CleanupNeedsRestart then
    QueueRestartDelete(Base);
end;

// Older version folders of a per-user installation are removed when nothing runs from them:
// Windows refuses to rename a folder while a program inside it runs, so a version a client session
// still uses is left and removed by a later install. In administrative install mode other users'
// client entries can still start an older version, so those folders are kept until uninstall.
procedure RemoveOlderVersions(EntriesMoved: Boolean);
var
  Base, Trash: String;
  Names: TStringList;
  I: Integer;
begin
  Base := ExpandConstant('{app}');
  Names := TStringList.Create;
  try
    FindFolders(Base, '.remove-*', Names);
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
    FindFolders(Base, 'app-*', Names);
    for I := 0 to Names.Count - 1 do
    if CompareText(Names[I], '{#VersionFolder}') <> 0 then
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

// An administrative uninstall that left files in use queued them for deletion at the next restart
// (ScheduleRestartDelete). Installing the same version into that folder before the restart would
// lose those files at the restart, so Setup asks to restart first. Inno Setup itself also stops
// when a [Files] destination is queued; this check names the reason and covers the folder too.
function PrepareToInstall(var NeedsRestart: Boolean): String;
var
  Pending, Folder: String;
begin
  Result := '';
  if not RegQueryMultiStringValue(HKEY_LOCAL_MACHINE, PendingRenameKey, 'PendingFileRenameOperations', Pending) then
    exit;
  Folder := ExpandConstant('{app}\{#VersionFolder}');
  Pending := Lowercase(Pending);
  if (Pos(Lowercase('\??\' + Folder + '\'), Pending) > 0) or (Pos(Lowercase('\??\' + Folder) + #0, Pending) > 0) then
  begin
    Log('Files in ' + Folder + ' are queued for deletion at the next restart; Setup asks to restart first.');
    NeedsRestart := True;
    Result := 'An earlier uninstall left files of this Folira version in ' + Folder + ' that Windows deletes at the next restart. '
      + 'Restart Windows, then run Setup again.';
  end;
end;

procedure CurStepChanged(CurStep: TSetupStep);
var
  Attention, Text: String;
  EntriesMoved: Boolean;
begin
  if CurStep = ssInstall then
  begin
    // Before any file is copied: a per-user uninstall may have scheduled the removal of this
    // installation's version folders at the next sign-in, possibly including the one installed now.
    RemoveCleanupValues(ExpandConstant('{app}'));
    VersionFolderExisted := DirExists(ExpandConstant('{app}\{#VersionFolder}'));
  end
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

function LaterRemovalText: String;
begin
  if IsAdminInstallMode then
    Result := 'when Windows restarts'
  else
    Result := 'the next time you sign in to Windows';
end;

// Before anything is removed: a version folder in use belongs to a folira.exe that an MCP client
// (or Folira Setup) still runs. Uninstall cannot delete those files. Retry probes again, Continue
// uninstalls and schedules the files that stay for later removal, Cancel stops before any change.
// A silent uninstall continues and logs the folders.
function CheckFoldersInUse: Boolean;
var
  InUse, Stuck, Text: String;
begin
  Result := True;
  repeat
    ProbeVersionFolders(InUse, Stuck);
    if Stuck <> '' then
    begin
      // Never happens in practice: the folder was renamed a moment before. Nothing was removed;
      // the uninstall stops so the user can give the folder its name back.
      Log('Uninstall stopped: a folder could not be renamed back after the in-use check:' + Stuck);
      if not UninstallSilent then
        MsgBox('Uninstall stopped before removing anything. While checking whether Folira is in use, it renamed a folder and could not rename it back:'
          + Stuck + #13#10#13#10 + 'Rename the folder back to its original name, then uninstall again.', mbError, MB_OK);
      Result := False;
      exit;
    end;
    if InUse = '' then
      exit;
    Log('Version folders in use before uninstall:' + InUse);
    if UninstallSilent then
    begin
      Log('Silent uninstall: continuing. Files that are still in use are scheduled for removal ' + LaterRemovalText + '.');
      exit;
    end;
    Text := 'Folira is still running in an MCP client (for example Claude, Codex or Antigravity), or Folira Setup is open';
    if IsAdminInstallMode then
      Text := Text + ', possibly for another Windows user';
    Text := Text + '. These folders are in use:' + InUse + #13#10#13#10 + 'Close those clients, then choose Retry.';
    // Labels in the order MB_ABORTRETRYIGNORE requires: Retry, Ignore (Continue), Abort (Cancel).
    // (A line of an .iss file must not start with "[", which would open a section.)
    case TaskDialogMsgBox('Folira is still running', Text, mbInformation, MB_ABORTRETRYIGNORE, [
      '&Retry' + #13#10 + 'Check again after closing the clients.',
      '&Continue' + #13#10 + 'Uninstall now. Files still in use are removed ' + LaterRemovalText + '.',
      'Cancel' + #13#10 + 'Stop the uninstall. Nothing is changed.'], 0) of
      IDRETRY:
        Log('Retry: checking the version folders again.');
      IDIGNORE:
        begin
          Log('Continue chosen: uninstalling while folders are in use.');
          exit;
        end;
    else
      begin
        Log('Uninstall cancelled while folders were in use; nothing was changed.');
        Result := False;
        exit;
      end;
    end;
  until False;
end;

function InitializeUninstall: Boolean;
begin
  Result := True;
  EntriesAllRemoved := False;
  CleanupNeedsRestart := False;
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
  // The probe renames each folder back, so the engine is still in place for RemoveRegistrations.
  if Result then
    Result := CheckFoldersInUse;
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
  EntriesAllRemoved := (Kept = '') and (Failed = '');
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

// After the files are removed: version folders (or .remove-* folders) that are still there hold
// files of a running folira.exe. They are scheduled for removal: per user at the next sign-in
// (HKCU RunOnce), with administrator rights at the next restart. Only those folders and then the
// installation folder, if empty, are removed; documents, checkpoints and %LOCALAPPDATA%\Folira
// are never touched.
procedure ScheduleLeftovers;
var
  Base, Text: String;
  Names, Manual: TStringList;
  I: Integer;
begin
  Base := ExpandConstant('{app}');
  Names := TStringList.Create;
  Manual := TStringList.Create;
  try
    FindFolders(Base, 'app-*', Names);
    FindFolders(Base, '.remove-*', Names);
    if Names.Count = 0 then
      exit;
    Log('Folders left after uninstall because files were in use:' + FolderList(Names, Base + '\'));
    if IsAdminInstallMode then
      ScheduleRestartDelete(Base, Names, Manual)
    else if not ScheduleSignInCleanup(Base, Names, Manual) then
    begin
      Manual.Clear;
      for I := 0 to Names.Count - 1 do
        Manual.Add(Names[I]);
    end;
    if Manual.Count > 0 then
      Log('Not scheduled; delete these folders yourself after closing the clients:' + FolderList(Manual, Base + '\'));
    if UninstallSilent then
      exit;

    Text := 'Folira was uninstalled, but some of its files were still in use, most likely by an MCP client that still runs Folira.';
    if Manual.Count < Names.Count then
    begin
      Text := Text + #13#10#13#10 + 'These folders will be removed ' + LaterRemovalText + ':';
      for I := 0 to Names.Count - 1 do
        if Manual.IndexOf(Names[I]) < 0 then
          Text := Text + #13#10 + '- ' + Base + '\' + Names[I];
    end;
    if Manual.Count > 0 then
      Text := Text + #13#10#13#10 + 'These folders could not be scheduled for removal. Close the clients, then delete them yourself:'
        + FolderList(Manual, Base + '\');
    if IsAdminInstallMode then
      Text := Text + #13#10#13#10 + 'Client entries were not changed (administrator uninstall).'
    else if EntriesAllRemoved then
      Text := Text + #13#10#13#10 + 'The Folira entries this installation wrote to your MCP clients were removed, so the clients will not start Folira again.'
    else
      Text := Text + #13#10#13#10 + 'The Folira entries this installation wrote to your MCP clients were removed, except those listed in the earlier message.';
    MsgBox(Text, mbInformation, MB_OK);
  finally
    Manual.Free;
    Names.Free;
  end;
end;

procedure CurUninstallStepChanged(CurUninstallStep: TUninstallStep);
begin
  if (CurUninstallStep = usUninstall) and (not IsAdminInstallMode) then
    RemoveRegistrations
  else if CurUninstallStep = usPostUninstall then
    ScheduleLeftovers;
end;

function UninstallNeedRestart: Boolean;
begin
  Result := CleanupNeedsRestart;
end;

#ifdef SavePreprocessed
// build-installer.ps1 -Preprocessed: the script as ISCC compiles it, for review.
#expr SaveToFile(SavePreprocessed)
#endif
