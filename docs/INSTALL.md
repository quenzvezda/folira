# Portable Windows installation

The portable ZIP is the evaluation package for the unsigned `0.1.0-preview.10` preview. The build targets Windows x64 with a Windows API minimum of build 19041. The ZIP bundles the .NET runtime. Desktop Excel or Word must be installed and licensed separately for native operations. The optional desktop companion and the [Windows installer](#windows-installer) are in development. [Validation and release status](VALIDATION.md)

Released versions are on the repository's [GitHub Releases](https://github.com/quenzvezda/folira/releases) page. Each release holds the ZIP, the [Windows installer](#windows-installer) and a `.sha256` for each, built by CI from the files that passed the direct-only checks on a hosted runner without Office checks; its notes state what CI did not verify. To build the ZIP or the installer from source, follow the [build instructions](../CONTRIBUTING.md).

## Install and verify

Copy the ZIP and its adjacent `.sha256` from a trusted source. SHA256 detects changes only when the checksum itself is trusted; this candidate has no publisher signature. A `.sha256` downloaded from the same release page detects a corrupted or incomplete download, but not a compromised release or account. Extract all files into a new version-specific directory; keep `licenses`, the DLLs, runtime, docs and manifests with the executable. Do not copy only `folira.exe`.

Built-in Windows PowerShell supports the basic portable workflow:

```powershell
$zip = 'C:\Downloads\folira-0.1.0-preview.10-win-x64.zip'
$expected = (Get-Content ($zip + '.sha256')).Split(' ')[0]
if ((Get-FileHash $zip -Algorithm SHA256).Hash -ne $expected) { throw 'Checksum mismatch' }
$install = 'C:\Tools\Folira\0.1.0-preview.10'
if (Test-Path $install) { throw 'Choose a fresh destination' }
Expand-Archive -LiteralPath $zip -DestinationPath $install
& "$install\folira.exe" version
& "$install\folira.exe" doctor
```

No installer, administrator rights, global PATH change, registry change or persistent service is involved. The source repository also supplies `scripts/verify-package.ps1` to verify every `SHA256SUMS` file hash and run the extracted app; the basic steps above do not require the repository. `build-manifest.json` records the actual runtime, SDK, source commit/dirty state and signing status. `source-files.json` binds the build to the reviewed source bytes; it is unsigned provenance, not a CI attestation.

## Choose access roots and configure a client

Create an ordinary local working directory and grant only the document folders needed by that client:

```powershell
& 'C:\Tools\Folira\0.1.0-preview.10\folira.exe' config --root 'D:\Documents\Working'
```

This prints a neutral JSON launch descriptor (`command`, `args`, `transport`) and changes no client settings; `folira.exe client-registration register --client claude|codex|antigravity|claude-desktop` writes such an entry into a client's user-scope configuration ([client registration](ACCESS.md#client-registration-command)). The command is the absolute `folira.exe` path and arguments are `serve`, `--root`, the absolute existing directory. Pass a separate argument for every value; avoid wrapping the command plus arguments into one shell string. `serve --root` is repeatable; `FOLIRA_ROOTS` with semicolon-separated paths is an alternative. Default serve uses local access; explicit restricted mode without allow entries fails closed. Root access includes files returned to your client/model provider, and should be restricted accordingly.

Use the exact product-specific configuration and approval settings documented for the installed client version. See [client compatibility](CLIENT-COMPATIBILITY.md); a launch descriptor or SDK test does not establish that every desktop/web product supports local stdio. Native operations may take up to 90 seconds for a response and can retain work after timeout. Choose an appropriate client request timeout and inspect the structured result. Do not treat a generic transport timeout as successful cancellation.

`serve` reserves stdout for MCP protocol. Run `doctor` separately for human-readable JSON. `doctor` checks registration without activating Office. `doctor --test-office` deliberately creates disposable synthetic workbooks/documents and tests real native exports. It returns nonzero if a requested live test fails. Registration alone is never reported as successful activation.

## Diagnostics

```powershell
& 'C:\Tools\Folira\0.1.0-preview.10\folira.exe' doctor --report 'D:\Documents\folira-diagnostics.json'
```

The destination must be a new absolute path with an existing parent; no file is overwritten. Exported reports omit installation paths and document contents. Review any report before sharing. It contains version, OS/architecture, memory counters, backend registration/test states and known limits. A standalone doctor describes its own process; call MCP `capabilities` to inspect a running server's caches. Test mode intentionally activates Office only when `--test-office` is present. Failed Office startup, busy/modal behavior or uncertain ownership may quarantine the native lane; inspect errors and preserve retained stages until real completion is known. Never terminate all Excel/Word processes as recovery.

## Upgrade, rollback and uninstall

Close the client connection and confirm its owned work has finished. Extract a verified new version beside the old directory, run doctor, and update only that client's executable path after reviewing its configuration. Keep document working copies, checkpoints and explicitly exported PDFs in their authorized document folders. They are user artifacts, independent of the installation directory. Prior server-local artifact IDs and continuations do not survive restart; regenerate them. Rollback means reconnecting to the previous executable path, then re-reading current saved revisions before any edit.

Uninstall by removing the Folira entry from the relevant client configuration after disconnecting (`folira.exe client-registration remove --client <client>` removes an entry that copy registered; see [client registration](ACCESS.md#client-registration-command)), then deleting only the chosen version directory when no Folira-owned operation remains. Folira creates no global install state; its per-user data is the local [issue reports](TOOLS.md#local-issue-reports) directory `%LOCALAPPDATA%\Folira\reports` and, once `client-registration register` or `remove` has run, the registration record `%LOCALAPPDATA%\Folira\client-registrations.json` with its `registration-backups` folder, whose configuration copies can hold other MCP servers' settings. Review it with `folira.exe reports list`, then empty it with `folira.exe reports clear --yes` or delete the directory. Do not delete document working folders, `.folira-checkpoint-*` files, recovery stages or unknown Office processes automatically. Explicitly review retained recovery files and remove them only when no work still owns them.

## Upgrade from older previews

Extract beside the old version and update only the client executable path. `read` and `find_rows` return `format: "table"` by default and native reads stay compact; for a Word document `read`'s `table` format is lean (table rows as arrays of cell text with derived locators, empty lists omitted, large tables paged by rows); request `format: "detailed"` for old full records (also the earlier Word block structure), and `maxPageBytes: 220000` for larger audit pages. Keep all query/pagination options unchanged when following continuations. Optional `skipBlanks` omits only no-value/no-formula cells. `find_rows` accepts `keyType: "date"` and a Gregorian ISO date; see the [tool reference](TOOLS.md#structured-reading-tools). Builds after preview.6 no longer offer the M0 prototypes `read_document` and `render_document`: read with `read`, and preview with `render_pages` or `render_range` followed by `get_render_artifact`. Later builds merge the per-format read tools into `inspect`, `read`, `search` and `compare` (no aliases for the old names) and accept `serve --toolsets` to offer a subset of the tools; re-run `config` and update saved prompts or allowlists that name old tools. The verification commands (`selftest`, `*-test`, `benchmark`, `fixtures`) moved from `folira.exe` into the separate build tool `folira-verify.exe`, which is not part of the ZIP.

Use [the access/registration guide](ACCESS.md) for user-scope Claude Code installation, optional project scope, deny rules and migration from project configuration. Default launch args are just `serve`; existing `--root` configurations remain restricted.

## Windows installer

**Partly validated.** `Folira-Setup-<version>-win-x64.exe` is published with each [GitHub release](https://github.com/quenzvezda/folira/releases). CI builds it with `scripts/build-installer.ps1` from the same verified build as the release's ZIP and runs Folira Setup's self-test against the staged files, but does not run the installer; it can also be built locally ([build instructions](../CONTRIBUTING.md#windows-installer)). The per-user mode was piloted on one Windows 11 host (install, registration from Setup and from Folira Setup, upgrade while clients ran the older engine, removal of the older folder, uninstall while clients ran the engine, and the sign-in cleanup); see [validation](VALIDATION.md). The all-users mode has not been run, so what this section says about it is the designed behavior only. The setup file is unsigned, so Windows SmartScreen may warn about an unknown publisher; compare it with its `.sha256` first, as for the ZIP:

```powershell
$setup = 'C:\Downloads\Folira-Setup-0.1.0-preview.10-win-x64.exe'
$expected = (Get-Content ($setup + '.sha256')).Split(' ')[0]
if ((Get-FileHash $setup -Algorithm SHA256).Hash -ne $expected) { throw 'Checksum mismatch' }
```

The installer holds the same engine files as the portable ZIP (copied unchanged from a checked `build.ps1` output) plus Folira Setup, the desktop companion (`desktop\Folira.Desktop.exe`). `installer-payload.json` in the installation lists every installed file with its SHA256 and whether it came from the product build or the desktop publish.

### Install mode

Setup first asks how to install:

| Mode | Rights | Default folder | Start menu and uninstall entry |
| --- | --- | --- | --- |
| Install for me only (default) | No administrator rights | `%LOCALAPPDATA%\Programs\Folira` | Current user only |
| Install for all users | Administrator | `%ProgramFiles%\Folira` | All users |

`/CURRENTUSER` or `/ALLUSERS` chooses the mode without the dialog, for example `Folira-Setup-<version>-win-x64.exe /CURRENTUSER /SILENT /TASKS="claude,codex" /LOG="C:\Temp\folira-setup.log"`. An upgrade keeps the mode of the installed copy. Installing for one user on a computer that already has an all-users copy creates a second, separate installation; Setup warns before it continues. Setup always writes a log (`Setup Log <date> #<n>.txt` in `%TEMP%` unless `/LOG` names a file).

### Client registration

The tasks page offers Claude Code, the Claude desktop app, Codex and Google Antigravity, all unchecked (`/TASKS` names: `claude`, `claudedesktop`, `codex`, `antigravity`). Registration is always per Windows account: for each selected client Setup runs `folira.exe client-registration adopt --client <client> --from <installation folder> --register` ([client registration](ACCESS.md#client-registration-command)) as the user who started Setup, never elevated. In all-users mode Setup itself runs elevated and starts the engine with the original user's credentials, so only that user's client configuration and registration record (`%LOCALAPPDATA%\Folira`) change; nothing is written to an administrator profile. Other users enable Folira themselves in Folira Setup from the Start menu; Setup says so when it finishes.

A selected client without a `folira` entry is registered with `--access local`. An entry this installation registered stays as it is, including restricted access chosen in Folira Setup. Setup never passes `--replace`: an entry that another program or Folira copy wrote is a conflict and stays unchanged. A conflict or failure does not fail the installation; Setup lists those clients and asks to open Folira Setup, which shows the existing entry and asks before replacing it. When Setup itself was started from an elevated process (Run as administrator, an elevated terminal), it has no non-elevated user to run as, the engine refuses (`elevated_process`) and the selected clients are reported for Folira Setup. In per-user mode the engine's JSON results are in the setup log; in all-users mode the log has only exit codes.

### Layout and upgrade

Each version is installed in its own folder, `<installation folder>\app-<version>\`, with `folira.exe`, the docs, licenses and manifests, and `desktop\Folira.Desktop.exe`. Client entries start `app-<version>\folira.exe`; the Start menu shortcut **Folira Setup** and the uninstall entry point at the current version. MCP clients keep `folira.exe` running for a whole session, so Setup never closes running `folira.exe` processes or replaces their files: an upgrade adds the new version's folder beside the old one.

After the files are installed, Setup runs `client-registration adopt` (without `--register`) for every client as the installing user. Entries that this installation registered with an earlier version, and that are unchanged since, move to the new `folira.exe` with their arguments, without a conflict prompt. Entries of other copies (the portable ZIP, development builds) are left unchanged. Then, in per-user mode, Setup removes older `app-*` folders that nothing runs from: it renames a folder first, which Windows refuses while a program inside it runs, so a version a client session still uses stays and is removed by a later install or by uninstall. Older folders are kept when a client could not be checked or still holds an entry inside the installation that `adopt` could not move (for example an entry edited by hand). Entries Folira cannot see, such as Claude Code project or local-scope entries that start an older version, stop working when that folder is removed; enable Folira again for them.

In all-users mode Setup keeps older version folders, because other users' client entries may still start them; uninstall removes all versions. Each user moves to the new version with **Enable** in Folira Setup, which currently asks to replace the entry of the older version as it would for any other Folira copy. Reinstalling a version that is already installed restores missing files only and never replaces existing ones; to repair changed files, uninstall and install again.

### Uninstall

Uninstall from Windows Settings > Apps > Installed apps. It removes only installation-owned files: all `app-*` version folders, folders an upgrade could not finish deleting (`.remove-*`), the shortcut and the uninstall entry. It never deletes documents, working copies, checkpoints, exported PDFs, `%LOCALAPPDATA%\Folira\reports`, the registration record or its `registration-backups`.

Close the MCP client sessions that use Folira first. Setup never closes a client's `folira.exe`, and Windows does not delete the files of a program that is still running. In the per-user pilot, uninstalling while two clients still ran the engine left the whole version folder behind (71 files reported as in use) without saying so; the uninstaller now handles this case as follows. In the per-user pilot, Cancel left everything unchanged, Continue removed the client entries and the unused version folder and scheduled the in-use folder, and Windows removed it at the next sign-in. The all-users path below has not been run.

- **Before removing anything**, the uninstaller checks every version folder with the same rename test the upgrade uses: it renames the folder and immediately renames it back, which Windows refuses while a program in the folder runs or a file in it is open. If a folder is in use, an interactive uninstall says that Folira is still running in an MCP client (for example Claude, Codex or Antigravity) or in Folira Setup, lists the folders and offers **Retry** (check again after closing the clients), **Continue** (uninstall now and remove the remaining files later) and **Cancel** (stop; nothing has changed). A silent uninstall continues and writes the folders to the uninstall log. If a folder could be renamed but not renamed back, the uninstall stops before removing anything and names the folder's temporary name so it can be renamed back by hand; this should not happen in practice.
- **After removing files**, any `app-*` or `.remove-*` folder that is still there is scheduled for removal, and the uninstaller says so in a message before its final one (silent: in the log). The message lists the folders and confirms that this installation's client entries were removed, so the clients do not start Folira again; the earlier message about preserved entries still appears when an entry was kept.
  - *Per-user installation:* the uninstaller adds an `HKCU\Software\Microsoft\Windows\CurrentVersion\RunOnce` value named `FoliraUninstallCleanup` (further values `FoliraUninstallCleanup2`, ... only when the folders do not fit in one command). Windows runs it once at the user's next sign-in. The command names each leftover folder by its absolute path and removes the installation folder only if it is empty afterwards: `"C:\WINDOWS\system32\cmd.exe" /d /v:off /c rd /s /q "<installation folder>\app-<version>"&rd "<installation folder>"`. It never deletes anything outside those folders and does nothing when they are already gone. Microsoft limits a RunOnce command to 260 characters; a folder that does not fit, or whose path contains `%` or `^`, is not scheduled and the message asks you to delete it yourself after closing the clients.
  - *All-users installation* (and any uninstaller with administrator rights): an `HKLM` RunOnce entry would run as whichever user signs in next, so the remaining files and folders are queued for deletion at the next restart instead (Inno Setup `RestartReplace`, the Windows pending file rename list), and the uninstaller asks to restart. Windows deletes a queued folder at restart only if it is empty by then, so the installation folder is removed only when nothing else is left in it.
- **Reinstalling before the cleanup ran** is safe. Before copying any file, Setup removes the per-user cleanup values that target its installation folder and logs it, so a pending sign-in cleanup cannot delete a version that was just installed again. The new installation then removes older leftover folders itself when they are no longer in use. If files of the version being installed are queued for deletion at the next restart, Setup stops on its Preparing page and asks to restart Windows first; Inno Setup documents a similar built-in stop when files it installs are queued for replacement or deletion at restart.

- **Per-user installation:** before deleting files, the uninstaller runs `adopt` and then `remove` for every client as the user. Entries this installation owns are removed. An entry Folira did not write, or that changed since, is preserved (exit 2); preserved entries and clients that could not be checked are listed in a message and the uninstall log, and neither stops the uninstall.
- **All-users installation** (and any uninstaller that runs with administrator rights, which includes a per-user installation made from an elevated process): the uninstaller cannot change client settings. They belong to each user, the engine refuses changes from an elevated process, and the uninstaller cannot start a program as the original user. It changes no client entry and first asks for confirmation, explaining that every user who enabled Folira should open Folira Setup and **Disable** it for each client before uninstalling. Entries left behind keep pointing at the removed `folira.exe`: `client-registration status` reports them with `commandExists: false`, and the client fails to start Folira until the entry is removed or replaced.
