# Portable Windows installation

The portable ZIP is the evaluation package for the unsigned `0.1.0-preview.7` preview. The build targets Windows x64 with a Windows API minimum of build 19041. The ZIP bundles the .NET runtime. Desktop Excel or Word must be installed and licensed separately for native operations. The optional desktop companion and Windows installer are in development. [Validation and release status](VALIDATION.md)

Released versions are on the repository's [GitHub Releases](https://github.com/quenzvezda/folira/releases) page. Each release holds the ZIP and its `.sha256`, packaged by CI from the files that passed the direct-only checks on a hosted runner without Office checks; its notes state what CI did not verify. The installer is not published. To build the ZIP from source, follow the [build instructions](../CONTRIBUTING.md).

## Install and verify

Copy the ZIP and its adjacent `.sha256` from a trusted source. SHA256 detects changes only when the checksum itself is trusted; this candidate has no publisher signature. A `.sha256` downloaded from the same release page detects a corrupted or incomplete download, but not a compromised release or account. Extract all files into a new version-specific directory; keep `licenses`, the DLLs, runtime, docs and manifests with the executable. Do not copy only `folira.exe`.

Built-in Windows PowerShell supports the basic portable workflow:

```powershell
$zip = 'C:\Downloads\folira-0.1.0-preview.7-win-x64.zip'
$expected = (Get-Content ($zip + '.sha256')).Split(' ')[0]
if ((Get-FileHash $zip -Algorithm SHA256).Hash -ne $expected) { throw 'Checksum mismatch' }
$install = 'C:\Tools\Folira\0.1.0-preview.7'
if (Test-Path $install) { throw 'Choose a fresh destination' }
Expand-Archive -LiteralPath $zip -DestinationPath $install
& "$install\folira.exe" version
& "$install\folira.exe" doctor
```

No installer, administrator rights, global PATH change, registry change or persistent service is involved. The source repository also supplies `scripts/verify-package.ps1` to verify every `SHA256SUMS` file hash and run the extracted app; the basic steps above do not require the repository. `build-manifest.json` records the actual runtime, SDK, source commit/dirty state and signing status. `source-files.json` binds the build to the reviewed source bytes; it is unsigned provenance, not a CI attestation.

## Choose access roots and configure a client

Create an ordinary local working directory and grant only the document folders needed by that client:

```powershell
& 'C:\Tools\Folira\0.1.0-preview.7\folira.exe' config --root 'D:\Documents\Working'
```

This prints a neutral JSON launch descriptor (`command`, `args`, `transport`) and changes no client settings; `folira.exe client-registration register --client claude|codex|antigravity|claude-desktop` writes such an entry into a client's user-scope configuration ([client registration](ACCESS.md#client-registration-command)). The command is the absolute `folira.exe` path and arguments are `serve`, `--root`, the absolute existing directory. Pass a separate argument for every value; avoid wrapping the command plus arguments into one shell string. `serve --root` is repeatable; `FOLIRA_ROOTS` with semicolon-separated paths is an alternative. Default serve uses local access; explicit restricted mode without allow entries fails closed. Root access includes files returned to your client/model provider, and should be restricted accordingly.

Use the exact product-specific configuration and approval settings documented for the installed client version. See [client compatibility](CLIENT-COMPATIBILITY.md); a launch descriptor or SDK test does not establish that every desktop/web product supports local stdio. Native operations may take up to 90 seconds for a response and can retain work after timeout. Choose an appropriate client request timeout and inspect the structured result. Do not treat a generic transport timeout as successful cancellation.

`serve` reserves stdout for MCP protocol. Run `doctor` separately for human-readable JSON. `doctor` checks registration without activating Office. `doctor --test-office` deliberately creates disposable synthetic workbooks/documents and tests real native exports. It returns nonzero if a requested live test fails. Registration alone is never reported as successful activation.

## Diagnostics

```powershell
& 'C:\Tools\Folira\0.1.0-preview.7\folira.exe' doctor --report 'D:\Documents\folira-diagnostics.json'
```

The destination must be a new absolute path with an existing parent; no file is overwritten. Exported reports omit installation paths and document contents. Review any report before sharing. It contains version, OS/architecture, memory counters, backend registration/test states and known limits. A standalone doctor describes its own process; call MCP `capabilities` to inspect a running server's caches. Test mode intentionally activates Office only when `--test-office` is present. Failed Office startup, busy/modal behavior or uncertain ownership may quarantine the native lane; inspect errors and preserve retained stages until real completion is known. Never terminate all Excel/Word processes as recovery.

## Upgrade, rollback and uninstall

Close the client connection and confirm its owned work has finished. Extract a verified new version beside the old directory, run doctor, and update only that client's executable path after reviewing its configuration. Keep document working copies, checkpoints and explicitly exported PDFs in their authorized document folders. They are user artifacts, independent of the installation directory. Prior server-local artifact IDs and continuations do not survive restart; regenerate them. Rollback means reconnecting to the previous executable path, then re-reading current saved revisions before any edit.

Uninstall by removing the Folira entry from the relevant client configuration after disconnecting (`folira.exe client-registration remove --client <client>` removes an entry that copy registered; see [client registration](ACCESS.md#client-registration-command)), then deleting only the chosen version directory when no Folira-owned operation remains. Folira creates no global install state; its per-user data is the local [issue reports](TOOLS.md#local-issue-reports) directory `%LOCALAPPDATA%\Folira\reports` and, once `client-registration register` or `remove` has run, the registration record `%LOCALAPPDATA%\Folira\client-registrations.json` with its `registration-backups` folder, whose configuration copies can hold other MCP servers' settings. Review it with `folira.exe reports list`, then empty it with `folira.exe reports clear --yes` or delete the directory. Do not delete document working folders, `.folira-checkpoint-*` files, recovery stages or unknown Office processes automatically. Explicitly review retained recovery files and remove them only when no work still owns them.

## Upgrade from older previews

Extract beside the old version and update only the client executable path. `read` and `find_rows` return `format: "table"` by default and native reads stay compact; request `format: "detailed"` for old full records, and `maxPageBytes: 220000` for larger audit pages. Keep all query/pagination options unchanged when following continuations. Optional `skipBlanks` omits only no-value/no-formula cells. `find_rows` accepts `keyType: "date"` and a Gregorian ISO date; see the [tool reference](TOOLS.md#structured-reading-tools). Builds after preview.6 no longer offer the M0 prototypes `read_document` and `render_document`: read with `read`, and preview with `render_pages` or `render_range` followed by `get_render_artifact`. Later builds merge the per-format read tools into `inspect`, `read`, `search` and `compare` (no aliases for the old names) and accept `serve --toolsets` to offer a subset of the tools; re-run `config` and update saved prompts or allowlists that name old tools. The verification commands (`selftest`, `*-test`, `benchmark`, `fixtures`) moved from `folira.exe` into the separate build tool `folira-verify.exe`, which is not part of the ZIP.

Use [the access/registration guide](ACCESS.md) for user-scope Claude Code installation, optional project scope, deny rules and migration from project configuration. Default launch args are just `serve`; existing `--root` configurations remain restricted.
