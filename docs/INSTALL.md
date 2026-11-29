# Portable Windows installation

This is an unsigned local **0.1.0-preview.5 readiness candidate**, not a public release. Windows x64 (Windows API minimum build19041) is the only build target. It has been exercised on Windows11 build26300 with Office16; that does not establish every Windows/Office combination. The ZIP contains .NET10.0.15 and needs no Git, Python, Node.js, .NET SDK or separate .NET runtime. Microsoft Office desktop must be separately installed, licensed and usable for native Excel/Word operations. Direct XLSX/DOCX reading, supported authoring without formulas and PDF previews work without Office.

## Install and verify

Copy the ZIP and its adjacent `.sha256` from a trusted source. SHA256 detects changes only when the checksum itself is trusted; this candidate has no publisher signature. Extract all files into a new version-specific directory; keep `licenses`, the DLLs, runtime, docs and manifests with the executable. Do not copy only `folira.exe`.

Built-in Windows PowerShell supports the basic portable workflow:

```powershell
$zip = 'C:\Downloads\folira-0.1.0-preview.5-win-x64.zip'
$expected = (Get-Content ($zip + '.sha256')).Split(' ')[0]
if ((Get-FileHash $zip -Algorithm SHA256).Hash -ne $expected) { throw 'Checksum mismatch' }
$install = 'C:\Tools\Folira\0.1.0-preview.5'
if (Test-Path $install) { throw 'Choose a fresh destination' }
Expand-Archive -LiteralPath $zip -DestinationPath $install
& "$install\folira.exe" version
& "$install\folira.exe" doctor
```

No installer, administrator rights, global PATH change, registry change or persistent service is involved. The source repository also supplies `scripts/verify-package.ps1` to verify every `SHA256SUMS` file hash and run the extracted app; the basic steps above do not require the repository. `build-manifest.json` records the actual runtime, SDK, source commit/dirty state and signing status. `source-files.json` binds this dirty local build to the reviewed source bytes; it is unsigned provenance, not a CI attestation.

## Choose access roots and configure a client

Create an ordinary local working directory and grant only the document folders needed by that client:

```powershell
& 'C:\Tools\Folira\0.1.0-preview.5\folira.exe' config --root 'D:\Documents\Working'
```

This prints a neutral JSON launch descriptor (`command`, `args`, `transport`) and changes no client settings. The command is the absolute `folira.exe` path and arguments are `serve`, `--root`, the absolute existing directory. Pass a separate argument for every value; avoid wrapping the command plus arguments into one shell string. `serve --root` is repeatable; `FOLIRA_ROOTS` with semicolon-separated paths is an alternative. Default serve uses local access; explicit restricted mode without allow entries fails closed. Root access includes files returned to your client/model provider, and should be restricted accordingly.

Use the exact product-specific configuration and approval settings documented for the installed client version. See [client compatibility](CLIENT-COMPATIBILITY.md); a launch descriptor or SDK test does not establish that every desktop/web product supports local stdio. Native operations may take up to90seconds for a response and can retain work after timeout. Choose an appropriate client request timeout and inspect the structured result. Do not treat a generic transport timeout as successful cancellation.

`serve` reserves stdout for MCP protocol. Run `doctor` separately for human-readable JSON. `doctor` checks registration without activating Office. `doctor --test-office` deliberately creates disposable synthetic workbooks/documents and tests real native exports. It returns nonzero if a requested live test fails. Registration alone is never reported as successful activation.

## Diagnostics

```powershell
& 'C:\Tools\Folira\0.1.0-preview.5\folira.exe' doctor --report 'D:\Documents\folira-diagnostics.json'
```

The destination must be a new absolute path with an existing parent; no file is overwritten. Exported reports omit installation paths and document contents. Review any report before sharing. It contains version, OS/architecture, memory counters, backend registration/test states and known limits. A standalone doctor describes its own process; call MCP `capabilities` to inspect a running server's caches. Test mode intentionally activates Office only when `--test-office` is present. Failed Office startup, busy/modal behavior or uncertain ownership may quarantine the native lane; inspect errors and preserve retained stages until real completion is known. Never terminate all Excel/Word processes as recovery.

## Upgrade, rollback and uninstall

Close the client connection and confirm its owned work has finished. Extract a verified new version beside the old directory, run doctor, and update only that client's executable path after reviewing its configuration. Keep document working copies, checkpoints and explicitly exported PDFs in their authorized document folders. They are user artifacts, independent of the installation directory. Prior server-local artifact IDs and continuations do not survive restart; regenerate them. Rollback means reconnecting to the previous executable path, then re-reading current saved revisions before any edit.

Uninstall by removing the Folira entry from the relevant client configuration after disconnecting, then deleting only the chosen version directory when no Folira-owned operation remains. Folira creates no global install state. Do not delete document working folders, `.folira-checkpoint-*` files, recovery stages or unknown Office processes automatically. Explicitly review retained recovery files and remove them only when no work still owns them.

## Validate on another clean Windows machine

The actual Office-free Windows requirement was **WAIVED by the maintainer on2026-11-29**, because no such host was available. This optional procedure is retained for future evidence; it is not required to close that waived item. Disabled-Office simulation is not an actual absence test, and bundled-runtime startup does not establish absence of a separate .NET installation. Direct and native readiness commands have also been reported passing on a second PC with Office (Windows build26200); see [M6 evidence](M6-EVIDENCE.md#post-package-second-pc-report-and-requirement-amendment). No Office uninstall, VM setup or GitHub push is required for the current validation decision.

1. Copy only the ZIP and `.sha256`, verify and extract as above. Record Windows edition/build and x64 architecture, and establish that neither Office nor a separate .NET runtime is installed. Do not install either for this gate.
2. Run `folira.exe version`, `folira.exe doctor --report C:\Evidence\doctor.json` (create `C:\Evidence` first), then `folira.exe selftest C:\Evidence\direct-smoke` and `folira.exe readiness-test C:\Evidence\readiness`. The evidence folders must be fresh. These commands contain their SDK test client and synthetic fixtures in the package; no developer tools or Office are needed. The default harness disables Office deliberately, so the independently documented host inventory is what establishes actual absence.
3. Verify doctor reports actual registration unavailable, direct tools/working copies/PDF images work, native calls fail with actionable missing-backend messages, stdout contains protocol only in MCP mode, and test processes exit. Keep version/hash/doctor/readiness reports and the console logs. Do not mark the clean-host gate passed from a screenshot of an installed app alone.

A later test on a machine with desktop Office should separately run `doctor --test-office` and `readiness-test <fresh-directory> --office`. Real named-client and adverse Office tests remain distinct gates. See [M6 evidence](M6-EVIDENCE.md) and [contribution instructions](../CONTRIBUTING.md).

## Preview.3 reading upgrade

Extract beside the old version and update only the client executable path. Compact range/native output is now the default; request `format: "detailed"` for old full records, and `maxPageBytes: 220000` for larger audit pages. Keep all query/pagination options unchanged when following continuations. Optional `skipBlanks` omits only no-value/no-formula cells. `find_rows` accepts `keyType: "date"` and a Gregorian ISO date; see the [preview.3 contract and evidence](PREVIEW3-EVIDENCE.md).

## Preview.4 access and registration

Use [the access/registration guide](ACCESS.md) for user-scope Claude Code installation, optional project scope, deny rules and migration from project configuration. Default launch args are just `serve`; existing `--root` configurations remain restricted.
