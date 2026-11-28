# Folira M1 foundation evidence

Status: M1 foundation complete as locally validated; do not interpret this report as a public release. Recorded 2026-11-28 on the same Windows x64/.NET SDK 10.0.402/Office 16.0 development host as M0. No real user documents, client configuration changes, blanket Office termination, global installation, commit or push were used.

## Implemented boundaries

- Explicit `serve --root` (repeatable) or fallback `FOLIRA_ROOTS`; no implicit cwd access and no client authority to expand roots. Local absolute paths only; sibling-prefix escapes, traversal, UNC/device/ADS and ambiguous names rejected. Existing ancestor directories are held without delete sharing and checked through their opened handles. The final source uses OPEN_REPARSE_POINT and checks that same handle before reading, refusing all reparse points.
- Read-only source leases block writers/deletion for the operation lifetime. SHA-256 revision and source selection locators are returned; optional `expectedRevision` rejects stale requests. Hashes are deliberately recomputed and verified per M1 operation, not described as a reusable metadata cache.
- Structured success/error JSON envelopes with request IDs and actionable error codes, plus MCP IsError. Source paths/content/exception messages are absent from default stderr logs. SDK request/payload logging is disabled. Invalid requests do not expose exception stack traces/document contents.
- JSON limited to 512000 UTF-8 bytes; source files to 128000000 bytes; PNG to 8000000 bytes and 1200x2400 bounding box; exported PDFs over 32000000 bytes rejected before rasterization. Existing parser-specific limits remain. Source XML/ZIP reading is a supported subset, not full OpenXML validation. PDF limit is a post-export acceptance bound, not a live disk quota.
- Exclusive per-request artifact directories under the first authorized root, held with ancestor/directory guards. Only known PDF/PNG filenames are cleaned; no recursive traversal. Inline preview metadata returns an artifact ID and revision, with no promised persistent file path. Leases stay alive across timeout responses until the associated worker actually finishes.
- Registration-only doctor/capabilities do not activate Office. Live probes create disposable synthetic files. Live doctor returns nonzero on failure and reports retained probe files if work may still run. Native capability outcomes are scoped to this process; registration is never equated to a successful activation test.
- Native request IDs, one lane acquired before process startup, bounded stdout/stderr collection and 90-second response timeout. Cancellation before launch is a boundary; cancellation/timeout after launch reports possibly running work and quarantines the native lane. No replacement worker overlaps it. Lane release requires actual worker exit and pipe drain, and waits for a proven owned Office PID when worker cleanup did not confirm exit. Malformed/empty output, worker crashes or unconfirmed cleanup conservatively latch the lane unavailable for that instance lifetime, return cleanup_unknown/workMayStillBeRunning, and retain source/artifact lease closures strongly. No kill is used. Direct reading stays available.
- Office settings are saved/restored, including macro security, visibility, alerts, Excel events/link prompts and Word link options. Force-disable macros is set before Word's disposable blank document Add. Quit remains conditional on HWND PID being absent before activation. Existing user sessions are not intentionally attached to or terminated.

## Executed checks

Commands (fresh output directories under ignored `artifacts/`):

```powershell
dotnet build src/Folira/Folira.csproj -c Release --no-restore
artifacts/publish/m1-win-x64/folira.exe foundation-test artifacts/m1-packaged-foundation-2
dotnet src/Folira/bin/Release/net10.0-windows10.0.19041.0/folira.dll selftest artifacts/m1-direct-1
artifacts/publish/m1-win-x64/folira.exe selftest artifacts/m1-packaged-native --office
artifacts/publish/m1-win-x64/folira.exe doctor --test-office
dotnet format src/Folira/Folira.csproj --no-restore --verify-no-changes
git diff --check
./scripts/build.ps1 -Output artifacts/publish/m1-win-x64
./scripts/verify.ps1 -Binary artifacts/publish/m1-win-x64/folira.exe
```

Build succeeded with zero warnings/errors. Final packaged foundation/direct/100000-row benchmark verification passed at `artifacts/check-42383dd8c6ec44e99e14e972e01beadf`. The benchmark direct cold read was 792.7 ms; repeated reads 654.2/219.4/222.4/224.7/287.2 ms, and MCP idle working set 44.8 MiB. These are same-host observations, not SLAs. Packaged native smoke and live doctor both exited zero; doctor reported Excel and Word tested, and a final process inventory found zero Excel/Word processes. Foundation tests passed the executed root/path cases, sibling prefix, real junction bypass, same-source writer exclusion, SHA-256 stale precondition, request/output bounds, temporary cleanup, deep pagination refusal, Office-disabled MCP startup/read, structured policy/backend errors, live-doctor nonzero failure, protocol-only stdout, unknown-cleanup lifetime latching and deterministic timeout/cancellation quarantine/non-overlap/late lease release using a disposable fake child process. The tests do not intentionally hang Office.

**Explicit pending checks:** file and directory symbolic-link fixture creation returned Win32 1314 (required privilege not held). The test reports both as PENDING, not passed. Real directory junction creation/rejection passed. No system privilege setting was changed.

Existing direct smoke passed XLSX row/formula-cache semantics, DOCX table text, bounded request behavior, actual official SDK MCP initialize/list/read, Office-disabled startup and source hashes. Small native smoke passed Word first-page export from a two-page synthetic source, Excel A1:D10 PDF/PNG, PNG signatures, source SHA-256 preservation and confirmed exit of both owned Office PIDs. Native results reported STA, force-disabled macros and external-link updates disabled; settings restoration returned without error. Word and Excel each used a fresh native worker. Neither deep Excel pagination nor a large render was repeated.

## Remaining limits and gates

- M1 is a local foundation milestone, not a hostile-document or OS sandbox. Office itself may parse embedded/linked package data. Compatibility and adverse-document matrices remain M6 work.
- Timeout tests validate coordinator policy with controlled child processes. Real blocked COM/modal dialogs, parent-process termination and ownership-safe hard recovery still require M3/M6 validation. A permanently hung operation or unknown native cleanup can retain one source/artifact lease indefinitely; its instance refuses further native work. Restart is not cleanup evidence. There is no persistent cache or automatic kill/restart.
- Native PDF output can grow until Office returns; the 32 MB bound is enforced before response/rasterization. Crash/forced-server-exit artifact cleanup is not guaranteed. Artifact cleanup failures produce a content-free warning.
- Source revisions currently cost multiple full reads; M2/M3 must optimize with validated fingerprint/cache rules. General search/comparison/edit/create features remain M2/M4, and broad preview selection remains M5.
- Actual clean Windows without Office or a separately installed .NET runtime remains the mandatory M6 release gate accepted when M0 closed. Production runtime patch servicing remains M6; this prototype uses the locally installed 10.0.13 runtime pack. No public package release, signing claim or compatibility guarantee is made.
