# M6 readiness evidence

Status: **in progress; unsigned local 0.1.0-preview.6 readiness candidate**, recorded2026-11-29. This is not a first public release and does not satisfy every M6 gate. Synthetic saved files only. No user Office documents, internal business data, global installs, user MCP configuration changes, pushes or public publication were part of this work.

## Gate checklist

PASS below always names its tested scope. PENDING means no completed evidence for that gate; passing a simulation does not replace it.

| Gate | Status | Evidence / remaining work |
| --- | --- | --- |
| Structured inspect/read/search/compare/copy/edit/revise | PASS locally | New official SDK stdio workflow covers XLSX and Word with source revisions, checkpoints and unchanged originals. |
| Native recalculation, render/review/revise and PDF export | PASS locally | Formula edit12.5→15 produces C2=30; later same-copy change, stale image refusal, fresh preview, separate recalculated copy, Word preview/PDF. The corrected complete harness passed with settled idle state below. |
| Two independent stdio servers | PASS locally | Separate roots; cross-root requests and foreign artifact IDs refused; two distinct live exact Excel identities; closing the first leaves the second usable. Limits are per instance, not machine-wide. |
| Batched direct/PDF resource bounds | PASS for bounded run |100reads and100PDF render calls in five batches. Render cache stays at16entries/22627bytes in the recorded direct run; clear and stdio exit release completed artifacts. No universal memory-leak claim. |
| Native repeated reads and actual default idle cleanup | PASS locally for bounded runs | Initial60reads/four batches plus a later300native/300direct/300PDF run over210.75seconds. Exact worker/Excel identities, cache bounds and settled default idle exit pass; see [additional hardening](#additional-synthetic-protection-and-sustained-load-hardening). No multi-hour or universal no-leak claim. |
| Locked/corrupt/unsupported/external modification/large files | PASS for bounded fixtures | Exclusive lock→file_busy, corrupt ZIP→invalid_document, legacy extension→invalid_input, stale revisions/checkpoints/cache invalidation. Full reading suite exercises100000rows×12columns and selection/pagination bounds. |
| Password-protected/encrypted Office documents | PASS scoped refusal/protection fixtures | Actual Excel/Word SaveAs opening-password fixtures are refused before Office open; generic CFB is not labeled proof of encryption. Separate sheet/workbook/Word restriction fixtures remain readable and edits are refused; see [additional hardening](#additional-synthetic-protection-and-sustained-load-hardening). Other encryption/protection variants are not certified. |
| Office absent | PASS simulation; actual Office-free host test WAIVED | On2026-11-29 the maintainer explicitly waived this release requirement because no Windows machine without Office was available. Disabled-Office checks still pass; no actual Office-absence test is claimed. Separately installed .NET absence was not established. |
| Registered Office activation failure/busy/modal/crash/timeout/parent death | PASS controlled fixtures; real adverse matrix PENDING | Existing fake-worker malformed/crash/busy/timeout/identity/cancellation/parent-exit/quarantine contracts pass. Real activation-hang/hostile-modal/crash/legacy Word parent-death behavior is not certified. |
| Root/reparse/snapshot/ownership guard regressions | PASS scoped; privileged symlinks PENDING | Junction and held-ancestor rename checks, immutable native snapshots, revision/preflight guards and exact owned process handling retained. Windows denies file/directory symlink fixture creation without privilege; no false pass. |
| Named product clients | PASS scoped direct/native CLI workflows; full matrix PENDING | Actual Codex CLI0.163.0 and Claude Code2.1.331 passed basic image smoke, direct copy/edit/compare and native calculation/Excel+Word preview/PDF/explicit cleanup. Independent output hashes/XML/images verified; a subsequent Code-desktop read/render run is maintainer-reported; desktop write/adverse lifecycle, other desktop surfaces and Gemini/Antigravity remain untested; see [client matrix](CLIENT-COMPATIBILITY.md). |
| Serviced self-contained runtime | PASS locally | Runtime/apphost10.0.15 resolved and bundled; SDK remains10.0.402. Current runtime verified against primary Microsoft release metadata dated2026-11-10. No SDK/runtime global installation. |
| Versioned ZIP, hashes, notices, dependency inventory, provenance | PASS local candidate | Versioned self-contained ZIP plus adjacent SHA256; fresh extraction verifies all manifest hashes and application startup. No public publication. |
| Install/config/upgrade/rollback/uninstall/doctor/build instructions | PASS documentation and local CLI checks | [Portable installation](INSTALL.md), neutral `config --root` descriptor, optional new-file `doctor --report`, [contribution/build](../CONTRIBUTING.md). No client config is modified. |
| Signing evaluation | PASS disclosure; unsigned artifact | Executable Authenticode status NotSigned. No available valid user code-signing certificate with private key was found. No certificate generated/exported, no signed attestation claimed. |
| Public-data/dependency audit | PASS scoped heuristic review | Public source/docs contain synthetic examples; scoped identifying-path/password/key-pattern scans found no matches. NuGet advisory query with transitive dependencies returned no vulnerable packages on the test date. These checks are not a comprehensive security audit or future vulnerability guarantee. |

## Implementation and distribution contract

`version` prints the assembly informational version. Packaged builds append the source commit and `.dirty` when appropriate. `doctor` rejects unknown/duplicate options, checks registration without activation, and can write a new absolute JSON report path with no overwrite. The report omits installation paths and document contents. `--test-office` is explicit and returns failure if live disposable probes fail. `config --root` validates an existing authorized root and prints a neutral launch descriptor without changing client settings.

The portable win-x64 ZIP contains the CLR, runtime libraries, app, docs and original license/notice bytes. It needs no Git, Python, Node.js, .NET SDK or separate runtime to execute. Build scripts require developer tooling; users can copy/extract the package. The Windows API target minimum is build19041; only Windows11Pro x64 build26300/Office16 has local native evidence. Office remains separately installed/licensed and Windows supplies Windows.Data.Pdf.

Builds use the pinned SDK and locked dependency graph. .NET runtime/apphost are pinned separately to10.0.15; the independent Windows SDK projection package remains10.0.19041.57. Inventory derives from actual assets, published `.deps.json` and `.runtimeconfig.json`, including the runtime/apphost packs and WinRT redistributable assemblies. Package nuspec/license/notice files and the original Windows SDK/CsWinRT terms are copied without transcoding. `dependencies.json` separates runtime dependencies, apphost template and reference/build-only scope. See [third-party notices](../THIRD-PARTY-NOTICES.txt).

`build-manifest.json` records version, RID, actual runtime/SDK, commit, dirty status, UTC build time and signing. `source-files.json` hashes tracked and untracked nonignored source files, binding a dirty candidate to reviewable bytes; `SHA256SUMS` hashes shipped files. These are unsigned local provenance, not CI attestation or a promise of bit-identical ZIP reproduction. Packaging refuses an existing ZIP/checksum unless explicitly `-Force`; build/extraction outputs must be absent. Checksum verification does not authenticate an untrusted checksum's publisher. Final ZIP SHA256 is adjacent to the artifact, avoiding a circular hash inside bundled documentation.

## Local verification and measurements

The full default self-contained regression suite passed against `artifacts/publish/m6-initial/folira.exe`, with report root `artifacts/check-247aeb7c06484efeb89e8c115a931921`: foundation policy/lifecycle, complete direct reading/session/SDK, controlled native fault cases, M4 authoring/checkpoint/shutdown, M5 PDF/render/cache/SDK/refusals, smoke and M0-method direct benchmark. Native Office activation was not part of that default invocation. The new M6 direct-only suite passed in `artifacts/m6-direct-initial`; the parent independently passed it on the same package in a separate temporary root. `verify.ps1` now includes the M6 harness in future runs.

The M6 native initial harness reached all native workflows, two live owners, independent close and60native reads, then failed an over-early idle observation. Excel can exit before its worker response/drain/cache cleanup finishes. A diagnostic rerun also encountered `native_busy` when the default idle timer started closing the prior cache during a render. The harness now retries only that explicit unstarted-busy refusal within35seconds with250ms delay, and polls the conjunction of exact owner exit, server `running=false` and zero cached workbooks for up to50seconds. It never retries timeout, unknown cleanup or possibly published writes. Engine guards, timeout/quarantine and ownership rules were not relaxed. Failed logs remain in `artifacts/m6-office-initial.log` and `artifacts/m6-office-diagnostic.log`.

The corrected final native harness passed at `artifacts/m6-office-final/readiness.json` using `artifacts/publish/m6-native-final/folira.exe`. Zero unstarted-busy retries were needed on that final run; the bounded retry policy remains reported. Actual default idle settlement took32670.5ms, exact owner exit=true, worker running=false, cached workbooks=0, quarantined=false and lastCleanup=graceful. All completed render artifacts released at stdio exit; original workbook/Word hashes remained unchanged. No Excel/Word process remained after completion. Four native batches of15reads each observed one cached workbook:

| Batch | Parent working/private MiB | Exact owned Excel working/private MiB |
| --- | --- | --- |
|1|143.65 /82.53|214.99 /122.66|
|2|144.96 /84.41|228.04 /128.03|
|3|143.99 /81.41|221.41 /121.39|
|4|145.67 /83.96|222.12 /122.16|

These bounded native counters fluctuate rather than rising in every batch; they do not prove a universal no-leak property. The failed earlier runs are retained as evidence and superseded only for the corrected harness's final local acceptance outcome. No engine lifecycle behavior was changed to obtain a pass.

Completed direct run memory observations, MiB (bytes/1048576), no forced GC:

| Batch (20reads/20renders each) | Read server working/private | PDF server working/private |
| --- | --- | --- |
|1|129.44 /65.54|115.82 /60.33|
|2|131.16 /66.99|119.10 /62.75|
|3|131.47 /65.69|123.62 /66.65|
|4|133.45 /68.46|129.44 /73.95|
|5|131.94 /65.66|135.45 /81.46|

Cache bounds and deletion passed; the PDF process's counters rose across this short run. This evidence does **not** establish a long-run plateau or satisfy a universal no-leak claim. OS caches were not flushed; process counters and allocator/WinRT retention are observational. The later twelve-batch combined-server run below adds longer bounded evidence; neither run establishes a multi-hour plateau.

The retained M0-method benchmark uses the unchanged synthetic generator:100000rows×12columns,99999formula cells,5419096compressed/44724357expanded bytes and Data rows99990–99999. ZIP timestamps can change its archive SHA256; this is the same generated dataset/selection/method, not a claim that independently generated ZIP bytes are identical. Process-cold first read with warm OS cache, five warm reads,10ms parent sampling, forced GC then1second direct idle, and a separate MCP server remain the method. Native M0 block-Value2 timings are not comparable to the full M6 typed per-cell SDK workflow.

| Direct observation | M0 baseline | M6 retained-method run |
| --- | --- | --- |
|First read|807.7ms|879.9ms|
|Five warm reads|619.9/215.7/233.7/210.3/235.9ms|694.9/283.5/358.0/337.9/659.6ms|
|After reads working set|53.18MiB|52.61MiB|
|After GC+1second working set|53.14MiB|47.05MiB|

Both runs are local observations; M6 had other validation activity on the host, so latency differences are not an isolated regression measurement or performance promise. The original2second investigation threshold was not crossed. Full source reports remain in the ignored artifacts directory.

The primary servicing reference checked2026-11-29 lists latest .NET10 runtime10.0.15, release2026-11-10, with security fixes: [Microsoft release metadata](https://builds.dotnet.microsoft.com/dotnet/release-metadata/10.0/releases.json) and [release notes](https://github.com/dotnet/core/blob/main/release-notes/10.0/README.md). Recheck servicing before any eventual public release. Native scope still includes M5's absolute Excel row200/column256/10000-cell print-layout limits and conservative Word-field refusals; no arbitrary crop or hostile-document sandbox claim was added.

The parent independently reran the original complete M0 benchmark method on the runtime10.0.15 candidate, including two fresh Excel workers and Word, after the main suite. Same generated100000×12fixture and original measurement path, with no cold-OS-cache claim. All three measured owned applications exited; final Office process count was zero. The report remains in a separate temporary evidence root rather than publishing raw local paths.

| Independent same-method observation | M0 | M6 |
| --- | --- | --- |
|Process-first direct read|807.7ms|863.2ms|
|Five warm direct reads|619.9/215.7/233.7/210.3/235.9ms|623.4/242.5/267.7/252.0/280.9ms|
|MCP1second idle/after read working set|44.0/58.3MiB|48.14/64.38MiB|
|Parent peak working/private|115.0/97.5MiB|108.47/102.15MiB|
|Fresh Excel workbook opens|1701.0/1780.5ms|1829.7/2442.6ms|
|Repeated same-instance block Value2 reads, after first|0.263–0.431ms|0.271–0.579ms|
|Excel top-area PDF export|314.7–371.7ms|366.8/438.3ms|
|Excel application peak working set|233.7–235.1MiB|239.38/237.54MiB|
|Word open/PDF export|86.2/1325.8ms|111.0/1363.5ms|
|Word peak working set|296.3MiB|282.35MiB|

Original provisional investigation thresholds all passed: direct read below2seconds, repeated Value2 below20ms, MCP idle below100MiB and no owned Office process left after normal completion. These measurements compare the same narrow method, and do not imply that the complete typed M6 SDK operation has submillisecond latency.

## Candidate artifacts and verification

The original handoff candidate is `artifacts/folira-0.1.0-preview.1-win-x64.zip`, with its unchanged adjacent `.sha256`; its build directory is `artifacts/publish/m6-candidate-final`. The subsequent frozen handoff candidate is `artifacts/folira-0.1.0-preview.2-win-x64.zip`, built in `artifacts/publish/m6-preview2-final`, which includes the post-handoff hardening and requirement amendment. Each version has its own checksum; preview.1 remains frozen. It is unsigned, source commit3307329 plus dirty M6 changes, SDK10.0.402/runtime10.0.15. The local package/extraction verification checks checksum filename/hash, every shipped-file SHA256, bundled `coreclr.dll`, self-contained runtime configuration, `version` and registration-only `doctor`. It is performed on the development host and does not substitute for clean-host testing. Exact ZIP hash belongs in the adjacent checksum and final handoff, not inside these bundled docs.

Representative commands (fresh output/test/extraction paths):

```powershell
./scripts/build.ps1 -Output artifacts/publish/m6-initial
./scripts/verify.ps1 -Binary artifacts/publish/m6-initial/folira.exe
artifacts/publish/m6-native-final/folira.exe readiness-test artifacts/m6-office-final --office
dotnet format src/Folira/Folira.csproj --no-restore --verify-no-changes
./scripts/package.ps1 -Output artifacts/publish/m6-preview2-final
./scripts/verify-package.ps1 -Zip artifacts/folira-0.1.0-preview.2-win-x64.zip -Destination artifacts/extracted-m6-preview2
git diff --check
```

The final package is built after the completed documentation/client-matrix updates, so its source inventory and file checksums bind those final bytes. No post-hash copying of updated docs is permitted; rebuild to change packaged contents. Package no-overwrite and checksum-mismatch refusals are checked separately. Registration-only doctor does not activate Office, and diagnostic export refuses an existing file.

## Remaining release decision

The maintainer explicitly revised the requirement on2026-11-29: the actual Windows-without-Office test is WAIVED, not passed, and no longer blocks release by itself. Bundled-runtime startup does not establish absence of a separately installed runtime. Full advertised product/client scope and unresolved adverse/lifecycle/resource gates still require evidence or their own explicit decisions before M6 can be called complete. Historical milestone notes describing the Office-free test as mandatory predate this amendment. [Second-machine ZIP validation](INSTALL.md#validate-on-another-clean-windows-machine) remains available as an optional check and needs no GitHub push or developer installation.

## Post-package second-PC report and requirement amendment

On2026-11-29 the maintainer supplied console output from another Windows x64 PC, build26200, PowerShell7.6.10, running package version `0.1.0-preview.1+3307329ad3b4543bcfe78644e1dd187fbae906a5.dirty` with .NET10.0.15. Registration-only doctor detected Excel and Word. Both the direct `readiness-test` and `readiness-test --office` reported all applicable assertions PASS and returned to the prompt. This is operator-reported evidence; the raw readiness JSON, exact Office build, memory samples and idle duration were not supplied.

The native output covers freshly calculated formulas, revised previews and stale-artifact refusal, different live Excel owners for two stdio instances, closing one while retaining the other, all four native-read batches, default idle owner exit/cache clear, unchanged original sources and completed-stage cleanup. It corroborates native package operation on a second Windows build. It does not establish actual Office absence, absence of a separate .NET installation, or the full named-client/adverse-document matrix.

Because no Office-free Windows host was available, the maintainer explicitly approved skipping that requirement. The status is WAIVED by project decision, not a simulated or actual pass. No Office installation needs to be removed to satisfy this revised requirement. Other pending checks are unchanged.

This report and amendment were recorded after ZIP publication to the local handoff folder. The already distributed ZIP and its adjacent checksum are unchanged; their bundled evidence reflects the earlier decision. Current repository documentation records the amendment. No new build or native rerun is needed for this documentation-only change.

## Additional synthetic protection and sustained-load hardening

Recorded2026-11-29 after the preview.1 ZIP handoff. The distributed ZIP/checksum remain unchanged; the following source changes require a new candidate build. Only synthetic test files were used.

`ReadingPackage.Open` and the legacy `read_document` reader now refuse the CFB signature with `unsupported_container`. The message explains that password-encrypted Office packages also use this container and asks for an unencrypted supported copy or conversion. CFB magic identifies a container, not encryption; legacy or other CFB renamed to `.xlsx`/`.docx` receives the same refusal. Folira does not accept a password or attempt to decrypt/open such files in Office. Other corrupt packages retain the existing `invalid_document` refusal.

The `hardening-test` harness created real open-password `.xlsx` and `.docx` files with Excel SaveAs and Word SaveAs2 in proven owned applications, using a public synthetic fixture password. Both creators reported successful save, proven ownership and exact process exit. The14848-byte Excel and21504-byte Word files had CFB magic; separate bounded byte observations found `EncryptionInfo` and `EncryptedPackage` marker sequences. Those observations supplement the known SaveAs operation, rather than serving as a production encryption classifier. Encrypted results were never reopened in Office. The relevant direct inspect/read, legacy read, copy validation, targeted edit, native Excel read/recalculation, Excel/Word render and PDF export routes returned `unsupported_container`. Sources remained unchanged, outputs were absent and the persistent native worker/cache remained unstarted. Signature-only fixtures separately exercise the generic container refusal.

Editing restrictions are distinct from opening passwords. XML fixtures for `sheetProtection`, `workbookProtection`, Word `documentProtection` and Word `writeProtection` remain directly readable; targeted edits return `unsupported_edit`. Workbook structure and Word settings markers also have template-refusal assertions. Inspection found Word settings protection was previously copied without a dedicated edit guard; the new writer check conservatively refuses either marker before transformation. It does not remove or bypass protection. Native read-only sheet access and protected Word page rendering also succeeded. This is not a claim that every protection/encryption variation has been tested.

The actual encrypted/refusal/native/load run passed with `artifacts/publish/m6-hardening-v2/folira.exe`; report: `artifacts/m6-hardening-office-load-v2/hardening.json`, with its adjacent console log. Twelve paced batches completed300direct range reads,300PDF page renders and300native range reads over210.75seconds; the complete fixture/load/idle/cleanup harness took274.22seconds. Each native selection contained six cells with expected B2 value12.5. Three workbook sources rotated every ten native reads, exercising eviction against the two-source cache. Exact worker/Excel identities remained unchanged throughout load. No timeout or unknown-outcome retry was added.

All twelve observations had16render entries,22572-23055render-cache bytes and at most two cached source workbooks. OS working/private counters were sampled after completed batches, without forced GC or a cold OS-cache claim. The parent combines direct/PDF handling and native coordination here, unlike the earlier separate-server100-call run. Every sample is retained in the JSON. MiB means bytes/1048576:

| Process | Observed working-set range MiB | Observed private-byte range MiB | Final working/private MiB |
| --- | --- | --- | --- |
| Server |147.94-151.86|87.35-91.65|151.86 /91.65|
| Native worker |62.52-69.93|28.38-34.55|69.93 /34.55|
| Exact owned Excel |225.34-231.76|130.01-132.97|231.76 /132.81|

The actual default30second idle policy settled in32479.0ms: exact Excel and worker exited, running=false, cached workbooks=0, quarantined=false and lastCleanup=graceful. Render-cache clear and stdio disposal removed completed staging/cache directories. Escalated real-process inventory immediately afterward found zero Excel/Word processes. These observations add confidence for this bounded small-document workload; they do not establish a universal no-leak property, multi-hour plateau, hostile-modal recovery or arbitrary-document support.

A subsequent fresh v3 build added test-side workbook-structure assertions and protected-source hash tracking plus contributor instructions. Its direct hardening run passed at `artifacts/m6-hardening-direct-v3/hardening.json`; the longer native load was not repeated for these test-only additions. Hardening production code is identical in v2/v3. Existing M4 writing/SDK/checkpoint regressions passed in `artifacts/m6-hardening-writing-v2`; controlled native busy/crash/timeout/quarantine/ownership/parent-death regressions passed in `artifacts/m6-hardening-controlled-v2` with benchmark/long-idle repeats skipped. Formatting and `git diff --check` passed. No commit, push, global install, user-client configuration edit or packaging was performed for this hardening work.

`verify.ps1` now runs focused refusal/protection coverage, forwards its opt-in Office flag and checks nonzero exits. Longer load remains explicit: `folira.exe hardening-test <fresh-directory> --office --load`; see [contribution instructions](../CONTRIBUTING.md). Actual Office absence remains WAIVED, not passed; absence of a separate .NET runtime remains unvalidated. Real adverse-Office cases and other release decisions remain separate from these scoped passes.

## Preview.2 integration follow-up

Actual Codex CLI and Claude Code direct authoring/revision and native Excel/Word workflows now pass; exact scope and independent file/image checks are in [client compatibility](CLIENT-COMPATIBILITY.md). The first native Codex attempt exposed an optional-leading-equals input issue. Preview.2 accepts one optional `=` without altering formula string literals; focused refusal/canonicalization checks and native numeric/string/boolean/error recalculation assertions pass. Full Word/Excel writing/render/checkpoint regressions also passed on hardening-v4. Native product runs used the same production guards; the version/help text was bumped afterward.

Preview.2 also makes the older readiness harness actually poll the complete settled idle condition (exact Excel exited, worker not running and zero cached workbooks), for up to50seconds. An earlier source loop stopped upon Excel exit despite the stated50second bound. This is a test observation correction, not a change to the engine's30second default idle policy or cleanup ownership rules. The separate longer hardening harness already used settled-state polling and passed.

The final preview.2 source regression passed through `scripts/verify.ps1` against `artifacts/publish/m6-preview2-check/folira.exe`, report root `artifacts/check-4cc71acbd2654333a7d7c1477a0bde2b`. This includes focused hardening/protection coverage, all existing default suites and the retained-method direct benchmark. Native writing checks including optional-equals formulas passed separately in `artifacts/m6-formula-v4.log`. The preview.2 full native SDK readiness run passed at `artifacts/m6-preview2-office/readiness.json`, with zero native-busy retries; actual settled default idle took32527.1ms, exact owner exited, worker running=false, cache0, quarantine=false and cleanup graceful. Escalated process inventory afterward found zero Excel/Word processes. Sanitized actual-client observations are retained locally in `artifacts/m6-product-clients.json`; raw account/session logs remain outside the repository.

M6 remains in progress. Actual Office-free testing is WAIVED; desktop write/full workflows, other desktop surfaces, Gemini/Antigravity product sessions, product cancellation/adverse lifecycle, real activation/modal/crash/legacy-Word parent-death behavior and privileged symlink fixtures are not certified. The bounded load evidence is not a multi-hour memory guarantee. Preview.2 is a local unsigned candidate, not a public release or a claim that every remaining gate has passed.

## Post-preview.2 desktop read/render report and usability follow-up

The maintainer supplied a successful Claude Code desktop local-project read/render report on2026-11-29; see the [scoped client evidence](CLIENT-COMPATIBILITY.md#post-package-code-desktop-user-report). This advances that surface from untested to operator-reported read/render success. Exact client versions, raw logs and desktop write/revision tests remain absent. No public fixture or internal document contents are included. The distributed preview.2 ZIP/hash are unchanged.

The main follow-up is agent-facing output size:192selected coordinates with approximately37populated cells reportedly yielded64615item JSON bytes, causing client spill-to-file and shell reparse. Current direct responses preserve requested blank coordinates and detailed typed/raw/cache/interpretation fields; a compact projection, explicit blank-handling option, shared metadata and smaller configurable byte pagination should preserve revisions, typed values, formulas and continuation integrity. Byte budgets reduce exposure but cannot universally guarantee a model token limit; single large items need explicit handling rather than silent truncation.

ISO-date lookup is a separate proposed enhancement, not a demonstrated search failure: `find_rows` was not used in this report and currently matches exact decoded stored/cached values. A future typed-date match must honor workbook1900/1904 systems, the Excel1900 leap-day anomaly, date-versus-datetime policy, missing/unsupported format interpretations and formula-cache freshness. Native `#######` remains literal display evidence, not a formula error; it should not replace raw native values, and a future diagnostic flag must distinguish a hash-only numeric display from literal text without claiming a proven cause. Whitespace follows the documented worksheet print layout; optional content-focused previews are a separate visual feature and must not silently change PDF/page semantics. Read-owner reuse and render-owner isolation remain distinct.

No engine behavior was changed from this report alone. Proposed priorities are output-size ergonomics first, typed-date lookup second, and optional display/visual diagnostics afterward. A future distributable should be rebuilt from a committed clean tree; `.dirty` accurately describes the already frozen local preview candidates.

## Preview.3 follow-up

Compact direct/native reads, optional blank omission, configurable byte pagination and typed ISO calendar-day lookup are implemented and validated as described in [preview.3 evidence and migration](PREVIEW3-EVIDENCE.md). Distribution now requires committed clean source by default. These usability changes do not close the remaining product/adverse-lifecycle gates. Existing preview ZIPs remain unchanged.

## Preview.4 access and registration

Default local access, optional deny rules, restricted allow rules with deny precedence and compatible --root are implemented; see [policy/migration](ACCESS.md). UNC/mapped-network, reparse, offline/recall and existing path/revision/ownership/checkpoint guards remain. Implicit caches moved outside document roots into guarded per-user temp; explicit publication stages remain destination-adjacent. Tests now track owned temporary directories so tamper/cleanup assertions remain meaningful. Full regression passed on check/finalcheck, including access conflicts, cross-folder copy/compare and artifact source reauthorization. Final access SDK tests exercise actual no-root stdio startup and cross-folder copy. Native SDK compact/read/cache reuse/close is tested separately. Registrar user/project/local/update/WhatIf/rollback preservation tests passed against isolated CLI settings; actual user MCP configuration was not edited. No actual OneDrive provider or mapped-network fixture is certified. Older ZIPs remain unchanged; all prior unvalidated M6 gates remain open.

Preview.4 final access SDK/native checks passed on `artifacts/publish/m6-preview4-precommit`: actual no-root stdio startup/cross-folder copy, exact native Excel reuse/close, immutable Word/Excel render snapshots and temporary cleanup. Full finalcheck regression evidence is `artifacts/check-8be039a1e96f4de7838ec7e601aabe9d`. Registrar engine prevalidation plus real isolated user add/update preservation passed after its final edit. Actual cloud-provider/mapped-share/ACL-denial environments remain unvalidated; explicit guards are retained, not claims of universal compatibility.

## Preview.4 user retest and approved distribution milestones

The maintainer's desktop/user-scope functional run and separate stdio benchmark now corroborate direct read/date/native compact behavior; see [scoped client report](CLIENT-COMPATIBILITY.md#maintainer-preview4-desktop-retest-and-benchmark). This remains operator-reported evidence, not independent reproduction or a write/full-lifecycle certification. Priorities to validate next: compact lookup results, bulk native Value2/formula reads with correct type/error semantics, bounded continuation-result reuse or incremental native paging, separate current-request/job timings, and installation discovery/session diagnostics. Preserve selected-coordinate semantics while evaluating a sparse-reading default; no engine defaults were changed from this report.

The maintainer approved [M7 optional desktop setup and M8 installer lifecycle pilot](../ROADMAP.md#m7---optional-desktop-setup-and-diagnostics). Their existing test PC is the designated install/upgrade/uninstall/reinstall pilot; Windows app-list removal, preservation of documents/checkpoints/unrelated MCP settings and safe reinstall are explicit acceptance criteria. Framework/installer technology is not yet selected. These milestones are planned, not implemented/tested, and do not close remaining M6 gates or alter frozen ZIPs.

Installer scope amendment: the maintainer selected Claude Code, Codex and Google Antigravity as the initial three registration targets. M7/M8 now require one-or-many client selection, independent scoped registration results/ownership, preservation of unselected clients and per-client plus multi-client install/uninstall pilot evidence. This records intended support; it does not change the currently validated client matrix or implement new adapters.

## Native Excel batch reads

The worker reads `Value2` and, where needed, `Formula` for a rectangular range. It uses Excel's per-cell formula check for ambiguous entries in a mixed range, such as literal text starting with `=`. It checks ambiguous COM error values individually and keeps per-cell appearance queries for display fidelity. Source snapshots, revision validation, and continuation behavior follow the existing contract. Each continuation still reads the selected rectangle.

A local comparison against preview.4 used the same synthetic workbook and validated exact returned cell records for a mixed 192-cell rectangle with and without appearance, a single column of formulas, a single row and scalar cells. Over five warm requests per mode, median 192-cell round trip dropped from 725.5 ms to 62.1 ms for plain reads and from 1410.9 ms to 1108.1 ms with appearance. These are local measurements with one workbook and one Office installation.

The real native suite verified typed values, formula errors, recalc, source revision guards and cache limits. Its graceful-close assertion after recalc and cache churn failed on both the batch build and the frozen preview.4 baseline on this machine. Treat that scenario as open. Focused SDK checks cover the separate normal read/explicit-close path.

## Preview.5 cleanup and registration

The earlier preview.4/batch graceful-close assertion failure is retained as historical evidence. Four instrumented runs on the current host completed the same recalc/cache-churn sequence successfully, so the cause of the earlier failure remains unconfirmed. Preview.5 cleans queued COM wrappers on the worker's owning STA instead of waiting for all process finalizers. Exact Excel process exit, timeout recovery and quarantine rules remain in place. Three successive native regression runs of the candidate passed the real recalc/cache-churn graceful-close check and controlled recovery tests. Those runs skipped the long idle benchmark. See [Microsoft's COM cleanup API](https://learn.microsoft.com/en-us/dotnet/api/system.runtime.interopservices.marshal.cleanupunusedobjectsincurrentcontext).

The Claude registrar checks PATH and then versioned Claude Desktop CLI bundles. It refuses nested Claude Code registration before touching settings and explains how to run it from a standalone terminal. An isolated real-CLI test with PATH restricted to System32 verified bundle discovery, add/update and unrelated-entry preservation. A simulated nested session left the config hash unchanged. Exact bundle layouts and client policies can vary. See [installation and registration](ACCESS.md).

Preview.5 includes compact `find_rows`, bulk native range reads and cached native pagination. Remaining M6 scope includes real adverse Office cases and unsupported or untested product surfaces. M7 and M8 continue to track the desktop companion and installer pilot.

Final preview.5 validation passed the full default verifier, live SDK native pagination and the Office readiness workflow. The last run exercised recalculation, rendered review, two independent Excel owners and default idle cleanup. No Excel or Word processes remained afterward.

## Preview.5 second PC feedback

The maintainer supplied a same-machine stdio comparison of preview.4 and preview.5 on a timesheet and a separate [Claude Code desktop functional retest](CLIENT-COMPATIBILITY.md#preview5-retest-on-the-second-pc). The latter confirms the user-scope upgrade and graceful idle cleanup on that PC. The figures below are operator-reported. Timing scopes are distinguished because worker time excludes client round-trip overhead.

| Case | Preview.4 | Preview.5 |
| --- | ---: | ---: |
| Warm plain native read of 192 cells, server time from one probe | 470.2 ms | 17.3 ms |
| Warm appearance read of 192 cells, first page, median server time | 1142.2 ms | 765.6 ms |
| Appearance continuation for the same range, round trip | 1151–1286 ms | 2.4–12.2 ms |
| Date lookup, four returned columns, item JSON | 1891 bytes | 1290 bytes |
| Date lookup, two returned columns, item JSON | 1172 bytes | 858 bytes |

Direct reads stayed around 5–10 ms median with no reported failures. Excel cold start and stdio initialization each have only one observation per version, so they do not establish a regression. The first appearance page still reads the full requested selection and uses per-cell calls for Excel-specific display properties. The source observation's `native.elapsedMs` is intentionally preserved on continuation. A separate request timing field would also help distinguish render cache hits from original render jobs.

Open design work includes a bounded plain-read date/format hint, appearance optimization with parity for mixed and conditional formatting, hash-only display interpretation, and content-focused render output. Exact coordinate preservation still motivates the current `skipBlanks` default. Item limits, transport encoding and Office reuse for rendering remain separate proposals that need client or fidelity measurements. The report records results and suggestions only.

## Preview.6 native format hints and appearance

Native reads accept `numberFormatHints: true` to include the base Excel number format and supported date and time interpretation alongside the original numeric value. The worker reads one format for a uniform selection and checks numeric cells individually when formats differ. Interpretation uses the workbook's date system and the direct reader's rules. Conditional formatting and displayed text remain available with `appearance`. The pagination cursor binds the hint option and continuations reuse the same observation.

For unmerged cells, the worker uses the known cell address as `mergeArea` and skips the COM calls for `MergeArea` and its address. Merged cells still use the area reported by Excel. In five warm samples per mode on one synthetic 192-cell workbook, median appearance round trip fell from 1151.7 ms on preview.5 to 965.7 ms. Plain reads with hints off took 58.5 ms and 59.8 ms respectively. Cell records matched exactly for the tested scalar, row, column and rectangle probes with hints off. The native regression also checks merged location and effective conditional fill.
