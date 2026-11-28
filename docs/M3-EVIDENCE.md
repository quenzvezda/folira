# Folira M3 native sessions and calculation evidence

Status: M3 complete as a locally validated experimental native preview, recorded 2026-11-28. Synthetic saved documents only. No user documents, AMS files, client settings, global installs, commits or pushes. The pinned third_party/license/dependency bytes are unchanged. This is not a first-release or product-client support claim.

## Implemented contract

- Optional `read_native_range`, `recalculate_workbook`, `close_native_session`; existing direct tools remain Office-free. Native selects at most 200 cells; per-server cache holds at most two source workbooks plus an empty manual-calculation controller. Capabilities show process-local cache/count/cleanup state without activating Office; standalone doctor does not inspect another server.
- Source SHA-256 is recomputed under an M1 SourceLease on every native request, including expected-revision enforcement and post-operation verification. Immutable, uniquely named snapshots reuse only the same source path/revision. Locks are released between calls, so normal source replacement is allowed and invalidates the next call. The cache never trusts metadata alone. LRU eviction, explicit close, server disposal and a monotonic 30-second completed-work idle timer serialize through the same native lane.
- Native Value2 and formula metadata are separate from direct XML raw/stored caches. Native opening can affect in-memory calculation even with a manual policy, so these values are not labeled original stored caches. Excel error values are classified with IsError on the cell, not by negative-integer heuristics. Numeric HRESULT-shaped values remain numeric in the fixture.
- Optional appearance returns locale/width-dependent `.Text`, observed DisplayFormat number/fill/font/bold, WrapText, row height/column width, merged addresses and requested sheet/window visibility, grid/headings/zoom/freeze/split/right-to-left properties. Colors are raw OLE_COLOR (low byte red), not HTML RGB integers. Hidden sheets that cannot activate fail explicitly. This is inspection, not a rendered image or general visual-equivalence guarantee.
- Recalculation copies to a guarded exclusive directory under the authorized destination parent, uses CalculateFullRebuild, verifies observed completion, scans formula-error areas, saves/closes, verifies the saved package/SHA-256 and publishes with a non-overwrite move on the same volume. Output must differ from source and not exist; parent must already exist. Source bytes remain unchanged. Tested automatic/manual calculation modes are preserved. Up to 200 error locations are returned with the full count and explicit truncation.
- Macro-enabled/VBA/XLM macro sheets, data connections and query tables are refused before Office startup. Force-disable macros/events and UpdateLinks=0 are observed live. There is no explicit refresh, external values may remain stale, and relative external workbook links are refused for recalculation because copying changes their base directory. Recalculation also conservatively refuses CELL/INFO function calls with any arguments (including dynamic arguments) in worksheet, defined-name and table formulas; quoted strings and quoted sheet identifiers are masked. This is a bounded token check, not a complete formula analyzer, and other path-dependent semantics remain unvalidated. Office is not a network or hostile-document sandbox. Absolute-link and general feature preservation remain bounded by the unvalidated Office save behavior.

## Lifecycle and failure behavior

The persistent Excel child runs COM on STA and exchanges command-correlated newline JSON. Hello ownership is independently validated in the parent using newly created Excel process membership, PID, executable and creation time. Termination uses the opened validated process handle; PID-only or blanket termination is never used. The worker publishes watchdog kill authority only after proving ownership. Parent exit causes the watchdog to stop only the exact owned application and its own worker.

One lane covers active persistent requests and the retained render prototype. Busy HRESULTs produce errors and discard the worker. Timeout/cancellation is a request bound followed by recovery; recovery can extend response time. Failed workers are never reused. Proven owned exit permits replacement. Unknown ownership/cleanup quarantines all native operations, strongly retains snapshots and keeps direct tools available. Shutdown does not block indefinitely on the older M1 lifetime latch. A startup hang before ownership proof cannot safely authorize killing an unknown application.

Publication cancellation is checked before the atomic move. A cancellation racing the final commit is reported as indeterminate rather than claiming that output cannot exist; inspect outputPath before retrying. Deterministic fault tests pause at the successful-worker/prepublication boundary, then timeout/cancel and verify no later output appears. Failed native saves use disposable copies and cannot modify the source. Crash/parent death can leave disposable `.folira-*` snapshots on disk; automatic crash scavenging is not claimed.

Word and the limited `render_document` path retain the M1 conservative timeout/quarantine implementation; they do not acquire the persistent Excel worker's hard-recovery guarantees. Small real Word/Excel render smoke is retained as regression coverage. Actual blocked Office/modal dialogs and adverse document families remain M6 checks. The controlled `modal` worker sleeps to model an unresponsive operation; it is not evidence of detecting or dismissing a real Office dialog.

## Verification

The executable `native-test` generates all fixtures and covers controlled busy, crash, wrong-command-ID, timeout, modal-like unresponsiveness, identity mismatch, no overlap, parent death, idle cleanup and source hashes. Identity mismatch cannot terminate a running non-owned process. Unproven cleanup disables all native calls. Fake-state reset is used only inside the synthetic no-Office verification process.

Real Excel fixtures cover raw stale formula cache versus native values versus a saved fresh result, locale displayed text, conditional red fill, merge addresses, view settings, numeric/error typing, five cache reuses, source revision invalidation, four LRU cycles, formula errors at noncontiguous C2/F3/G4, 208 errors with 200-location truncation, source/output identity and overwrite refusal, manual/automatic calculation-mode preservation, refresh/XLM/relative-link/CELL/INFO preflight refusal and quoted-string acceptance, graceful settings restoration, explicit/default-idle owned-process exit and snapshot cleanup. Official C# SDK tests discover tools, call real native reads/close and inspect cache capabilities. SDK protocol evidence does not establish Claude, Codex, ChatGPT, Gemini or Antigravity product compatibility.

Commands below include representative package checks; choose a fresh output directory. Exact completed runs are identified after the block:

```powershell
dotnet build src/Folira/Folira.csproj -c Release --no-restore
dotnet src/Folira/bin/Release/net10.0-windows10.0.19041.0/folira.dll native-test artifacts/m3-native-final --office
dotnet format src/Folira/Folira.csproj --no-restore --verify-no-changes
./scripts/build.ps1 -Output artifacts/publish/m3-win-x64
./scripts/verify.ps1 -Binary artifacts/publish/m3-win-x64/folira.exe
artifacts/publish/m3-win-x64/folira.exe native-test <fresh-output-directory> --office --skip-benchmark --skip-long-idle
artifacts/publish/m3-win-x64/folira.exe selftest artifacts/m3-packaged-render --office
git diff --check
```

`verify.ps1` includes M3 fake lifecycle tests by default and the complete native suite with `-Office`. The skip flags avoid repeating already recorded measurements when checking later protocol-only changes; they print explicit SKIP lines. Builds report zero warnings/errors. Native full-suite evidence and measurement reports are in `artifacts/m3-native-final`; final packaged default regressions passed in `artifacts/check-afde1d34daba46cdacc80ddf19927032`. Independent packaged real-core verification passed in the temporary `folira-m3-real-root-9e3140ad14fb4aa1bcdef97df2f6aad6` directory with both measurement skips. The final CELL/INFO preflight-only change passed `native-test artifacts/m3-final-preflight`; existing native measurements were not repeated for this refusal-only change. Final packaged preflight/fault checks passed in `artifacts/m3-packaged-final-preflight`; retained packaged native Word first-page and Excel A1:D10 PDF/PNG smoke passed in `artifacts/m3-packaged-render`, with source hashes unchanged and both owned applications exited. A final shared-lane quarantine recheck was covered by focused fake/lifecycle regression before the final package build. File/directory symlink fixture privilege remains explicitly pending from M1; real junction rejection passes.

## Measurements and interpretation

Same Windows x64/Office16/.NET SDK10.0.402 host as M0–M2. Synthetic large fixture: 100000 rows ×12 columns, 5419096 ZIP bytes, SHA-256 `62c086bc31416faffab5c23fd99e40252ad0c0b6bee5635eb7aea7961b9670d5`. Selection Data!A99990:L99999 (120 cells), no rendering or deep-row pagination. The OS cache is not flushed, and the test process has already exercised the small semantic fixtures: these are warm-host observations, not process-cold or cross-machine promises.

| Measurement | Observed |
| --- | --- |
| First full native request, including worker/Excel startup/hash/copy/result | 5086.0 ms |
| Excel workbook open inside that request | 1532.6 ms |
| Five repeated full native requests, same cached workbook | 481.4 / 490.8 / 508.5 / 472.2 / 469.5 ms |
| Repeated workbook lookup/open inside worker | 0.006–0.030 ms |
| Excel working set across six requests | 259.1–277.7 MB |
| Excel peak working set | 277.7 MB |
| Worker working set, first / sixth request | 63.0 / 68.7 MB |
| Parent working set before / after benchmark | 74.1 / 75.4 MB |
| Actual default idle deadline plus graceful shutdown | 33732 ms |
| Explicit close and default idle | Owned Excel exit confirmed, cache cleared |

The cache removes reopen cost. Per-cell COM value/formula/error inspection plus hashing/protocol work still costs about 0.47–0.51 seconds for this selection; it does not outperform M2 direct reads on this fixture. M0's submillisecond same-instance block Value2 reads measure a narrower operation and are not comparable to full M3 typed results. Six reads/four LRU cycles are bounded local observations, not a sustained-memory-leak proof or universal speedup. M6 retains longer lifecycle/memory/load matrices. Full local reports record selected items and process counters; the table above summarizes them.

## Remaining release gates

M4 creation/editing and M5 general render/review remain pending. M6 retains actual clean Windows without Office or separate runtime, real product-client matrix, broader protected/corrupt/external/hostile/modal cases, long-run memory/load/exit tests, symlink privilege gap, signed/versioned distribution and serviced runtime validation. This build uses the installed .NET10.0.13 pack; update and validate the supported servicing patch before production. No public package publication or new support guarantee is made.
