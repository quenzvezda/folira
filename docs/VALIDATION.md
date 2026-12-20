# Validation and release status

Folira `0.1.0-preview.7` is an unsigned Windows x64 preview. The self-contained portable ZIP can be built from source and includes the .NET runtime, file checksums, dependency inventory, and license notices. The desktop companion and Inno Setup installer are in development. The installer can be built locally; its install, upgrade, uninstall, and reinstall checks are pending.

CI is set up to publish the portable ZIP and its `.sha256` as a GitHub release for each new `<Version>` pushed to `main`, after the direct-only `scripts/verify.ps1` checks pass on a GitHub-hosted Windows runner. Those checks do not cover native Office features, a clean host or product-client compatibility, so a release does not by itself record results in those areas. The installer and desktop companion are not published. [Build and verification](../CONTRIBUTING.md)

## Recorded results

Automated checks use synthetic files. Results apply to the scenarios and builds exercised, including earlier previews where indicated.

| Area | Recorded result | Scope |
| --- | --- | --- |
| Direct Excel and Word operations | Passed in local regression | Structured reads, search, comparison, working copies, revision and checkpoint behavior, and source preservation. Large-workbook coverage includes a synthetic 100,000-row workbook with 12 columns. On 2026-12-04 the direct-only `scripts/verify.ps1` run with Office disabled passed on Windows 11 x64 build 26200, including the tools added since preview.6. |
| Native checks for features added since preview.6 | Passed in local integration | Round trips of workbooks and documents saved by Excel or Word, `restructure_workbook`, deep `render_range`/`export_pdf` isolation, Word web hyperlinks in previews and exports, formula recalculation after `append_rows`, Excel opening written validations and conditional formats, and progress notifications from `read_native_range` and `render_range`. These run in the `-Office` mode of `scripts/verify.ps1`. On 2026-12-04 that run and `doctor --test-office` passed with synthetic fixtures on one Windows 11 x64 build 26200 host with Office 16, leaving no owned Excel or Word process. PivotTables and threaded comments carried through an edit are covered by direct checks only. |
| Tool metadata | Passed in local verification | `selftest` checks over MCP that every tool declares a title and read-only, destructive, idempotent and closed-world annotations, that tools with `outputPath` are not read-only and tools with `overwrite` are destructive, and that descriptions stay within 360 characters each and 12,000 in total. It also checks that `render_pages` on a PDF reports progress to a caller with a progress token. |
| Native Office workflows | Passed in local integration | Recalculation, rendered review, PDF export, two independent Excel owners, and default idle cleanup. A maintainer-reported preview.1 run on Windows x64 build 26200 with Office also passed the direct and native readiness checks. |
| File handling | Passed for tested fixtures | Locked and corrupt files, stale revisions, junctions, protected documents, and refusal of files created with Office opening passwords. Privileged symlink fixtures remain pending. |
| Resource lifecycle | Passed for a bounded workload | A staged run completed 300 direct reads, 300 PDF renders, and 300 native reads over approximately 211 seconds of paced load. Verified bounded caches, stable owned Excel/worker identity during load, and graceful idle cleanup. Long-duration memory behavior remains unverified. |
| Office-disabled mode | Passed in simulation | The actual Office-free Windows requirement was waived for this preview. A host without Office or a separately installed .NET runtime has yet to be verified. |
| Windows installer | Built locally; not installed | On 2026-12-20 `scripts/build-installer.ps1` built `Folira-Setup-0.1.0-preview.7-win-x64.exe` with Inno Setup 6.7 on one Windows 11 x64 build 26300 host from a dirty-tree product build (`-AllowDirty`) and, separately, from a clean commit. ISCC reported no warnings, the payload manifest matched the staged files, the staged payload held no verification tool, and Folira Setup's `--self-test` passed against the staged layout. The installer and uninstaller were not run: per-user and all-users install, upgrade, uninstall and reinstall (the M8 pilot) are pending, as is client registration from Setup. |
| Portable ZIP | Passed in local verification | Extraction, checksum and manifest verification, bundled runtime startup, and diagnostics. The executable is unsigned. Since 2026-12-04 the ZIP contains only the product; `verify-package.ps1` fails if the verification tool is present. |

Real Office activation failures, blocking dialogs, crashes, and legacy Word parent-exit behavior still require validation. Controlled worker fault tests cover selected timeout, recovery, quarantine, and shutdown behavior. End-to-end client coverage is documented by surface. [Client compatibility](CLIENT-COMPATIBILITY.md)

## Performance observations

| Comparison | Scenario | Recorded result |
| --- | --- | --- |
| Preview.4 → preview.5 | Maintainer-reported stdio comparison on one workbook using a warm 192-cell Excel selection | Median server time for the first appearance page dropped from 1,142.2 ms to 765.6 ms. Continuation round trips dropped from 1,151–1,286 ms to 2.4–12.2 ms. |
| Preview.5 → preview.6 | Local synthetic 192-cell workbook, five warm samples per mode | Median end-to-end appearance time dropped from 1,151.7 ms to 965.7 ms. Plain reads with format hints off measured 58.5 ms and 59.8 ms. |

The measurements describe the workloads listed. Server time measures work within Folira, while round-trip time includes client and transport overhead.

## Reproduce checks

The build and verification scripts generate fresh synthetic fixtures and reports. `scripts/build.ps1` publishes the product and, beside it, the separate verification tool `folira-verify.exe`; `scripts/verify.ps1 -Binary <folder>/folira.exe` runs the checks against that product. The default verification run exercises direct and controlled lifecycle checks. Add `-Office` to run native checks using disposable files and Folira-owned Office sessions. See [build and verification](../CONTRIBUTING.md) and [portable installation](INSTALL.md).
