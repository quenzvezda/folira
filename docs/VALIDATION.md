# Validation and release status

Folira `0.1.0-preview.6` is an unsigned Windows x64 preview. The self-contained portable ZIP can be built from source and includes the .NET runtime, file checksums, dependency inventory, and license notices. The desktop companion and Inno Setup installer are in development. Their install, upgrade, uninstall, and reinstall checks are pending.

## Recorded results

Automated checks use synthetic files. Results apply to the scenarios and builds exercised, including earlier previews where indicated.

| Area | Recorded result | Scope |
| --- | --- | --- |
| Direct Excel and Word operations | Passed in local regression | Structured reads, search, comparison, working copies, revision and checkpoint behavior, and source preservation. Large-workbook coverage includes a synthetic 100,000-row workbook with 12 columns. |
| Native Office workflows | Passed in local integration | Recalculation, rendered review, PDF export, two independent Excel owners, and default idle cleanup. A maintainer-reported preview.1 run on Windows x64 build 26200 with Office also passed the direct and native readiness checks. |
| File handling | Passed for tested fixtures | Locked and corrupt files, stale revisions, junctions, protected documents, and refusal of files created with Office opening passwords. Privileged symlink fixtures remain pending. |
| Resource lifecycle | Passed for a bounded workload | A staged run completed 300 direct reads, 300 PDF renders, and 300 native reads over approximately 211 seconds of paced load. Verified bounded caches, stable owned Excel/worker identity during load, and graceful idle cleanup. Long-duration memory behavior remains unverified. |
| Office-disabled mode | Passed in simulation | The actual Office-free Windows requirement was waived for this preview. A host without Office or a separately installed .NET runtime has yet to be verified. |
| Portable ZIP | Passed in local verification | Extraction, checksum and manifest verification, bundled runtime startup, and diagnostics. The executable is unsigned. |

Real Office activation failures, blocking dialogs, crashes, and legacy Word parent-exit behavior still require validation. Controlled worker fault tests cover selected timeout, recovery, quarantine, and shutdown behavior. End-to-end client coverage is documented by surface. [Client compatibility](CLIENT-COMPATIBILITY.md)

## Performance observations

| Comparison | Scenario | Recorded result |
| --- | --- | --- |
| Preview.4 → preview.5 | Maintainer-reported stdio comparison on one workbook using a warm 192-cell Excel selection | Median server time for the first appearance page dropped from 1,142.2 ms to 765.6 ms. Continuation round trips dropped from 1,151–1,286 ms to 2.4–12.2 ms. |
| Preview.5 → preview.6 | Local synthetic 192-cell workbook, five warm samples per mode | Median end-to-end appearance time dropped from 1,151.7 ms to 965.7 ms. Plain reads with format hints off measured 58.5 ms and 59.8 ms. |

The measurements describe the workloads listed. Server time measures work within Folira, while round-trip time includes client and transport overhead.

## Reproduce checks

The build and verification scripts generate fresh synthetic fixtures and reports. The default verification run exercises direct and controlled lifecycle checks. Add `-Office` to run native checks using disposable files and Folira-owned Office sessions. See [build and verification](../CONTRIBUTING.md) and [portable installation](INSTALL.md).
