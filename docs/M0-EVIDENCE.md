# Folira M0 technical evidence

Status: M0 complete as a locally validated experimental prototype. Project decision on 2026-11-28 moved actual clean-host testing to the mandatory M6 release gate; no such test is claimed here. Recorded 2026-11-28. No real user documents were used. No client MCP settings were changed and no source was copied from another MCP Office project.

## Implemented and exercised

- .NET 10 LTS, SDK pinned to 10.0.402. Windows x64, Windows API contract 10.0.19041. Official ModelContextProtocol 2.4.0 stdio server and SDK client initialize/list/call smoke.
- `read_document`: read-only ZIP/XML streaming XLSX stored values/formulas, main-body DOCX paragraphs including table-cell text. Formula values are labeled cached, never described as freshly calculated. Dates/styles, headers/footers, notes and drawings are outside the M0 extraction scope.
- `capabilities` and `doctor`: registration detection without Office activation, explicit not-tested activation state. `FOLIRA_DISABLE_OFFICE=1` simulation starts MCP and reads both formats without invoking Office.
- A child process owns each Office operation; COM work runs on a dedicated STA thread. Newly created application HWND resolves an ownership PID not present before activation. Word uses a disposable blank document window to obtain its HWND. Read-only document open, macros force-disabled, Excel UpdateLinks=0, no refresh or clipboard calls. Word link-update option is restored. Normal success requires owned-process exit confirmation after Close/Quit/releasing RCWs.
- `render_document`: first Word page or first sheet's bounded Excel print area exported by native Office to PDF, rendered by Windows.Data.Pdf, returned through MCP as inline PNG plus metadata. Excel is a print-layout page preview including whitespace/margins, not a cropped screenshot. Synthetic source hashes remain unchanged.
- Executable smoke assertions cover known row offsets, formula-cache labels, DOCX table text, output limits, actual MCP calls, PNG signature, Office-disabled startup, native cleanup and source hashes. Multipage Word assertion checks first-page export independently of source page count.

## Baseline

Machine: Windows build 26300, x64, 12 logical processors, 14,701,584,384 bytes available to .NET GC. Excel and Word report version 16.0. SDK 10.0.402, packaged runtime 10.0.13. No cross-machine compatibility claim.

Fixture: synthetic 100,000 rows x 12 columns, 99,999 formulas, 5,419,096 ZIP bytes / 44,724,357 uncompressed package bytes. Sequential keys, repeated status strings, numeric values and one formula per data row; no charts, pivots, shared-string stress, embedded media, complex styles or external links. It models repeated lookup traversal but does not represent every large real workbook. XML content is repeatable; ZIP timestamps make whole-file hashes differ between fixture generations. Each report identifies its exact fixture SHA-256.

`artifacts/baseline-final-top20/baseline.json` contains local raw results. Public sanitized measurements are in `docs/m0-baseline.json`.

| Measurement | Observed |
| --- | --- |
| Direct first end-row read, process cold | 807.7 ms |
| Direct five repeated end-row reads | 619.9, 215.7, 233.7, 210.3, 235.9 ms |
| MCP idle / after one large-file read working set | 44.0 / 58.3 MiB |
| Direct idle after GC + 1 second | 53.1 MiB |
| Parent sampled peak working/private memory, includes PDF work | 115.0 / 97.5 MiB |
| Excel initial open, two separate fresh workers | 1701.0 / 1780.5 ms |
| Excel first Value2 end-row read in each open workbook | 2.686 / 2.232 ms |
| Excel next four Value2 reads, same workbook | 0.263–0.431 ms |
| Excel top-20-row PDF export | 314.7–371.7 ms |
| Excel PDF-to-PNG first / subsequent | 404.7 / 63.2 ms |
| Excel owned application peak / 1-second idle working set | 233.7–235.1 / 229.6–230.5 MiB |
| Excel worker peak working set | 54.1–54.4 MiB |
| Word open / first-page PDF export / PDF-to-PNG | 86.2 / 1325.8 / 63.1 ms |
| Word application / worker peak working set | 296.3 / 52.6 MiB |
| Normal native cleanup | 3/3 measured owned Office PIDs exited |

Method: a fresh benchmark process creates the fixture, then scans Data rows 99990–99999. OS file cache is not flushed, so "cold" means process cold only. Each native worker opens once and performs five Value2 reads of those same rows, then separately prints A1:L20. This demonstrates the cost of reopen versus retaining an instance, not a universal end-to-end speedup. Another fresh Excel worker repeats the sequence. Memory sampling every 10ms starts after fixture generation; parent peak includes subsequent PDF rendering, native peak counters come from the OS. MCP idle is a separate server after handshake and one-second idle; Office idle is a one-second hold before close. There is no public persistent workbook cache yet.

Provisional regression investigation thresholds on this fixture/machine (not promises): direct end-row reads above 2s, same-instance Value2 reads above 20ms, MCP idle above 100 MiB, and owned Office remaining after normal worker completion. Startup/render variation needs more samples before setting an SLA. Cache/idle policy remains M3 work; the measurements favor exploring bounded reuse over reopening on every lookup.

## Discovered limitation

An exploratory Excel print area at A99990:L99999 caused prolonged pagination/high CPU; a 2.9 MB PDF and PNG eventually appeared, but that attempt did not complete a valid baseline report. The known Folira benchmark parent was stopped after its native worker/application had exited. The successful baseline therefore measures end-row lookup and top-row rendering separately. A small selected cell count does not bound Excel pagination cost. The prototype's 90-second response timeout is not hard cancellation and does not guarantee cleanup of in-flight COM or rendering. Recovery from blocked workers is an open M1/M3 gate; no automatic process-wide kill exists.

Two earlier failed HWND probes left two empty, newly launched Word instances. Only their exact recorded PIDs were closed after matching executable path and start-time window. The corrected HWND path then passed native lifecycle checks. This is why registration, activation, and successful cleanup are reported separately.

## Self-contained deployment evidence

`artifacts/publish/win-x64/folira.exe` ran doctor and the direct/MCP smoke with DOTNET_ROOT pointing to an empty location and DOTNET_MULTILEVEL_LOOKUP=0. Doctor reported its runtime directory inside the publish folder, proving this build loaded its bundled CLR on this host. Native packaged smoke also passed. No Python, Node, separate .NET runtime or Office interop assembly installation is required by that executable. Windows supplies PDF APIs; desktop Office is required only for native export.

The build script includes package metadata, dependency inventory, .NET/MIT/Apache notices, SDK terms and unmodified WinRT projection assemblies. The package is unsigned and uses runtime 10.0.13 from the installed toolchain; the official support page listed 10.0.15 on the test date. Updating and validating a serviced patch is required before production distribution.

## Deferred M6 release gate

- Reproduce the packaged executable on an actual clean Windows host with no separately installed .NET runtime and no Office. Disabled-Office simulation and local runtime-directory verification are evidence, not substitutes for that test.
Public GitHub release publication is deferred to M6; local dotnet publish and the experimental ZIP satisfy the M0 package preparation scope. M0 source is prepared for a local milestone commit; no push or public release is part of this milestone. Deep-range rendering and hard timeout recovery remain disclosed later-milestone hardening tasks.

M1–M6 remain pending: file-root policy, reparse-point handling, secure artifact retention, comprehensive structured errors, cancellation/recovery, persistent caches, general edits/creation, compatibility matrix and full release hardening. M0 accepts trusted local synthetic files only; it is not a production document sandbox.

## Library decisions and sources

| Component | Decision / terms / deployment |
| --- | --- |
| .NET 10 LTS | Supported LTS, already installed SDK; pinned. Runtime self-contained. MIT runtime plus original third-party notices. https://dotnet.microsoft.com/en-us/platform/support/policy/dotnet-core |
| Official C# MCP SDK 2.4.0 | Selected, Apache-2.0; hosted stdio plus official client for executable smoke. Lock file pins full restored graph. https://github.com/modelcontextprotocol/csharp-sdk |
| System.IO.Compression + System.Xml | Selected for bounded streaming M0 reads, bundled .NET runtime; no document-library runtime dependency. XML DTD/external resolver disabled. Subset readers deliberately report scope; shared strings limited to 32 MB, ZIP expansion to 1 GB and XML reader to 250M characters. One selected XML row is materialized before the 2,000-cell response cap, so malformed/oversize rows need further hardening. |
| Open XML SDK | Evaluated as future typed validation/feature-preserving editing option, MIT; not needed or bundled for this prototype's narrow read-only scope. M0 readers do not claim full OpenXML conformance. https://github.com/dotnet/Open-XML-SDK |
| Office COM | Selected for application layout, installed/licensed separately. Late-bound COM avoids redistributing Office interop assemblies. Worker reuses an app only within one operation, not across public calls. |
| Windows.Data.Pdf | Selected for PNG rasterization, Windows 10 API; no external PDF executable or native PDFium deployment. Windows SDK .NET projection pack 10.0.19041.57 uses SDK terms; official REDIST explicitly permits its runtime projection DLLs unmodified as part of an app. CsWinRT MIT notice also retained. https://learn.microsoft.com/en-us/legal/windows-sdk/redist and https://aka.ms/WinSDKLicenseURL |
| PDFium / Poppler / Ghostscript | Not bundled or adopted. Built-in Windows PDF API met M0 requirements and avoids adding another native parser/distribution dependency. No blanket license judgment about those projects. |
