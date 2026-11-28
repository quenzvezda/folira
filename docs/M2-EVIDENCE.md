# Folira M2 reading evidence

Status: M2 reading preview complete as locally validated, recorded 2026-11-28. This is a supported-subset reading milestone, not the first public release. Tests use generated public synthetic documents only. No AMS files, real user documents, client configuration, global installation, commit or push was used. No new NuGet/runtime dependency was introduced; the existing pinned dependency/license inventory and third_party bytes are preserved.

## Implemented contract

- Workbook inspection exposes supported worksheet names/visibility, declared dimensions, actual stored-cell bounding areas, present structures beyond cell values, and explicit unsupported sheet kinds. The area includes stored styled blanks and is neither native Excel UsedRange nor visual extent.
- Multiple bounded ranges include absent coordinates, raw `<v>` lexical data, decoded stored values, formula text/type/reference/shared index, cached-result labels, booleans/errors/ISO dates and a bounded date-format subset. Shared and inline rich text is flattened; phonetic rPh annotations are excluded. Shared-formula followers are reported without expansion. Missing caches remain missing, never recalculated.
- Date 1900/date 1904 serials preserve raw input. Serial 59/60/61, fractional days, equivalent dates across systems, time-only and duration values are exercised. Serial 60 is explicitly the fictional 1900-02-29. Color/conditional/locale/complex formats outside the subset remain uninterpreted. No displayed-text or external/formula-result freshness claim.
- Key lookup uses exact ordinal decoded stored/cached values, explicit headers or detection in physical rows 1..50, selected columns, missing/ambiguous/duplicate header reporting and complete duplicate-key counts. A synthetic CASE-001 is found on Data and Shifted with header rows 1/4 and different key/status/owner column positions. Full count and streamed row scans avoid claiming uniqueness from a partial page.
- Legacy Excel comments are exposed as notes with author/cell location and flattened text. Threaded-comment relationships produce explicit unsupported records, not legacy-note results. Threaded persons/conversations/VML appearance are not resolved.
- Word extraction returns main-body headings from direct paragraph/style outline properties, paragraphs including tabs/breaks, structural table rows/cells, merge metadata, original embedded image metadata and unsupported block markers. Revision-scoped locators include body/table/image positions. Original signature-checked PNG/JPEG extraction requires expectedRevision and returns inline bytes up to 8 MB. Linked/external images are never fetched and no image temp files are created.
- Selected range comparison supports decoded/typed value, lexical raw/type/format and stored-formula metadata modes, aligned by relative coordinate. Interpreted equivalent dates across 1900/1904 and decimal 1/1.0 are equal in value mode; raw differences remain recoverable. Word comparison aligns selected block sequences, compares supported text/structure/image hashes and ignores source locator/relationship names. Neither comparison claims full document or visual equivalence; unsupported content can differ outside the compared extraction.
- Whole-item pagination has item/byte boundaries, offsets, explicit truncation reason and continuation. Per-server HMAC tokens bind unchanged query and SHA-256 source revision (both sources for comparisons). Tampered/foreign/query-changed tokens and changed revisions fail. Tokens are not portable across server restarts. Continuation stays within the original bounded selection.
- SHA-256 reuse is explicit via open_read_session/close_read_session: max 2, absolute 30 s monotonic lifetime, independent 250 ms cleanup timer and one serialized gate per server. The original M1 SourceLease and ancestor guards remain continuously held, blocking normal writes/deletion/replacement. The SHA-256 is reused only under that same locked handle, with handle identity/version checks. Metadata alone is never described as cryptographic identity. Close, cancellation, expiry and orderly shutdown release leases; active synchronous work must finish/observe cancellation before cleanup. Stateless reads still hash before and verify after. No document parse/index cache or native Office cache was added.
- M1 path/root/reparse policy, output envelope, stdout separation, native worker ownership/quarantine and ephemeral preview boundaries remain in force. The official SDK requires the explicit shared WithTools(target) overload for stateful tool targets; the generic per-invocation target caused a continuation-key failure during development and was replaced before final protocol checks.

## Executed local checks

Core Release build and reading-test regressions passed with 0 warnings/errors at artifacts/m2-final-core (without remeasuring the benchmark). An independent root-agent reading-test --skip-benchmark run also passed. Coverage includes typed/date/shared-string fixtures, shifted/ambiguous/duplicate headers and keys, multiple ranges/blanks, complete byte-page continuation, oversized-cell refusal, HMAC tamper/foreign-server/query/revision changes, changed comparison source, Word headings/tables/images/unsupported content controls, original-image revision enforcement, selected comparisons, source preservation, session count/path/expiry/writer exclusion/concurrency/cancellation and host-shutdown lock release.

Official C# MCP SDK 2.4.0 calls exercise initialize/list-tools, new structured range object arrays, continuation across actual calls, cross-sheet key lookup, Word/image retrieval and held-session shutdown. Range object schema names are explicitly lowercase sheet/range. All named actual product integrations remain NOT TESTED: Claude Desktop/Code, Codex desktop/CLI, applicable ChatGPT modes, Gemini CLI and Google Antigravity. The [client matrix](CLIENT-COMPATIBILITY.md) remains an M6 gate; SDK tests are not product support claims.

Final self-contained build: `artifacts/publish/m2-win-x64/folira.exe`. Commands executed successfully:

```powershell
dotnet build src/Folira/Folira.csproj -c Release --no-restore
./scripts/build.ps1 -Output artifacts/publish/m2-win-x64
artifacts/publish/m2-win-x64/folira.exe foundation-test artifacts/m2-packaged-foundation
artifacts/publish/m2-win-x64/folira.exe reading-test artifacts/m2-packaged-reading --skip-benchmark
artifacts/publish/m2-win-x64/folira.exe selftest artifacts/m2-packaged-native --office
dotnet format src/Folira/Folira.csproj --no-restore --verify-no-changes
git diff --check
```

Build/publish succeeded with 0 warnings/errors; final format verification and git diff --check passed. Packaged foundation regression passed the executed M1 root/path/junction/lock/revision/output/worker-quarantine/stdout tests. Directory/file symlink creation remains explicitly PENDING due missing Windows privilege, as in M1; no privilege change was attempted. Packaged reading regressions passed, including exact lowercase schema discovery and actual SDK calls. Root independently repeated the packaged reading regressions successfully.

The small packaged native smoke passed existing direct reads, official SDK calls, Word first-page PDF/PNG export from a two-page fixture, Excel A1:D10 export, PNG signatures, source SHA-256 preservation and confirmed ownership-safe exit of both Office processes. Word/Excel each used one fresh STA worker with macros and external link updates disabled. No deep-row render or native cache work was added. Final process inventory found zero Excel/Word processes. No blanket termination was used. Native smoke CLI output still carries the older generic Office-absence sentence; this run used `--office` and exercised installed Office 16.0, while the separate reading-test server used Office disabled. Neither is clean-host evidence.

## Repeated-read measurement

Recorded artifacts/m2-reading-windowed/m2-performance.json; exact synthetic file SHA-256 `66cbbfee2c437ee972aa3ccecf0854315500c0ed9602dec6c4cfff1fdea02783`. Fixture: 100000 rows × 12 columns, 5419096 ZIP bytes, selected Data!A99990:L99999. Same Windows x64/.NET SDK 10.0.402 host as M0/M1. This is one process after semantic reader/JIT exercise; fixture was just generated and OS cache was not flushed. The first large-fixture read is not a process-cold measurement. No competing benchmark was intentionally run.

| Measurement | Observed |
| --- | --- |
| First large-fixture selected read | 650.3ms |
| Next five stateless reads | 487.7/256.5/234.9/271.1/246.2ms |
| Explicit session open (including initial SHA-256) | 8.28ms |
| Five held-session reads | 214.1/229.3/201.6/216.7/206.0ms |
| Stateless six-read SHA-256 passes | 12 |
| Session open/read SHA-256 passes | 1/0 |
| Process working set after measurements | 81.3MB (decimal bytes/1000000) |

The initial unoptimized M2 reader decoded every preceding cell and measured roughly 2.6 s per end-row read. Targeted row-window skipping removed that allocation/decoding work before the recorded result above. Multiple ranges now share one scan per sheet. Each call/page still scans XML as needed; session reuse removes hash passes only. Search count/row scans cost more than indexed lookup, and these observations are not an SLA or a universal speedup claim. Compare M0/M1 cautiously: the selected data is similar but the M2 return contract, decoding and warm-up differ.

## Bounds and remaining limits

- M1 source 128 MB compressed, ZIP 20000 entries / 1 GB expanded aggregate, JSON 512000 bytes and inline-image 8 MB limits remain. XML readers prohibit DTDs/external resolvers and cap 250 M characters. Materialized metadata/Word-body XML parts are capped 32 MB. This is not full OpenXML conformance or a hostile-document/OS sandbox.
- Supported worksheets max 100; each streaming scan caps 2 million stored cells. Range selection max 8 ranges / 20000 total coordinates; selected cell strings cap 4 million characters. Individual strings/formulas cap 64000 characters, using chunked cell text reads before materialization. Pages max 200 items / 220000 item-JSON bytes. A single oversized item errors rather than shortening raw data. Large Word tables cannot always be subdivided by block selection and may require a smaller supported document.
- Word selections max 1000 main-body blocks; tables max 1000 rows / 10000 cells / depth 8; images max 32 per paragraph. Word body/styles remain bounded in-memory XML rather than a full streaming document model. Heading basedOn/default-style inheritance, full numbering, field evaluation, headers/footers/notes, content controls, legacy VML, unsupported embedded image formats and layout remain outside supported extraction. Deleted revision text is omitted and relevant revision/field/object markers reported.
- Transitional XML namespaces and a narrow package-relationship subset are supported; escaped/query-bearing/non-package targets are refused as unsupported. Embedded PNG/JPEG signatures are checked but images are not decoded or dimension-validated. Original image extraction does not render the containing page. External targets are never fetched.
- Sessions retain locks deliberately and only when requested. Their deadline does not forcibly interrupt synchronous XML work; timer cleanup waits for the serialized gate. Timer cleanup exceptions produce content-free warnings. There is no persistent revision cache once the source lease is released, no cursor persistence, and no global cross-instance cache/limit.
- Existing M1 symlink privilege gaps, real hung-COM/parent-exit recovery, clean Windows without Office/runtime, runtime patch servicing, actual client compatibility, complete adversarial-document testing, signing/public distribution and broader memory/lifecycle hardening remain M3/M6 gates. Native calculation/cache is M3; creation/editing M4; general render/review M5. No first-release or clean-host claim is made.
