# Folira — MCP server for Excel and Word on Windows

Folira is a local-first Model Context Protocol (MCP) server that gives AI agents tools to read, search, compare, create, and edit Microsoft Excel (`.xlsx`) and Word (`.docx`) files on Windows.

Use Folira to find spreadsheet rows by key, inspect formulas and formatting, or make targeted edits to working copies. With Microsoft Office desktop installed, Folira can also recalculate Excel formulas, report cell errors, render Word pages and worksheet print layouts, and export documents to PDF. Folira can render PDF page previews without Microsoft Office.

> **Status: unsigned 0.1.0-preview.6 M6 readiness candidate; external release gates remain pending.** Structured reading/comparison, native Excel reuse/calculation, bounded authoring and checkpointed edits, explicit Word/PDF page previews, bounded Excel worksheet print-layout previews and native PDF export are available. Excel deep-row rendering remains refused. See [M5 evidence and limits](docs/M5-EVIDENCE.md), [M4 evidence and limits](docs/M4-EVIDENCE.md), [M3 evidence](docs/M3-EVIDENCE.md), [M2 evidence](docs/M2-EVIDENCE.md), [M1 evidence](docs/M1-EVIDENCE.md), [M0 evidence](docs/M0-EVIDENCE.md) and the [roadmap](ROADMAP.md). See [preview.3 changes and checks](docs/PREVIEW3-EVIDENCE.md), [M6 readiness evidence](docs/M6-EVIDENCE.md) and [portable installation](docs/INSTALL.md). The actual Office-free Windows test was waived by maintainer decision; no pass is claimed. Remaining advertised-client and hardening gates are tracked in M6 evidence.

## Why Folira?

Document work often involves repeatedly opening large workbooks, finding rows by a business key, inspecting formulas and formatting, and checking rendered output. Rebuilding these operations in ad hoc scripts adds overhead and makes behavior harder to reproduce.

Folira is designed around a repeatable workflow:

1. Inspect a source document and retrieve only the relevant content.
2. Create a working copy, or create a new document with consistent styles.
3. Apply targeted changes to that working file.
4. Recalculate or render when needed, then review the result.
5. Continue revising the same working copy after feedback.

Examples include test-case tracking, report revision, spreadsheet validation, and document review. The engine will remain independent of any particular business domain.

## First-release scope

The first release targets **local Excel and Word files on Windows**, exposed through **MCP over stdio**.

| Area | Planned scope |
| --- | --- |
| Read and search | Workbook structure, selected ranges, rows matched by keys or headers, formulas, comments/notes where supported, Word paragraphs and tables |
| Compare | Selected data and text differences with source locations; explicit reporting of unsupported comparisons |
| Create | New workbooks and documents with headings, tables, basic layout, and consistent style presets |
| Edit | Targeted content, formula, and formatting changes; working copies by default |
| Calculate | Native Excel recalculation and formula-error reporting |
| Inspect appearance | Supported Excel display properties, including rendered text, effective colors, and merged ranges |
| Render and export | Word pages and Excel ranges as images, plus native PDF export |
| Diagnostics | Environment checks, capability reporting, and actionable operation errors |

Initial format targets are `.xlsx` and `.docx`. Support for legacy, binary, macro-enabled, protected, and other formats will be documented only after validation. Preserving a workbook feature does not imply support for creating or editing that feature.

PowerPoint, LibreOffice backends, Google Workspace integration, and control of documents already open in the user's Office session are later possibilities. They are not first-release requirements.

## How it will work

```text
AI agent / MCP client
        |
        | stdio
        v
Folira MCP server
  - Tool schemas and input validation
  - Backend selection and bounded results
  - Working-copy and artifact management
        |
        +-- Direct file readers and writers
        +-- Isolated Office COM workers with STA dispatch
        |     +-- Microsoft Excel / Microsoft Word
        +-- PDF and image rendering workers
```

The implementation uses **C# on .NET10 LTS** and the **official C# MCP SDK2.4.0**. Bounded direct readers/writers use standard ZIP/XML APIs; isolated Office COM workers provide native calculation/export, with Windows PDF rendering for previews. Python is not a required runtime.

Backend selection will follow the requested semantics, not speed alone:

- Direct file processing for supported structural operations and stored values.
- Office COM for native calculation, displayed values, and application-dependent layout.
- PDF/image processing for page previews and image transformations.

Stored formula results will be identified as cached values. Folira must not present them as freshly recalculated results. Unsupported or incomplete extraction must be reported rather than silently omitted.

## MCP, engine, and skills

Folira is one application: an MCP server backed by document-processing components and a diagnostic CLI. Backend workers are implementation details, not separate products users must configure individually.

The server's tool descriptions will allow an agent to use Folira without a custom skill. Optional companion skills may explain longer workflows, such as revising a report and checking its visual output. Those skills will use the engine rather than replace it.

Folira will not include its own language model or require an LLM API key. An MCP client and its model remain responsible for interpreting the user's request and reviewing results.

## File handling and resource lifecycle

The first release will operate on saved files using Office sessions owned by Folira. Unsaved edits in an existing user session are outside the initial scope.

Planned defaults:

- Read source files without modifying them. Create a working copy before editing an existing source.
- Revise that same working copy on subsequent requests; reject overwrites unless explicitly requested.
- Apply local/restricted file policy with deny precedence. Stdio does not itself provide a filesystem sandbox.
- Disable macros and automatic external-link updates in native Office operations. External data refresh is outside the first release.
- Bound returned cells, text, images, and pagination. Provide source locations and document revision metadata.
- Start heavy workers only when needed. Bound open workbooks and caches, and close owned Office sessions after an idle interval.
- Keep logs separate from MCP stdout and avoid document contents in default diagnostic logs.
- Confine cleanup and recovery to processes whose ownership Folira can establish; never terminate all Office processes.

Each stdio client may launch its own Folira instance. Resource limits will initially apply per instance, not globally across all clients. Persistent sessions trade memory for faster repeated access; defaults will be based on measurements.

Local-first means Folira's document backends process files on the local machine. Content returned to an MCP client may be sent to that client's model provider. Enabling Folira does not make a cloud-backed agent offline or guarantee that returned content stays on-device.

## Installation and requirements

**There is no public release yet.** A versioned unsigned local self-contained Windows x64 ZIP candidate can be built from source. See [portable installation, upgrade, diagnostics and clean-host checks](docs/INSTALL.md).

The primary candidate format is a versioned Windows ZIP with self-contained .NET10.0.15 binaries, license notices, dependency/source inventories, an unsigned provenance manifest and checksums. Public GitHub release publication waits for the remaining gates. Users should not need Git, Python, Node.js, or the .NET SDK to run that package. Contributors use the [pinned build and test toolchain](CONTRIBUTING.md).

Microsoft Office desktop must be installed and usable for native operations. Office is not bundled or licensed by Folira. Supported Windows, CPU architectures, and Office configurations will be listed after compatibility testing.

The CLI is:

```text
folira doctor                # Check environment and report capabilities
folira doctor --test-office  # Exercise Office using disposable test documents
folira serve --root D:\Documents\Working  # Run stdio with an explicit local access root
```

These commands exist in the experimental preview. The M2 reading, M3 native, M4 writing and M5 rendering tools below add to `capabilities`, the retained M0 `read_document` convenience reader, and the limited native `render_document` prototype. The older convenience reader keeps its original extraction semantics; use the structured M2 tools for typed values and continuation.

The setup workflow will distinguish Office registration from a successful live automation test. Without Office, validated direct-file capabilities should remain usable; native operations should explain the missing requirement. Startup checks cannot guarantee that every user document will work.

Client configuration examples, MCPB packaging for compatible desktop clients, and package-manager distribution will follow validation of the release binaries. See the [client compatibility matrix](docs/CLIENT-COMPATIBILITY.md) for planned Claude, ChatGPT/Codex, Gemini CLI and Google Antigravity checks; product support is not claimed until each surface is verified.

## Structured reading tools

All paths must be saved `.xlsx`/`.docx` files authorized by the active access policy. These tools use direct package processing without starting Office.

| Tool | Selection and result |
| --- | --- |
| `inspect_workbook` | Worksheet names/visibility, actual stored-cell bounding boxes, declared dimensions and reported unsupported sheet kinds/structures. A stored-cell area includes styled blanks and is not native Excel UsedRange or visual extent. |
| `read_ranges` | 1–8 `{sheet, range}` objects, up to 20000 total coordinates, including absent cells. Multiple selections on one sheet share one XML scan per call. Default compact fields; optional `skipBlanks`; detailed audit format and byte pagination available. |
| `find_rows` | Exact stored key or `keyType: "date"` ISO calendar-day lookup across 1–16 sheets; select up to 32 header-named columns. Detect headers in physical rows 1–50 or supply `headerRow`. Missing/ambiguous headers and duplicate keys are explicit statuses; complete match counts precede rows. |
| `read_comments` | Legacy Excel notes with author/cell locators and flattened rich text. Threaded comment relationships are explicitly unsupported. |
| `read_word` | Selected main-body headings/paragraphs, structural tables, image metadata and unsupported block markers; `startBlock`/`count` select up to 1000 physical body blocks. |
| `read_word_image` | Original embedded PNG/JPEG used by a main-document drawing, up to 8 MB inline; requires the `expectedRevision` and `relationshipId` returned by `read_word`. External images are never fetched. Extraction is separate from page rendering. |
| `compare_ranges` | Equally sized rectangles aligned by relative coordinates. `value` compares decoded values and supported interpreted dates/times; equivalent dates across 1900/1904 systems and decimal `1`/`1.0` compare equal. `raw` preserves lexical raw/type/format differences. `formula` compares stored formula metadata. |
| `compare_word` | Selected block sequences aligned by relative position; compares extracted text/headings, structural tables and image hashes, ignoring source locators and relationship names. Unsupported content and visual equivalence are outside scope. |
| `open_read_session` / `close_read_session` | Opt in to repeated SHA-256 reuse for one locked source. Maximum two sessions; absolute 30-second lifetime, checked with a monotonic clock and independent cleanup timer. Close promptly. |

For example, call `read_ranges` with these arguments (range-object property names are explicitly lowercase in the MCP schema):

```json
{
  "path": "D:\\Documents\\Working\\tracker.xlsx",
  "ranges": [
    {"sheet": "Cases", "range": "A2:F10"},
    {"sheet": "Review", "range": "B4:E8"}
  ],
  "pageSize": 100
}
```

Call `find_rows` with `{"path":"D:\\Documents\\Working\\tracker.xlsx","sheets":["Cases","Review"],"keyHeader":"Key","key":"CASE-001","columns":["Status","Owner"]}`. Header and key matching uses decoded stored/cached strings exactly, with no trimming, case folding or displayed-text matching. Formula caches are never described as recalculated. Search results use compact cell fields by default, with decoding rules under `data.result.metadata`. Use `format: "detailed"` for the original cell fields. Keep the format unchanged across continuations.

Successful structured reads return `data.source.revision` and `data.result.items`. Follow `data.result.pagination.next` by passing it as `continuation` with the unchanged path and selection. Pages contain at most 200 items. `read_ranges` defaults to a20000-byte complete items-array budget; `maxPageBytes` accepts1024..220000. Other structured readers retain their220000-byte budget. Envelope/metadata add bytes, so byte limits are not model token guarantees; `hasMore`, `truncated`, `reason` and offsets expose the boundary. A page never silently shortens a raw cell. One item above the page budget returns `item_limit`; increase the explicit range budget (restart pagination) or select fewer columns/a smaller supported block. Pagination remains inside the original selection, rather than expanding to the whole document. Tokens bind query and SHA-256 revision using a per-server HMAC; altered/foreign tokens and changed sources are refused. Comparisons bind both revisions. Tokens stop working after server restart.

`StoredCell.RawValue` preserves the lexical `<v>` value (a shared-string index when applicable); `Value` provides decoded text/boolean or stored numeric/error/ISO-date content. Inline text has no separate `<v>`. Formula text, type, reference and shared index remain separate from the cached result. Shared-formula followers retain their metadata and are explicitly not expanded. Supported date/time formats expose an additional interpretation while keeping raw values: 1900 and 1904 systems, fractional days, time-only and duration values are distinct; serial 60 in the 1900 system is labeled the fictional 1900-02-29. Locale/conditional/complex formats are left uninterpreted. Stored external/formula results may be stale.

Word locators are revision-scoped main-body XML positions, including table row/cell positions and image relationship metadata. Direct paragraph/style outline properties identify headings; inherited styles, numbering, fields, headers/footers, notes and page layout are not fully interpreted. Unsupported blocks and relevant revision/field/drawing markers are reported. Extracted text is not a complete visual representation.

Preview.3 defaults `read_ranges` to `format: "compact"`. Items retain `selection` and typed `cell` fields; shared sheet/locator prefixes and value/cache semantics are in `data.result.metadata`. Nulls and repeated defaults are omitted with explicit reconstruction rules. `skipBlanks: true` is opt-in and retains zero, false, empty text, errors and formulas without caches. For the legacy cell records use `format: "detailed"`; set `maxPageBytes: 220000` when a larger audit page is required. Repeat the same format, blank policy, pageSize and byte budget on every continuation. Single oversized values return `item_limit`; no raw text is silently shortened.

Date lookup example: `{"path":"D:\\Documents\\Working\\tracker.xlsx","sheets":["Data"],"keyHeader":"Date","key":"2026-11-26","keyType":"date","columns":["Status"]}`. It matches a whole local calendar day using supported1900/1904 serial interpretations or typed timezone-free ISO date/date-time cells. Date keys must be real Gregorian `yyyy-MM-dd`; fractional times are included. Unformatted numbers, text lookalikes, durations/time-only values, unsupported formats, fictional1900-02-29 and timezone-bearing ISO cells are excluded. Formula caches may be stale. The default `keyType: "stored"` keeps exact-string matching.

Read sessions are optional: pass the returned `sessionId` with the same source path to subsequent structured reads, then close it. They hold the source read lock, so normal edits/replacement are blocked. Session work is serialized through one gate per server. Expiry/shutdown/cancellation releases locks; a running synchronous read finishes or observes cancellation before its lease is released, so cleanup can occur after the nominal deadline. Reuse avoids hashing only: every call/page still parses the required package XML, and key lookup performs complete count scans. There is no direct-reader document index or promise of a universal speedup. The optional native cache below has a separate lifecycle. Stateless continuations remain available without held sessions.

Parser limits include 100 supported worksheets, 2 million scanned stored cells per worksheet, 32 MB per materialized metadata/Word-body XML part, 64000 characters per cell string/formula, and 4 million selected cell-string characters across ranges. Word tables are limited to 1000 rows/10000 cells with nesting depth 8 and 32 drawing images per paragraph. Package/JSON/image bounds still apply. These are a supported OpenXML subset rather than conformance validation: strict/alternative namespaces, escaped relationship targets and unsupported embedded formats are not general-purpose conversion support. No macros, external relationship fetches or recalculation are performed by these readers.

## Create, edit, and revise

M4 adds `create_workbook`, `create_word`, `create_working_copy`, `edit_workbook` and `edit_word`. Inputs are structured JSON, with no raw XML. New outputs must be absent and their existing parent directory must be authorized by the active access policy. All successful outputs include a SHA-256 revision.

- Workbooks support typed cells, scalar formulas, tables, number formats, fonts, fills, borders, alignment, column widths and freeze panes. `plain`, `report` and `compact` presets provide a small baseline; individual styles override supported properties. Formula-bearing outputs require successful native Excel full recalculation. Verified scalar caches are transplanted into the original supported package; changed/shared/array/spill formula structures are refused. External values are not refreshed.
- Word supports `title`, `heading`, `paragraph`, `bullet`, `numbered`, `table` and embedded PNG/JPEG `image` blocks, margins, headers/footers and PAGE fields. Image inputs require an authorized local path and SHA-256 revision. New documents default to one-inch margins and page numbers. Tables fit the section content width; image dimensions must fit its content area. Use the M5 page previews below for selected multipage layout review.
- `templatePath` plus `expectedTemplateRevision` seeds a supported existing document. Workbook input applies to existing named sheets; Word input appends blocks. Existing style definitions and omitted Word layout/header/footer/page-number settings are preserved. Missing requested title/heading styles are added. The presets are built-in styles, not template files or a template registry.
- Start with `create_working_copy(path, outputPath, expectedRevision)` for a byte-identical copy. Targeted edits require `expectedRevision` and an explicit `outputPath`. A distinct output preserves its source. Revising the same path requires `overwrite=true`; a retained checkpoint contains the exact previous file. Word edit entries use the exact main-body `locator` returned by `read_word`, plus a structured `replacement` block.

Same-copy publication exclusively locks and hashes the target, renames that held file into a unique checkpoint, then publishes without overwrite. There is a brief path gap; this is not atomic compare-and-swap or a crash-durable journal. Failure/cancellation after checkpointing returns `write_recovery_required` with paths, state, previous revision and prepared output revision. Inspect those hashes before retrying or restoring; Folira never rolls back over a concurrent newcomer. Checkpoints and failure stages remain on disk until the user explicitly removes them. New-file publication uses a same-volume nonoverwrite move after verification.

Password-encrypted `.xlsx`/`.docx` compound containers are refused before Office activation; save an unencrypted copy first. Editing-protected documents remain readable, but targeted transformations conservatively refuse supported protection markers. Formula expressions accept one optional leading `=` and are stored in canonical OpenXML form.

Targeted transformation is intentionally conservative: unknown package parts, external relationships, macros/connections, charts/pivots, unsupported extensions, shared/array formulas, Word revisions/unsupported fields and structures are refused. Table header content changes and style overlays on cells inheriting row/column styles are also refused; value-only edits preserve that inheritance. Existing advanced documents can still be copied unchanged. No arbitrary-feature-preservation guarantee is made.

For example, `create_workbook` accepts:

```json
{
  "outputPath": "D:\\Documents\\Working\\report.xlsx",
  "workbook": {
    "preset": "report",
    "sheets": [{
      "name": "Data",
      "cells": [
        {"address": "A1", "text": "Item"},
        {"address": "B1", "text": "Amount"},
        {"address": "A2", "text": "ITEM-001"},
        {"address": "B2", "number": 12.5, "style": {"numberFormat": "0.00"}},
        {"address": "B3", "formula": "B2*2"}
      ],
      "columns": [{"column": 1, "width": 22}, {"column": 2, "width": 14}],
      "freezeRows": 1,
      "tables": [{"name": "Items", "range": "A1:B2"}]
    }]
  }
}
```

`create_word` accepts `{"outputPath":"D:\\Documents\\Working\\report.docx","document":{"preset":"report","blocks":[{"type":"title","text":"Synthetic report"},{"type":"heading","text":"Status","level":1},{"type":"paragraph","text":"Ready for review."}],"header":"Synthetic report","footer":"Folira","pageNumbers":true}}`.

Writing requests allow at most 20 requested sheets, 10000 cells and 32 new tables; aggregate workbook text/formula/style strings are limited to one million characters. Excel text/formula limits are 32767/8192 characters. Word allows 1000 blocks, 10000 table cells and 16 images per request; text is bounded to one million characters, images to 8 MB each. Transformation materializes at most 64 MB expanded package content and 16 MB per part; the original source/JSON/root bounds still apply. See [M4 evidence](docs/M4-EVIDENCE.md) for the precise subset and failure tests.

## Optional native Excel tools

Ordinary structured reads and diagnostics never start Office. Call native tools only when native in-memory values, display properties or calculation are needed. These tools accept `.xlsx` and at most 200 selected cells per call.

| Tool | Contract |
| --- | --- |
| `read_native_range` | `path`, `sheet`, `range`, optional `appearance` and `expectedRevision`. Returns typed native Value2, formulas and semantics. `appearance=true` adds Excel `.Text`, DisplayFormat number format/fill/font/bold, wrapping, row height/column width, merged area and requested sheet visibility/window view properties. |
| `recalculate_workbook` | Required distinct `outputPath` authorized by the active access policy, plus selected sheet/range. Full native internal formula recalculation on a disposable copy; save/close/verify then publish the explicit output without overwrite. Returns selected fresh values, total formula-error count and at most 200 error locations with explicit truncation. |
| `close_native_session` | Close cached source snapshots and the Folira-owned Excel application. Independent of the M2 direct read sessions. |

The private Excel worker caches at most two immutable source snapshots, plus one empty controller workbook that establishes manual calculation before source open. Each request hashes the current source under a read lease, invalidates a changed revision and reuses only a matching snapshot. Source locks are released after each call. LRU eviction closes old snapshots; explicit close, normal server shutdown or 30 seconds idle after completed work closes owned Excel. Limits are per server instance. Snapshot files have unique workbook names and live in guarded `.folira-<id>` directories. Their retention consumes disk as well as memory; normal cleanup removes only known filenames.

Preview.3 native reads also default to compact output: `data.native.items` retains values/types/formulas and selected display properties, while `data.native.schema` carries shared semantics/color encoding and per-column widths/per-row heights. `format: "detailed"` restores full per-cell fields. Native reads support optional `skipBlanks`, `pageSize` (default200), `maxPageBytes` (default20000;1024..220000) and `continuation`; follow `data.native.pagination.next` with all options unchanged. Limits apply to the returned items array, not the entire envelope. The original selection remains limited to 200 cells. Continuations reuse the initial observation and recheck file access and SHA256 without calling Excel again. Each server caches at most four paged observations. They expire after 120 seconds and are swept on the next cache access. Availability is independent of Excel idle or explicit close. Start a fresh query if the observation expired or was evicted. Native timing and Office identity describe the original read.

Use `numberFormatHints: true` to get the base Excel number format and supported date/time interpretations on numeric cells during a plain native read. The original numeric value remains available. Hints follow the workbook's 1900 or 1904 date system, and their date/time interpretation follows the direct reader's supported subset. Conditional display formatting still requires `appearance`.

Native values are in-memory results, not claims about the original XML cache. Excel may calculate during opening even under a manual policy. Only a completed explicit working-copy calculation claims fresh internal formula results; direct `read_ranges` continues to expose original raw/stored caches. Display text includes locale and width effects such as `####`; DisplayFormat is the observed application state. Fill/font colors are raw Office OLE_COLOR integers, with red in the low byte (BGR integer layout), not HTML RGB integers. Sheet view activation occurs only inside the private application; hidden sheets that cannot be activated return a native failure.

Macro-enabled/VBA/XLM macro-sheet packages, connections and query tables are refused before activation. Native opens use force-disabled automation macros, disabled events and `UpdateLinks=0`; there is no explicit data refresh. External values may remain stale, and relative workbook links can be unresolved in snapshots. Recalculation refuses relative external workbook links because copying changes their base directory. It also conservatively refuses CELL/INFO calls with any arguments, including named/table formulas, because staging changes path identity; quoted formula strings are ignored by this token check. Other path-dependent formula semantics remain unvalidated. Office is not a network or hostile-document sandbox. Formula functions and embedded content have not received a general security/conformance validation.

Recalculation stages under the destination parent directory, keeping final publication on the same volume. A destination parent must already exist and be authorized by the active access policy; no overwrite is supported. Source bytes remain unchanged, and the output retains the source automatic/manual calculation mode in the tested fixtures. Failed or cancelled save/publication results are reported as indeterminate; inspect the requested output path before retrying. Native Excel saves may normalize package XML and unsupported features are not covered by a general preservation guarantee. The M4 authoring tools use the narrower preservation policy described above; they do not imply general native-save preservation.

Persistent-worker commands share the serialized native lane with native render/export tools and the retained render prototype. A failed/busy worker is discarded. A timeout/cancellation has a 90-second request bound followed by bounded recovery, which may extend response time. Recovery terminates only a proven owned Excel process using an opened process handle after PID, executable and creation-time checks, and stops its private worker. Unknown ownership/cleanup quarantines all native work and retains snapshots; direct tools stay available. A worker watchdog handles observed parent exit only after ownership proof. An activation hang before proof cannot safely authorize termination of an unknown Excel process. Fake fault tests model busy/crash/unresponsive/modal-like blocking; real hostile/modal Office fixtures remain M6 work.

## Render, retrieve, and export

| Tool | Selection and result |
| --- | --- |
| `render_pages` | Saved `.docx` or `.pdf`, explicit `pages` array of 1–8 distinct 1-based page numbers. Returns ordered PNG artifact metadata and IDs. Word exports the complete native PDF internally; only the requested pages are rasterized/returned. Direct PDF does not activate Office. |
| `render_range` | Saved `.xlsx`, explicit visible `sheet` and `range`. One native print-layout page including margins, fit to one page. This preserves native table/merge/chart layout within the print area; it is not an exact pixel crop. |
| `get_render_artifact` | One inline PNG by server-local `artifactId`, at most8MB. Reopens the authorized saved source, rehashes it and refuses an earlier revision even when `expectedRevision` is omitted. |
| `export_pdf` | `.docx` all pages, or `.xlsx` explicit visible sheet/range. Publishes a distinct absent `.pdf` in an existing authorized parent directory; returns path, SHA256, byte count and page count without PDF base64. No overwrite. |
| `clear_render_cache` | Removes known cached artifacts and invalidates their IDs. Persisted exported PDFs and authoring checkpoints remain. Separate from `close_native_session`. |

For example, call `render_pages` with `{"path":"D:\\Documents\\Working\\report.docx","pages":[2,1],"maxWidth":1200,"maxHeight":1600}`. Retrieve a returned ID using `get_render_artifact` with `{"artifactId":"<returned-id>"}`. Call `render_range` with `{"path":"D:\\Documents\\Working\\report.xlsx","sheet":"Review","range":"A1:J20"}`. Call `export_pdf` with a distinct `outputPath` and the same Excel selection, or omit sheet/range for Word.

Both image bounds are64–2400 actual PNG pixels; aspect ratio is preserved and the IHDR dimensions are checked. A bounded retry handles Windows display scaling. Each response contains metadata or one PNG; selecting eight pages does not return eight inline images. Original embedded Word image extraction remains `read_word_image`, separate from page rendering.

Excel requests are preflight-limited to absolute row200, column256 and10000 selected cells. Deep selections such as `A99990:B99999` are refused before Office activation: setting PrintArea/FitToPages does not reliably prevent expensive pagination through preceding rows. Hidden sheets are refused. Excel export replaces print titles/manual page breaks only in its disposable snapshot and fits the requested rectangle onto one page; existing margins/orientation remain. A multiple-page result is refused rather than silently dropping pages. There is no all-workbook or arbitrary deep-range export claim.

The process-local render cache holds at most16 jobs and64MB of PDF+PNG bytes, with an absolute monotonic120-second lifetime per job. Exact image queries reuse IDs; other page/size/export selections can reuse a verified PDF for the same source revision and Excel selection without restarting Office. Every request revalidates source SHA256/root/read access. Changed revisions invalidate old IDs; expired/cleared/foreign IDs are refused. Modified cache files are refused/evicted, and a subsequent render can regenerate them. There are no source locks between calls. Cache cleanup removes only known filenames in exclusively created, guarded directories.

Native rendering holds a revision-checked read lease on each immutable saved snapshot through actual native completion, then releases it before cleanup. Native rendering uses saved read-only snapshots in owned Office sessions, the shared native lane and the retained conservative Word/render quarantine lifecycle. Macro/connection/XLM/ActiveX/embedded-object content and all external relationships are refused before activation. Word complex fields and simple fields other than PAGE/NUMPAGES are refused; link updates on open/print and field updates at print are disabled/restored. CELL/INFO path-sensitive formulas and external-workbook/DDE/OLE link parts are refused because staging can change their meaning. Excel may recalculate in memory while opening; a rendered display is not a fresh saved-cache claim. Office is not a network/hostile-document sandbox. Export size is checked after native output completes, not as a disk quota. The native90-second timeout can retain snapshots while ownership/exit remains uncertain. Windows PDF operations are awaited to actual completion before cleanup, with cancellation checked around the WinRT calls; there is no hard PDF-render timeout.

## Development and contributions

See [ROADMAP.md](ROADMAP.md) for sequencing, release gates, and deferred features.

For development use Windows x64, .NET SDK **10.0.402** and **PowerShell 7**. Run `./scripts/build.ps1`, then `./scripts/verify.ps1` (add `-Office` to exercise disposable native tests). Build output is `artifacts/publish/win-x64`; keep all files together. The packaged executable requires neither PowerShell nor an independently installed .NET runtime. Native tools require desktop Excel/Word. Network access is needed only to restore development dependencies.

Run `folira serve` for default local access, or explicitly `folira serve --access local`. Use repeatable `--allow` or compatible `--root` for restricted access, and repeatable `--deny` for exclusions in either mode; deny wins. Restricted mode without allow entries fails closed. Legacy `FOLIRA_ROOTS` remains a restricted fallback unless access mode is explicit. UNC/mapped network drives, device paths, alternate streams, traversal, ambiguous device names, reparse points and offline/recall sources remain refused. Internal previews use guarded user temporary storage; document roots need not be writable for reads. See [policy and installation](docs/ACCESS.md).

Tools return `{success, requestId, data, error}` JSON, with `IsError` on tool failures. Successful document results identify source paths and SHA-256 revisions, with selection locations in `source.location` or revision-scoped item locators. Supply optional `expectedRevision` to reject stale content. Ordinary reads hash before processing and verify again afterward. Optional explicit read sessions reuse the SHA-256 only while the original read-only source handle and ancestor guards remain continuously held; same-handle identity/version is checked on each operation. Source leases deny normal concurrent writes/deletion while held. File metadata alone is never used as cryptographic identity.

Responses are limited to 512 KB of JSON plus one supported inline image up to 8 MB (PNG previews or original PNG/JPEG extraction). Source packages are limited to 128 MB; exported PDFs over 32 MB are refused before rasterization. The retained `read_document` reader keeps its 100-row/2000-cell or main-body paragraph-offset limits. Structured M2 reads use the separate selection/page limits above. Native Excel previews/exports are restricted to the first 200 rows/256 columns and 10000 selected cells because deep-row pagination proved costly in M0. These are preview limits, not a claim of a complete document parser or operating-system sandbox.

M5 preview files use the bounded cache above in exclusive `.folira-<id>` directories under guarded user temporary storage. The retained `render_document` prototype still returns only its first Word page/first-sheet top rectangle inline and deletes its temporary artifacts after response construction; prefer the explicit M5 tools for selection and retrieval. Cleanup deletes only known Folira output filenames. PDF size is checked after Office export, not enforced as a hard on-disk quota while Office runs.

Set `FOLIRA_DISABLE_OFFICE=1` for direct-only behavior. `doctor` checks registration without starting Office; `doctor --test-office` uses disposable synthetic files and exits nonzero on failed probes. Capabilities distinguish registration detection, live tests in the current server process, unavailable/disabled backends and failed activation. Default stderr logs contain request IDs/error codes only; SDK payload logging is disabled, and stdout is reserved for MCP protocol messages during `serve`.

The retained M1 render path uses one serialized lane per server. A 90-second timeout or cancellation after worker startup reports `workMayStillBeRunning: true`, retains its source/artifact leases and refuses another native operation until the original worker exits and pipes drain (and an unconfirmed owned Office process exits). If a native worker exits with unknown cleanup or malformed output, the instance latches the native lane unavailable and retains its leases for its lifetime; worker exit alone cannot prove Office cleanup. Direct reads remain usable. Cancellation before startup stops at that boundary. No blanket Office termination or speculative PID cleanup is performed. Stopping/restarting the server is not proof that Office stopped; its parent-exit/hung-COM hard recovery remains a later hardening gate. The M3 persistent Excel worker uses the separate ownership-safe recovery described above.

Use fresh directories for `folira fixtures <directory> [rows]`, `folira foundation-test <directory>`, `folira reading-test <directory> [--skip-benchmark]`, `folira native-test <directory> [--office]`, `folira writing-test <directory> [--office]`, `folira render-test <directory> [--office]`, `folira selftest <directory> [--office]`, or `folira benchmark <directory> [--office]`; fixture creation refuses existing outputs. `scripts/verify.ps1` runs foundation, M2 reading, M3 lifecycle/native, M4 writing and M5 render/cache/SDK regressions before the existing smoke and benchmark. M2 reading verification measures repeated hashing/read costs unless `--skip-benchmark` is supplied. Symbolic-link fixture checks print explicit PENDING when Windows denies link creation; junction checks still run. Only synthetic saved files have been exercised; see [M1 evidence and limitations](docs/M1-EVIDENCE.md).

Documentation and public fixtures should use general workflows and synthetic or explicitly redistributable data. Do not submit credentials, connection strings, internal documents, or identifying business data in issues, logs, or test fixtures.

Folira is an independent project and is not affiliated with or endorsed by Microsoft, LibreOffice, Google, or MCP client vendors.

## License

Licensed under the [Apache License, Version 2.0](LICENSE). Third-party components and assets retain their own licenses; applicable notices will accompany distributed packages.

## Access and registration update

Preview.4 defaults to local Windows-account access with optional deny rules. `--allow`/`--root` select restricted access; deny always wins. UNC/reparse guards remain. See [access policy and user-scope installation](docs/ACCESS.md). Internal cache placement is independent of document roots.
