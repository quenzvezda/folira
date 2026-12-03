# MCP tool reference

Folira exposes its tools over local stdio. Use `capabilities` to inspect the running server and its available backends. See the [access policy](ACCESS.md) for path authorization.

## Results and limits

Tools return `{success, requestId, data, error}` JSON, with `IsError` on tool failures. Successful document results identify source paths and SHA-256 revisions, with selection locations in `source.location` or revision-scoped item locators. Supply optional `expectedRevision` to reject stale content. Ordinary reads hash before processing and verify again afterward. Optional explicit read sessions reuse the SHA-256 only while the original read-only source handle and ancestor guards remain continuously held; same-handle identity/version is checked on each operation. Source leases deny normal concurrent writes/deletion while held. File metadata alone is never used as cryptographic identity.

Responses are limited to 512 KB of JSON plus one supported inline image up to 8 MB (PNG previews or original PNG/JPEG extraction). The default source file limit is 128,000,000 bytes. Set a per-server limit with [MCP launch arguments](CLIENT-COMPATIBILITY.md#configure-a-local-stdio-client). Exported PDFs over 32 MB are refused before rasterization. The retained `read_document` reader keeps its 100-row/2000-cell or main-body paragraph-offset limits. Structured readers use the selection and pagination limits below. Native Excel previews/exports are restricted to the first 200 rows/256 columns and 10,000 selected cells to bound native pagination work. These are preview limits, not a claim of a complete document parser or operating-system sandbox.

Preview files use the bounded cache described below in exclusive `.folira-<id>` directories under guarded user temporary storage. The retained `render_document` prototype still returns only its first Word page/first-sheet top rectangle inline and deletes its temporary artifacts after response construction; prefer the explicit preview tools for selection and retrieval. Cleanup deletes only known Folira output filenames. PDF size is checked after Office export, not enforced as a hard on-disk quota while Office runs.

Set `FOLIRA_DISABLE_OFFICE=1` for direct-only behavior. `doctor` checks registration without starting Office; `doctor --test-office` uses disposable synthetic files and exits nonzero on failed probes. Capabilities distinguish registration detection, live tests in the current server process, unavailable/disabled backends and failed activation. Default stderr logs contain request IDs/error codes only; SDK payload logging is disabled, and stdout is reserved for MCP protocol messages during `serve`.

The retained render path uses one serialized lane per server. A 90-second timeout or cancellation after worker startup reports `workMayStillBeRunning: true`, retains its source/artifact leases and refuses another native operation until the original worker exits and pipes drain (and an unconfirmed owned Office process exits). If a native worker exits with unknown cleanup or malformed output, the instance latches the native lane unavailable and retains its leases for its lifetime; worker exit alone cannot prove Office cleanup. Direct reads remain usable. Cancellation before startup stops at that boundary. No blanket Office termination or speculative PID cleanup is performed. Stopping/restarting the server is not proof that Office stopped; its parent-exit/hung-COM hard recovery remains a later hardening gate. The persistent Excel worker uses the recovery rules described below.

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

Successful structured reads return `data.source.revision` and `data.result.items`. Follow `data.result.pagination.next` by passing it as `continuation` with the unchanged path and selection. Pages contain at most 200 items. `read_ranges` defaults to a 20000-byte complete items-array budget; `maxPageBytes` accepts1024..220000. Other structured readers retain their 220000-byte budget. Envelope/metadata add bytes, so byte limits are not model token guarantees; `hasMore`, `truncated`, `reason` and offsets expose the boundary. A page never silently shortens a raw cell. One item above the page budget returns `item_limit`; increase the explicit range budget (restart pagination) or select fewer columns/a smaller supported block. Pagination remains inside the original selection, rather than expanding to the whole document. Tokens bind query and SHA-256 revision using a per-server HMAC; altered/foreign tokens and changed sources are refused. Comparisons bind both revisions. Tokens stop working after server restart.

`StoredCell.RawValue` preserves the lexical `<v>` value (a shared-string index when applicable); `Value` provides decoded text/boolean or stored numeric/error/ISO-date content. Inline text has no separate `<v>`. Formula text, type, reference and shared index remain separate from the cached result. Shared-formula followers retain their metadata and are explicitly not expanded. Supported date/time formats expose an additional interpretation while keeping raw values: 1900 and 1904 systems, fractional days, time-only and duration values are distinct; serial 60 in the 1900 system is labeled the fictional 1900-02-29. Locale/conditional/complex formats are left uninterpreted. Stored external/formula results may be stale.

Word locators are revision-scoped main-body XML positions, including table row/cell positions and image relationship metadata. Direct paragraph/style outline properties identify headings; inherited styles, numbering, fields, headers/footers, notes and page layout are not fully interpreted. Unsupported blocks and relevant revision/field/drawing markers are reported. Extracted text is not a complete visual representation.

Folira defaults `read_ranges` to `format: "compact"`. Items retain `selection` and typed `cell` fields; shared sheet/locator prefixes and value/cache semantics are in `data.result.metadata`. Nulls and repeated defaults are omitted with explicit reconstruction rules. `skipBlanks: true` is opt-in and retains zero, false, empty text, errors and formulas without caches. For the legacy cell records use `format: "detailed"`; set `maxPageBytes: 220000` when a larger audit page is required. Repeat the same format, blank policy, pageSize and byte budget on every continuation. Single oversized values return `item_limit`; no raw text is silently shortened.

Date lookup example: `{"path":"D:\\Documents\\Working\\tracker.xlsx","sheets":["Data"],"keyHeader":"Date","key":"2026-11-26","keyType":"date","columns":["Status"]}`. It matches a whole local calendar day using supported 1900/1904 serial interpretations or typed timezone-free ISO date/date-time cells. Date keys must be real Gregorian `yyyy-MM-dd`; fractional times are included. Unformatted numbers, text lookalikes, durations/time-only values, unsupported formats, fictional 1900-02-29 and timezone-bearing ISO cells are excluded. Formula caches may be stale. The default `keyType: "stored"` keeps exact-string matching.

Read sessions are optional: pass the returned `sessionId` with the same source path to subsequent structured reads, then close it. They hold the source read lock, so normal edits/replacement are blocked. Session work is serialized through one gate per server. Expiry/shutdown/cancellation releases locks; a running synchronous read finishes or observes cancellation before its lease is released, so cleanup can occur after the nominal deadline. Reuse avoids hashing only: every call/page still parses the required package XML, and key lookup performs complete count scans. There is no direct-reader document index or promise of a universal speedup. The optional native cache below has a separate lifecycle. Stateless continuations remain available without held sessions.

Parser limits include 100 supported worksheets, 2 million scanned stored cells per worksheet, 32 MB per materialized metadata/Word-body XML part, 64000 characters per cell string/formula, and 4 million selected cell-string characters across ranges. Word tables are limited to 1000 rows/10000 cells with nesting depth 8 and 32 drawing images per paragraph. Package/JSON/image bounds still apply. These are a supported OpenXML subset rather than conformance validation: strict/alternative namespaces, escaped relationship targets and unsupported embedded formats are not general-purpose conversion support. No macros, external relationship fetches or recalculation are performed by these readers.

## Create, edit, and revise

Authoring tools include `create_workbook`, `create_word`, `create_working_copy`, `edit_workbook` and `edit_word`. Inputs are structured JSON, with no raw XML. New outputs must be absent and their existing parent directory must be authorized by the active access policy. All successful outputs include a SHA-256 revision.

- Workbooks support typed cells, scalar formulas, tables, number formats, fonts, fills, borders, alignment, column widths and freeze panes. `plain`, `report` and `compact` presets provide a small baseline; individual styles override supported properties. Formula-bearing outputs require successful native Excel full recalculation. Verified scalar caches are transplanted into the original supported package; changed/shared/array/spill formula structures are refused. External values are not refreshed.
- Word supports `title`, `heading`, `paragraph`, `bullet`, `numbered`, `table` and embedded PNG/JPEG `image` blocks, margins, headers/footers and PAGE fields. Image inputs require an authorized local path and SHA-256 revision. New documents default to one-inch margins and page numbers. Tables fit the section content width; image dimensions must fit its content area. Use the page previews below for selected multipage layout review.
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

Writing requests allow at most 20 requested sheets, 10000 cells and 32 new tables; aggregate workbook text/formula/style strings are limited to one million characters. Excel text/formula limits are 32767/8192 characters. Word allows 1000 blocks, 10000 table cells and 16 images per request; text is bounded to one million characters, images to 8 MB each. Transformation materializes at most 64 MB expanded package content and 16 MB per part; the original source/JSON/root bounds still apply.

## Optional native Excel tools

Ordinary structured reads and diagnostics never start Office. Call native tools only when native in-memory values, display properties or calculation are needed. These tools accept `.xlsx` and at most 200 selected cells per call.

| Tool | Contract |
| --- | --- |
| `read_native_range` | `path`, `sheet`, `range`, optional `appearance` and `expectedRevision`. Returns typed native Value2, formulas and semantics. `appearance=true` adds Excel `.Text`, DisplayFormat number format/fill/font/bold, wrapping, row height/column width, merged area and requested sheet visibility/window view properties. |
| `recalculate_workbook` | Required distinct `outputPath` authorized by the active access policy, plus selected sheet/range. Full native internal formula recalculation on a disposable copy; save/close/verify then publish the explicit output without overwrite. Returns selected fresh values, total formula-error count and at most 200 error locations with explicit truncation. |
| `restructure_workbook` | `path`, `outputPath`, `expectedRevision`, ordered `operations` (1–32), optional `overwrite`. Native Excel applies sheet, row/column and merge operations to a disposable copy, recalculates fully and saves; verified publication follows the targeted-edit rules. Returns the resulting sheet list and formula-error locations with an `introduced` flag. |
| `close_native_session` | Close cached source snapshots and the Folira-owned Excel application. Independent of direct read sessions. |

The private Excel worker caches at most two immutable source snapshots, plus one empty controller workbook that establishes manual calculation before source open. Each request hashes the current source under a read lease, invalidates a changed revision and reuses only a matching snapshot. Source locks are released after each call. LRU eviction closes old snapshots; explicit close, normal server shutdown or 30 seconds idle after completed work closes owned Excel. Limits are per server instance. Snapshot files have unique workbook names and live in guarded `.folira-<id>` directories. Their retention consumes disk as well as memory; normal cleanup removes only known filenames.

Native reads default to compact output. `data.native.items` retains values/types/formulas and selected display properties, while `data.native.schema` carries shared semantics/color encoding and per-column widths/per-row heights. `format: "detailed"` restores full per-cell fields. Native reads support optional `skipBlanks`, `pageSize` (default 200), `maxPageBytes` (default 20000, range 1024–220000) and `continuation`; follow `data.native.pagination.next` with all options unchanged. Limits apply to the returned items array, not the entire envelope. The original selection remains limited to 200 cells. Continuations reuse the initial observation and recheck file access and SHA256 without calling Excel again. Each server caches at most four paged observations. They expire after 120 seconds and are swept on the next cache access. Availability is independent of Excel idle or explicit close. Start a fresh query if the observation expired or was evicted. Native timing and Office identity describe the original read.

Use `numberFormatHints: true` to get the base Excel number format and supported date/time interpretations on numeric cells during a plain native read. The original numeric value remains available. Hints follow the workbook's 1900 or 1904 date system, and their date/time interpretation follows the direct reader's supported subset. Conditional display formatting still requires `appearance`.

Native values are in-memory results, not claims about the original XML cache. Excel may calculate during opening even under a manual policy. Only a completed explicit working-copy calculation claims fresh internal formula results; direct `read_ranges` continues to expose original raw/stored caches. Display text includes locale and width effects such as `####`; DisplayFormat is the observed application state. Fill/font colors are raw Office OLE_COLOR integers, with red in the low byte (BGR integer layout), not HTML RGB integers. Sheet view activation occurs only inside the private application; hidden sheets that cannot be activated return a native failure.

Macro-enabled/VBA/XLM macro-sheet packages, connections and query tables are refused before activation. Native opens use force-disabled automation macros, disabled events and `UpdateLinks=0`; there is no explicit data refresh. External values may remain stale, and relative workbook links can be unresolved in snapshots. Recalculation refuses relative external workbook links because copying changes their base directory. It also conservatively refuses CELL/INFO calls with any arguments, including named/table formulas, because staging changes path identity; quoted formula strings are ignored by this token check. Other path-dependent formula semantics remain unvalidated. Office is not a network or hostile-document sandbox. Formula functions and embedded content have not received a general security/conformance validation.

Recalculation stages under the destination parent directory, keeping final publication on the same volume. A destination parent must already exist and be authorized by the active access policy; no overwrite is supported. Source bytes remain unchanged, and the output retains the source automatic/manual calculation mode in the tested fixtures. Failed or cancelled save/publication results are reported as indeterminate; inspect the requested output path before retrying. Native Excel saves may normalize package XML and unsupported features are not covered by a general preservation guarantee. The authoring tools use the narrower preservation policy described above; they do not imply general native-save preservation.

Each `restructure_workbook` operation has a `type` and only the fields that type uses: `addSheet` (`name`, optional `before` or `after`), `renameSheet` (`sheet`, new `name`), `deleteSheet` (`sheet`), `moveSheet` (`sheet`, exactly one of `before`/`after`), `insertRows`/`deleteRows` (`sheet`, 1-based `row`, `count` 1–10,000, default 1), `insertColumns`/`deleteColumns` (`sheet`, 1-based `column` where 1 is A, `count` 1–1,000) and `mergeCells`/`unmergeCells` (`sheet`, `range` such as `A6:C6`, at most 20,000 cells). Operations run in order, so later operations use names produced by earlier ones. Field shapes, sheet names and the sequence are checked against the package before Office starts; unused fields are refused rather than ignored. Excel itself adjusts formula references, defined names, tables, conditional formats, validation and chart references. A merge that would discard values outside its top-left cell is refused, as is any operation Excel rejects (for example a table, array formula or PivotTable in the way, or data pushed off the sheet edge); the copy is then discarded unsaved and nothing is published.

Restructuring uses the publication rules of `edit_workbook`: `expectedRevision` and an explicit `outputPath` are required, a distinct output is the default, and revising the same path requires `overwrite=true` and retains a checkpoint. Before activation it applies the refusals of both recalculation and rendering (macros/XLM, connections/query tables, external link parts and external relationships, embedded objects/ActiveX, CELL/INFO formulas) and refuses workbook-structure protection and protected target worksheets; protection is never removed. The copy is fully recalculated before and after the operations. `formulaErrorCount` counts formula errors after the operations, and `formulaErrors` lists at most 200 locations, introduced errors first. `introduced` compares each error cell, followed back through the row, column and sheet operations, with the recalculated unmodified copy: a `#REF!` from a deleted row is introduced, while an existing `#DIV/0!` that only moved is not. Above 10,000 error areas or 1,000,000 error cells the classification is reported as unavailable and `introduced` is null. Formula text in this list is capped at 1,024 characters with `formulaTruncated: true`.

The restructured output is saved by Excel, so its package XML may be normalized and no general preservation guarantee applies; the result states this in `preservation`. In local tests `edit_workbook` refused an Excel-saved output (`unsupported_edit`) because Excel writes workbook elements outside the targeted-edit subset. Apply targeted value edits before restructuring, or continue with native tools.

Persistent-worker commands share the serialized native lane with native render/export tools and the retained render prototype. A failed/busy worker is discarded. A timeout/cancellation has a 90-second request bound followed by bounded recovery, which may extend response time. Recovery terminates only a proven owned Excel process using an opened process handle after PID, executable and creation-time checks, and stops its private worker. Unknown ownership/cleanup quarantines all native work and retains snapshots; direct tools stay available. A worker watchdog handles observed parent exit only after ownership proof. An activation hang before proof cannot safely authorize termination of an unknown Excel process. Fake fault tests model busy/crash/unresponsive/modal-like blocking; real blocking Office dialogs remain unverified.

## Render, retrieve, and export

| Tool | Selection and result |
| --- | --- |
| `render_pages` | Saved `.docx` or `.pdf`, explicit `pages` array of 1–8 distinct 1-based page numbers. Returns ordered PNG artifact metadata and IDs. Word exports the complete native PDF internally; only the requested pages are rasterized/returned. Direct PDF does not activate Office. |
| `render_range` | Saved `.xlsx`, explicit visible `sheet` and `range`. One native print-layout page including margins, fit to one page. This preserves native table/merge/chart layout within the print area; it is not an exact pixel crop. |
| `get_render_artifact` | One inline PNG by server-local `artifactId`, at most 8MB. Reopens the authorized saved source, rehashes it and refuses an earlier revision even when `expectedRevision` is omitted. |
| `export_pdf` | `.docx` all pages, or `.xlsx` explicit visible sheet/range. Publishes a distinct absent `.pdf` in an existing authorized parent directory; returns path, SHA256, byte count and page count without PDF base64. No overwrite. |
| `clear_render_cache` | Removes known cached artifacts and invalidates their IDs. Persisted exported PDFs and authoring checkpoints remain. Separate from `close_native_session`. |

For example, call `render_pages` with `{"path":"D:\\Documents\\Working\\report.docx","pages":[2,1],"maxWidth":1200,"maxHeight":1600}`. Retrieve a returned ID using `get_render_artifact` with `{"artifactId":"<returned-id>"}`. Call `render_range` with `{"path":"D:\\Documents\\Working\\report.xlsx","sheet":"Review","range":"A1:J20"}`. Call `export_pdf` with a distinct `outputPath` and the same Excel selection, or omit sheet/range for Word.

Both image bounds are 64–2400 actual PNG pixels; aspect ratio is preserved and the IHDR dimensions are checked. A bounded retry handles Windows display scaling. Each response contains metadata or one PNG; selecting eight pages does not return eight inline images. Original embedded Word image extraction remains `read_word_image`, separate from page rendering.

Excel requests are preflight-limited to absolute row200, column256 and10,000 selected cells. Deep selections such as `A99990:B99999` are refused before Office activation: setting PrintArea/FitToPages does not reliably prevent expensive pagination through preceding rows. Hidden sheets are refused. Excel export replaces print titles/manual page breaks only in its disposable snapshot and fits the requested rectangle onto one page; existing margins/orientation remain. A multiple-page result is refused rather than silently dropping pages. There is no all-workbook or arbitrary deep-range export claim.

The process-local render cache holds at most 16 jobs and 64 MB of PDF+PNG bytes, with an absolute monotonic 120-second lifetime per job. Exact image queries reuse IDs; other page/size/export selections can reuse a verified PDF for the same source revision and Excel selection without restarting Office. Every request revalidates source SHA256/root/read access. Changed revisions invalidate old IDs; expired/cleared/foreign IDs are refused. Modified cache files are refused/evicted, and a subsequent render can regenerate them. There are no source locks between calls. Cache cleanup removes only known filenames in exclusively created, guarded directories.

Native rendering holds a revision-checked read lease on each immutable saved snapshot through actual native completion, then releases it before cleanup. Native rendering uses saved read-only snapshots in owned Office sessions, the shared native lane and the retained conservative Word/render quarantine lifecycle. Macro/connection/XLM/ActiveX/embedded-object content and all external relationships are refused before activation. Word complex fields and simple fields other than PAGE/NUMPAGES are refused; link updates on open/print and field updates at print are disabled/restored. CELL/INFO path-sensitive formulas and external-workbook/DDE/OLE link parts are refused because staging can change their meaning. Excel may recalculate in memory while opening; a rendered display is not a fresh saved-cache claim. Office is not a network/hostile-document sandbox. Export size is checked after native output completes, not as a disk quota. The native 90-second timeout can retain snapshots while ownership/exit remains uncertain. Windows PDF operations are awaited to actual completion before cleanup, with cancellation checked around the WinRT calls; there is no hard PDF-render timeout.
