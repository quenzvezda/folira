# Folira MCP roadmap

This roadmap defines the intended first release and the evidence required to ship it. It is not a list of implemented features or a date commitment.

**Current state** · The engine and portable ZIP are at unsigned preview.15. The desktop companion and Inno Setup installer are in development. See [validation and release status](docs/VALIDATION.md) for recorded results and open checks.

**Update 2026-12-04** · Since preview.6 the engine gained: checkpoint list/restore/delete tools; tolerant matching and AND filters in `find_rows`; header-free `search_values`; workbook structure details in `inspect_workbook`; derived shared-formula followers and edits beside shared groups; threaded comments in `read_comments`; native `restructure_workbook`; `render_range` and `export_pdf` selections anywhere on the sheet; 5,000-cell `read_native_range`; editing of workbooks and documents saved by Excel or Word under a preservation rule; `append_rows` and `replace_values`; data validations, conditional formats and hyperlinks in workbook inputs; Word block insertion and deletion, inline runs, table-cell edits, `replace_word_text` and `fill_word_template`; Word text search, outline, headers, notes, comments and a tracked-change view; Word web hyperlinks in previews and exports; local issue reports; local paths up to 32,000 characters; and a direct-only CI workflow. The 2026-12-04 cleanup removed the M0 `read_document` and `render_document` prototypes (the direct baseline benchmark now times `read_ranges`, so it is no longer the M0 measurement method), added MCP tool annotations, shorter tool descriptions and coarse progress notifications for native work, and moved the verification commands into the separate, undistributed `folira-verify.exe`. Locally validated on 2026-12-04 (Windows 11 x64 build 26200, .NET SDK 10.0.402): Release build, format check, the direct-only `scripts/verify.ps1` run with Office disabled, packaging and package verification. The `-Office` native checks and `doctor --test-office` also passed on that host with Office 16 (see [validation](docs/VALIDATION.md)), and the direct-only GitHub CI workflow ran green on the branch. Not yet validated for this work: product-client sessions with the new tools and a clean host.

**Update 2026-12-15** · The lean-tool-surface redesign (unreleased, breaking) shrinks responses and the tool list. Success results are `{"success":true,"data":...}` without request IDs or repeated static prose (now in the [tool reference](docs/TOOLS.md) and the server instructions); `read` and `find_rows` default to the compact `table` format; read sessions, `close_native_session` and `clear_render_cache` are gone. The per-format read tools are merged, without aliases: `inspect` (was `inspect_workbook` and `read_word_outline`), `read` (was `read_ranges`, `read_comments`, `read_word` and `read_word_parts`), `search` (was `search_values` and `find_word_text`) and `compare` (was `compare_ranges` and `compare_word`), leaving 28 tools. Each merged tool refuses an argument of the other file type instead of ignoring it, and a range may omit its sheet in a one-sheet workbook. `serve --toolsets` limits a server to any subset of the `read`, `write`, `native`, `render` and `support` sets. The read tools also read `.csv` and `.tsv` files as one text-only sheet named `csv` (no value inference, RFC 4180 quoting, detected or overridden delimiter and encoding); write, native and render tools still refuse them. Paged reads other than workbook ranges now stop at a soft 40,000 bytes per page.

**Update 2026-12-17** · The same redesign adds macro-enabled and legacy formats to the read tools. `.xlsm` and `.docm` are read directly without Office; macros are never read or run, and `inspect` reports that the file has them. `.xls`, `.xlsb` and `.doc` are read through a Folira-owned Excel or Word that converts a private copy to an internal `.xlsx`/`.docx` snapshot (signature and encryption checks first, macros disabled, no link updates, password prompts or repair, stored formula results kept); the reported revision stays the original file's SHA-256, snapshots are cached (4, 10 minutes) so paging does not restart Office, and `export_word_markdown` accepts `.docm` and `.doc` too. Without Office these three formats return `backend_unavailable` with the manual save-as hint. The server still lists 28 tools; tool definitions total 33,142 characters with every set and 7,923 with `--toolsets read`, and the server instructions 1,970. Still open: writing, native use and rendering of legacy or macro-enabled files (they keep `unsupported_format`); validation of `.doc` conversion against real documents with complex layouts; an occasional Excel exit that takes about 60 seconds after `Quit` and holds the native lane meanwhile; and `native-test --office`, which has not passed completely on this host on either the old or the new code, failing at varying steps. See the [tool reference](docs/TOOLS.md#macro-enabled-and-legacy-files).

**Update 2026-12-18** · A file above `--max-source-bytes` no longer needs a configuration change: the server asks the user through MCP elicitation (file, size, limit, tool and risk) and proceeds only on the user's confirmation, remembered per file identity while the server runs. There is no tool argument that approves a file, a decline tells the agent not to retry, and a client that cannot ask keeps the `source_limit` refusal. Hard ceilings stay: 4 GB for direct reads, 1 GB for tools that copy or load the file. CSV/TSV files are scanned once per revision with a sparse record index, so later reads skip the scan and a range read seeks to its first row; the limits rise to 100,000,000 records and 2,000,000,000 fields, and CSV rows may pass 1,048,576. The server instructions mention the confirmation (1,992 characters with every set), and `capabilities` drops the cache lifetimes and the page maxima the tool schemas already state, to stay under 2,000 characters. See [large files](docs/ACCESS.md#large-files) and [CSV and TSV files](docs/TOOLS.md#csv-and-tsv-files).

**Update 2026-12-18** · HTML is read as a document without Office (M9). The read tools decide by the first bytes, not the extension, for `.xls`, `.xlsb`, `.doc`, `.htm` and `.html`: binary Office files still go through the Office conversion, an `.xlsx`/`.docx` package under a legacy name is read directly (`data.source.contentFormat` `xlsx`/`docx`), and HTML, such as a web application's report saved as `.xls` or `.doc`, is converted by a hand-written, bounded, streaming parser into an internal `.docx` snapshot in the same cache (`contentFormat` `html`), so `inspect`, `read`, `search`, `compare`, `read_word_image` and `export_word_markdown` work as for Word and `FOLIRA_DISABLE_OFFICE=1` does not matter. Headings, paragraphs, lists with literal markers, bold/italic/underline/strike/super/subscript runs, absolute hyperlinks, tables with spans and nesting, and base64 `data:` images are mapped; nothing referenced is fetched or opened. Workbook-only arguments and `find_rows` explain that the file is read as a document; write, native and render tools keep `unsupported_format`. A 39.7 MB synthetic export converts in about 2–3 s into a 27.7 MB snapshot body, within the readers' 32 MB part limit; larger bodies are refused with `unsupported_structure`. Still open: HTML as a sheet for `find_rows`, CSS formatting, MHT and XML Spreadsheet 2003. See [HTML files](docs/TOOLS.md#html-files-and-web-exports-saved-as-xls-or-doc).

**Update 2026-12-18** · `main` now holds the lean-tool-surface redesign. Word `read` gets the lean default as well: `format: "table"` (default) omits empty `images`/`unsupported` lists and returns a table block as rows of cell text, with an object only for a merged cell or a cell that is not one plain paragraph (several paragraphs, a heading or styled paragraph, an image, a nested table in the same shape); row, cell and cell-paragraph locators are derived by one rule (`<table locator>/row/r/cell/c[/block/k]`) and are the ones `edit_word` and `replace_word_text` accept. `format: "detailed"` keeps the earlier structure, `compact` stays workbook-only. A 50 x 13 table of short text shrinks from 139,864 to 3,457 bytes, a prose document by 17%. Pages now split a main-body table block between whole rows when it does not fit `maxPageBytes` (parts carry `firstRow` and `rowCount`, the continuation resumes at the next row), so a 3,000-byte page no longer returns one 67 KB table block and a table block above 220,000 bytes no longer fails with `item_limit`; a single row or paragraph above the budget is still sent whole. `compare` drops the empty lists from its Word blocks. See [Word read formats](docs/TOOLS.md#word-read-formats).

**Update 2026-12-22** · The tables of an HTML file are readable as sheets as well. Reports that web applications export as `.xls` are usually one long HTML table, and as a document they could not be read by range or by key. The outermost tables that are not layout wrappers are now sheets `table1`, `table2`, ... for `read` ranges, `find_rows`, `search` with sheets and `compare` with ranges; `inspect` lists them in `data.source.tables`. Cells stay text as shown, `colspan`/`rowspan` are merged areas, and nested tables are text of their cell. The document view is unchanged. See [tables as sheets](docs/TOOLS.md#tables-of-an-html-file-as-sheets).

**Update 2026-12-23** · Three gaps found while reading a real specification document are closed. List and heading numbers are counted from `numbering.xml` without Office and appear in `read` (`list`), `inspect` (`label`) and `export_word_markdown`; the counting rules were checked against the labels Word reports. Strikethrough and highlight colours are kept in the Markdown export, counted in its summary and reported by `includeRuns`. Word comments carry `parentId` and `resolved`. See [list and heading numbers](docs/TOOLS.md#list-and-heading-numbers).

**Update 2026-12-23** · Pictures in workbooks are readable. A picture placed in a cell, which is stored as `#VALUE!`, is shown as an image by `read` and `find_rows`; `inspect` counts and lists pictures in cells and floating ones, and the new `read_workbook_image` returns the original PNG or JPEG. `render_range` and `export_pdf` accept workbooks that link to other workbooks: the private snapshot is detached from every link target and shows the last saved values. See [images in workbooks](docs/TOOLS.md#images-in-workbooks).

**Update 2026-12-23** · Two reads that could mislead are closed. Fill colours and hidden rows are part of `read`, `search`, `inspect` and `find_rows`, and `find_rows` can select by them (`fillColor`, `visibleOnly`, `key: null`); theme tints give exactly the colour Excel reports. A Word document whose text is an embedded HTML page or Word document (`altChunk`), as web applications export letters, is read, searched, outlined and exported like ordinary blocks. See [fills and hidden rows](docs/TOOLS.md#fills-and-hidden-rows) and [imported content](docs/TOOLS.md#imported-content-in-word-documents).

**Update 2026-12-23** · Folira shows what changed between two versions of a workbook. `compare` with `mode: "rows"` pairs rows by a key column or, since real trackers often have none, by their contents, and reports new, removed and changed rows with values, fills and hidden state. The optional history keeps a small encrypted trace of each version read, so `workbook_changes` can compare a file with the version it replaced; it is off until the user turns it on, and expires by itself. `read_native_range` returns colours as RGB hex. See [changes between workbook versions](docs/TOOLS.md#changes-between-workbook-versions).

**Update 2026-12-23** · An evaluation with new agents found Folira behind plain scripts: a one-cell edit refused because of a link to another workbook, no way to summarize a table, and a struck word found only by reading a whole document. All three are closed: edits carry workbook links, `summarize` counts, sums and groups, `filters` compare numbers and dates, and `inspect` locates struck text. Rows and dates are written shorter, a wrong header is answered with the right ones, and `workbook_changes` is listed only while the history is on. The questions are now a fixed check with token budgets. See [agent evaluation](docs/AGENT-EVAL.md).

## Product direction

Provide local document tools that agents can call without generating one-off scripts for routine Office work. Prioritize reliable results, explicit document semantics, bounded resource use, and reviewable changes.

The first release covers Excel and Word: reading, searching, selected comparisons, creation with consistent basic styling, targeted editing, Excel recalculation, and rendering. Read/render-only previews may ship earlier, but they do not satisfy the first-release goal.

## Agreed design boundaries

- C#/.NET is the primary stack; MCP stdio is the initial transport.
- Windows and saved local files are the initial environment.
- Excel and Word are first; PowerPoint follows later.
- Direct file processing and native Office COM are complementary backends.
- Office operations run in isolated workers with STA dispatch and explicit lifecycle ownership.
- Source files are read-only by default. An edit workflow starts with a working copy and continues revising that copy.
- Creation from scratch includes a bounded set of document blocks and style presets, not arbitrary professional layout generation.
- Custom agent skills are optional. The MCP tools must be usable independently.
- Macros, automatic external-link updates, and external data refresh are excluded initially.
- Product documentation is in English. Business examples use synthetic data and do not introduce domain-specific behavior into the engine.

## M0 - Technical prototype and baseline (complete)

Prove the risky integrations before building the full tool surface.

Work:

- Select the supported .NET LTS target and pin the development toolchain.
- Establish a minimal C# MCP stdio handshake and tool call.
- Prototype direct `.xlsx`/`.docx` reading, streaming where useful.
- Exercise Excel/Word COM on an STA worker using disposable files.
- Prove Word PDF export, PDF-to-image rendering, and Excel range-image capture.
- Evaluate libraries for correctness, licensing, redistribution, and deployment requirements.
- Define reproducible synthetic fixtures, including a large workbook representative of repeated lookup workloads.
- Measure initial open, repeated reads, render time, idle memory, peak memory, and cleanup.
- Publish a self-contained experimental binary and exercise it without a separately installed .NET runtime.

Acceptance:

- A client can invoke one document read and retrieve one rendered artifact.
- COM registration and actual activation tests produce distinct results.
- Direct-only startup and capability reporting passed with Office disabled in the prototype. See [validation status](docs/VALIDATION.md) for host coverage.
- Baseline measurements and library decisions are recorded with machine and fixture details.
- Performance targets are chosen from the baseline; no unmeasured speed or memory promises.

## M1 - Server foundation and diagnostics (complete locally)

Work:

- Implement `serve`, `doctor`, and an explicit live Office test mode.
- Define validated tool inputs, structured result/error envelopes, source locations, and revision identifiers.
- Implement configured file-access roots, temporary artifacts, output limits, and stderr logging.
- Add capability reporting with states for detected, tested, unavailable, and failed backends.
- Define worker request IDs, timeouts, cancellation boundaries, and process ownership.

Acceptance:

- MCP stdout contains protocol messages only.
- Invalid paths, out-of-root requests, missing files, and missing backends return actionable errors.
- Diagnostics do not start Office merely to check registration.
- Live tests use disposable files and do not alter user documents or terminate user Office sessions.
- Timeout responses distinguish stopped work from operations that may still be running.

## M2 - Reading, search, and selected comparison (complete locally)

Locally validated 2026-11-28 with synthetic fixtures and official SDK protocol calls. This is the reading preview milestone, with explicit supported-subset limits. Native sessions/calculation, editing/creation, general rendering and product-client/clean-host validation remain M3–M6.

Work:

- Inspect workbook sheets and used areas; read multiple bounded ranges per call.
- Find rows by key and selected columns, with explicit or detected header locations and ambiguity reporting.
- Expose stored values and formulas, labeling cached formula results accurately.
- Read Excel legacy notes and, since 2026-12-03, threaded comment conversations; unreadable comment parts are reported as unsupported.
- Read Word headings, paragraphs, tables, and supported embedded images with stable locators.
- Compare selected workbook ranges and Word content, distinguishing content differences from rendering differences.
- Add pagination, truncation metadata, and document-change detection.

Acceptance:

- A synthetic test-tracking workflow can find the same key across sheets with different header positions.
- Large output remains bounded and can be continued without silent truncation or mixed document revisions.
- Date interpretation respects workbook date systems; raw values remain recoverable.
- Unsupported structures are reported. Extracted text is not described as a complete visual representation.
- Repeated file hashing is avoided when a validated revision fingerprint can be reused; metadata checks are not described as cryptographic identity.

## M3 - Native Office sessions and calculation (complete locally)

Locally validated 2026-11-28 on synthetic fixtures. Excel native reads use bounded immutable snapshots with fresh source revision validation, explicit working-copy calculation and ownership-safe recovery. Existing Word/render lifecycle stays at the disclosed M1 conservative policy. Real modal/adverse-document and product/clean-host matrices remain M6 gates.

Work:

- Implement bounded workbook reuse, eviction, idle shutdown, and revision invalidation.
- Serialize work within each Office worker and prevent overlapping use of a timed-out operation.
- Recalculate an Excel working copy and report formula errors with cell locations.
- Expose requested displayed text, effective formatting, merged areas, and relevant sheet view properties.
- Keep native display inspection optional so ordinary reads do not unnecessarily start Office.
- Handle Office busy states, modal dialogs, worker failure, and ownership-safe recovery.

Acceptance:

- Cached reads cannot silently serve a replaced source file.
- Raw values, cached results, displayed text, and newly calculated values are distinguishable.
- Macro and external-link defaults are verified where practical; stale external values are disclosed.
- Recovery touches only owned processes and prevents reuse of a failed worker.
- Idle cleanup and bounded open workbooks pass repeated-operation measurements.

## M4 - Create, edit, and revise working copies (complete locally)

Locally validated 2026-11-29 with synthetic structured authoring, official SDK calls, stale-revision/checkpoint/failure tests and a small native Excel/Word creation smoke. The scope was first an explicit simple OpenXML subset. Since 2026-12-03, workbooks and documents saved by Excel or Word are editable under a preservation rule that carries untargeted content unchanged and still refuses active, external or structurally risky content ([tool reference](docs/TOOLS.md#create-edit-and-revise)); their native round trips belong to the `-Office` checks tracked in [validation status](docs/VALIDATION.md). Formula-bearing workbooks require native recalculation with verified scalar cache transplantation. Same-copy revision retains the previous file and has a documented recoverable path gap, without an atomic CAS/crash-durability claim. Full visual review and actual product-client/clean-host matrices remain M5/M6.


Work:

- Create Excel workbooks with data, formulas, tables, number formats, fonts, fills, borders, alignment, column widths, and freeze panes.
- Create Word documents with titles, headings, paragraphs, lists, tables, images, margins, headers/footers, and page numbering.
- Provide a small documented set of style presets and a path for reusable templates.
- Support targeted edits with revision preconditions and explicit output/overwrite behavior.
- Provide a working-copy operation, preserving source identity and returning the output path.
- Select edit backends according to feature preservation; reject unsafe or unsupported transformations.
- Define checkpoint/recovery behavior for failed or partial writes.

Acceptance:

- A client can create a styled workbook and Word report from structured inputs.
- A source-copy-edit-review-revise workflow continues on the same working copy.
- Source files remain unchanged under default behavior.
- External changes to the working copy are detected before applying stale edits.
- Formula changes are recalculated where required; document features outside the validated edit scope are preserved or the operation is refused.
- Save failures do not falsely report success; partial outcomes include recovery information.

## M5 - Render and review (complete locally)

Locally validated 2026-11-29 with explicit Word/PDF page selection, native nonoverwrite PDF export, bounded PNG retrieval and revision-aware cache reuse/invalidation. Excel uses the exact requested visible worksheet and selected print area, including native charts/merges. The first version accepted only top-of-sheet areas because exporting deep selections was very slow (the M0 pagination hang). Since 2026-12-03, any rectangle of up to 10,000 cells is accepted; selections starting below row 200 are rendered from a disposable snapshot with the rows above cleared, as described in the [tool reference](docs/TOOLS.md#render-retrieve-and-export). Native checks of that isolation are tracked in [validation status](docs/VALIDATION.md). This experimental milestone does not claim arbitrary-range/exact-crop fidelity or production lifecycle hardening. M4 preset families and a deliberate clipping→same-copy revision fixture receive visual review.

Work:

- Export Word and Excel to PDF using native applications.
- Render selected Word/PDF pages and Excel ranges as images.
- Support bounded image dimensions, page/range selection, artifact retrieval, and revision-aware render caching.
- Validate rendered output against fixtures with tables, long text, merged cells, charts, and multipage layouts.
- Distinguish extracting an embedded image from rendering its containing page.

Acceptance:

- An agent can retrieve the requested preview without receiving an entire document unnecessarily.
- Preview metadata identifies the file revision, target, rendering method, and dimensions.
- An edit invalidates earlier previews; output is not silently reused after changes.
- Agent review can detect and revise deliberately introduced clipping or layout problems in representative fixtures.
- Creation/style presets from M4 receive visual review before being declared ready.

## M6 - Hardening, distribution, and first release

Work:

- Test the complete first-release workflow against the named [client compatibility matrix](docs/CLIENT-COMPATIBILITY.md): Claude Desktop/Code, Codex desktop/CLI, applicable ChatGPT desktop modes, Gemini CLI, and Google Antigravity. Verify each surface and transport independently; record unavailable clients as not tested or blocked.
- Exercise two independent stdio instances and document per-instance resource limits.
- Test locked, corrupt, protected, unsupported, large, and externally modified files.
- Test Office absent, registration present but activation failing, busy applications, crashes, timeouts, and parent-process exit.
- Publish versioned self-contained Windows ZIP packages with checksums, license notices, and dependency inventory.
- Document install, capability checks, client configuration, upgrade, uninstall, diagnostics, and known limitations.
- Evaluate signing and build provenance; disclose the signing status of release artifacts.
- Add build/test/contribution instructions and document the validated compatibility matrix.

Acceptance:

- Users can install a release without Git, Python, Node.js, or the .NET SDK.
- Validate missing-Office behavior with Office disabled. A separate Office-free host check was waived for the preview. See [validation status](docs/VALIDATION.md).
- Missing Office reduces capabilities without misrepresenting native functionality.
- Working-copy creation, reads, search, comparison, edits, recalculation, rendering, and revision all pass end-to-end checks.
- Repeated operations show no sustained unbounded memory growth, and idle/exit cleanup leaves no owned Office processes behind in tested scenarios.
- Results are compared with M0 using the same fixtures and measurement method.
- Public examples contain no internal business data or credentials.

## M7 - Optional desktop setup and diagnostics

The Windows desktop companion is in development. The portable engine remains the standalone MCP and CLI entry point.

- Keep `folira.exe` as the independent MCP stdio/CLI host and reuse the same engine in portable and installed distributions.
- Add an optional `Folira.Desktop.exe` companion for version/install location, backend registration, explicit COM activation tests, access policy, client registration and sanitized diagnostics export.
- Initial client selection: Claude Code (including its local desktop Code surface), Codex and Google Antigravity. Let users select one or several clients; detect installed clients and allow explicit executable/config locations. Verify each client surface and supported configuration scope independently; current support is not implied by this planned selection.
- Clearly distinguish Office registration detected from successful activation; activate Office only for an explicit live test or document operation.
- GUI closes independently of MCP client sessions; no required tray, autostart, Windows service, HTTP listener or shared daemon.
- Installation health is available independently. Live per-session worker/cache status requires a deliberately designed local communication channel and ownership checks; standalone doctor is not evidence about another process.

Acceptance: GUI/CLI diagnostics agree for the same tested scope, no unintended Office startup, no GUI requirement for MCP operation, other MCP entries preserved and per-session stdio lifecycle explained.

## M8 - Installer, upgrade and uninstall pilot

The Inno Setup installer is in development; `scripts/build-installer.ps1` builds it locally, and CI builds it from the verified build and publishes it with each release. The pilot below is pending beyond the per-user pilot recorded in [validation status](docs/VALIDATION.md). It installs per user without administrator rights by default, or for all users, keeps each version in its own folder so an upgrade never replaces a running engine, and uses the same engine files as the portable ZIP ([Windows installer](docs/INSTALL.md#windows-installer)).

- Install/uninstall entry visible in Windows Settings > Apps > Installed apps (Add/Remove Programs), appropriate shortcuts and a clear installed version/location.
- Offer optional registration targets for Claude Code, Codex and Google Antigravity, selectable individually or together; installing the engine without client registration remains possible. Never install an agent application or change an unselected client implicitly.
- User-scope MCP registration is the default for supported clients; project scope remains explicit. Discover supported client executables, allow an explicit path and provide actionable feedback when absent. Handle execution from inside an agent session before changing settings; registration from an ordinary terminal must be documented.
- Upgrade/repair/rollback should preserve access policy and unrelated client registrations. Disconnect or safely defer while owned work is active; never terminate all Office processes.
- Uninstall removes only installation-owned files, shortcuts and still-owned registrations. If a Folira entry was modified/repointed by the user, preserve it and explain manual cleanup. Preserve documents, exported PDFs, checkpoints, recovery artifacts and all unrelated MCP settings. Offer separately reviewed removal of optional app preferences/logs.
- Track installation-owned Folira registration separately for each selected client. Show per-client install/update/remove results; a failure in one target must not silently remove another target's valid registration. Detect missing clients, explain unsupported scopes and permit retry or skipping that target. Preserve unrelated entries and revalidate client/version-specific configuration adapters before advertising support.
- Portable and installed copies can coexist without silently hijacking each other's registration. Signing/provenance and publisher verification remain explicit distribution decisions.

Required pilot sequence: inspect current state/back up affected settings; install; check Windows app entry and GUI/doctor; register and use MCP from a new ordinary project/Code desktop session; upgrade/repair; uninstall through Windows Apps; verify owned app/registration removal plus unchanged documents/checkpoints/unrelated MCP settings; reinstall and repeat a small read/edit/render smoke. Repeat registration/use/removal checks separately for Claude Code, Codex and Antigravity, including a multi-client installation and a missing/unselected-client case. Keep version/hash and before/after evidence. A failed/cancelled install/update must leave a recoverable state.

## M9 - HTML-based Word exports and targeted text search (done 2026-12-18)

In a reported field test, `read_word` and `read_document` returned `invalid_input` for an HTML export saved with a `.doc` extension. Static HTML inspection and a Word-converted `.docx` copy agreed on the sampled table contents. The copy provided row and cell locators, but scanning its 49 blocks returned about 160 KB of block data. Layout parity was outside the comparison, and the source hash was unchanged.

Status 2026-12-17: Word text search with continuation (`search`) and binary `.doc` reading through an Office-converted copy are done. An HTML export saved as `.doc` is now refused with `unsupported_format` saying that it is HTML and that Folira does not open it in Office; the direct HTML parser below is still planned.

Status 2026-12-18: done. The format is detected from the content; HTML saved as `.doc`, `.xls`, `.htm` or `.html` is read directly by a bounded static parser into a cached internal `.docx` snapshot, without Word or Office, and searched with row and cell locators for table hits (`html-test`). Still open beyond this milestone: CSS formatting, MHT and XML Spreadsheet 2003. HTML tables as sheets (`find_rows`) followed on 2026-12-22.

Work:

- Detect the document format from file contents. Read paragraphs and tables in HTML-based `.doc` exports directly with a bounded static parser. Keep this scope read-only and keep legacy binary `.doc` in deferred scope.
- Distinguish unsupported or unrecognized formats from invalid tool parameters. Include the detected format when known and identify the expected range for invalid parameters, including the one-based `startBlock`.
- Add bounded text search for `.docx` and supported HTML-based `.doc` exports. Return matching blocks with locators and include the containing row and matched cell locator for table hits. Provide continuation when results exceed the response limit.

Acceptance:

- A synthetic HTML export saved as `.doc` yields the expected table labels, detail rows, numeric values, and rating without Word or conversion. Reading and searching leave the source hash unchanged.
- Fixtures with scripts and external resources verify that the parser executes no code and fetches no external content.
- An unsupported binary `.doc` reports its detected container when recognizable. A valid `.docx` read with `startBlock: 0` identifies `startBlock` and says indexing starts at 1.
- Searching a heading and two table labels in representative HTML and `.docx` fixtures returns the expected heading and table rows with resolvable locators. Results stay within response limits and can be continued without scanning full block output in the client.

## Release progression

- **Technical preview:** M0-M1. Integration and diagnostics only.
- **Reading preview:** M2. Useful retrieval and search; not the complete first release.
- **Feature-complete candidate:** M3-M5. Includes native calculation, creation, editing, and visual review.
- **Engine/portable readiness:** M6 acceptance gates pass.
- **Desktop setup preview:** M7 acceptance passes.
- **Stable installer distribution:** M8 install/upgrade/uninstall/reinstall pilot passes alongside the applicable engine/client gates. Portable ZIP remains supported.

Rendering is prototyped in M0 even though its full public tool surface is delivered in M5. Each milestone adds meaningful fixture and contract coverage; final release testing does not replace incremental verification.

## Deferred scope

- PowerPoint creation, editing, and rendering.
- Attaching to user-owned Office sessions and accessing unsaved edits.
- Advanced chart/PivotTable authoring and external connection refresh.
- Macro execution and automation of untrusted code.
- Writing, native calculation and rendering of legacy binary (`.xls`, `.xlsb`, `.doc`) and macro-enabled (`.xlsm`, `.docm`) files; reading them is supported since the 2026-12-17 update.
- LibreOffice, Google Workspace, and cloud-storage backends.
- HTTP transport or a shared local daemon across clients.
- MCPB bundles and package-manager installation after the primary release path is stable.
- Optional companion skills for domain-specific or longer document workflows.

## Decisions still requiring prototype evidence

These are engineering validation tasks, not blockers requiring additional product clarification:

- Exact library choices, target runtime, CPU architectures, and supported Office versions.
- Office worker startup/reuse strategy and safe isolation across client instances.
- Cache sizes, idle intervals, output limits, and quantitative performance targets.
- Native Excel range capture reliability without disturbing the user's clipboard or desktop.
- Supported edit-preservation boundaries for complex existing documents.
- Style preset/template schema and the balance between small tools and batched operations.
