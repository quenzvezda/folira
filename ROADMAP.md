# Folira MCP roadmap

This roadmap defines the intended first release and the evidence required to ship it. It is not a list of implemented features or a date commitment.

**Current state:** M0 experimental implementation is locally exercised. Official MCP handshake/read/render, direct readers, isolated STA Office workers and baseline measurements pass on the development host. M0 is complete as a locally validated prototype by project decision on 2026-11-28. Actual clean-host validation was deferred from M0 to M6; the actual Office-free host requirement was subsequently waived by maintainer decision on2026-11-29 (not recorded as a pass; see M6 evidence). M1 is complete as a locally validated foundation; M2 is complete as a locally validated reading preview. M3 is complete as a locally validated native preview; M4 is complete as a locally validated bounded creation/editing preview; M5 is complete as a locally validated bounded render/review preview; M6 is in progress as an unsigned 0.1.0-preview.1 readiness candidate; mandatory external gates remain pending. See [M6 evidence](docs/M6-EVIDENCE.md). See [M5 evidence](docs/M5-EVIDENCE.md) for explicit Word/PDF page selection, native print-layout range limits, artifact/cache semantics and visual evidence. See [M4 evidence](docs/M4-EVIDENCE.md) for supported authoring, preservation and checkpoint limits. See [M3 evidence](docs/M3-EVIDENCE.md) for native cache/calculation/recovery limits. See [M2 evidence](docs/M2-EVIDENCE.md) for selected extraction, continuation, session and comparison limits. See [M1 evidence](docs/M1-EVIDENCE.md) for policy, lifecycle, and diagnostic verification limits. See [M0 evidence](docs/M0-EVIDENCE.md) and [sanitized baseline](docs/m0-baseline.json).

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
- Direct-only startup and capability reporting pass with Office disabled in the prototype. The actual Office-free host requirement, originally deferred to M6, was waived by maintainer decision on2026-11-29; no actual absence test is claimed.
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

Locally validated 2026-11-28 with synthetic fixtures and official SDK protocol calls; see [M2 evidence](docs/M2-EVIDENCE.md). This is the reading preview milestone, with explicit supported-subset limits. Native sessions/calculation, editing/creation, general rendering and product-client/clean-host validation remain M3–M6.

Work:

- Inspect workbook sheets and used areas; read multiple bounded ranges per call.
- Find rows by key and selected columns, with explicit or detected header locations and ambiguity reporting.
- Expose stored values and formulas, labeling cached formula results accurately.
- Read supported Excel comments/notes with clear limits on comment types.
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

Locally validated 2026-11-28 on synthetic fixtures. Excel native reads use bounded immutable snapshots with fresh source revision validation, explicit working-copy calculation and ownership-safe recovery. Existing Word/render lifecycle stays at the disclosed M1 conservative policy. Real modal/adverse-document and product/clean-host matrices remain M6 gates. See [M3 evidence](docs/M3-EVIDENCE.md).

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

Locally validated 2026-11-29 with synthetic structured authoring, official SDK calls, stale-revision/checkpoint/failure tests and a small native Excel/Word creation smoke. Scope is an explicit simple OpenXML subset; advanced unsupported transformations are refused. Formula-bearing workbooks require native recalculation with verified scalar cache transplantation. Same-copy revision retains the previous file and has a documented recoverable path gap, without an atomic CAS/crash-durability claim. Full visual review and actual product-client/clean-host matrices remain M5/M6. See [M4 evidence](docs/M4-EVIDENCE.md).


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

Locally validated 2026-11-29 with explicit Word/PDF page selection, native nonoverwrite PDF export, bounded PNG retrieval and revision-aware cache reuse/invalidation. Excel uses the exact requested visible worksheet and bounded top-of-sheet print area, including native charts/merges; arbitrary deep rows remain refused before activation after the M0 pagination hang. This experimental milestone does not claim arbitrary-range/exact-crop fidelity or production lifecycle hardening. M4 preset families and a deliberate clipping→same-copy revision fixture receive visual review. See [M5 evidence](docs/M5-EVIDENCE.md).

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
- The original actual Office-free Windows installation gate, deferred from M0 on2026-11-28, was WAIVED by the maintainer on2026-11-29 because no such host was available. Keep disabled-Office checks and capability reporting; do not claim actual absence testing. Bundled-runtime startup and a second-PC native run pass, while absence of a separately installed runtime remains unestablished. See the M6 evidence amendment.
- Missing Office reduces capabilities without misrepresenting native functionality.
- Working-copy creation, reads, search, comparison, edits, recalculation, rendering, and revision all pass end-to-end checks.
- Repeated operations show no sustained unbounded memory growth, and idle/exit cleanup leaves no owned Office processes behind in tested scenarios.
- Results are compared with M0 using the same fixtures and measurement method.
- Public examples contain no internal business data or credentials.

## M7 - Optional desktop setup and diagnostics

Approved direction2026-11-29. Build after the engine/portable path is sufficiently stable; this approval records scope, not completed implementation.

- Keep `folira.exe` as the independent MCP stdio/CLI host and reuse the same engine in portable and installed distributions.
- Add an optional `Folira.Desktop.exe` companion for version/install location, backend registration, explicit COM activation tests, access policy, client registration and sanitized diagnostics export.
- Initial client selection: Claude Code (including its local desktop Code surface), Codex and Google Antigravity, reflecting the maintainer's three active clients. Let users select one or several clients; detect installed clients and allow explicit executable/config locations. Verify each client surface and supported configuration scope independently; current support is not implied by this planned selection.
- Clearly distinguish Office registration detected from successful activation; activate Office only for an explicit live test or document operation.
- GUI closes independently of MCP client sessions; no required tray, autostart, Windows service, HTTP listener or shared daemon.
- Installation health is available independently. Live per-session worker/cache status requires a deliberately designed local communication channel and ownership checks; standalone doctor is not evidence about another process.

Acceptance: GUI/CLI diagnostics agree for the same tested scope, no unintended Office startup, no GUI requirement for MCP operation, other MCP entries preserved and per-session stdio lifecycle explained. Choose GUI framework/IPC only after prototype evidence; this milestone does not select a vendor/toolkit.

## M8 - Installer, upgrade and uninstall pilot

Approved direction2026-11-29. Provide an installer for general users and retain portable ZIP using the same versioned engine/runtime payload. Initial installation should be per user with no administrator requirement for ordinary use. Installer technology and final package extension remain to be selected.

- Install/uninstall entry visible in Windows Settings > Apps > Installed apps (Add/Remove Programs), appropriate shortcuts and a clear installed version/location.
- Offer optional registration targets for Claude Code, Codex and Google Antigravity, selectable individually or together; installing the engine without client registration remains possible. Never install an agent application or change an unselected client implicitly.
- User-scope MCP registration is the default for supported clients; project scope remains explicit. Discover supported client executables, allow an explicit path and provide actionable feedback when absent. Handle execution from inside an agent session before changing settings; registration from an ordinary terminal must be documented.
- Upgrade/repair/rollback should preserve access policy and unrelated client registrations. Disconnect or safely defer while owned work is active; never terminate all Office processes.
- Uninstall removes only installation-owned files, shortcuts and still-owned registrations. If a Folira entry was modified/repointed by the user, preserve it and explain manual cleanup. Preserve documents, exported PDFs, checkpoints, recovery artifacts and all unrelated MCP settings. Offer separately reviewed removal of optional app preferences/logs.
- Track installation-owned Folira registration separately for each selected client. Show per-client install/update/remove results; a failure in one target must not silently remove another target's valid registration. Detect missing clients, explain unsupported scopes and permit retry or skipping that target. Preserve unrelated entries and revalidate client/version-specific configuration adapters before advertising support.
- Portable and installed copies can coexist without silently hijacking each other's registration. Signing/provenance and publisher verification remain explicit distribution decisions.

The maintainer's current test PC (reported Windows11Pro build26200/Office16) is the designated installation pilot. Exact client/build inventory is recorded at execution, not assumed from earlier reports. This is an existing working PC, not a clean-host claim; the separately waived Office-free test remains waived.

Required pilot sequence: inspect current state/back up affected settings; install; check Windows app entry and GUI/doctor; register and use MCP from a new ordinary project/Code desktop session; upgrade/repair; uninstall through Windows Apps; verify owned app/registration removal plus unchanged documents/checkpoints/unrelated MCP settings; reinstall and repeat a small read/edit/render smoke. Repeat registration/use/removal checks separately for Claude Code, Codex and Antigravity, including a multi-client installation and a missing/unselected-client case. Keep version/hash and before/after evidence. A failed/cancelled install/update must leave a recoverable state. No install/uninstall has been performed merely by approving this roadmap.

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
- Legacy/binary formats and macro-enabled document editing beyond validated preservation.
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
