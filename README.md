# Folira MCP

A local-first MCP server for AI agents to read, search, create, edit, and render Office documents.

Folira aims to give agents structured document tools instead of requiring a new PowerShell or Python script for each task. It will combine direct file processing with native Microsoft Office automation when calculation or application layout is required.

> **Status: experimental M1 foundation, locally validated.** M0 is accepted as a locally validated prototype. M1 adds configured roots, revision-aware result/error contracts, ephemeral artifacts, diagnostics and native timeout quarantine. See [M1 evidence](docs/M1-EVIDENCE.md), [M0 evidence](docs/M0-EVIDENCE.md) and the [roadmap](ROADMAP.md). Actual clean-host validation remains a mandatory M6 gate; most document features below are still planned.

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

The planned primary stack is **C# and .NET**, using the C# MCP SDK. A supported .NET LTS release and document libraries will be selected during the technical prototype. Python is not a required runtime in the proposed architecture.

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
- Restrict access to configured filesystem roots. Stdio does not itself provide a filesystem sandbox.
- Disable macros and automatic external-link updates in native Office operations. External data refresh is outside the first release.
- Bound returned cells, text, images, and pagination. Provide source locations and document revision metadata.
- Start heavy workers only when needed. Bound open workbooks and caches, and close owned Office sessions after an idle interval.
- Keep logs separate from MCP stdout and avoid document contents in default diagnostic logs.
- Confine cleanup and recovery to processes whose ownership Folira can establish; never terminate all Office processes.

Each stdio client may launch its own Folira instance. Resource limits will initially apply per instance, not globally across all clients. Persistent sessions trade memory for faster repeated access; defaults will be based on measurements.

Local-first means Folira's document backends process files on the local machine. Content returned to an MCP client may be sent to that client's model provider. Enabling Folira does not make a cloud-backed agent offline or guarantee that returned content stays on-device.

## Installation and requirements

**There is no public installable release yet.** A local self-contained experimental build is available from source.

The proposed primary distribution is a versioned Windows ZIP on GitHub Releases, with self-contained .NET binaries, license notices, and checksums. Users should not need Git, Python, Node.js, or the .NET SDK to run that package. Contributors will build from source using the documented development toolchain once it exists.

Microsoft Office desktop must be installed and usable for native operations. Office is not bundled or licensed by Folira. Supported Windows, CPU architectures, and Office configurations will be listed after compatibility testing.

The proposed CLI is:

```text
folira doctor                # Check environment and report capabilities
folira doctor --test-office  # Exercise Office using disposable test documents
folira serve --root D:\Documents\Working  # Run stdio with an explicit local access root
```

These commands now exist in the experimental prototype. The MCP tools are `capabilities`, `read_document`, and `render_document`; they support the limited M0 scope documented in the evidence report.

The setup workflow will distinguish Office registration from a successful live automation test. Without Office, validated direct-file capabilities should remain usable; native operations should explain the missing requirement. Startup checks cannot guarantee that every user document will work.

Client configuration examples, MCPB packaging for compatible desktop clients, and package-manager distribution will follow validation of the release binaries. See the [client compatibility matrix](docs/CLIENT-COMPATIBILITY.md) for planned Claude, ChatGPT/Codex, Gemini CLI and Google Antigravity checks; product support is not claimed until each surface is verified.

## Development and contributions

See [ROADMAP.md](ROADMAP.md) for sequencing, release gates, and deferred features.

For development use Windows x64, .NET SDK **10.0.402** and **PowerShell 7**. Run `./scripts/build.ps1`, then `./scripts/verify.ps1` (add `-Office` to exercise disposable native tests). Build output is `artifacts/publish/win-x64`; keep all files together. The packaged executable requires neither PowerShell nor an independently installed .NET runtime. Native tools require desktop Excel/Word. Network access is needed only to restore development dependencies.

Run `folira serve --root D:\Documents\Working` for stdio. Repeat `--root` for additional server-authorized directories, or set `FOLIRA_ROOTS` to semicolon-separated absolute directories when no CLI roots are supplied. The server fails closed without roots; client roots cannot expand access. Use narrow roots: UNC/device paths, alternate streams, traversal, ambiguous device names and all reparse points (including junctions/symlinks) are refused. The first root must be writable for native previews; direct reads need only read access.

Tools return `{success, requestId, data, error}` JSON, with `IsError` on tool failures. Successful document results identify `source.path`, `source.revision` (SHA-256) and `source.location`. Supply optional `expectedRevision` to reject stale content. This M1 implementation hashes each request and verifies again after processing; revision caching is later work. Source leases deny concurrent writes/deletion while operations are active.

Responses are limited to 512 KB of JSON plus one PNG up to 8 MB. Source packages are limited to 128 MB; exported PDFs over 32 MB are refused before rasterization. XLSX reads remain capped at 100 rows/2000 cells; DOCX reads use bounded main-body paragraph offsets. Native Excel previews are temporarily restricted to the first 200 rows/256 columns and 10000 selected cells because deep-row pagination proved costly in M0. These are preview limits, not a claim of a complete document parser or operating-system sandbox.

Preview files are created in an exclusive `.folira-<id>` directory under the first authorized root, guarded against reparse/rename substitution, returned inline and removed after response construction. Cleanup deletes only known Folira output filenames. There is no persistent artifact cache or retrieval tool yet. PDF size is checked after Office export, not enforced as a hard on-disk quota while Office runs.

Set `FOLIRA_DISABLE_OFFICE=1` for direct-only behavior. `doctor` checks registration without starting Office; `doctor --test-office` uses disposable synthetic files and exits nonzero on failed probes. Capabilities distinguish registration detection, live tests in the current server process, unavailable/disabled backends and failed activation. Default stderr logs contain request IDs/error codes only; SDK payload logging is disabled, and stdout is reserved for MCP protocol messages during `serve`.

Native work uses one serialized lane per server. A 90-second timeout or cancellation after worker startup reports `workMayStillBeRunning: true`, retains its source/artifact leases and refuses another native operation until the original worker exits and pipes drain (and an unconfirmed owned Office process exits). If a native worker exits with unknown cleanup or malformed output, the instance latches the native lane unavailable and retains its leases for its lifetime; worker exit alone cannot prove Office cleanup. Direct reads remain usable. Cancellation before startup stops at that boundary. No blanket Office termination or speculative PID cleanup is performed. Stopping/restarting the server is not proof that Office stopped; parent-exit/hung-COM hard recovery is still a later hardening gate.

Use fresh directories for `folira fixtures <directory> [rows]`, `folira foundation-test <directory>`, `folira selftest <directory> [--office]`, or `folira benchmark <directory> [--office]`; fixture creation refuses existing files. `scripts/verify.ps1` runs foundation regressions before the existing smoke and benchmark. Symbolic-link fixture checks print explicit PENDING when Windows denies link creation; junction checks still run. Only synthetic saved files have been exercised; see [M1 evidence and limitations](docs/M1-EVIDENCE.md).

Documentation and public fixtures should use general workflows and synthetic or explicitly redistributable data. Do not submit credentials, connection strings, internal documents, or identifying business data in issues, logs, or test fixtures.

Folira is an independent project and is not affiliated with or endorsed by Microsoft, LibreOffice, Google, or MCP client vendors.

## License

Licensed under the [Apache License, Version 2.0](LICENSE). Third-party components and assets retain their own licenses; applicable notices will accompany distributed packages.
