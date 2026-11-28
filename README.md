# Folira MCP

A local-first MCP server for AI agents to read, search, create, edit, and render Office documents.

Folira aims to give agents structured document tools instead of requiring a new PowerShell or Python script for each task. It will combine direct file processing with native Microsoft Office automation when calculation or application layout is required.

> **Status: experimental M0 prototype.** Local executable MCP/direct-file/native-render checks now exist. M0 is complete as a locally validated prototype. Actual clean-host validation is a required M6 release gate; public distribution follows later milestones. Most of the full tool surface below is still planned. See [M0 evidence](docs/M0-EVIDENCE.md) for measured results and limits, and the [roadmap](ROADMAP.md) for acceptance criteria.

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
folira serve                 # Run the stdio MCP server
```

These commands now exist in the experimental prototype. The MCP tools are `capabilities`, `read_document`, and `render_document`; they support the limited M0 scope documented in the evidence report.

The setup workflow will distinguish Office registration from a successful live automation test. Without Office, validated direct-file capabilities should remain usable; native operations should explain the missing requirement. Startup checks cannot guarantee that every user document will work.

Client configuration examples, MCPB packaging for compatible desktop clients, and package-manager distribution will follow validation of the release binaries.

## Development and contributions

See [ROADMAP.md](ROADMAP.md) for sequencing, release gates, and deferred features.

For development use Windows x64, .NET SDK **10.0.402** and **PowerShell 7**. Run `./scripts/build.ps1`, then `./scripts/verify.ps1` (add `-Office` to exercise disposable native tests). Build output is `artifacts/publish/win-x64`; keep all files together. The packaged executable requires neither PowerShell nor an independently installed .NET runtime. Native tools require desktop Excel/Word. Network access is needed only to restore development dependencies.

Run `folira serve` for stdio. Set `FOLIRA_DISABLE_OFFICE=1` to test direct-only behavior. Use a fresh directory for `folira fixtures <directory> [rows]`, `folira selftest <directory> [--office]`, or `folira benchmark <directory> [--office]`; fixture creation refuses existing outputs. Render artifacts are retained under the temporary `folira-artifacts` directory and need manual deletion after review.

The prototype accepts trusted saved files. File-root restrictions and hard worker recovery are M1 work. Do not connect it to an untrusted client or infer that returned formula caches are newly calculated. See [measured limits and pending gates](docs/M0-EVIDENCE.md).

Documentation and public fixtures should use general workflows and synthetic or explicitly redistributable data. Do not submit credentials, connection strings, internal documents, or identifying business data in issues, logs, or test fixtures.

Folira is an independent project and is not affiliated with or endorsed by Microsoft, LibreOffice, Google, or MCP client vendors.

## License

Licensed under the [Apache License, Version 2.0](LICENSE). Third-party components and assets retain their own licenses; applicable notices will accompany distributed packages.
