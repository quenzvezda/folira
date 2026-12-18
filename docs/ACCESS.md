# Local access and registration

`folira.exe serve` defaults to broad local access under the Windows account that starts it. Folira does not elevate privileges, disable client tool approvals or escape an inherited OS sandbox. MCP tool permission and client sandbox enforcement belong to the launching client; Folira does not claim to import a client's separate filesystem rules automatically. Use explicit restricted Folira policy where directory confinement is required.

```powershell
folira.exe serve
folira.exe serve --access local --deny C:\Private
folira.exe serve --access restricted --allow D:\Documents --allow C:\Downloads --deny D:\Documents\Private
folira.exe serve --root D:\Documents
```

## Tool sets

`serve --toolsets read,render` lists and accepts only the tools of the named sets: `read` (inspect, read, search, find_rows, compare, read_word_image), `write` (creation, editing, checkpoints and Markdown export), `native` (read_native_range, recalculate_workbook, restructure_workbook), `render` (render_pages, render_range, get_render_artifact, export_pdf) and `support` (capabilities, report_issue). Without the option every set is enabled. The choice is fixed when the server starts, the server instructions mention only enabled tools, and an unknown or empty name stops `serve`/`config` with `invalid_toolsets`. `config` accepts the option and emits it in the launch descriptor; `register-claude.ps1 -Toolsets read,render` passes it on. Use it to keep a client's tool list short, for example `--toolsets read` for read-only review. Tool sets are not an access boundary: every enabled tool still obeys the access policy below, and a server without `write` still reads every allowed path. The full list is in the [tool reference](TOOLS.md#tool-sets).

```powershell
folira.exe serve --toolsets read
folira.exe config --toolsets read,render --access restricted --allow D:\Documents
```

## Access policy

Allow/deny entries are absolute local paths matched as exact paths or descendant subtrees, case-insensitively with directory boundaries. Deny wins. Restricted access without allow entries fails closed. `--allow` and compatible `--root` imply restricted mode; explicit local mode cannot combine with either. Existing FOLIRA_ROOTS remains a restricted-mode fallback when no explicit mode/allow/root is given. Pass `--access local` to explicitly override that legacy environment setting.

The same policy authorizes sources, output paths, unchanged copies, both comparison inputs, renders and original-source validation during artifact retrieval. Windows ACLs remain in force. UNC/network paths, device paths, alternate streams, traversal, ambiguous/device names, and symlink/junction/reparse points remain refused. OneDrive regular local files can work; placeholders/cloud reparse points remain unsupported even when hydrated. Make a regular local copy outside reparse directories if needed; Folira does not silently download/hydrate or follow links. Existing format/size/revision limits remain.

Local drive paths up to 32,000 characters are supported, with each folder or file name limited to 255 characters; longer paths are refused with `path_too_long`. The limit includes the checkpoint and staging names Folira creates next to a document. Folira passes Windows extended-length paths to its own file-handle calls and does not depend on the `LongPathsEnabled` system policy. Microsoft Office and Windows.Data.Pdf receive only Folira-owned staging paths, which have their own shorter limits; see the [tool reference](TOOLS.md#results-and-limits).

Implicit cache/snapshot directories are exclusively created `.folira-*` directories under the guarded user temporary directory, separate from document allowlists; user access is not automatically granted to internal cache locations. Explicit output publication stages stay adjacent to the authorized destination for same-volume nonoverwrite/checkpoint behavior. Cleanup still removes only known owned artifacts, and unknown native cleanup retains stages. No cache is implicitly placed at a drive root. Office ownership and checkpoints remain unchanged.

Reading a binary `.xls`, `.xlsb` or `.doc` file is the one read that uses Office. The access policy authorizes the original path like any other read. Folira copies the saved file into one of these internal `.folira-*` directories, checks the copy and lets a Folira-owned Excel or Word open only that copy and save an internal `.xlsx`/`.docx` snapshot beside it. Office never receives the original path; the original is held only while it is copied and is never opened, locked or saved by Office. Snapshots are server-owned (at most four per server, ten minutes each, deleted on expiry and at shutdown), and tools refuse paths inside them with `internal_path`. The conversion needs Office installed and enabled: without Excel or Word registration, or with `FOLIRA_DISABLE_OFFICE=1`, these three formats return `backend_unavailable` and every other read is unaffected. Tool sets do not change this: the conversion belongs to the read tools, so a server started with `--toolsets read` still starts a Folira-owned Office for these formats when Office is available. Set `FOLIRA_DISABLE_OFFICE=1` to keep a server from starting Office at all. Details are in the [tool reference](TOOLS.md#macro-enabled-and-legacy-files).

HTML, whether named `.htm`/`.html` or saved by a web application as `.xls` or `.doc`, never reaches Office: the server reads the authorized file itself (once per revision) and writes an internal `.docx` snapshot into the same kind of server-owned `.folira-*` directory, under the same cache bounds. Nothing the HTML references is fetched or opened: remote, relative, `file:` and UNC image sources, stylesheets, frames and links are only reported, so reading it reaches no other path or host than the file itself. It works with `FOLIRA_DISABLE_OFFICE=1`. Details are in the [tool reference](TOOLS.md#html-files-and-web-exports-saved-as-xls-or-doc).

Local issue reports are the one deliberate exception to root confinement. While reporting is on (the default for `serve`), the server writes one JSON file per report to `%LOCALAPPDATA%\Folira\reports`, or to the directory set by `--reports-dir` or `FOLIRA_REPORTS_DIR`, regardless of allow, root and deny rules. The directory belongs to Folira, not to the documents, and the access policy does not grant document access to it: tools refuse paths inside it as server-owned. Folira never opens a document to fill a report, but in the default `dogfood` privacy mode reports can contain document paths, tool argument values (which may include text taken from documents), agent-written text and error messages, and some error messages quote document text (header names, stored values, placeholder names). Use `--report-privacy strict` to keep paths, argument values, object keys and error messages out, or `--no-reports`/`FOLIRA_REPORTS=off` to write nothing. An unusable `FOLIRA_REPORTS_DIR` disables reporting with a warning instead of stopping the server. Nothing is uploaded. See [local issue reports](TOOLS.md#local-issue-reports).

## Large files

`--max-source-bytes <bytes>` (default 128,000,000) is the size up to which a file is processed without asking. For a larger file the server asks the user, not the agent, through MCP elicitation before the tool opens it: the client shows a short form with the file name and size, the configured limit, the tool and its risk, and one required `proceed` checkbox. There is no tool argument that approves a file; only the user's answer does. An approval is remembered while the server runs, for that path, length and last-write time, so paging and follow-up calls are not asked again and a rewritten file is asked again; a decline is not remembered, and the agent is told not to retry unless the user asks. A client that does not declare form elicitation, such as a headless client, a script or a hook-driven run without a user, cannot ask, so the file is refused with `source_limit` as before; raise `--max-source-bytes` for such a client. A question that gets no answer within 5 minutes, or fails, is refused the same way. The access policy is checked first, so the user is never asked about a path the policy refuses. Hard ceilings are never asked about: 4,000,000,000 bytes for direct reads and 1,000,000,000 bytes for tools that copy or load the file (write, checkpoint, native and render tools, embedded images and `.xls`/`.xlsb`/`.doc` conversion); a larger `--max-source-bytes` raises them. Reading streams the file, so a large read mainly costs time; tools that copy a file use disk space for the copy, and Office loads it into memory. `capabilities` shows the limit, the ceilings and whether the connected client can be asked (`limits.largeFileConfirmation`). Details are in the [tool reference](TOOLS.md#results-and-limits).

## Claude Code installation

The portable ZIP includes `scripts/register-claude.ps1`; PowerShell7 and installed Claude Code CLI are registration tooling, not Folira runtime dependencies. Run registration from a standalone PowerShell terminal. The helper checks `PATH`, then versioned Claude Desktop bundles under `%LOCALAPPDATA%`. Pass `-ClaudeExecutable` for other layouts. Inspect the launch descriptor first with `folira.exe config` or `folira.exe config --access restricted --allow D:\Documents`.

```powershell
./scripts/register-claude.ps1 -WhatIf
./scripts/register-claude.ps1
./scripts/register-claude.ps1 -Access restricted -Allow D:\Documents -Deny D:\Documents\Private -MaxSourceBytes 250000000
./scripts/register-claude.ps1 -Scope project -ProjectDirectory C:\Folira-Test
./scripts/register-claude.ps1 -ReportPrivacy strict
./scripts/register-claude.ps1 -NoReports
./scripts/register-claude.ps1 -Toolsets read,render
```

Registration defaults to user scope in Claude Code, making it available across projects, including local Code-desktop sessions that read user configuration. Project/local scopes are explicit. The helper changes only Folira's scoped server entry through the official CLI and preserves other servers; review the script's output for update/rollback results. Registration is not executed by extraction or by this development task. Remove an old Folira entry from a project's `.mcp.json` when migrating to user scope, preserving other entries: project/local definitions can shadow the user entry. Restart the client/start a new session to load new configuration. Choose a local Windows session for native Windows Office.

User/global scope means shared configuration, not a shared server process. Each stdio client/session can launch its own Folira process and own bounded caches/Office workers. For clients without a user-scope registrar, use the `config` descriptor in that client's supported settings. No persistent service or HTTP listener is introduced.

Upgrade by extracting beside the previous version, rerunning the registrar against the new executable (or updating only its command path) and reconnecting after owned work finishes. Old ZIPs remain unchanged. `find_rows` ISO date matching requires `keyType: "date"`; its default `stored` mode intentionally matches stored strings. Blank omission remains opt-in, preserving range coordinates by default.
