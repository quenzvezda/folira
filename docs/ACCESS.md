# Local access and registration

`folira.exe serve` defaults to broad local access under the Windows account that starts it. Folira does not elevate privileges, disable client tool approvals or escape an inherited OS sandbox. MCP tool permission and client sandbox enforcement belong to the launching client; Folira does not claim to import a client's separate filesystem rules automatically. Use explicit restricted Folira policy where directory confinement is required.

```powershell
folira.exe serve
folira.exe serve --access local --deny C:\Private
folira.exe serve --access restricted --allow D:\Documents --allow C:\Downloads --deny D:\Documents\Private
folira.exe serve --root D:\Documents
```

Allow/deny entries are absolute local paths matched as exact paths or descendant subtrees, case-insensitively with directory boundaries. Deny wins. Restricted access without allow entries fails closed. `--allow` and compatible `--root` imply restricted mode; explicit local mode cannot combine with either. Existing FOLIRA_ROOTS remains a restricted-mode fallback when no explicit mode/allow/root is given. Pass `--access local` to explicitly override that legacy environment setting.

The same policy authorizes sources, output paths, unchanged copies, both comparison inputs, renders and original-source validation during artifact retrieval. Windows ACLs remain in force. UNC/network paths, device paths, alternate streams, traversal, ambiguous/device names, and symlink/junction/reparse points remain refused. OneDrive regular local files can work; placeholders/cloud reparse points remain unsupported even when hydrated. Make a regular local copy outside reparse directories if needed; Folira does not silently download/hydrate or follow links. Existing format/size/revision limits remain.

Local drive paths up to 32,000 characters are supported, with each folder or file name limited to 255 characters; longer paths are refused with `path_too_long`. The limit includes the checkpoint and staging names Folira creates next to a document. Folira passes Windows extended-length paths to its own file-handle calls and does not depend on the `LongPathsEnabled` system policy. Microsoft Office and Windows.Data.Pdf receive only Folira-owned staging paths, which have their own shorter limits; see the [tool reference](TOOLS.md#results-and-limits).

Implicit cache/snapshot directories are exclusively created `.folira-*` directories under the guarded user temporary directory, separate from document allowlists; user access is not automatically granted to internal cache locations. Explicit output publication stages stay adjacent to the authorized destination for same-volume nonoverwrite/checkpoint behavior. Cleanup still removes only known owned artifacts, and unknown native cleanup retains stages. No cache is implicitly placed at a drive root. Office ownership and checkpoints remain unchanged.

Local issue reports are the one deliberate exception to root confinement. While reporting is on (the default for `serve`), the server writes one JSON file per report to `%LOCALAPPDATA%\Folira\reports`, or to the directory set by `--reports-dir` or `FOLIRA_REPORTS_DIR`, regardless of allow, root and deny rules. The directory belongs to Folira, not to the documents, and the access policy does not grant document access to it: tools refuse paths inside it as server-owned. Folira never opens a document to fill a report, but in the default `dogfood` privacy mode reports can contain document paths, tool argument values (which may include text taken from documents), agent-written text and error messages, and some error messages quote document text (header names, stored values, placeholder names). Use `--report-privacy strict` to keep paths, argument values, object keys and error messages out, or `--no-reports`/`FOLIRA_REPORTS=off` to write nothing. An unusable `FOLIRA_REPORTS_DIR` disables reporting with a warning instead of stopping the server. Nothing is uploaded. See [local issue reports](TOOLS.md#local-issue-reports).

## Claude Code installation

The portable ZIP includes `scripts/register-claude.ps1`; PowerShell7 and installed Claude Code CLI are registration tooling, not Folira runtime dependencies. Run registration from a standalone PowerShell terminal. The helper checks `PATH`, then versioned Claude Desktop bundles under `%LOCALAPPDATA%`. Pass `-ClaudeExecutable` for other layouts. Inspect the launch descriptor first with `folira.exe config` or `folira.exe config --access restricted --allow D:\Documents`.

```powershell
./scripts/register-claude.ps1 -WhatIf
./scripts/register-claude.ps1
./scripts/register-claude.ps1 -Access restricted -Allow D:\Documents -Deny D:\Documents\Private -MaxSourceBytes 250000000
./scripts/register-claude.ps1 -Scope project -ProjectDirectory C:\Folira-Test
./scripts/register-claude.ps1 -ReportPrivacy strict
./scripts/register-claude.ps1 -NoReports
```

Registration defaults to user scope in Claude Code, making it available across projects, including local Code-desktop sessions that read user configuration. Project/local scopes are explicit. The helper changes only Folira's scoped server entry through the official CLI and preserves other servers; review the script's output for update/rollback results. Registration is not executed by extraction or by this development task. Remove an old Folira entry from a project's `.mcp.json` when migrating to user scope, preserving other entries: project/local definitions can shadow the user entry. Restart the client/start a new session to load new configuration. Choose a local Windows session for native Windows Office.

User/global scope means shared configuration, not a shared server process. Each stdio client/session can launch its own Folira process and own bounded caches/Office workers. For clients without a user-scope registrar, use the `config` descriptor in that client's supported settings. No persistent service or HTTP listener is introduced.

Upgrade by extracting beside the previous version, rerunning the registrar against the new executable (or updating only its command path) and reconnecting after owned work finishes. Old ZIPs remain unchanged. `find_rows` ISO date matching requires `keyType: "date"`; its default `stored` mode intentionally matches stored strings. Blank omission remains opt-in, preserving range coordinates by default.
