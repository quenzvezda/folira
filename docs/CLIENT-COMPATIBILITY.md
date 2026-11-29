# MCP client compatibility

Folira integrates with MCP client applications, not directly with a model family. Desktop, CLI, IDE and web surfaces have independent transports, approvals and image support. An SDK test does not establish product compatibility.

## Recorded results

Recorded 2026-11-29 on Windows 11 Pro x64 build 26300. The basic smoke used the self-contained `0.1.0-preview.1` M6 initial candidate; an additional ten-call authoring/revision test used the frozen final preview.1 candidate. Both used .NET10.0.15, local stdio and synthetic files, with native Office deliberately disabled. Subsequent native product workflows used the fresh hardening-v4 build (still carrying preview.1 before the preview.2 version bump). These are scoped results, not complete first-release certification.

| Client surface | Status | Evidence and remaining scope |
| --- | --- | --- |
| Claude Desktop Chat surface | Not tested | Installed package6.28899.6.0 was inventoried only. The separately reported Code-tab test below does not establish Chat-surface behavior. |
| Claude Code in desktop app, local project | Maintainer-reported read/render pass | Preview.2 on Windows11Pro build26200/Office16 Click-to-Run, project `.mcp.json`; capabilities, workbook/Word reads, native appearance and selected Excel render/image succeeded. Exact app/embedded Code versions and raw tool logs were not supplied. Writes, cancellation and full lifecycle remain untested on this surface. |
| Claude Code in desktop app, user scope | Maintainer-reported preview.5 read and idle cleanup pass | Second PC, `0.1.0-preview.5+449daa7f`. Registrar succeeded without an explicit CLI path and preserved another MCP entry. The Code session reported preview.5 and passed compact date lookup, native read and idle cleanup. |
| Claude Code CLI2.1.331 | Direct and native workflow passed | Five-tool image smoke, ten-call direct revision workflow and fourteen-call native XLSX/Word workflow below. GUI, cancellation/fault recovery and full lifecycle through this product remain untested. |
| Codex desktop | Not tested | Installed package26.1120.6357.0 was inventoried only. CLI evidence does not establish desktop behavior. |
| Codex CLI0.163.0 | Direct and native workflow passed | Five-tool image smoke, ten-call direct revision workflow and fifteen-call native XLSX/Word workflow below using automatic approval review. Desktop, cancellation/fault recovery and full lifecycle through this product remain untested. |
| ChatGPT desktop, applicable local-tool mode | Not tested | No separate applicable local-stdio mode was exercised. Do not infer support from Codex tests or add an HTTP bridge implicitly. |
| Gemini CLI | Not tested | CLI command unavailable during local inventory; no install/configuration/authentication test performed. |
| Google Antigravity | Not tested | No CLI command found; no product session/version/configuration test performed. |
| Official C# MCP SDK2.4.0 test client | Local M0–M5 and M6 direct checks passed | Automated schemas/stdio/tools/images, root/revision guards, read sessions, native ownership/cleanup, authoring/checkpoints, selected render/PDF/cache checks. M6 adds two independent stdio roots/processes and batched reads/PDF load. Native M6 and remaining gates are recorded separately in [M6 evidence](M6-EVIDENCE.md). |

An unavailable application, account or required permission is a test limitation, not evidence of engine incompatibility. Advertised support must match the exact tested surface and scope.

## Actual product smoke

Each product launched its own Folira stdio process against an isolated temporary document root and completed these real calls:

1. `capabilities` identified the M6 readiness candidate and disabled native backends.
2. `create_workbook` created a plain workbook with sheet Data and cells Item, Amount, CLI-001 and numeric12.5.
3. `read_ranges` verified Data!A1:B2 and its value types.
4. `render_pages` selected page2 of a synthetic three-page PDF at256×256 maximum dimensions.
5. `get_render_artifact` returned one128×256 PNG. Both clients' models correctly identified the green rectangle and heading “TWO portrait”.

Claude Code reported success with no permission denials and selected `claude-opus-5-5`. Codex reported all five MCP calls completed without tool errors; it used the CLI-selected default model, whose identifier was not captured. No shell/file/web tools or other MCP servers were used in the successful workflows. No existing user MCP configuration was modified. Raw account/session logs remain outside the repository; public evidence contains only versions, synthetic outcomes and scoped test methods.

The Codex test used `exec --ignore-user-config --ephemeral --approve-for-me`, invocation-only Folira command/args/environment overrides, and a temporary working directory. An earlier test with `approval_policy="never"` discovered tools but denied all MCP calls; that was a client approval configuration failure. The subsequent documented automatic-review mode passed. It did not bypass approvals or the sandbox.

Claude Code used `--print --restricted --strict-mcp-config --mcp-config <temporary-json> --tools ""`, an allowlist limited to the five Folira tools above, `--no-session-persistence` and stream-JSON output. `FOLIRA_DISABLE_OFFICE=1` was set only on each test server. The test's explicit tool exposure/allowlist is a repeatability choice, not a recommendation to disable normal client safeguards or tool search.

## Extended direct authoring/revision through both CLIs

Both products also completed ten real MCP calls against separate synthetic filenames in an isolated temporary root: create XLSX, make a byte-identical working copy, revise that copy with its expected SHA256 and a retained checkpoint, compare source/work, and reread the changed value; then create Word, read its exact paragraph locator, edit to a distinct output, compare, and reread the revised text. Excel changed Data!B2 from10 to20; Word changed “Initial text” to “Reviewed via Folira”.

All ten tool calls completed without tool errors or permission denials in each product. Independent ZIP/XML and SHA256 inspection, outside the agents' final reports, confirmed changed values/text, unchanged original source bytes, and checkpoint bytes matching the pre-edit workbook revision. This exercises direct authoring and revision through actual agent products; it does not establish native recalculation or Office lifecycle behavior. Codex elapsed70.39seconds and Claude53.40seconds for this one local run; these are whole agent workflows with different models/planning, not an engine benchmark or comparative speed claim.

The same temporary configuration approach was used, with the exact required authoring/read/comparison tools allowed for Claude. Office remained disabled. Raw product logs and synthetic documents remain outside the repository.

## Native authoring, calculation, previews and cleanup through both CLIs

On the same date both products completed a native workflow against hardening-v4 with Office enabled, in separate stdio sessions and synthetic filenames. No global client settings were changed. Claude completed14calls and Codex15 (including one additional `read_ranges` verification), all without tool errors or permission denials:

1. Create a formula workbook with Quantity7 and Double14, copy it, then revise the working copy with its current SHA256/checkpoint to Quantity9 and Double18.
2. Explicitly `recalculate_workbook` to a distinct output and `read_native_range` with appearance: native values9/18, no formula errors.
3. Render the selected worksheet print layout, retrieve one PNG, then explicitly close the native Excel session.
4. Create a styled Word report, render/retrieve page1, export its PDF, clear render cache and verify stopped/unquarantined native state and empty caches.

Both models correctly identified the Excel headers/values and Word title “Synthetic native review”, paragraph “Reviewed via Folira native Word.” and footer1 from the returned images. Independent ZIP/XML and SHA256 checks confirmed source7/14, both edited/recalculated outputs9/18 with formula `A2*2`, unchanged source bytes and exact checkpoint revision. Returned PNG bytes had matching metadata hashes/dimensions: Excel927×1200/8780bytes and Word848×1200/13416bytes; the parent visually inspected these artifacts. Persisted Word outputs had valid PDF headers and reported hashes. PDF export can reuse the verified native PDF already generated for preview, as designed.

Final MCP capabilities reported nativeExcel running=false, cachedWorkbooks=0, quarantined=false and renderCache entries/bytes=0. These explicit-close checks do not replace the SDK's separate measured default-idle/two-owner tests or real product cancellation/parent-death validation. Codex elapsed113.34seconds and Claude68.75seconds for this one local agent workflow, not an engine/model comparison benchmark.

An earlier Codex attempt safely stopped at its first `create_workbook` because it supplied `=A2*2` while Folira required formulas without `=`. No output was published. The writer now accepts one optional leading equals, stores canonical OpenXML formulas, and rejects empty/doubled prefixes; formula string-literal contents are preserved. Focused direct and native writing checks passed, then both complete product workflows above passed on fresh files. The failed attempt remains recorded separately. No content, revision or ownership guard was relaxed.

Claude's temporary allowlist covered the required native tools, and each temporary server used `FOLIRA_DISABLE_OFFICE=0`. Both clients used120second invocation-only tool timeouts; this is test configuration, not a hard cancellation guarantee. Raw account/session logs and images remain outside the repository.

## Configuration shapes

The following launch shapes were exercised through temporary CLI configurations. Substitute the extracted executable and an existing narrow document root. These examples do not edit configuration for you, enable untested desktop surfaces or grant universal tool approval.

Codex uses a TOML server entry (or equivalent invocation overrides):

```toml
[mcp_servers.folira]
command = 'C:\Tools\Folira\0.1.0-preview.3\folira.exe'
args = ['serve', '--root', 'D:\Documents\Working']
```

Claude Code's temporary JSON uses:

```json
{
  "mcpServers": {
    "folira": {
      "command": "C:\\Tools\\Folira\\0.1.0-preview.3\\folira.exe",
      "args": ["serve", "--root", "D:\\Documents\\Working"]
    }
  }
}
```

Keep appropriate client approvals enabled. A noninteractive policy that cannot approve an MCP call can refuse even a read-only operation. Native requests can take90seconds before a structured timeout/retention response; configure the installed client's request timeout accordingly. See the official [Codex MCP configuration](https://learn.chatgpt.com/docs/extend/mcp?surface=cli), [Codex automatic review](https://learn.chatgpt.com/docs/sandboxing/auto-review), [Claude Code MCP](https://code.claude.com/docs/en/mcp) and [Claude CLI reference](https://code.claude.com/docs/en/cli-reference). Settings and flags are version-specific.

Gemini CLI and Antigravity configuration references are available from [Gemini CLI](https://geminicli.com/docs/tools/mcp-server/) and [Antigravity](https://antigravity.google/docs/mcp?tab=ide). Their Folira integration remains untested; no verified installation instructions are asserted here.

## Post-package Code desktop user report

On2026-11-29 the maintainer supplied an agent-written usage report for preview.2 (`0.1.0-preview.2+3307329ad3b4543bcfe78644e1dd187fbae906a5.dirty`), .NET10.0.15, Windows11Pro build26200 and Office16 Click-to-Run. The client was Claude Code in the desktop app, launched through project `.mcp.json`; exact desktop and embedded Code versions were not reported. This is operator-reported evidence, not an independently captured root-agent run. The report and actual document contents are not copied into public source.

Reported successful scope: `capabilities`, `inspect_workbook`, five-block `read_word`, `read_native_range` with and without appearance, `render_range` and `get_render_artifact`. Native reads were approximately0.66/0.76seconds and a selected eight-row/sixteen-column Excel print-layout render approximately4.3seconds, returning a1200x848PNG around23KB. The report states no native error/quarantine, correct formula values, and proven render-owner exit. These are one-run observations, not a performance guarantee. Registration-only capabilities correctly reported activation not yet tested before native use. Creation/edit/copy/recalculation/export, Word page render, search/compare/comments/images and read sessions were not exercised on this surface.

Reported usability findings: a192-coordinate range with approximately37populated cells produced64615 item JSON bytes and client spill-to-file/reparse; repeated null fields/locators/semantics and native appearance metadata contributed overhead. Date-key search was suggested but `find_rows` was not tested. Hash-filled native display text and large print-layout whitespace were observed. Source inspection confirms current exact stored-value lookup, per-cell metadata, literal native `.Text`, and fit-to-one-page render semantics. Different observed Excel PIDs do not prove that every native read starts a new application: the bounded read cache can reuse its owner until30seconds idle, while native render owns a separate session.

This report expands the desktop Code read/render evidence only. It does not close write/revision, cancellation, adverse-lifecycle or other named-client gates. The preview.2 ZIP/checksum remain frozen; these documentation updates were made after its handoff.

## Remaining integration scenarios

Use synthetic fixtures and isolated settings. Do not overwrite the user's existing MCP setup.

- Install/extract the verified package and check missing-Office behavior.
- Complete source inspection/search/comparison, working-copy creation, edit/recalculation/render/revision through each advertised product surface.
- Verify stale revisions, root restrictions, pagination and single-image handling.
- Exercise cancellation, shutdown, worker quarantine and two independent client instances.
- Record exact application version, transport, approval settings, model, date and pass/fail/blocked scope. Keep native engine/SDK evidence separate from product-agent planning and task quality.

M6 owns the final support decision. Clean-host validation and first-release gates remain in [M6 evidence](M6-EVIDENCE.md); these scoped CLI workflows do not close desktop, unavailable-client or adverse-lifecycle gates.

## Preview.3 actual CLI read ergonomics

A temporary Folira-only Claude Code CLI session completed five read-only calls on the synthetic preview.3 check3 build: capabilities, default compact192-coordinate read, sparse37-cell read, typed date lookup and a four-cell detailed fallback. Every result was a complete inline JSON envelope. The agent used no shell/file parsing or spill files, and found date rows2/3/6/7/13 directly. Observed full contract text sizes were18752bytes for default compact,5371for sparse and3372for date lookup; these are fixture/client observations, not universal token guarantees. Raw logs remain outside the repository. The later cleanup removes irrelevant compactDefaults from detailed metadata and explicitly reports compact/default byte budgets in capabilities; it does not change stored values or date matching. Desktop Code preview.3 still requires its own session evidence.

## Maintainer preview.4 desktop retest and benchmark

Report received2026-11-29 for preview.4+f98f7be0 on the previously reported Windows11Pro build26200/Office16 environment. The user registered Claude Code desktop in user scope through the helper with local access and removed the old project entry. Exact desktop/embedded Code version was not supplied. This is operator-reported evidence; raw JSON-RPC logs, harness arguments and workbook are not included in public source.

The direct functional run confirms date lookup with `keyType: "date"` finds the expected row with automatic header detection and missing-key reporting; native compact appearance is smaller, and the version remains clean. The separate PowerShell stdio harness used explicit restricted access and reported0failures across90direct calls, roughly5–10ms median direct operations,374ms process-to-initialize startup and clean exit on stdin close. Reported native cold start was1758ms; warm five-cell plain read median29.6ms. A192-cell warm range cost470.2ms plain/1043ms appearance (server timings); the appearance response returned107items due to the byte budget. Render miss was about4.3–4.6seconds; cache hits about3ms. One final working-set sample was150MB, not a sustained-load/memory-leak result. Timing methods differ; these are one-machine observations, not engine guarantees.

Outstanding usability issues: `find_rows` still returns detailed cells; native range work grows with per-cell COM operations and continuation can repeat selection work; render metadata retains original job elapsed time on cache hits; item-count pagination adds model tool turns even when byte budget permits more. Hash-only display and print-layout whitespace persist as documented. Suggestions to change blank defaults, reuse the native worker for rendering, add structuredContent or relax item limits require their own semantic/ownership/client validation; the report is evidence and proposals, not authorization to silently change those contracts.

Installation report: CLI discovery failed when only a desktop-bundled/npm executable was present outside PATH; an explicit ClaudeExecutable was needed. Registration invoked from inside a Claude Code session refused JSON stdin; rollback reportedly restored state. Record these as M7/M8 installation-ergonomics work, with an ordinary-terminal path and early detection before mutation. Installer/user-scope availability is now operator-reported on Code desktop; desktop writes/adverse lifecycle remain untested. Some benchmark item byte counts exceed the default20000 without full per-case arguments; confirm explicit budget overrides/harness fields before diagnosing a budget violation. Model-token or transport-escaping effects were not independently measured.

## Preview.5 retest on the second PC

Maintainer report dated 2026-11-29. A same-machine stdio comparison measured preview.4 and preview.5. A separate functional run used the Claude Code tab after upgrading the user-scope registration and restarting Claude Desktop. The registrar ran from standalone PowerShell without `-ClaudeExecutable`, preserved an unrelated MCP entry and registered the preview.5 binary with local access. The report does not identify which discovery path the registrar selected.

The Code session confirmed `0.1.0-preview.5+449daa7f`, compact ISO date lookup with automatic header detection, native appearance read and reuse of a warm workbook. The owned Excel process closed after about 30 seconds of idle. Capabilities reported `running: false`, zero cached workbooks and `lastCleanup: graceful`. This evidence covers the reported read and idle lifecycle. See [the preview.5 harness observations](M6-EVIDENCE.md#preview5-second-pc-feedback).
