# MCP client compatibility

These results cover the listed client surfaces over local stdio. Results refer to the Folira builds exercised in each scenario. See [release validation](VALIDATION.md) for engine and package checks.

| Client surface | Result | Tested scope |
| --- | --- | --- |
| Claude Code CLI 2.1.331 | Direct and native workflows passed | Synthetic Excel and Word inspection, working-copy revision, native calculation, page previews, PDF export, and explicit cleanup on preview.1-era builds. A separate preview.3 CLI run exercised compact reads, blank omission, date lookup, and detailed output. |
| Codex CLI 0.163.0 | Direct and native workflows passed | Synthetic Excel and Word inspection, working-copy revision, native calculation, page previews, PDF export, and explicit cleanup on preview.1-era builds. |
| Claude Code in Claude Desktop | Maintainer-reported pass | Preview.2 project-scope reads and Excel previews. Preview.4 user-scope date lookup and native appearance. Preview.5 user-scope registration, date lookup, native reads, and graceful idle cleanup. |
| Claude Desktop Chat, Codex desktop, ChatGPT desktop | Untested | Each desktop surface requires its own integration check. |
| Gemini CLI, Google Antigravity | Untested | End-to-end product sessions are pending. |

CLI workflow runs used Windows 11 Pro x64 build 26300 and synthetic fixtures. The desktop reports describe Windows 11 Pro x64 build 26200 with Office 16. The exact desktop and embedded Code versions were unavailable. In the preview.5 test, registration preserved an unrelated MCP entry and Folira reported graceful cleanup with zero cached workbooks after about 30 seconds of inactivity.

Desktop writes and revisions, client cancellation, and adverse lifecycle handling still require product testing. Claude Code's desktop results apply to the Code tab.

## Configure a local stdio client

Substitute the extracted executable and an existing narrow document root. Set `--max-source-bytes` in the server's `args` to override the default of 128,000,000 bytes for that entry. A larger file is processed only after the user confirms it in the client (MCP form elicitation); a client without elicitation refuses it instead ([large files](ACCESS.md#large-files)). The examples set 250,000,000 bytes. Restart the client or start a new session to apply the change. Use `capabilities` and check `limits.sourceBytes` to confirm the effective limit.

Codex uses a TOML server entry (or equivalent invocation overrides):

```toml
[mcp_servers.folira]
command = 'C:\Tools\Folira\0.1.0-preview.10\folira.exe'
args = ['serve', '--root', 'D:\Documents\Working', '--max-source-bytes', '250000000']
```

Claude Code's temporary JSON uses:

```json
{
  "mcpServers": {
    "folira": {
      "command": "C:\\Tools\\Folira\\0.1.0-preview.10\\folira.exe",
      "args": ["serve", "--root", "D:\\Documents\\Working", "--max-source-bytes", "250000000"]
    }
  }
}
```

Keep the executable and every argument as separate values, as above; paths may then contain spaces. A client that starts the executable directly passes them through unchanged. The MCP TypeScript SDK 1.17.5 stdio transport, which spawns `.exe` commands without a shell, launched Folira from a folder with spaces with `--root` set to a folder containing spaces and `&` in a local check. A client that instead wraps the command as `cmd.exe /c <command> <arguments>` can fail when the executable path and an argument both contain spaces: `cmd.exe` removes the outer quotes and reports that the first word of the path is not a recognized command. The MCP C# SDK 2.4.0 `StdioClientTransport` does this on Windows. For such a client, install Folira in a folder without spaces. These are SDK checks, not product-client sessions.

A noninteractive policy that cannot approve an MCP call can refuse even a read-only operation. Native requests can take 90 seconds before a structured timeout/retention response; configure the installed client's request timeout accordingly. See the official [Codex MCP configuration](https://learn.chatgpt.com/docs/extend/mcp?surface=cli), [Codex automatic review](https://learn.chatgpt.com/docs/sandboxing/auto-review), [Claude Code MCP](https://code.claude.com/docs/en/mcp) and [Claude CLI reference](https://code.claude.com/docs/en/cli-reference). Settings and flags are version-specific.
