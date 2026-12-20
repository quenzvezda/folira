using System.Diagnostics;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;

namespace Folira;

// client-registration-test: the read-only client-registration status command of the real
// folira.exe against synthetic configuration files under a fresh directory (--config-root or
// CLAUDE_CONFIG_DIR), never a real client configuration. Covers configured, missing, malformed
// and unrecognized entries, unsupported actions and unknown commands, and that no file changes.
public static class ClientRegistrationVerification
{
    static void Check(bool value, string label) { if (!value) throw new InvalidOperationException("FAIL: " + label); Console.WriteLine("PASS: " + label); }

    sealed record Run(int ExitCode, string Output, string Error)
    {
        // The result object: status prints it on stdout, command errors on stderr.
        public JsonElement Json
        {
            get
            {
                string text = Output.Trim().Length > 0 ? Output : Error;
                using var doc = JsonDocument.Parse(text);
                return doc.RootElement.Clone();
            }
        }
        public string State => Json.TryGetProperty("state", out var s) ? s.GetString() ?? "" : "";
        public string Code => Json.TryGetProperty("code", out var c) ? c.GetString() ?? "" : "";
        public override string ToString() => $"exit {ExitCode}: {Output.Trim()} {Error.Trim()}";
    }

    static Run Product(string? claudeConfigDir, params string[] args)
    {
        var start = new ProcessStartInfo(Office.ProductExecutable) { UseShellExecute = false, CreateNoWindow = true, RedirectStandardOutput = true, RedirectStandardError = true, StandardOutputEncoding = Encoding.UTF8, StandardErrorEncoding = Encoding.UTF8 };
        foreach (string arg in args) start.ArgumentList.Add(arg);
        // The host's own CLAUDE_CONFIG_DIR must never lead the product to a real configuration.
        start.Environment.Remove("CLAUDE_CONFIG_DIR");
        if (claudeConfigDir is not null) start.Environment["CLAUDE_CONFIG_DIR"] = claudeConfigDir;
        using var process = Process.Start(start)!;
        var output = process.StandardOutput.ReadToEndAsync();
        var error = process.StandardError.ReadToEndAsync();
        if (!process.WaitForExit(30000)) { process.Kill(); throw new InvalidOperationException("FAIL: client-registration did not finish within 30 s"); }
        return new(process.ExitCode, output.Result, error.Result);
    }

    static Run Status(string client, string? root, string? claudeConfigDir = null)
        => root is null ? Product(claudeConfigDir, "client-registration", "status", "--client", client) : Product(claudeConfigDir, "client-registration", "status", "--client", client, "--config-root", root);

    static string Profile(string directory, string name) { string path = Path.Combine(directory, name); Directory.CreateDirectory(path); return path; }
    static void WriteClaude(string profile, string json) => File.WriteAllText(Path.Combine(profile, ".claude.json"), json, new UTF8Encoding(false));
    static void WriteAntigravity(string profile, string json)
    {
        string config = Path.Combine(profile, ".gemini", "config");
        Directory.CreateDirectory(config);
        File.WriteAllText(Path.Combine(config, "mcp_config.json"), json, new UTF8Encoding(false));
    }
    static string Entry(string command) => JsonSerializer.Serialize(new { command, args = new[] { "serve" } });

    public static Task RunAsync(string directory)
    {
        if (Directory.Exists(directory)) throw new ArgumentException("Use a fresh client registration evidence directory");
        Directory.CreateDirectory(directory);
        string product = Path.GetFullPath(Office.ProductExecutable);
        const string Secret = "SYNTHETIC-SECRET-7f3a";

        // Claude Code user scope.
        string configured = Profile(directory, "claude-configured");
        WriteClaude(configured, $$$"""{"numStartups":3,"mcpServers":{"other":{"command":"C:\\Tools\\other.exe"},"folira":{{{Entry(product)}}}}}""");
        var run = Status("claude", configured);
        var json = run.Json;
        Check(run.ExitCode == 0 && run.State == "configured" && json.GetProperty("success").GetBoolean() && json.GetProperty("connection").GetString() == "not_checked"
            && json.GetProperty("commandExists").GetBoolean() && json.GetProperty("commandMatchesEngine").GetBoolean() && json.GetProperty("scope").GetString() == "user"
            && json.GetProperty("configPath").GetString() == Path.Combine(configured, ".claude.json"), "claude: user-scope folira entry is configured, starts this engine, connection not checked: " + run);
        Check(json.GetProperty("message").GetString()!.Contains("Connection is not checked", StringComparison.Ordinal), "claude: message separates configured from connected");

        string stale = Profile(directory, "claude-stale");
        WriteClaude(stale, $$$"""{"mcpServers":{"folira":{{{Entry(Path.Combine(directory, "missing", "folira.exe"))}}}}}""");
        run = Status("claude", stale);
        Check(run.ExitCode == 0 && run.State == "configured" && !run.Json.GetProperty("commandExists").GetBoolean() && !run.Json.GetProperty("commandMatchesEngine").GetBoolean(), "claude: an entry pointing to a missing folira.exe is configured but flagged: " + run);

        run = Status("claude", Profile(directory, "claude-missing"));
        Check(run.ExitCode == 0 && run.State == "not_configured" && run.Json.GetProperty("success").GetBoolean(), "claude: no configuration file is not_configured: " + run);

        string other = Profile(directory, "claude-other");
        WriteClaude(other, """{"mcpServers":{"other":{"command":"C:\\Tools\\other.exe"}}}""");
        run = Status("claude", other);
        Check(run.ExitCode == 0 && run.State == "not_configured" && run.Json.GetProperty("localScopeProjects").GetInt32() == 0, "claude: other servers only is not_configured: " + run);

        string local = Profile(directory, "claude-local");
        WriteClaude(local, """{"projects":{"D:\\Work":{"mcpServers":{"folira":""" + Entry(product) + """}},"D:\\Other":{"mcpServers":{}}}}""");
        run = Status("claude", local);
        Check(run.ExitCode == 0 && run.State == "configured_local_scope" && run.Json.GetProperty("localScopeProjects").GetInt32() == 1, "claude: local-scope-only entries are reported as such: " + run);

        string malformed = Profile(directory, "claude-malformed");
        WriteClaude(malformed, "{\n  \"mcpServers\": {\n    \"folira\": { \"command\": \"" + Secret + "\" ,,\n}");
        run = Status("claude", malformed);
        Check(run.ExitCode == 1 && run.State == "unreadable" && run.Code == "client_config_unreadable" && !run.Json.GetProperty("success").GetBoolean()
            && run.Json.GetProperty("message").GetString()!.Contains("line ", StringComparison.Ordinal) && run.Json.TryGetProperty("action", out _), "claude: malformed JSON is unreadable with its line: " + run);
        Check(!run.Output.Contains(Secret, StringComparison.Ordinal) && !run.Error.Contains(Secret, StringComparison.Ordinal), "claude: an unreadable file's content is not echoed");

        string array = Profile(directory, "claude-array");
        WriteClaude(array, "[1,2]");
        run = Status("claude", array);
        Check(run.ExitCode == 1 && run.State == "unreadable", "claude: a non-object root is unreadable: " + run);

        string remote = Profile(directory, "claude-unrecognized");
        WriteClaude(remote, """{"mcpServers":{"folira":{"type":"http","url":"https://""" + Secret + """.invalid"}}}""");
        run = Status("claude", remote);
        Check(run.ExitCode == 0 && run.State == "unrecognized_entry" && run.Json.TryGetProperty("action", out _) && !run.Output.Contains(Secret, StringComparison.Ordinal), "claude: a folira entry without command is unrecognized, not configured: " + run);

        string listServers = Profile(directory, "claude-servers-list");
        WriteClaude(listServers, """{"mcpServers":[{"name":"folira"}]}""");
        run = Status("claude", listServers);
        Check(run.ExitCode == 0 && run.State == "unrecognized_entry", "claude: mcpServers that is not an object is unrecognized: " + run);

        // Without --config-root the CLAUDE_CONFIG_DIR rule of register-claude.ps1 applies.
        run = Status("claude", null, configured);
        Check(run.ExitCode == 0 && run.State == "configured" && run.Json.GetProperty("configPath").GetString() == Path.Combine(configured, ".claude.json"), "claude: CLAUDE_CONFIG_DIR selects the configuration file: " + run);

        // Antigravity: profile\.gemini\config\mcp_config.json.
        string antigravity = Profile(directory, "antigravity-configured");
        WriteAntigravity(antigravity, """{"mcpServers":{"folira":""" + Entry(product) + "}}");
        run = Status("antigravity", antigravity);
        Check(run.ExitCode == 0 && run.State == "configured" && run.Json.GetProperty("commandMatchesEngine").GetBoolean() && run.Json.GetProperty("connection").GetString() == "not_checked"
            && run.Json.GetProperty("configPath").GetString() == Path.Combine(antigravity, ".gemini", "config", "mcp_config.json") && !run.Json.TryGetProperty("localScopeProjects", out _), "antigravity: mcp_config.json folira entry is configured: " + run);

        run = Status("antigravity", Profile(directory, "antigravity-missing"));
        Check(run.ExitCode == 0 && run.State == "not_configured", "antigravity: no mcp_config.json is not_configured: " + run);

        string antigravityEmpty = Profile(directory, "antigravity-empty");
        WriteAntigravity(antigravityEmpty, """{"mcpServers":{}}""");
        run = Status("antigravity", antigravityEmpty);
        Check(run.ExitCode == 0 && run.State == "not_configured", "antigravity: empty mcpServers is not_configured: " + run);

        string antigravityMalformed = Profile(directory, "antigravity-malformed");
        WriteAntigravity(antigravityMalformed, "{ \"mcpServers\": ");
        run = Status("antigravity", antigravityMalformed);
        Check(run.ExitCode == 1 && run.State == "unreadable" && run.Code == "client_config_unreadable", "antigravity: malformed JSON is unreadable: " + run);

        string antigravityArgs = Profile(directory, "antigravity-args");
        WriteAntigravity(antigravityArgs, JsonSerializer.Serialize(new { mcpServers = new { folira = new { command = product, args = "serve" } } }));
        run = Status("antigravity", antigravityArgs);
        Check(run.ExitCode == 0 && run.State == "unrecognized_entry", "antigravity: args that is not a list is unrecognized: " + run);

        // Codex: the configuration location is not documented, so status is honestly unknown.
        run = Product(null, "client-registration", "status", "--client", "codex", "--config-root", configured, "--client-exe", Path.Combine(directory, "codex.exe"));
        Check(run.ExitCode == 0 && run.State == "unknown" && run.Json.GetProperty("success").GetBoolean() && run.Json.GetProperty("connection").GetString() == "not_checked", "codex: status is unknown, not an error: " + run);

        // Clear failures.
        foreach (string action in new[] { "register", "remove" })
        {
            run = Product(null, "client-registration", action, "--client", "claude", "--config-root", configured, "--access", "local");
            Check(run.ExitCode == 1 && run.Code == "not_implemented" && run.Json.GetProperty("message").GetString()!.Contains(action, StringComparison.Ordinal) && run.Json.TryGetProperty("action", out _), $"{action}: not_implemented, no change attempted: " + run);
        }
        run = Product(null, "client-registration", "status", "--client", "claude", "--config-root", "relative\\dir");
        Check(run.ExitCode == 1 && run.Code == "invalid_arguments" && run.Json.GetProperty("message").GetString()!.Contains("--config-root", StringComparison.Ordinal), "a relative --config-root is invalid_arguments: " + run);
        run = Product(null, "client-registration", "status", "--client", "cursor");
        Check(run.ExitCode == 1 && run.Code == "invalid_arguments", "an unknown client is invalid_arguments: " + run);
        run = Product(null, "client-registration", "status");
        Check(run.ExitCode == 1 && run.Code == "invalid_arguments" && run.Json.GetProperty("message").GetString()!.Contains("--client", StringComparison.Ordinal), "a missing --client is invalid_arguments: " + run);
        run = Product(null, "no-such-command");
        Check(run.ExitCode == 1 && run.Code == "unknown_command" && run.Json.GetProperty("message").GetString()!.Contains("'no-such-command'", StringComparison.Ordinal), "an unknown command is unknown_command naming it: " + run);

        // Read-only: every fixture keeps its bytes (hashes recorded after all runs equal fresh ones).
        var before = Hashes(directory);
        Status("claude", configured); Status("claude", malformed); Status("antigravity", antigravity);
        var after = Hashes(directory);
        Check(before.Count > 0 && before.SequenceEqual(after), "status writes no configuration file");
        return Task.CompletedTask;
    }

    static List<string> Hashes(string directory)
        => Directory.EnumerateFiles(directory, "*", SearchOption.AllDirectories).Order(StringComparer.Ordinal)
            .Select(f => f + ":" + Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(f))) + ":" + File.GetLastWriteTimeUtc(f).Ticks).ToList();
}
