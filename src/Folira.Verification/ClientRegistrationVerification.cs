using System.Diagnostics;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;

namespace Folira;

// client-registration-test: client-registration status, register and remove of the real
// folira.exe against synthetic configurations under the fresh evidence directory, never a real
// client configuration or the real Folira registration record. Every product run gets
// FOLIRA_REGISTRATION_DIR, APPDATA and LOCALAPPDATA inside the evidence directory and no
// CLAUDE_CONFIG_DIR or CODEX_HOME of its own. Claude Code and Codex are exercised through a fake
// CLI (this tool, started as --client-exe with FOLIRA_FAKE_CLIENT set) that records its calls and
// edits the configuration under --config-root. The real claude and codex CLIs, when installed,
// run only against temporary homes; without them that part reports "NOT RUN".
public static class ClientRegistrationVerification
{
    internal const string FakeClientVariable = "FOLIRA_FAKE_CLIENT";
    const string FakeLogVariable = "FOLIRA_FAKE_CLIENT_LOG";
    const string FakeFailVariable = "FOLIRA_FAKE_CLIENT_FAIL";
    const string Secret = "SYNTHETIC-SECRET-7f3a";

    static void Check(bool value, string label) { if (!value) throw new InvalidOperationException("FAIL: " + label); Console.WriteLine("PASS: " + label); }

    sealed record Run(int ExitCode, string Output, string Error)
    {
        // The result object: client-registration prints it on stdout, command errors on stderr.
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
        public string Message => Json.TryGetProperty("message", out var m) ? m.GetString() ?? "" : "";
        public bool? Owned => Json.TryGetProperty("owned", out var o) && o.ValueKind is JsonValueKind.True or JsonValueKind.False ? o.GetBoolean() : null;
        public string[] Args => Json.TryGetProperty("args", out var a) ? a.EnumerateArray().Select(x => x.GetString()!).ToArray() : [];
        public bool Leaks => Output.Contains(Secret, StringComparison.Ordinal) || Error.Contains(Secret, StringComparison.Ordinal);
        public override string ToString() => $"exit {ExitCode}: {Output.Trim()} {Error.Trim()}";
    }

    static string stateDir = "", roaming = "", local = "";

    // Variables a product run must never inherit from the host, then this run's own.
    static Run Product(Dictionary<string, string?>? env, params string[] args)
    {
        var start = new ProcessStartInfo(Office.ProductExecutable) { UseShellExecute = false, CreateNoWindow = true, RedirectStandardOutput = true, RedirectStandardError = true, StandardOutputEncoding = Encoding.UTF8, StandardErrorEncoding = Encoding.UTF8 };
        foreach (string arg in args) start.ArgumentList.Add(arg);
        foreach (string name in new[] { "CLAUDE_CONFIG_DIR", "CODEX_HOME", FakeClientVariable, FakeLogVariable, FakeFailVariable, RegistrationState.AssumeElevatedVariable })
            start.Environment.Remove(name);
        start.Environment[RegistrationState.DirectoryVariable] = stateDir;
        start.Environment["APPDATA"] = roaming;
        start.Environment["LOCALAPPDATA"] = local;
        foreach (var (name, value) in env ?? [])
            if (value is null) start.Environment.Remove(name); else start.Environment[name] = value;
        using var process = Process.Start(start)!;
        var output = process.StandardOutput.ReadToEndAsync();
        var error = process.StandardError.ReadToEndAsync();
        if (!process.WaitForExit(120000)) { process.Kill(true); throw new InvalidOperationException("FAIL: client-registration did not finish within 120 s"); }
        return new(process.ExitCode, output.Result, error.Result);
    }

    static Run Cmd(Dictionary<string, string?>? env, params string[] args) => Product(env, ["client-registration", .. args]);

    static Run Status(string client, string? root, string? claudeConfigDir = null)
    {
        var env = claudeConfigDir is null ? null : new Dictionary<string, string?> { ["CLAUDE_CONFIG_DIR"] = claudeConfigDir };
        return root is null ? Cmd(env, "status", "--client", client) : Cmd(env, "status", "--client", client, "--config-root", root);
    }

    static string Profile(string directory, string name) { string path = Path.Combine(directory, name); Directory.CreateDirectory(path); return path; }
    static void WriteClaude(string profile, string json) => File.WriteAllText(Path.Combine(profile, ".claude.json"), json, new UTF8Encoding(false));
    static string AntigravityFile(string profile) => Path.Combine(profile, ".gemini", "config", "mcp_config.json");
    static void WriteAntigravity(string profile, string json)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(AntigravityFile(profile))!);
        File.WriteAllText(AntigravityFile(profile), json, new UTF8Encoding(false));
    }
    static string Entry(string command) => JsonSerializer.Serialize(new { command, args = new[] { "serve" } });
    static JsonObject ReadJson(string file) => JsonNode.Parse(File.ReadAllText(file))!.AsObject();
    static string Hash(string file) => File.Exists(file) ? Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(file))) : "absent";
    static int Count(string directory) => Directory.Exists(directory) ? Directory.EnumerateFiles(directory, "*", SearchOption.AllDirectories).Count() : 0;
    static string Backups => Path.Combine(stateDir, "registration-backups");
    static string StateFile => Path.Combine(stateDir, "client-registrations.json");
    static string[] LocalArgs => ["serve", "--access", "local"];
    static JsonNode? Record(string client, string configPath)
        => File.Exists(StateFile) ? ReadJson(StateFile)["registrations"]!.AsArray().FirstOrDefault(r => (string?)r!["client"] == client && string.Equals((string?)r["configPath"], configPath, StringComparison.OrdinalIgnoreCase)) : null;

    static Dictionary<string, string?> Fake(string kind, string log, string? fail = null) => new() { [FakeClientVariable] = kind, [FakeLogVariable] = log, [FakeFailVariable] = fail };
    static string[] Calls(string log) => File.Exists(log) ? File.ReadAllLines(log).Select(l => string.Join(' ', JsonNode.Parse(l)!["args"]!.AsArray().Select(a => (string?)a))).ToArray() : [];

    public static Task RunAsync(string directory)
    {
        if (Directory.Exists(directory)) throw new ArgumentException("Use a fresh client registration evidence directory");
        Directory.CreateDirectory(directory);
        stateDir = Path.Combine(directory, "state");
        roaming = Profile(directory, "sandbox-appdata");
        local = Profile(directory, "sandbox-localappdata");
        string realState = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Folira", "client-registrations.json");
        string realStateBefore = Hash(realState);
        string product = Path.GetFullPath(Office.ProductExecutable);

        StatusChecks(directory, product);
        AntigravityChecks(directory, product);
        ClaudeDesktopChecks(directory, product);
        string fake = Environment.ProcessPath ?? "";
        if (!fake.EndsWith("folira-verify.exe", StringComparison.OrdinalIgnoreCase))
            throw new InvalidOperationException("FAIL: the fake client CLI needs the published folira-verify.exe, not " + Path.GetFileName(fake));
        ClaudeCodeChecks(directory, product, fake);
        CodexChecks(directory, product, fake);
        AdoptChecks(directory, product, fake);
        UsageChecks(directory);
        RealClientChecks(product);

        Check(Hash(realState) == realStateBefore, "the real %LOCALAPPDATA%\\Folira registration record is unchanged (every run used FOLIRA_REGISTRATION_DIR)");
        return Task.CompletedTask;
    }

    // Read-only status, as before register and remove existed.
    static void StatusChecks(string directory, string product)
    {
        string configured = Profile(directory, "claude-configured");
        WriteClaude(configured, $$$"""{"numStartups":3,"mcpServers":{"other":{"command":"C:\\Tools\\other.exe"},"folira":{{{Entry(product)}}}}}""");
        var run = Status("claude", configured);
        var json = run.Json;
        Check(run.ExitCode == 0 && run.State == "configured" && json.GetProperty("success").GetBoolean() && json.GetProperty("connection").GetString() == "not_checked"
            && json.GetProperty("commandExists").GetBoolean() && json.GetProperty("commandMatchesEngine").GetBoolean() && json.GetProperty("scope").GetString() == "user"
            && json.GetProperty("configPath").GetString() == Path.Combine(configured, ".claude.json"), "claude: user-scope folira entry is configured, starts this engine, connection not checked: " + run);
        Check(run.Message.Contains("Connection is not checked", StringComparison.Ordinal), "claude: message separates configured from connected");
        Check(run.Owned == false && json.GetProperty("command").GetString() == product, "claude: an entry Folira's register did not write is owned false and names its command");

        string stale = Profile(directory, "claude-stale");
        WriteClaude(stale, $$$"""{"mcpServers":{"folira":{{{Entry(Path.Combine(directory, "missing", "folira.exe"))}}}}}""");
        run = Status("claude", stale);
        Check(run.ExitCode == 0 && run.State == "configured" && !run.Json.GetProperty("commandExists").GetBoolean() && !run.Json.GetProperty("commandMatchesEngine").GetBoolean(), "claude: an entry pointing to a missing folira.exe is configured but flagged: " + run);

        run = Status("claude", Profile(directory, "claude-missing"));
        Check(run.ExitCode == 0 && run.State == "not_configured" && run.Json.GetProperty("success").GetBoolean() && run.Json.TryGetProperty("owned", out var owned) && owned.ValueKind == JsonValueKind.Null, "claude: no configuration file is not_configured, owned null: " + run);

        string other = Profile(directory, "claude-other");
        WriteClaude(other, """{"mcpServers":{"other":{"command":"C:\\Tools\\other.exe"}}}""");
        run = Status("claude", other);
        Check(run.ExitCode == 0 && run.State == "not_configured" && run.Json.GetProperty("localScopeProjects").GetInt32() == 0, "claude: other servers only is not_configured: " + run);

        string localScope = Profile(directory, "claude-local");
        WriteClaude(localScope, """{"projects":{"D:\\Work":{"mcpServers":{"folira":""" + Entry(product) + """}},"D:\\Other":{"mcpServers":{}}}}""");
        run = Status("claude", localScope);
        Check(run.ExitCode == 0 && run.State == "configured_local_scope" && run.Json.GetProperty("localScopeProjects").GetInt32() == 1, "claude: local-scope-only entries are reported as such: " + run);

        string malformed = Profile(directory, "claude-malformed");
        WriteClaude(malformed, "{\n  \"mcpServers\": {\n    \"folira\": { \"command\": \"" + Secret + "\" ,,\n}");
        run = Status("claude", malformed);
        Check(run.ExitCode == 1 && run.State == "unreadable" && run.Code == "client_config_unreadable" && !run.Json.GetProperty("success").GetBoolean()
            && run.Message.Contains("line ", StringComparison.Ordinal) && run.Json.TryGetProperty("action", out _), "claude: malformed JSON is unreadable with its line: " + run);
        Check(!run.Leaks, "claude: an unreadable file's content is not echoed");

        string array = Profile(directory, "claude-array");
        WriteClaude(array, "[1,2]");
        run = Status("claude", array);
        Check(run.ExitCode == 1 && run.State == "unreadable", "claude: a non-object root is unreadable: " + run);

        string remote = Profile(directory, "claude-unrecognized");
        WriteClaude(remote, """{"mcpServers":{"folira":{"type":"http","url":"https://""" + Secret + """.invalid"}}}""");
        run = Status("claude", remote);
        Check(run.ExitCode == 0 && run.State == "unrecognized_entry" && run.Json.TryGetProperty("action", out _) && !run.Leaks, "claude: a folira entry without command is unrecognized, not configured: " + run);

        string listServers = Profile(directory, "claude-servers-list");
        WriteClaude(listServers, """{"mcpServers":[{"name":"folira"}]}""");
        run = Status("claude", listServers);
        Check(run.ExitCode == 0 && run.State == "unrecognized_entry", "claude: mcpServers that is not an object is unrecognized: " + run);

        // Without --config-root the CLAUDE_CONFIG_DIR rule of register-claude.ps1 applies.
        run = Status("claude", null, configured);
        Check(run.ExitCode == 0 && run.State == "configured" && run.Json.GetProperty("configPath").GetString() == Path.Combine(configured, ".claude.json"), "claude: CLAUDE_CONFIG_DIR selects the configuration file: " + run);

        string antigravity = Profile(directory, "antigravity-configured");
        WriteAntigravity(antigravity, """{"mcpServers":{"folira":""" + Entry(product) + "}}");
        run = Status("antigravity", antigravity);
        Check(run.ExitCode == 0 && run.State == "configured" && run.Json.GetProperty("commandMatchesEngine").GetBoolean() && run.Json.GetProperty("connection").GetString() == "not_checked"
            && run.Json.GetProperty("configPath").GetString() == AntigravityFile(antigravity) && !run.Json.TryGetProperty("localScopeProjects", out _), "antigravity: mcp_config.json folira entry is configured: " + run);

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

        // Read-only: status leaves every fixture byte-identical.
        string[] watched = [configured, malformed, antigravity];
        var before = watched.SelectMany(Hashes).ToList();
        Status("claude", configured); Status("claude", malformed); Status("antigravity", antigravity);
        Check(before.Count > 0 && before.SequenceEqual(watched.SelectMany(Hashes)) && !File.Exists(StateFile), "status writes no configuration file and no registration record");
    }

    static void AntigravityChecks(string directory, string product)
    {
        // Register into an absent configuration: the file and its folders are created.
        string fresh = Profile(directory, "ag-absent");
        var run = Cmd(null, "register", "--client", "antigravity", "--config-root", fresh);
        Check(run.ExitCode == 0 && run.State == "registered" && run.Owned == true && run.Json.GetProperty("command").GetString() == product && run.Args.SequenceEqual(LocalArgs)
            && !run.Json.TryGetProperty("backup", out _) && run.Json.GetProperty("connection").GetString() == "not_checked", "antigravity: register into an absent configuration creates it, local access by default: " + run);
        Check(JsonNode.DeepEquals(ReadJson(AntigravityFile(fresh))["mcpServers"]!["folira"], new JsonObject { ["command"] = product, ["args"] = new JsonArray("serve", "--access", "local") }), "antigravity: the written entry is command + args");
        var record = Record("antigravity", AntigravityFile(fresh));
        Check(record is not null && (string?)record["engine"] == product && record["previousEntry"] is null && File.Exists(StateFile), "antigravity: the registration record names the engine and the entry, in FOLIRA_REGISTRATION_DIR");
        run = Status("antigravity", fresh);
        Check(run.State == "configured" && run.Owned == true && run.Json.GetProperty("commandMatchesEngine").GetBoolean(), "antigravity: status reports the entry as owned: " + run);
        string hash = Hash(AntigravityFile(fresh));
        int backups = Count(Backups);
        run = Cmd(null, "register", "--client", "antigravity", "--config-root", fresh);
        Check(run.ExitCode == 0 && run.State == "unchanged" && Hash(AntigravityFile(fresh)) == hash && Count(Backups) == backups, "antigravity: registering the same entry again writes nothing: " + run);

        // Register preserves every other server and key, and keeps a backup of the old file.
        string keep = Profile(directory, "ag-preserve");
        string original = "{\n  \"theme\": \"dark\",\n  \"mcpServers\": {\n    \"other\": { \"command\": \"C:\\\\Tools\\\\other.exe\", \"args\": [\"--x\"], \"env\": { \"TOKEN\": \"" + Secret + "\" } },\n    \"remote\": { \"serverUrl\": \"https://example.invalid/mcp\" }\n  },\n  \"zzz\": [1, 2.50, { \"caf\u00e9\": \"\u00fc\" }]\n}\n".Replace("\n", "\r\n");
        // Written with a UTF-8 byte order mark and CRLF line endings, which register keeps.
        byte[] originalBytes = [.. "\uFEFF"u8, .. Encoding.UTF8.GetBytes(original)];
        Directory.CreateDirectory(Path.GetDirectoryName(AntigravityFile(keep))!);
        File.WriteAllBytes(AntigravityFile(keep), originalBytes);
        var before = ReadJson(AntigravityFile(keep));
        string allowed = Profile(directory, "ag-allowed");
        run = Cmd(null, "register", "--client", "antigravity", "--config-root", keep, "--access", "restricted", "--allow", allowed, "--deny", Path.Combine(allowed, "Private"));
        Check(run.ExitCode == 0 && run.State == "registered" && run.Args.SequenceEqual(["serve", "--access", "restricted", "--allow", allowed, "--deny", Path.Combine(allowed, "Private")]) && !run.Leaks,
            "antigravity: register with restricted access writes the validated policy and does not echo other servers: " + run);
        var after = ReadJson(AntigravityFile(keep));
        Check(after.Select(p => p.Key).SequenceEqual(before.Select(p => p.Key)) && JsonNode.DeepEquals(after["theme"], before["theme"]) && JsonNode.DeepEquals(after["zzz"], before["zzz"])
            && JsonNode.DeepEquals(after["mcpServers"]!["other"], before["mcpServers"]!["other"]) && JsonNode.DeepEquals(after["mcpServers"]!["remote"], before["mcpServers"]!["remote"])
            && after["mcpServers"]!.AsObject().Select(p => p.Key).SequenceEqual(["other", "remote", "folira"]), "antigravity: other servers and keys are identical and keep their order");
        string text = File.ReadAllText(AntigravityFile(keep));
        byte[] written = File.ReadAllBytes(AntigravityFile(keep));
        Check(text.Contains("2.50", StringComparison.Ordinal) && text.Contains("caf\u00e9", StringComparison.Ordinal) && text.EndsWith("\r\n", StringComparison.Ordinal) && !text.Replace("\r\n", "").Contains('\n')
            && written.AsSpan().StartsWith("\uFEFF"u8), "antigravity: number text, non-ASCII text, the byte order mark, CRLF line endings and the final newline are kept");
        string backup = run.Json.GetProperty("backup").GetString()!;
        Check(backup.StartsWith(Backups, StringComparison.OrdinalIgnoreCase) && File.ReadAllBytes(backup).AsSpan().SequenceEqual(originalBytes), "antigravity: the backup in the registration directory holds the file as it was: " + backup);

        // An owned entry is updated in place when the policy changes.
        run = Cmd(null, "register", "--client", "antigravity", "--config-root", keep);
        Check(run.ExitCode == 0 && run.State == "updated" && run.Args.SequenceEqual(LocalArgs) && JsonNode.DeepEquals(ReadJson(AntigravityFile(keep))["mcpServers"]!["other"], before["mcpServers"]!["other"]), "antigravity: an owned entry is updated: " + run);
        run = Cmd(null, "remove", "--client", "antigravity", "--config-root", keep);
        after = ReadJson(AntigravityFile(keep));
        Check(run.ExitCode == 0 && run.State == "removed" && after["mcpServers"]!.AsObject().Select(p => p.Key).SequenceEqual(["other", "remote"]) && JsonNode.DeepEquals(after["zzz"], before["zzz"])
            && Record("antigravity", AntigravityFile(keep)) is null && File.Exists(run.Json.GetProperty("backup").GetString()), "antigravity: remove deletes only the owned entry and its record: " + run);
        run = Cmd(null, "remove", "--client", "antigravity", "--config-root", keep);
        Check(run.ExitCode == 0 && run.State == "not_configured" && run.Json.GetProperty("success").GetBoolean(), "antigravity: removing again is not_configured, exit 0: " + run);

        // A foreign entry is never hijacked: conflict unless --replace.
        string foreign = Profile(directory, "ag-foreign");
        WriteAntigravity(foreign, """{"mcpServers":{"folira":{"command":"C:\\Old\\folira.exe","args":["serve"]},"other":{"command":"C:\\Tools\\other.exe"}}}""");
        hash = Hash(AntigravityFile(foreign));
        run = Cmd(null, "register", "--client", "antigravity", "--config-root", foreign);
        Check(run.ExitCode == 2 && run.State == "conflict" && run.Code == "registration_conflict" && run.Owned == false && run.Message.Contains("C:\\Old\\folira.exe", StringComparison.Ordinal)
            && run.Json.GetProperty("action").GetString()!.Contains("--replace", StringComparison.Ordinal) && Hash(AntigravityFile(foreign)) == hash, "antigravity: a foreign entry is a conflict naming its command, file unchanged: " + run);
        run = Cmd(null, "remove", "--client", "antigravity", "--config-root", foreign);
        Check(run.ExitCode == 2 && run.State == "preserved" && run.Code == "entry_not_owned" && Hash(AntigravityFile(foreign)) == hash, "antigravity: remove preserves a foreign entry: " + run);
        run = Cmd(null, "register", "--client", "antigravity", "--config-root", foreign, "--replace");
        record = Record("antigravity", AntigravityFile(foreign));
        Check(run.ExitCode == 0 && run.State == "replaced" && run.Message.Contains("C:\\Old\\folira.exe", StringComparison.Ordinal) && (string?)record?["previousEntry"]?["command"] == "C:\\Old\\folira.exe"
            && JsonNode.DeepEquals(ReadJson(AntigravityFile(foreign))["mcpServers"]!["other"], JsonNode.Parse("""{"command":"C:\\Tools\\other.exe"}""")), "antigravity: --replace replaces it and keeps the previous entry in the record: " + run);
        run = Cmd(null, "remove", "--client", "antigravity", "--config-root", foreign);
        Check(run.ExitCode == 0 && run.State == "removed" && ReadJson(AntigravityFile(foreign))["mcpServers"]!.AsObject().Select(p => p.Key).SequenceEqual(["other"]), "antigravity: remove after --replace removes the owned entry: " + run);

        // An owned entry changed afterwards is no longer Folira's.
        string modified = Profile(directory, "ag-modified");
        Cmd(null, "register", "--client", "antigravity", "--config-root", modified);
        var config = ReadJson(AntigravityFile(modified));
        config["mcpServers"]!["folira"]!["args"] = new JsonArray("serve", "--access", "local", "--max-source-bytes", "999");
        File.WriteAllText(AntigravityFile(modified), config.ToJsonString());
        hash = Hash(AntigravityFile(modified));
        run = Status("antigravity", modified);
        Check(run.State == "configured" && run.Owned == false, "antigravity: an owned entry the user changed is no longer owned: " + run);
        run = Cmd(null, "remove", "--client", "antigravity", "--config-root", modified);
        Check(run.ExitCode == 2 && run.State == "preserved" && run.Code == "entry_not_owned" && Hash(AntigravityFile(modified)) == hash, "antigravity: remove refuses a modified entry: " + run);
        run = Cmd(null, "register", "--client", "antigravity", "--config-root", modified);
        Check(run.ExitCode == 2 && run.State == "conflict" && Hash(AntigravityFile(modified)) == hash, "antigravity: register refuses to overwrite a modified entry: " + run);

        // An entry another Folira copy registered is that copy's to change.
        string portable = Profile(directory, "ag-other-copy");
        const string Portable = "C:\\Portable\\Folira\\folira.exe";
        WriteAntigravity(portable, JsonSerializer.Serialize(new { mcpServers = new { folira = new { command = Portable, args = new[] { "serve" } } } }));
        AddRecord("antigravity", AntigravityFile(portable), Portable, new JsonObject { ["command"] = Portable, ["args"] = new JsonArray("serve") });
        hash = Hash(AntigravityFile(portable));
        run = Status("antigravity", portable);
        Check(run.State == "configured" && run.Owned == true && !run.Json.GetProperty("commandMatchesEngine").GetBoolean(), "antigravity: an entry another Folira copy registered is owned, not by this engine: " + run);
        run = Cmd(null, "register", "--client", "antigravity", "--config-root", portable);
        Check(run.ExitCode == 2 && run.State == "conflict" && run.Owned == true && run.Message.Contains("another Folira copy", StringComparison.Ordinal) && Hash(AntigravityFile(portable)) == hash, "antigravity: register does not hijack another copy's entry: " + run);
        run = Cmd(null, "remove", "--client", "antigravity", "--config-root", portable);
        Check(run.ExitCode == 2 && run.State == "preserved" && run.Code == "entry_owned_by_other_copy" && Hash(AntigravityFile(portable)) == hash, "antigravity: remove leaves another copy's entry: " + run);

        // Unusable files are refused before any write.
        int files = Count(Backups);
        foreach (var (name, content, code) in new[]
        {
            ("ag-invalid", "{ \"mcpServers\": { \"other\": " + Secret, "client_config_unreadable"),
            ("ag-array", "[1,2]", "client_config_unreadable"),
            ("ag-duplicate", """{"mcpServers":{"folira":{"command":"a"},"folira":{"command":"b"}}}""", "client_config_unreadable"),
            ("ag-servers-list", """{"mcpServers":[{"name":"other"}]}""", "client_config_unrecognized"),
        })
        {
            string profile = Profile(directory, name);
            WriteAntigravity(profile, content);
            hash = Hash(AntigravityFile(profile));
            run = Cmd(null, "register", "--client", "antigravity", "--config-root", profile);
            Check(run.ExitCode == 1 && !run.Json.GetProperty("success").GetBoolean() && run.Code == code && Hash(AntigravityFile(profile)) == hash && !run.Leaks && Record("antigravity", AntigravityFile(profile)) is null,
                $"antigravity: {name} is refused with {code}, nothing written: " + run);
        }
        string oversized = Profile(directory, "ag-oversized");
        Directory.CreateDirectory(Path.GetDirectoryName(AntigravityFile(oversized))!);
        using (var stream = new FileStream(AntigravityFile(oversized), FileMode.CreateNew)) stream.SetLength(ClientRegistration.MaxConfigBytes + 1);
        run = Cmd(null, "register", "--client", "antigravity", "--config-root", oversized);
        Check(run.ExitCode == 1 && run.Code == "client_config_unreadable" && run.Message.Contains("larger than", StringComparison.Ordinal) && new FileInfo(AntigravityFile(oversized)).Length == ClientRegistration.MaxConfigBytes + 1,
            "antigravity: a configuration above the size bound is refused: " + run);
        File.Delete(AntigravityFile(oversized));
        Check(Count(Backups) == files, "antigravity: refused files leave no backup");

        // Policy validation and the elevation rule apply before any client is touched.
        string untouched = Profile(directory, "ag-untouched");
        string state = Hash(StateFile);
        foreach (var (label, extra, code) in new[]
        {
            ("restricted access without --allow", new[] { "--access", "restricted" }, "roots_required"),
            ("an --allow directory that does not exist", new[] { "--allow", Path.Combine(directory, "no-such-folder") }, "invalid_root"),
            ("local access combined with --allow", new[] { "--access", "local", "--allow", allowed }, "invalid_access"),
            ("a relative --deny path", new[] { "--deny", "relative\\dir" }, "invalid_path"),
        })
        {
            run = Cmd(null, ["register", "--client", "antigravity", "--config-root", untouched, .. extra]);
            Check(run.ExitCode == 1 && run.Code == code && !Directory.Exists(Path.Combine(untouched, ".gemini")) && Hash(StateFile) == state, $"register: {label} fails with {code} before any write: " + run);
        }
        var elevated = new Dictionary<string, string?> { [RegistrationState.AssumeElevatedVariable] = "1" };
        string freshHash = Hash(AntigravityFile(fresh));
        foreach (string action in new[] { "register", "remove" })
        {
            run = Cmd(elevated, action, "--client", "antigravity", "--config-root", fresh);
            Check(run.ExitCode == 1 && run.Code == "elevated_process" && run.Json.GetProperty("action").GetString()!.Contains("normal", StringComparison.Ordinal) && Hash(StateFile) == state && Hash(AntigravityFile(fresh)) == freshHash,
                $"{action}: an elevated process is refused before any change: " + run);
        }
        Check(Record("antigravity", AntigravityFile(fresh)) is not null, "elevated refusals left the owned entry's record in place");
        run = Cmd(elevated, "status", "--client", "antigravity", "--config-root", fresh);
        Check(run.ExitCode == 0 && run.State == "configured" && run.Owned == true, "status: still allowed in an elevated process: " + run);

        // FOLIRA_REGISTRATION_DIR selects where ownership is recorded.
        string otherState = Path.Combine(directory, "state-other");
        string separate = Profile(directory, "ag-other-state");
        run = Cmd(new() { [RegistrationState.DirectoryVariable] = otherState }, "register", "--client", "antigravity", "--config-root", separate);
        Check(run.ExitCode == 0 && File.Exists(Path.Combine(otherState, "client-registrations.json")) && Record("antigravity", AntigravityFile(separate)) is null, "FOLIRA_REGISTRATION_DIR moves the registration record: " + run);
        run = Status("antigravity", separate);
        Check(run.Owned == false, "ownership is per registration directory: another record does not own the entry: " + run);
        run = Cmd(new() { [RegistrationState.DirectoryVariable] = "relative\\state" }, "register", "--client", "antigravity", "--config-root", separate);
        Check(run.ExitCode == 1 && run.Code == "invalid_registration_dir", "a relative FOLIRA_REGISTRATION_DIR is refused: " + run);
    }

    static void AddRecord(string client, string configPath, string engine, JsonNode entry)
    {
        Directory.CreateDirectory(stateDir);
        var root = File.Exists(StateFile) ? ReadJson(StateFile) : new JsonObject { ["schemaVersion"] = 1, ["registrations"] = new JsonArray() };
        root["registrations"]!.AsArray().Add(new JsonObject { ["client"] = client, ["configPath"] = configPath, ["engine"] = engine, ["entry"] = entry, ["registeredAt"] = DateTimeOffset.UtcNow, ["previousEntry"] = null, ["backup"] = null });
        File.WriteAllText(StateFile, root.ToJsonString());
    }

    static void ClaudeDesktopChecks(string directory, string product)
    {
        // --config-root names the directory of claude_desktop_config.json.
        string root = Profile(directory, "claude-desktop");
        string file = Path.Combine(root, "claude_desktop_config.json");
        File.WriteAllText(file, """{"mcpServers":{"other":{"command":"C:\\Tools\\other.exe","env":{"TOKEN":"SYNTHETIC-SECRET-7f3a"}}},"preferences":{"sidebarMode":"chat","quickEntry":false},"coworkUserFilesPath":"D:\\Cowork"}""");
        var before = ReadJson(file);
        var run = Cmd(null, "register", "--client", "claude-desktop", "--config-root", root);
        var after = ReadJson(file);
        Check(run.ExitCode == 0 && run.State == "registered" && run.Json.GetProperty("configPath").GetString() == file && !run.Leaks
            && JsonNode.DeepEquals(after["preferences"], before["preferences"]) && JsonNode.DeepEquals(after["coworkUserFilesPath"], before["coworkUserFilesPath"])
            && JsonNode.DeepEquals(after["mcpServers"]!["other"], before["mcpServers"]!["other"]) && JsonNode.DeepEquals(after["mcpServers"]!["folira"], new JsonObject { ["command"] = product, ["args"] = new JsonArray("serve", "--access", "local") }),
            "claude-desktop: register adds only mcpServers.folira and keeps preferences and other servers: " + run);
        run = Status("claude-desktop", root);
        Check(run.State == "configured" && run.Owned == true, "claude-desktop: status reports the owned entry: " + run);
        run = Cmd(null, "remove", "--client", "claude-desktop", "--config-root", root);
        after = ReadJson(file);
        Check(run.ExitCode == 0 && run.State == "removed" && after["mcpServers"]!.AsObject().Select(p => p.Key).SequenceEqual(["other"]) && JsonNode.DeepEquals(after["preferences"], before["preferences"]), "claude-desktop: remove keeps everything else: " + run);

        // Discovery without --config-root: APPDATA and LOCALAPPDATA point into this sandbox.
        string Sandbox(string name, out Dictionary<string, string?> env)
        {
            string box = Profile(directory, name);
            env = new() { ["APPDATA"] = Profile(box, "Roaming"), ["LOCALAPPDATA"] = Profile(box, "Local") };
            return box;
        }
        Sandbox("cd-none", out var none);
        run = Cmd(none, "status", "--client", "claude-desktop");
        Check(run.ExitCode == 0 && run.State == "not_configured", "claude-desktop: no app data is not_configured: " + run);
        run = Cmd(none, "register", "--client", "claude-desktop");
        Check(run.ExitCode == 1 && run.Code == "client_not_found", "claude-desktop: register without the app is client_not_found: " + run);
        run = Cmd(none, "remove", "--client", "claude-desktop");
        Check(run.ExitCode == 0 && run.State == "not_configured", "claude-desktop: remove without the app is not_configured: " + run);

        string single = Sandbox("cd-single", out var one);
        Directory.CreateDirectory(Path.Combine(single, "Roaming", "Claude"));
        string packaged = Path.Combine(single, "Local", "Claude-Data", "claude_test", "claude_desktop_config.json");
        Directory.CreateDirectory(Path.GetDirectoryName(packaged)!);
        File.WriteAllText(packaged, """{"preferences":{}}""");
        run = Cmd(one, "status", "--client", "claude-desktop");
        Check(run.ExitCode == 0 && run.State == "not_configured" && run.Json.GetProperty("configPath").GetString() == packaged, "claude-desktop: the one existing configuration file is used: " + run);

        string both = Sandbox("cd-ambiguous", out var two);
        string classic = Path.Combine(both, "Roaming", "Claude", "claude_desktop_config.json");
        string current = Path.Combine(both, "Local", "Claude-Data", "claude_test", "claude_desktop_config.json");
        foreach (string path in new[] { classic, current }) { Directory.CreateDirectory(Path.GetDirectoryName(path)!); File.WriteAllText(path, """{"mcpServers":{}}"""); }
        string hashes = Hash(classic) + Hash(current);
        run = Cmd(two, "status", "--client", "claude-desktop");
        Check(run.ExitCode == 1 && run.State == "ambiguous" && run.Code == "client_config_ambiguous" && run.Json.GetProperty("candidates").GetArrayLength() == 2, "claude-desktop: two configuration files are ambiguous: " + run);
        run = Cmd(two, "register", "--client", "claude-desktop");
        Check(run.ExitCode == 1 && run.Code == "client_config_ambiguous" && Hash(classic) + Hash(current) == hashes, "claude-desktop: register refuses an ambiguous location without writing: " + run);
        run = Cmd(two, "register", "--client", "claude-desktop", "--config-root", Path.GetDirectoryName(current)!);
        Check(run.ExitCode == 0 && run.State == "registered" && Hash(classic) + Hash(current) != hashes && ReadJson(classic)["mcpServers"]!.AsObject().Count == 0, "claude-desktop: --config-root resolves the ambiguity: " + run);
    }

    static void ClaudeCodeChecks(string directory, string product, string fake)
    {
        string log = Path.Combine(directory, "fake-claude.log");
        var env = Fake("claude", log);
        string profile = Profile(directory, "cc-register");
        string original = """{"numStartups":3,"mcpServers":{"other":{"type":"stdio","command":"C:\\Tools\\other.exe","args":[],"env":{"TOKEN":"SYNTHETIC-SECRET-7f3a"}}},"projects":{"D:\\Work":{"allowedTools":[]}}}""";
        WriteClaude(profile, original);
        var before = ReadJson(Path.Combine(profile, ".claude.json"));
        var run = Cmd(env, "register", "--client", "claude", "--config-root", profile, "--client-exe", fake);
        var after = ReadJson(Path.Combine(profile, ".claude.json"));
        string[] calls = Calls(log);
        Check(run.ExitCode == 0 && run.State == "registered" && run.Owned == true && run.Json.GetProperty("clientExe").GetString() == fake && !run.Leaks
            && calls.SequenceEqual([$"mcp add-json --scope user folira {new JsonObject { ["type"] = "stdio", ["command"] = product, ["args"] = new JsonArray("serve", "--access", "local") }.ToJsonString()}"]),
            "claude: register calls only `claude mcp add-json --scope user folira <json>` with the JSON as an argument: " + run);
        Check((string?)JsonNode.Parse(File.ReadAllLines(log)[0])!["home"] == profile, "claude: --config-root reaches the CLI as CLAUDE_CONFIG_DIR");
        Check(JsonNode.DeepEquals(after["mcpServers"]!["other"], before["mcpServers"]!["other"]) && JsonNode.DeepEquals(after["projects"], before["projects"]) && File.ReadAllText(run.Json.GetProperty("backup").GetString()!) == original,
            "claude: other servers and projects are unchanged and the backup holds the old file");
        run = Status("claude", profile);
        Check(run.State == "configured" && run.Owned == true && run.Json.GetProperty("commandMatchesEngine").GetBoolean(), "claude: status reports the entry as owned: " + run);
        run = Cmd(env, "register", "--client", "claude", "--config-root", profile, "--client-exe", fake);
        Check(run.ExitCode == 0 && run.State == "unchanged" && Calls(log).Length == 1, "claude: an identical entry is not rewritten and the CLI is not called: " + run);
        run = Cmd(env, "remove", "--client", "claude", "--config-root", profile, "--client-exe", fake);
        Check(run.ExitCode == 0 && run.State == "removed" && Calls(log)[^1] == "mcp remove --scope user folira" && ReadJson(Path.Combine(profile, ".claude.json"))["mcpServers"]!.AsObject().Select(p => p.Key).SequenceEqual(["other"]),
            "claude: remove calls `claude mcp remove --scope user folira`: " + run);
        int count = Calls(log).Length;
        run = Cmd(env, "remove", "--client", "claude", "--config-root", profile, "--client-exe", fake);
        Check(run.ExitCode == 0 && run.State == "not_configured" && Calls(log).Length == count, "claude: removing again is not_configured without calling the CLI: " + run);

        // A foreign entry: conflict without a CLI call; --replace removes it and adds Folira's;
        // a failed add puts the previous entry back.
        string foreign = Profile(directory, "cc-foreign");
        WriteClaude(foreign, """{"mcpServers":{"folira":{"type":"stdio","command":"C:\\Old\\folira.exe","args":["serve"]},"other":{"command":"C:\\Tools\\other.exe"}}}""");
        string file = Path.Combine(foreign, ".claude.json");
        var old = ReadJson(file)["mcpServers"]!["folira"]!.DeepClone();
        string hash = Hash(file);
        count = Calls(log).Length;
        run = Cmd(env, "register", "--client", "claude", "--config-root", foreign, "--client-exe", fake);
        Check(run.ExitCode == 2 && run.State == "conflict" && run.Message.Contains("C:\\Old\\folira.exe", StringComparison.Ordinal) && Hash(file) == hash && Calls(log).Length == count, "claude: a foreign entry is a conflict and the CLI is not called: " + run);
        run = Cmd(Fake("claude", log, "add-json"), "register", "--client", "claude", "--config-root", foreign, "--client-exe", fake, "--replace");
        Check(run.ExitCode == 1 && run.Code == "client_cli_failed" && run.Message.Contains("restored", StringComparison.Ordinal) && JsonNode.DeepEquals(ReadJson(file)["mcpServers"]!["folira"], old)
            && Record("claude", file) is null && File.Exists(run.Json.GetProperty("backup").GetString()), "claude: a failed add restores the previous entry, records nothing and names the backup: " + run);
        count = Calls(log).Length;
        run = Cmd(env, "register", "--client", "claude", "--config-root", foreign, "--client-exe", fake, "--replace");
        Check(run.ExitCode == 0 && run.State == "replaced" && Calls(log)[count..].Select(c => string.Join(' ', c.Split(' ').Take(2))).SequenceEqual(["mcp remove", "mcp add-json"])
            && JsonNode.DeepEquals(Record("claude", file)?["previousEntry"], old) && ReadJson(file)["mcpServers"]!["other"] is not null, "claude: --replace removes then adds and records the previous entry: " + run);

        // CLI discovery failures name what to pass.
        string needsCli = Profile(directory, "cc-no-cli");
        WriteClaude(needsCli, "{}");
        hash = Hash(Path.Combine(needsCli, ".claude.json"));
        run = Cmd(env, "register", "--client", "claude", "--config-root", needsCli, "--client-exe", Path.Combine(directory, "no-such", "claude.exe"));
        Check(run.ExitCode == 1 && run.Code == "client_cli_not_found" && Hash(Path.Combine(needsCli, ".claude.json")) == hash, "claude: a missing --client-exe is client_cli_not_found: " + run);
        string shim = Path.Combine(Profile(directory, "cc-shim"), "claude.cmd");
        File.WriteAllText(shim, "@echo off\r\n");
        run = Cmd(env, "register", "--client", "claude", "--config-root", needsCli, "--client-exe", shim);
        Check(run.ExitCode == 1 && run.Code == "client_cli_unsupported" && Hash(Path.Combine(needsCli, ".claude.json")) == hash, "claude: a .cmd launcher without its npm package is refused, never run through cmd.exe: " + run);
    }

    static void CodexChecks(string directory, string product, string fake)
    {
        string log = Path.Combine(directory, "fake-codex.log");
        var env = Fake("codex", log);
        string home = Profile(directory, "codex-register");
        var run = Cmd(env, "status", "--client", "codex", "--config-root", home, "--client-exe", fake);
        Check(run.ExitCode == 0 && run.State == "not_configured" && Calls(log).Length == 0, "codex: no config.toml is not_configured without starting the CLI: " + run);
        SeedCodex(home, CodexServer("other", "C:\\Tools\\other.exe", [], Secret));
        run = Cmd(env, "register", "--client", "codex", "--config-root", home, "--client-exe", fake);
        string[] calls = Calls(log);
        Check(run.ExitCode == 0 && run.State == "registered" && run.Owned == true && !run.Leaks && calls.Contains($"mcp add folira -- {product} serve --access local") && calls[0] == "mcp list --json",
            "codex: register reads with `codex mcp list --json` and writes with `codex mcp add folira -- <engine> serve ...`: " + run);
        Check((string?)JsonNode.Parse(File.ReadAllLines(log)[0])!["home"] == home && File.Exists(run.Json.GetProperty("backup").GetString()), "codex: --config-root reaches the CLI as CODEX_HOME and config.toml is backed up");
        run = Cmd(env, "status", "--client", "codex", "--config-root", home, "--client-exe", fake);
        Check(run.ExitCode == 0 && run.State == "configured" && run.Owned == true && run.Json.GetProperty("enabled").GetBoolean() && run.Json.GetProperty("commandMatchesEngine").GetBoolean() && !run.Leaks, "codex: status reads the entry through the CLI: " + run);
        run = Cmd(env, "register", "--client", "codex", "--config-root", home, "--client-exe", fake);
        Check(run.ExitCode == 0 && run.State == "unchanged", "codex: an identical entry is unchanged: " + run);
        run = Cmd(env, "remove", "--client", "codex", "--config-root", home, "--client-exe", fake);
        Check(run.ExitCode == 0 && run.State == "removed" && Calls(log).Contains("mcp remove folira") && FakeServers(home).Select(s => (string?)s!["name"]).SequenceEqual(["other"]), "codex: remove calls `codex mcp remove folira` and keeps other servers: " + run);
        run = Cmd(env, "remove", "--client", "codex", "--config-root", home, "--client-exe", fake);
        Check(run.ExitCode == 0 && run.State == "not_configured", "codex: removing again is not_configured: " + run);

        string foreign = Profile(directory, "codex-foreign");
        SeedCodex(foreign, CodexServer("folira", "C:\\Old\\folira.exe", ["serve"]));
        run = Cmd(env, "register", "--client", "codex", "--config-root", foreign, "--client-exe", fake);
        Check(run.ExitCode == 2 && run.State == "conflict" && run.Message.Contains("C:\\Old\\folira.exe", StringComparison.Ordinal) && (string?)FakeServers(foreign)[0]!["transport"]!["command"] == "C:\\Old\\folira.exe", "codex: a foreign entry is a conflict: " + run);
        run = Cmd(env, "remove", "--client", "codex", "--config-root", foreign, "--client-exe", fake);
        Check(run.ExitCode == 2 && run.State == "preserved", "codex: remove preserves a foreign entry: " + run);
        run = Cmd(env, "register", "--client", "codex", "--config-root", foreign, "--client-exe", fake, "--replace");
        Check(run.ExitCode == 0 && run.State == "replaced" && (string?)Record("codex", Path.Combine(foreign, "config.toml"))?["previousEntry"]?["transport"]?["command"] == "C:\\Old\\folira.exe", "codex: --replace replaces it and records the previous entry: " + run);

        // Without a usable CLI, Codex status is unknown and register fails before any change.
        run = Cmd(env, "status", "--client", "codex", "--config-root", foreign, "--client-exe", Path.Combine(directory, "no-such", "codex.exe"));
        Check(run.ExitCode == 0 && run.State == "unknown" && run.Json.GetProperty("success").GetBoolean() && run.Json.TryGetProperty("action", out _), "codex: status without a CLI is unknown, not an error: " + run);
        run = Cmd(env, "register", "--client", "codex", "--config-root", foreign, "--client-exe", Path.Combine(directory, "no-such", "codex.exe"));
        Check(run.ExitCode == 1 && run.Code == "client_cli_not_found", "codex: register without a CLI is client_cli_not_found: " + run);
    }

    // adopt: the installer's upgrade step. Versions of one installation live in sibling folders
    // (installation\app-<version>\folira.exe); here the installation folder is the parent of the
    // product's folder and an older version is a path beside it that only the record names.
    static void AdoptChecks(string directory, string product, string fake)
    {
        string installation = Path.GetDirectoryName(Path.GetDirectoryName(product)!)!;
        string old = Path.Combine(installation, "app-0.0.1-old", "folira.exe");
        const string Portable = "C:\\Portable\\Folira\\folira.exe";
        string allowed = Profile(directory, "adopt-allowed");
        string[] restricted = ["serve", "--access", "restricted", "--allow", allowed];
        JsonObject Entry(string command, string[] args) => new() { ["command"] = command, ["args"] = new JsonArray(args.Select(a => (JsonNode?)a).ToArray()) };
        Run Adopt(string client, string root, params string[] extra) => Cmd(null, ["adopt", "--client", client, "--config-root", root, "--from", installation, .. extra]);

        // An entry an older version of this installation registered moves with its arguments.
        string moved = Profile(directory, "adopt-moved");
        WriteAntigravity(moved, new JsonObject { ["mcpServers"] = new JsonObject { ["folira"] = Entry(old, restricted), ["other"] = new JsonObject { ["command"] = "C:\\Tools\\other.exe" } } }.ToJsonString());
        AddRecord("antigravity", AntigravityFile(moved), old, Entry(old, restricted));
        var run = Adopt("antigravity", moved);
        var record = Record("antigravity", AntigravityFile(moved));
        Check(run.ExitCode == 0 && run.State == "updated" && run.Owned == true && run.Json.GetProperty("command").GetString() == product && run.Args.SequenceEqual(restricted)
            && JsonNode.DeepEquals(ReadJson(AntigravityFile(moved))["mcpServers"]!["folira"], Entry(product, restricted)) && ReadJson(AntigravityFile(moved))["mcpServers"]!["other"] is not null
            && (string?)record?["engine"] == product && File.Exists(run.Json.GetProperty("backup").GetString()), "adopt: an entry an older version of the installation registered moves to this engine with its arguments: " + run);
        run = Status("antigravity", moved);
        Check(run.State == "configured" && run.Owned == true && run.Json.GetProperty("commandMatchesEngine").GetBoolean(), "adopt: the moved entry is owned by this engine: " + run);
        string hash = Hash(AntigravityFile(moved));
        run = Adopt("antigravity", moved);
        Check(run.ExitCode == 0 && run.State == "unchanged" && Hash(AntigravityFile(moved)) == hash, "adopt: adopting again writes nothing: " + run);
        run = Adopt("antigravity", moved, "--register");
        Check(run.ExitCode == 0 && run.State == "unchanged" && run.Args.SequenceEqual(restricted) && Hash(AntigravityFile(moved)) == hash, "adopt --register keeps the access arguments of an entry of this installation: " + run);
        run = Cmd(null, "remove", "--client", "antigravity", "--config-root", moved);
        Check(run.ExitCode == 0 && run.State == "removed", "adopt: this engine can remove the moved entry: " + run);

        // Without an entry adopt changes nothing; --register registers with local access.
        string empty = Profile(directory, "adopt-empty");
        run = Adopt("antigravity", empty);
        Check(run.ExitCode == 0 && run.State == "not_configured" && !File.Exists(AntigravityFile(empty)) && Record("antigravity", AntigravityFile(empty)) is null, "adopt: no entry is not_configured and nothing is written: " + run);
        run = Adopt("antigravity", empty, "--register");
        Check(run.ExitCode == 0 && run.State == "registered" && run.Owned == true && run.Args.SequenceEqual(LocalArgs), "adopt --register registers when there is no entry: " + run);

        // Entries outside the installation are not adopt's business; --register reports the conflict.
        string portable = Profile(directory, "adopt-portable");
        WriteAntigravity(portable, new JsonObject { ["mcpServers"] = new JsonObject { ["folira"] = Entry(Portable, ["serve"]) } }.ToJsonString());
        AddRecord("antigravity", AntigravityFile(portable), Portable, Entry(Portable, ["serve"]));
        hash = Hash(AntigravityFile(portable));
        run = Adopt("antigravity", portable);
        Check(run.ExitCode == 0 && run.State == "other_entry" && run.Owned == true && Hash(AntigravityFile(portable)) == hash, "adopt: an entry another Folira copy registered outside the installation is left unchanged, exit 0: " + run);
        run = Adopt("antigravity", portable, "--register");
        Check(run.ExitCode == 2 && run.State == "conflict" && Hash(AntigravityFile(portable)) == hash, "adopt --register: an entry outside the installation is a conflict, never replaced: " + run);
        string relative = Profile(directory, "adopt-relative");
        WriteAntigravity(relative, new JsonObject { ["mcpServers"] = new JsonObject { ["folira"] = Entry("folira.exe", ["serve"]) } }.ToJsonString());
        run = Adopt("antigravity", relative);
        Check(run.ExitCode == 0 && run.State == "other_entry", "adopt: a command that is not an absolute path is outside the installation: " + run);

        // An entry inside the installation that Folira did not write, or that changed, is preserved.
        string edited = Profile(directory, "adopt-edited");
        WriteAntigravity(edited, new JsonObject { ["mcpServers"] = new JsonObject { ["folira"] = Entry(old, ["serve", "--access", "local", "--max-source-bytes", "999"]) } }.ToJsonString());
        AddRecord("antigravity", AntigravityFile(edited), old, Entry(old, LocalArgs));
        string unrecorded = Profile(directory, "adopt-unrecorded");
        WriteAntigravity(unrecorded, new JsonObject { ["mcpServers"] = new JsonObject { ["folira"] = Entry(old, LocalArgs) } }.ToJsonString());
        foreach (var (label, root) in new[] { ("an edited entry", edited), ("an entry without a record", unrecorded) })
        {
            hash = Hash(AntigravityFile(root));
            run = Adopt("antigravity", root);
            Check(run.ExitCode == 2 && run.State == "preserved" && run.Code == "entry_not_owned" && run.Message.Contains(old, StringComparison.Ordinal) && Hash(AntigravityFile(root)) == hash, $"adopt: {label} of the installation is preserved, exit 2: " + run);
            run = Adopt("antigravity", root, "--register");
            Check(run.ExitCode == 2 && run.State == "preserved" && Hash(AntigravityFile(root)) == hash, $"adopt --register: {label} of the installation stays preserved: " + run);
        }

        // Claude Code and Codex move through their CLIs.
        string log = Path.Combine(directory, "fake-adopt.log");
        string claude = Profile(directory, "adopt-claude");
        var claudeEntry = new JsonObject { ["type"] = "stdio", ["command"] = old, ["args"] = new JsonArray("serve", "--access", "local") };
        WriteClaude(claude, new JsonObject { ["mcpServers"] = new JsonObject { ["folira"] = claudeEntry.DeepClone() } }.ToJsonString());
        AddRecord("claude", Path.Combine(claude, ".claude.json"), old, claudeEntry);
        run = Cmd(Fake("claude", log), "adopt", "--client", "claude", "--config-root", claude, "--client-exe", fake, "--from", installation);
        Check(run.ExitCode == 0 && run.State == "updated" && Calls(log).Select(c => string.Join(' ', c.Split(' ').Take(2))).SequenceEqual(["mcp remove", "mcp add-json"])
            && (string?)ReadJson(Path.Combine(claude, ".claude.json"))["mcpServers"]!["folira"]!["command"] == product, "adopt: Claude Code's entry moves through `claude mcp remove` and `mcp add-json`: " + run);
        string codex = Profile(directory, "adopt-codex");
        var server = CodexServer("folira", old, restricted);
        SeedCodex(codex, server);
        AddRecord("codex", Path.Combine(codex, "config.toml"), old, new JsonObject { ["enabled"] = true, ["transport"] = server["transport"]!.DeepClone() });
        run = Cmd(Fake("codex", log), "adopt", "--client", "codex", "--config-root", codex, "--client-exe", fake, "--from", installation);
        Check(run.ExitCode == 0 && run.State == "updated" && Calls(log).Contains($"mcp add folira -- {product} {string.Join(' ', restricted)}"), "adopt: Codex's entry moves through `codex mcp add` with the same arguments: " + run);

        // --from must contain this engine; the elevation rule applies.
        foreach (var (label, from) in new[] { ("a folder without this engine", allowed), ("a relative folder", "relative\\dir"), ("a missing folder", Path.Combine(directory, "no-such-folder")) })
        {
            run = Cmd(null, "adopt", "--client", "antigravity", "--config-root", empty, "--from", from);
            Check(run.ExitCode == 1 && run.Code == "invalid_arguments", $"adopt: --from {label} is invalid_arguments: " + run);
        }
        hash = Hash(AntigravityFile(empty));
        run = Cmd(new() { [RegistrationState.AssumeElevatedVariable] = "1" }, "adopt", "--client", "antigravity", "--config-root", empty, "--from", installation);
        Check(run.ExitCode == 1 && run.Code == "elevated_process" && Hash(AntigravityFile(empty)) == hash, "adopt: an elevated process is refused: " + run);
    }

    static void UsageChecks(string directory)
    {
        string root = Profile(directory, "usage");
        foreach (var (label, args) in new[]
        {
            ("--replace with status", new[] { "status", "--client", "claude", "--replace" }),
            ("access options with remove", new[] { "remove", "--client", "claude", "--access", "local" }),
            ("adopt without --from", new[] { "adopt", "--client", "antigravity", "--config-root", root }),
            ("--from with register", new[] { "register", "--client", "antigravity", "--config-root", root, "--from", root }),
            ("--register with remove", new[] { "remove", "--client", "antigravity", "--register" }),
            ("--replace with adopt", new[] { "adopt", "--client", "antigravity", "--from", root, "--replace" }),
            ("--client-exe for antigravity", new[] { "register", "--client", "antigravity", "--config-root", root, "--client-exe", "C:\\x\\a.exe" }),
            ("an unknown client", new[] { "status", "--client", "cursor" }),
            ("a missing --client", new[] { "status" }),
            ("an unknown action", new[] { "enable", "--client", "claude" }),
        })
        {
            var run = Cmd(null, args);
            Check(run.ExitCode == 1 && run.Code == "invalid_arguments", $"usage: {label} is invalid_arguments: " + run);
        }
        var relative = Cmd(null, "status", "--client", "claude", "--config-root", "relative\\dir");
        Check(relative.ExitCode == 1 && relative.Code == "invalid_arguments" && relative.Message.Contains("--config-root", StringComparison.Ordinal), "a relative --config-root is invalid_arguments: " + relative);
        var unknown = Product(null, "no-such-command");
        Check(unknown.ExitCode == 1 && unknown.Code == "unknown_command" && unknown.Message.Contains("'no-such-command'", StringComparison.Ordinal), "an unknown command is unknown_command naming it: " + unknown);
    }

    // The installed claude and codex CLIs against temporary homes; the user's own configurations
    // must keep their folira entries.
    static void RealClientChecks(string product)
    {
        var before = RealEntries();
        // Discovery uses this process's PATH and LOCALAPPDATA; the registration record stays in the sandbox.
        var env = new Dictionary<string, string?> { ["APPDATA"] = Environment.GetEnvironmentVariable("APPDATA"), ["LOCALAPPDATA"] = Environment.GetEnvironmentVariable("LOCALAPPDATA") };
        foreach (string client in new[] { "claude", "codex" })
        {
            string home = Path.Combine(Path.GetTempPath(), "folira-real-" + client + "-" + Guid.NewGuid().ToString("N")[..8]);
            Directory.CreateDirectory(home);
            try
            {
                string file = Path.Combine(home, client == "claude" ? ".claude.json" : "config.toml");
                File.WriteAllText(file, client == "claude" ? """{"mcpServers":{"other":{"type":"stdio","command":"C:\\Tools\\other.exe","args":[]}}}""" : "[mcp_servers.other]\ncommand = 'C:\\Tools\\other.exe'\n", new UTF8Encoding(false));
                var run = Cmd(env, "register", "--client", client, "--config-root", home);
                if (run.Code is "client_cli_not_found")
                {
                    Console.WriteLine($"NOT RUN: real {client} CLI checks: {run.Message}");
                    continue;
                }
                string cli = run.Json.TryGetProperty("clientExe", out var exe) ? exe.GetString() ?? "" : "";
                Console.WriteLine($"INFO: real {client} CLI {cli}; CLAUDECODE={Environment.GetEnvironmentVariable("CLAUDECODE") ?? "unset"}");
                Check(run.ExitCode == 0 && run.State == "registered" && run.Owned == true, $"real {client}: register into a temporary home succeeds: " + run);
                run = Cmd(env, "status", "--client", client, "--config-root", home);
                Check(run.State == "configured" && run.Owned == true && run.Json.GetProperty("commandMatchesEngine").GetBoolean() && run.Args.SequenceEqual(LocalArgs), $"real {client}: status reads back the entry it wrote: " + run);
                string text = File.ReadAllText(file);
                Check(client == "claude" ? ReadJson(file)["mcpServers"]!["other"] is not null : text.Contains("[mcp_servers.other]", StringComparison.Ordinal) && text.Contains("[mcp_servers.folira]", StringComparison.Ordinal), $"real {client}: the other server is kept");
                run = Cmd(env, "register", "--client", client, "--config-root", home);
                Check(run.ExitCode == 0 && run.State == "unchanged", $"real {client}: registering again is unchanged: " + run);
                run = Cmd(env, "remove", "--client", client, "--config-root", home);
                Check(run.ExitCode == 0 && run.State == "removed", $"real {client}: remove deletes the owned entry: " + run);
                run = Cmd(env, "status", "--client", client, "--config-root", home);
                text = File.ReadAllText(file);
                Check(run.State == "not_configured" && (client == "claude" ? ReadJson(file)["mcpServers"]!["other"] is not null : text.Contains("[mcp_servers.other]", StringComparison.Ordinal)), $"real {client}: after remove only the other server remains: " + run);
            }
            finally
            {
                // Claude Code copies account details into a new configuration; do not keep it.
                try { Directory.Delete(home, true); } catch (Exception e) when (e is IOException or UnauthorizedAccessException) { Console.WriteLine("WARNING: could not delete " + home); }
            }
        }
        Check(before.SequenceEqual(RealEntries()), "the real Claude Code, Codex, Antigravity and Claude desktop configurations keep their folira entries: " + string.Join(" | ", before));
    }

    // The folira entry of each real configuration of this user (other servers are never read out).
    static List<string> RealEntries()
    {
        string profile = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
        string JsonEntry(string? file)
        {
            if (file is null) return "no file";
            for (int attempt = 0; ; attempt++)
            {
                try
                {
                    if (!File.Exists(file)) return file + ": absent";
                    using var stream = new FileStream(file, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
                    return file + ": " + (JsonNode.Parse(stream)?["mcpServers"]?["folira"]?.ToJsonString() ?? "no folira entry");
                }
                catch (Exception e) when (e is JsonException or IOException && attempt < 3) { Thread.Sleep(200); }
            }
        }
        string codex = Path.Combine(Environment.GetEnvironmentVariable("CODEX_HOME") is { Length: > 0 } codexHome ? codexHome : Path.Combine(profile, ".codex"), "config.toml");
        string codexSection = "absent";
        if (File.Exists(codex))
        {
            var section = new List<string>();
            bool inside = false;
            foreach (string line in File.ReadAllLines(codex))
            {
                string trimmed = line.Trim();
                if (trimmed.StartsWith('[')) inside = trimmed.StartsWith("[mcp_servers.folira]", StringComparison.Ordinal) || trimmed.StartsWith("[mcp_servers.folira.", StringComparison.Ordinal);
                if (inside && trimmed.Length > 0) section.Add(trimmed);
            }
            codexSection = string.Join(" ", section);
        }
        return
        [
            JsonEntry(ClientRegistration.ClaudeConfigFile(null)),
            JsonEntry(ClientRegistration.AntigravityConfigFile(null)),
            JsonEntry(ClientRegistration.ClaudeDesktopConfigFile(null).File),
            codex + ": " + codexSection,
        ];
    }

    static List<string> Hashes(string directory)
        => Directory.EnumerateFiles(directory, "*", SearchOption.AllDirectories).Order(StringComparer.Ordinal)
            .Select(f => f + ":" + Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(f))) + ":" + File.GetLastWriteTimeUtc(f).Ticks).ToList();

    // Fake Codex servers in the shape `codex mcp list --json` prints.
    static JsonObject CodexServer(string name, string command, string[] args, string? token = null) => new()
    {
        ["name"] = name,
        ["enabled"] = true,
        ["disabled_reason"] = null,
        ["transport"] = new JsonObject
        {
            ["type"] = "stdio",
            ["command"] = command,
            ["args"] = new JsonArray(args.Select(a => (JsonNode?)a).ToArray()),
            ["env"] = token is null ? null : new JsonObject { ["TOKEN"] = token },
            ["env_vars"] = new JsonArray(),
            ["cwd"] = null,
        },
        ["startup_timeout_sec"] = null,
        ["tool_timeout_sec"] = null,
        ["auth_status"] = "unsupported",
    };

    static JsonArray FakeServers(string home) => JsonNode.Parse(File.ReadAllText(Path.Combine(home, "fake-codex.json")))!.AsArray();

    static void SeedCodex(string home, params JsonObject[] servers) => SaveCodex(home, new JsonArray(servers.Select(s => (JsonNode?)s).ToArray()));

    // The fake keeps its servers in fake-codex.json and mirrors them into a config.toml, which
    // the product only checks for existence and backs up.
    static void SaveCodex(string home, JsonArray servers)
    {
        File.WriteAllText(Path.Combine(home, "fake-codex.json"), servers.ToJsonString(Program.Json));
        var toml = new StringBuilder("# written by the fake codex CLI of client-registration-test\n");
        foreach (var server in servers) toml.Append("[mcp_servers.").Append((string?)server!["name"]).Append("]\ncommand = '").Append((string?)server["transport"]!["command"]).Append("'\n");
        File.WriteAllText(Path.Combine(home, "config.toml"), toml.ToString());
    }

    // Entry point of the fake client CLI: folira-verify.exe started by the product as --client-exe.
    internal static int FakeClient(string kind, string[] args)
    {
        string? home = Environment.GetEnvironmentVariable(kind == "claude" ? "CLAUDE_CONFIG_DIR" : "CODEX_HOME");
        if (Environment.GetEnvironmentVariable(FakeLogVariable) is { Length: > 0 } log)
            File.AppendAllText(log, JsonSerializer.Serialize(new { kind, args, home }) + "\n");
        if (home is null) { Console.Error.WriteLine("fake client: no configuration directory"); return 3; }
        // The first call of the named verb fails (later ones, such as a rollback, succeed).
        if (args.Length > 1 && Environment.GetEnvironmentVariable(FakeFailVariable) == args[1] && !File.Exists(Path.Combine(home, ".fake-failed-" + args[1])))
        {
            File.WriteAllText(Path.Combine(home, ".fake-failed-" + args[1]), "");
            Console.Error.WriteLine($"fake {kind} refused {args[1]}");
            return 1;
        }
        if (kind == "claude")
        {
            string file = Path.Combine(home, ".claude.json");
            var root = File.Exists(file) ? JsonNode.Parse(File.ReadAllText(file))!.AsObject() : [];
            if (root["mcpServers"] is not JsonObject servers) root["mcpServers"] = servers = [];
            switch (args)
            {
                case ["mcp", "add-json", "--scope", "user", "folira", var json]:
                    if (servers.ContainsKey("folira")) { Console.Error.WriteLine("MCP server folira already exists in user config"); return 1; }
                    servers["folira"] = JsonNode.Parse(json);
                    break;
                case ["mcp", "remove", "--scope", "user", "folira"]:
                    if (!servers.Remove("folira")) { Console.Error.WriteLine("No MCP server named \"folira\" in user scope"); return 1; }
                    break;
                default: Console.Error.WriteLine("fake claude: unexpected arguments"); return 2;
            }
            File.WriteAllText(file, root.ToJsonString(Program.Json));
            Console.WriteLine("ok");
            return 0;
        }
        string store = Path.Combine(home, "fake-codex.json");
        var list = File.Exists(store) ? JsonNode.Parse(File.ReadAllText(store))!.AsArray() : [];
        switch (args)
        {
            case ["mcp", "list", "--json"]:
                Console.Error.WriteLine("WARNING: fake codex warning on stderr");
                Console.WriteLine(list.ToJsonString(Program.Json));
                return 0;
            case ["mcp", "add", "folira", "--", var command, .. var rest]:
                foreach (var existing in list.Where(s => (string?)s!["name"] == "folira").ToList()) list.Remove(existing);
                list.Add(CodexServer("folira", command, rest));
                break;
            case ["mcp", "remove", "folira"]:
                foreach (var existing in list.Where(s => (string?)s!["name"] == "folira").ToList()) list.Remove(existing);
                break;
            default: Console.Error.WriteLine("fake codex: unexpected arguments"); return 2;
        }
        SaveCodex(home, list);
        Console.WriteLine("ok");
        return 0;
    }
}
