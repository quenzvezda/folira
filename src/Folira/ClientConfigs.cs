using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;

namespace Folira;

// What a client configuration holds under the name folira. Problem is set when the file cannot
// be used at all (unreadable, mcpServers not an object); Entry is null when there is no folira
// entry; Command is null when the entry exists in a form Folira does not recognize.
internal sealed record ConfigRead
{
    public ClientRegistration.Status? Problem { get; init; }
    public bool FileExists { get; init; }
    // The whole file as read: the backup source and the base a JSON update must still match.
    public byte[]? Bytes { get; init; }
    // The comparable form of the entry: the JSON entry itself, or for Codex its enabled flag and
    // transport as `codex mcp list --json` reports them.
    public JsonNode? Entry { get; init; }
    public string? Command { get; init; }
    public string[]? Args { get; init; }
    public bool? Enabled { get; init; }
    public int? LocalScopeProjects { get; init; }
}

// The client configuration file changed between Folira's read and its write.
internal sealed class ConfigChangedException() : Exception("client configuration changed");

// One client's user-scope MCP configuration and how Folira changes its folira entry.
internal abstract class ClientConfig(string id, string name, string file)
{
    public string Id => id;
    public string Name => name;
    public string File => file;
    public virtual string Scope => "user";
    // The client CLI that read or changed the configuration, reported with the result.
    public string? ClientExe { get; protected set; }
    public abstract string RepairAction { get; }
    public abstract ConfigRead Read();
    // Whether the current entry already is the one register would write.
    public abstract bool Matches(ConfigRead current, string engine, string[] args);
    public abstract void Write(ConfigRead current, string engine, string[] args);
    public abstract void Delete(ConfigRead current);

    protected static JsonArray Strings(IEnumerable<string> values) => new(values.Select(v => (JsonNode?)JsonValue.Create(v)).ToArray());
}

// Clients whose configuration is a JSON file Folira edits itself: only mcpServers.folira changes.
internal sealed class JsonFileClient(string id, string name, string file, string repairAction) : ClientConfig(id, name, file)
{
    public override string RepairAction => repairAction;
    public override ConfigRead Read() => JsonConfig.Read(this, localScope: false);
    static JsonObject Desired(string engine, string[] args) => new() { ["command"] = engine, ["args"] = Strings(args) };
    public override bool Matches(ConfigRead current, string engine, string[] args) => JsonNode.DeepEquals(current.Entry, Desired(engine, args));
    public override void Write(ConfigRead current, string engine, string[] args)
        => JsonConfig.Update(File, current.Bytes, servers => servers["folira"] = Desired(engine, args));
    public override void Delete(ConfigRead current) => JsonConfig.Update(File, current.Bytes, servers => servers.Remove("folira"));
}

// Claude Code: .claude.json is rewritten constantly by running Claude processes, so Folira reads
// it but changes it only through `claude mcp remove|add-json --scope user`.
internal sealed class ClaudeCodeClient(string file, string? configRoot, string? clientExe) : ClientConfig("claude", "Claude Code", file)
{
    public override string RepairAction => "Register Folira again with folira.exe client-registration register --client claude, which replaces only the folira entry.";
    public override ConfigRead Read() => JsonConfig.Read(this, localScope: true);
    static JsonObject Desired(string engine, string[] args) => new() { ["type"] = "stdio", ["command"] = engine, ["args"] = Strings(args) };
    public override bool Matches(ConfigRead current, string engine, string[] args) => JsonNode.DeepEquals(current.Entry, Desired(engine, args));

    ClientCli.Run Claude(params string[] args)
    {
        ClientExe ??= ClientCli.Resolve("claude", clientExe);
        return ClientCli.Start(ClientExe, args, "CLAUDE_CONFIG_DIR", configRoot, Path.GetDirectoryName(File)!);
    }

    public override void Write(ConfigRead current, string engine, string[] args)
    {
        // add-json refuses an existing name, so an existing entry is removed first and put back
        // if the new one cannot be added. The JSON goes as an argument: Claude Code can refuse
        // stdin inside its own sessions.
        if (current.Entry is not null) ClientCli.Expect(Name, "mcp remove", Claude("mcp", "remove", "--scope", "user", "folira"), "");
        var added = Claude("mcp", "add-json", "--scope", "user", "folira", Desired(engine, args).ToJsonString());
        if (added.ExitCode == 0) return;
        string restored = "";
        if (current.Entry is not null)
            restored = Claude("mcp", "add-json", "--scope", "user", "folira", current.Entry.ToJsonString()).ExitCode == 0
                ? " The previous folira entry was restored."
                : " The previous folira entry could not be restored; the backup named in this result holds it.";
        ClientCli.Expect(Name, "mcp add-json", added, restored);
    }

    public override void Delete(ConfigRead current) => ClientCli.Expect(Name, "mcp remove", Claude("mcp", "remove", "--scope", "user", "folira"), "");
}

// Codex keeps config.toml in CODEX_HOME (default %USERPROFILE%\.codex). Folira has no TOML
// library, so it reads the entry with `codex mcp list --json` and changes it with
// `codex mcp add|remove`; the Codex CLI rewrites the file in its own format.
internal sealed class CodexClient(string file, string? configRoot, string? clientExe) : ClientConfig("codex", "Codex", file)
{
    public override string RepairAction => "Register Folira again with folira.exe client-registration register --client codex, or check [mcp_servers.folira] with codex mcp get folira.";

    ClientCli.Run Codex(params string[] args)
    {
        ClientExe ??= ClientCli.Resolve("codex", clientExe);
        return ClientCli.Start(ClientExe, args, "CODEX_HOME", configRoot, Path.GetDirectoryName(File)!);
    }

    public override ConfigRead Read()
    {
        // Without config.toml there is nothing to list, so the CLI is not needed.
        if (!System.IO.File.Exists(File)) return new() { FileExists = false };
        var bytes = JsonConfig.ReadBytes(File, out string? problem);
        if (bytes is null) return new() { FileExists = true, Problem = JsonConfig.Unreadable(this, problem!) };
        var run = Codex("mcp", "list", "--json");
        if (run.ExitCode != 0) return new() { FileExists = true, Problem = JsonConfig.Unreadable(this, FormattableString.Invariant($"could not be listed by the Codex CLI (exit {run.ExitCode})")) };
        JsonArray servers;
        try
        {
            // Codex prints warnings to stderr; stdout holds only the JSON list.
            int start = run.Output.IndexOf('['), end = run.Output.LastIndexOf(']');
            servers = start >= 0 && end > start && JsonNode.Parse(run.Output[start..(end + 1)]) is JsonArray list ? list : throw new JsonException();
        }
        catch (JsonException) { return new() { FileExists = true, Problem = JsonConfig.Unreadable(this, "was listed by the Codex CLI in a form Folira does not recognize") }; }
        var item = servers.OfType<JsonObject>().FirstOrDefault(s => s["name"] is JsonValue n && n.TryGetValue(out string? text) && text == "folira");
        if (item is null) return new() { FileExists = true, Bytes = bytes };
        var transport = item["transport"] as JsonObject;
        var entry = new JsonObject { ["enabled"] = item["enabled"]?.DeepClone(), ["transport"] = transport?.DeepClone() };
        bool stdio = transport?["type"] is JsonValue t && t.TryGetValue(out string? type) && type == "stdio";
        string? command = stdio && transport!["command"] is JsonValue c && c.TryGetValue(out string? text) && text.Length > 0 ? text : null;
        string[]? args = command is null ? null : JsonConfig.StringList(transport!["args"]);
        bool? enabled = item["enabled"] is JsonValue e && e.TryGetValue(out bool on) ? on : null;
        return new() { FileExists = true, Bytes = bytes, Entry = entry, Command = args is null ? null : command, Args = args, Enabled = enabled };
    }

    public override bool Matches(ConfigRead current, string engine, string[] args)
        => current.Command == engine && current.Args is { } a && a.SequenceEqual(args) && current.Enabled != false
            && current.Entry?["transport"]?["env"] is null && current.Entry?["transport"]?["cwd"] is null;

    // codex mcp add replaces an existing entry of the same name.
    public override void Write(ConfigRead current, string engine, string[] args)
        => ClientCli.Expect(Name, "mcp add", Codex(["mcp", "add", "folira", "--", engine, .. args]), "");

    public override void Delete(ConfigRead current) => ClientCli.Expect(Name, "mcp remove", Codex("mcp", "remove", "folira"), "");
}

internal static class JsonConfig
{
    static readonly JsonDocumentOptions Strict = new() { AllowDuplicateProperties = false };

    public static ClientRegistration.Status Unreadable(ClientConfig client, string why) => new(false, client.Id, "unreadable", $"{client.Name} configuration {client.File} {why}; registration is unknown.")
    {
        Code = "client_config_unreadable",
        Scope = client.Scope,
        ConfigPath = client.File,
        Action = $"Check the file in {client.Name}; Folira does not change it.",
    };

    // The whole file, or null with the reason when it is too large or cannot be read.
    public static byte[]? ReadBytes(string file, out string? problem)
    {
        problem = null;
        try
        {
            using var stream = new FileStream(file, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
            if (stream.Length > ClientRegistration.MaxConfigBytes) { problem = FormattableString.Invariant($"is larger than {ClientRegistration.MaxConfigBytes} bytes"); return null; }
            var bytes = new byte[stream.Length];
            stream.ReadExactly(bytes);
            return bytes;
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException) { problem = "could not be read (" + e.GetType().Name + ")"; return null; }
    }

    static ReadOnlyMemory<byte> WithoutBom(byte[] bytes) => bytes.AsMemory(bytes.AsSpan().StartsWith("\uFEFF"u8) ? 3 : 0);

    public static string[]? StringList(JsonNode? node)
    {
        if (node is null) return [];
        if (node is not JsonArray array) return null;
        var list = new List<string>();
        foreach (var item in array)
        {
            if (item is not JsonValue value || !value.TryGetValue(out string? text)) return null;
            list.Add(text);
        }
        return list.ToArray();
    }

    public static ConfigRead Read(ClientConfig client, bool localScope)
    {
        string file = client.File;
        if (!System.IO.File.Exists(file)) return new() { FileExists = false };
        var bytes = ReadBytes(file, out string? problem);
        if (bytes is null) return new() { FileExists = true, Problem = Unreadable(client, problem!) };
        JsonDocument document;
        // Only the position is reported: a parser message can quote file content.
        try { document = JsonDocument.Parse(WithoutBom(bytes), Strict); }
        catch (JsonException e) { return new() { FileExists = true, Problem = Unreadable(client, FormattableString.Invariant($"is not valid JSON or repeats a property name (line {(e.LineNumber ?? 0) + 1})")) }; }
        using (document)
        {
            var root = document.RootElement;
            if (root.ValueKind != JsonValueKind.Object) return new() { FileExists = true, Problem = Unreadable(client, "is not a JSON object") };
            int? localProjects = null;
            if (localScope)
            {
                localProjects = 0;
                if (root.TryGetProperty("projects", out var projects) && projects.ValueKind == JsonValueKind.Object)
                    foreach (var project in projects.EnumerateObject())
                        if (Entry(project.Value).ValueKind != JsonValueKind.Undefined) localProjects++;
            }
            if (root.TryGetProperty("mcpServers", out var servers) && servers.ValueKind != JsonValueKind.Object)
                return new()
                {
                    FileExists = true,
                    Problem = new(true, client.Id, "unrecognized_entry", $"{client.Name} configuration {file}: mcpServers is not an object. Folira does not recognize this format, so registration is unknown.")
                    {
                        Code = "client_config_unrecognized",
                        Scope = client.Scope,
                        ConfigPath = file,
                        LocalScopeProjects = localProjects,
                        Action = client.RepairAction,
                    },
                };
            var entry = Entry(root);
            if (entry.ValueKind == JsonValueKind.Undefined) return new() { FileExists = true, Bytes = bytes, LocalScopeProjects = localProjects };
            string? command = entry.ValueKind == JsonValueKind.Object && entry.TryGetProperty("command", out var c) && c.ValueKind == JsonValueKind.String && c.GetString() is { Length: > 0 } text ? text : null;
            string[]? args = command is null ? null : StringList(entry.TryGetProperty("args", out var a) ? JsonNode.Parse(a.GetRawText()) : null);
            return new() { FileExists = true, Bytes = bytes, Entry = JsonNode.Parse(entry.GetRawText()), Command = args is null ? null : command, Args = args, LocalScopeProjects = localProjects };
        }
    }

    static JsonElement Entry(JsonElement scope)
        => scope.ValueKind == JsonValueKind.Object && scope.TryGetProperty("mcpServers", out var servers) && servers.ValueKind == JsonValueKind.Object && servers.TryGetProperty("folira", out var entry) ? entry : default;

    // Changes mcpServers of the file Folira read (expected; null when it did not exist) and keeps
    // every other property. The new content is written to a temporary file in the same directory
    // and swapped in only if the file still holds the bytes Folira read, so an edit the client
    // made in between is never overwritten; the caller retries from a fresh read.
    public static void Update(string file, byte[]? expected, Action<JsonObject> change)
    {
        JsonObject root;
        string newline = Environment.NewLine;
        bool bom = false, trailingNewline = true;
        if (expected is null) root = [];
        else
        {
            bom = expected.AsSpan().StartsWith("\uFEFF"u8);
            newline = expected.AsSpan().IndexOf("\r\n"u8) >= 0 ? "\r\n" : "\n";
            trailingNewline = expected.Length > 0 && expected[^1] == (byte)'\n';
            root = JsonNode.Parse(WithoutBom(expected).Span, documentOptions: Strict) as JsonObject ?? throw new ConfigChangedException();
        }
        if (root["mcpServers"] is not JsonObject servers)
        {
            if (root.ContainsKey("mcpServers")) throw new ConfigChangedException();
            root["mcpServers"] = servers = [];
        }
        change(servers);

        using var buffer = new MemoryStream();
        if (bom) buffer.Write("\uFEFF"u8);
        using (var writer = new Utf8JsonWriter(buffer, new JsonWriterOptions { Indented = true, NewLine = newline, Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping }))
            root.WriteTo(writer);
        if (trailingNewline) buffer.Write(Encoding.UTF8.GetBytes(newline));

        string directory = Path.GetDirectoryName(file)!;
        Directory.CreateDirectory(directory);
        string temp = Path.Combine(directory, "." + Path.GetFileName(file) + ".folira-" + Guid.NewGuid().ToString("N")[..8] + ".tmp");
        using (var stream = new FileStream(temp, FileMode.CreateNew, FileAccess.Write, FileShare.None))
        {
            buffer.Position = 0;
            buffer.CopyTo(stream);
            stream.Flush(flushToDisk: true);
        }
        try
        {
            if (!Unchanged(file, expected)) throw new ConfigChangedException();
            if (expected is null) System.IO.File.Move(temp, file, overwrite: false);
            else System.IO.File.Replace(temp, file, null, ignoreMetadataErrors: true);
        }
        catch (IOException) when (System.IO.File.Exists(temp))
        {
            System.IO.File.Delete(temp);
            if (!Unchanged(file, expected)) throw new ConfigChangedException();
            throw new FoliraException("client_config_busy", $"{file} could not be replaced; it was not changed.", "Close the client or the program that holds the file, then retry.");
        }
        catch { if (System.IO.File.Exists(temp)) System.IO.File.Delete(temp); throw; }
    }

    static bool Unchanged(string file, byte[]? expected)
    {
        if (!System.IO.File.Exists(file)) return expected is null;
        if (expected is null) return false;
        var now = ReadBytes(file, out _);
        return now is not null && now.AsSpan().SequenceEqual(expected);
    }
}

// Finds and starts a client's own CLI. Only a real .exe is started, never cmd.exe: an npm shim
// (claude.cmd, codex.cmd) is resolved to the native executable it launches, so no argument
// (the entry JSON, paths) passes through cmd.exe quoting.
internal static class ClientCli
{
    internal sealed record Run(int ExitCode, string Output, string Error);
    static readonly TimeSpan Timeout = TimeSpan.FromSeconds(60);

    public static string Resolve(string client, string? explicitPath)
    {
        string exe = client + ".exe";
        if (explicitPath is not null)
        {
            if (!Path.IsPathFullyQualified(explicitPath) || !File.Exists(explicitPath))
                throw new FoliraException("client_cli_not_found", $"--client-exe {explicitPath} is not an existing absolute file.", $"Pass the absolute path of {exe}.");
            string full = Path.GetFullPath(explicitPath);
            if (full.EndsWith(".exe", StringComparison.OrdinalIgnoreCase)) return full;
            return NpmNative(client, Path.GetDirectoryName(full)!)
                ?? throw new FoliraException("client_cli_unsupported", $"--client-exe {explicitPath} is not an .exe, and Folira found no {exe} in the npm package it launches.", $"Pass the absolute path of {exe}; Folira does not start .cmd or script launchers.");
        }
        foreach (string entry in (Environment.GetEnvironmentVariable("PATH") ?? "").Split(';', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
        {
            string directory;
            try { if (!Path.IsPathFullyQualified(entry)) continue; directory = Path.GetFullPath(entry); }
            catch (Exception e) when (e is ArgumentException or NotSupportedException or PathTooLongException) { continue; }
            if (File.Exists(Path.Combine(directory, exe))) return Path.Combine(directory, exe);
            if ((File.Exists(Path.Combine(directory, client + ".cmd")) || File.Exists(Path.Combine(directory, client))) && NpmNative(client, directory) is { } native) return native;
        }
        return (client == "claude" ? ClaudeDesktopBundle() : CodexDesktopPackage())
            ?? throw new FoliraException("client_cli_not_found", $"The {(client == "claude" ? "Claude Code" : "Codex")} CLI ({exe}) was not found on PATH{(client == "claude" ? " or in a Claude desktop bundle" : ", in an npm installation or in the Codex desktop app")}.",
                $"Install the client, or pass --client-exe with the absolute path of {exe}.");
    }

    // The native executable an npm global install's shim starts.
    static string? NpmNative(string client, string directory)
    {
        string modules = Path.Combine(directory, "node_modules");
        string[] candidates;
        if (client == "claude") candidates = [Path.Combine(modules, "@anthropic-ai", "claude-code", "bin", "claude.exe")];
        else
        {
            bool arm = RuntimeInformation.OSArchitecture == Architecture.Arm64;
            string triple = arm ? "aarch64-pc-windows-msvc" : "x86_64-pc-windows-msvc", package = arm ? "codex-win32-arm64" : "codex-win32-x64";
            candidates =
            [
                Path.Combine(modules, "@openai", "codex", "node_modules", "@openai", package, "vendor", triple, "bin", "codex.exe"),
                Path.Combine(modules, "@openai", package, "vendor", triple, "bin", "codex.exe"),
                Path.Combine(modules, "@openai", "codex", "vendor", triple, "bin", "codex.exe"),
            ];
        }
        return candidates.FirstOrDefault(File.Exists);
    }

    // The newest Claude Code CLI bundled by the Claude desktop app, as register-claude.ps1 finds it.
    static string? ClaudeDesktopBundle()
    {
        string? local = Environment.GetEnvironmentVariable("LOCALAPPDATA");
        string data = local is { Length: > 0 } ? Path.Combine(local, "Claude-Data") : "";
        if (data.Length == 0 || !Directory.Exists(data)) return null;
        var found = new List<(Version Version, string Path)>();
        try
        {
            foreach (string install in Directory.EnumerateDirectories(data, "claude_*"))
            {
                string code = Path.Combine(install, "claude-code");
                if (!Directory.Exists(code)) continue;
                foreach (string folder in Directory.EnumerateDirectories(code))
                {
                    if (!Version.TryParse(Path.GetFileName(folder), out var version)) continue;
                    foreach (string candidate in new[] { Path.Combine(folder, "claude.exe") }.Concat(Directory.EnumerateDirectories(folder).Select(d => Path.Combine(d, "claude.exe"))))
                        if (File.Exists(candidate)) found.Add((version, candidate));
                }
            }
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException) { }
        return found.OrderByDescending(f => f.Version).ThenBy(f => f.Path, StringComparer.Ordinal).Select(f => f.Path).FirstOrDefault();
    }

    // The Codex desktop app (MSIX) ships the Codex CLI as app\resources\codex.exe.
    static string? CodexDesktopPackage()
    {
        try
        {
            foreach (var package in new Windows.Management.Deployment.PackageManager().FindPackagesForUser(string.Empty, "OpenAI.Codex_2p2nqsd0c76g0"))
            {
                string candidate = Path.Combine(package.InstalledPath, "app", "resources", "codex.exe");
                if (File.Exists(candidate)) return candidate;
            }
        }
        catch (Exception e) when (e is COMException or UnauthorizedAccessException or IOException or InvalidOperationException or ArgumentException) { }
        return null;
    }

    // Starts the CLI with the configuration directory variable set when --config-root names it.
    public static Run Start(string exe, IReadOnlyList<string> args, string variable, string? value, string workingDirectory)
    {
        var start = new ProcessStartInfo(exe)
        {
            UseShellExecute = false,
            CreateNoWindow = true,
            RedirectStandardInput = true,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            StandardOutputEncoding = Encoding.UTF8,
            StandardErrorEncoding = Encoding.UTF8,
            WorkingDirectory = Directory.Exists(workingDirectory) ? workingDirectory : Path.GetTempPath(),
        };
        foreach (string arg in args) start.ArgumentList.Add(arg);
        if (value is not null) start.Environment[variable] = value;
        Process process;
        try { process = Process.Start(start) ?? throw new InvalidOperationException(); }
        catch (Exception e) when (e is System.ComponentModel.Win32Exception or InvalidOperationException)
        {
            throw new FoliraException("client_cli_failed", $"{Path.GetFileName(exe)} could not be started ({e.GetType().Name}).", "Check the client installation or pass --client-exe.");
        }
        using (process)
        {
            process.StandardInput.Close();
            var output = process.StandardOutput.ReadToEndAsync();
            var error = process.StandardError.ReadToEndAsync();
            if (!process.WaitForExit(Timeout))
            {
                try { process.Kill(entireProcessTree: true); } catch (Exception e) when (e is InvalidOperationException or System.ComponentModel.Win32Exception) { }
                throw new FoliraException("client_cli_timeout", $"{Path.GetFileName(exe)} did not finish within {Timeout.TotalSeconds:0} seconds.", "Check the folira entry with the client before retrying.");
            }
            process.WaitForExit();
            return new(process.ExitCode, output.Result, error.Result);
        }
    }

    // A failed change names the CLI's first error line (bounded, control characters removed);
    // list output, which holds other servers' settings, is never reported.
    public static void Expect(string client, string verb, Run run, string detail)
    {
        if (run.ExitCode == 0) return;
        string line = (run.Error + "\n" + run.Output).Split('\n').Select(l => l.Trim()).FirstOrDefault(l => l.Length > 0) ?? "";
        line = new string(line.Take(200).Select(c => char.IsControl(c) ? ' ' : c).ToArray());
        throw new FoliraException("client_cli_failed", FormattableString.Invariant($"{client} CLI '{verb}' failed (exit {run.ExitCode}){(line.Length > 0 ? ": " + line : "")}.{detail}"),
            $"Check the folira entry with {client}; the backup named in this result holds the configuration as Folira found it.");
    }
}
