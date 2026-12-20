using System.Text.Json;

namespace Folira;

// client-registration status: whether a client's configuration holds a folira MCP entry.
// Read-only: no client file is written and no client process is started. A configured entry is
// not evidence of a connection; the client loads it when a new session starts, so every result
// carries connection "not_checked". register and remove are not implemented in this build.
public static class ClientRegistration
{
    const string Usage = "Expected client-registration status --client claude|codex|antigravity [--config-root <absolute directory>] [--client-exe <path>]";
    // .claude.json also keeps per-project history; this bounds what status will parse.
    internal const long MaxConfigBytes = 64_000_000;
    static readonly string[] Clients = ["claude", "codex", "antigravity"];
    static readonly JsonSerializerOptions Output = new(Program.ErrorJson) { PropertyNamingPolicy = JsonNamingPolicy.CamelCase, DefaultIgnoreCondition = System.Text.Json.Serialization.JsonIgnoreCondition.WhenWritingNull };

    static FoliraException UsageError(string? detail = null) => new("invalid_arguments", detail is null ? Usage : detail + " " + Usage, "Run folira.exe client-registration status --client <name> as shown.");

    public static int Run(string[] args)
    {
        string? action = args.FirstOrDefault();
        if (action is "register" or "remove")
            throw new FoliraException("not_implemented", $"client-registration {action} is not available in this Folira build; only status is.",
                "Register or remove Folira with the client's own MCP settings (for Claude Code, scripts/register-claude.ps1); docs/ACCESS.md describes it.");
        if (action != "status") throw UsageError();
        string? client = null, configRoot = null;
        bool clientExe = false;
        for (int i = 1; i < args.Length; i++)
        {
            if (args[i] == "--client" && client is null && i + 1 < args.Length) client = args[++i];
            else if (args[i] == "--config-root" && configRoot is null && i + 1 < args.Length) configRoot = args[++i];
            // Accepted because Folira Desktop passes it for Codex; status does not start the client.
            else if (args[i] == "--client-exe" && !clientExe && i + 1 < args.Length) { clientExe = true; i++; }
            else throw UsageError();
        }
        if (client is null || !Clients.Contains(client)) throw UsageError(client is null ? "--client is required." : "Unknown client.");
        if (configRoot is not null && (!Path.IsPathFullyQualified(configRoot) || !Directory.Exists(configRoot)))
            throw new FoliraException("invalid_arguments", "--config-root must name an existing absolute directory.", "Pass the directory that holds the client's configuration, or omit --config-root.");

        var result = client switch
        {
            "claude" => Inspect(new("claude", "Claude Code", "user", ClaudeConfigFile(configRoot), LocalScope: true,
                "Register Folira again with scripts/register-claude.ps1, which replaces only the folira entry.")),
            "antigravity" => Inspect(new("antigravity", "Antigravity", "user", AntigravityConfigFile(configRoot), LocalScope: false,
                "Check the folira entry with Antigravity's Edit config; it needs command and args.")),
            _ => new Status(true, client, "unknown", "This Folira build cannot verify Codex registration: Folira documents the [mcp_servers.folira] TOML entry, not where Codex keeps its configuration. Check the folira entry in Codex's MCP settings."),
        };
        Console.WriteLine(JsonSerializer.Serialize(result, Output));
        return result.Success ? 0 : 1;
    }

    public sealed record Status(bool Success, string Client, string State, string Message)
    {
        public string? Code { get; init; }
        // A configuration entry is never reported as a live connection.
        public string Connection { get; init; } = "not_checked";
        public string? Scope { get; init; }
        public string? ConfigPath { get; init; }
        public bool? CommandExists { get; init; }
        public bool? CommandMatchesEngine { get; init; }
        public int? LocalScopeProjects { get; init; }
        public string? Action { get; init; }
    }

    // The same file scripts/register-claude.ps1 reads for user scope: CLAUDE_CONFIG_DIR, else the
    // profile directory. --config-root takes the place of either.
    internal static string ClaudeConfigFile(string? configRoot)
    {
        string? directory = configRoot ?? (Environment.GetEnvironmentVariable("CLAUDE_CONFIG_DIR") is { Length: > 0 } configured ? configured : null);
        return Path.Combine(directory ?? Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), ".claude.json");
    }

    // Where Antigravity's Edit config opened the file on a maintainer host (profile\.gemini\config);
    // other Antigravity versions may keep it elsewhere. --config-root replaces the profile directory.
    internal static string AntigravityConfigFile(string? configRoot)
        => Path.Combine(configRoot ?? Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), ".gemini", "config", "mcp_config.json");

    // A client whose configuration is a JSON object with mcpServers.folira { command, args };
    // LocalScope adds Claude Code's per-project projects[<dir>].mcpServers entries.
    sealed record JsonClient(string Id, string Name, string Scope, string File, bool LocalScope, string RepairAction);

    static Status Inspect(JsonClient client)
    {
        string file = client.File;
        Status Unreadable(string why) => new(false, client.Id, "unreadable", $"{client.Name} configuration {file} {why}; registration is unknown.")
        {
            Code = "client_config_unreadable",
            Scope = client.Scope,
            ConfigPath = file,
            Action = $"Check the file in {client.Name}; Folira does not change it.",
        };
        string notInspected = client.LocalScope ? " Project .mcp.json files are not inspected." : " Folira checks only this location.";
        if (!File.Exists(file))
            return new(true, client.Id, "not_configured", $"No {client.Name} configuration at {file}.{notInspected}") { Scope = client.Scope, ConfigPath = file };

        JsonDocument document;
        try
        {
            using var stream = new FileStream(file, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
            if (stream.Length > MaxConfigBytes) return Unreadable(FormattableString.Invariant($"is larger than {MaxConfigBytes} bytes"));
            document = JsonDocument.Parse(stream);
        }
        // Only the position is reported: a parser message can quote file content.
        catch (JsonException e) { return Unreadable(FormattableString.Invariant($"is not valid JSON (line {(e.LineNumber ?? 0) + 1})")); }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException) { return Unreadable("could not be read (" + e.GetType().Name + ")"); }

        using (document)
        {
            var root = document.RootElement;
            if (root.ValueKind != JsonValueKind.Object) return Unreadable("is not a JSON object");
            int? localProjects = null;
            if (client.LocalScope)
            {
                localProjects = 0;
                if (root.TryGetProperty("projects", out var projects) && projects.ValueKind == JsonValueKind.Object)
                    foreach (var project in projects.EnumerateObject())
                        if (Entry(project.Value).ValueKind != JsonValueKind.Undefined) localProjects++;
            }
            Status Unrecognized(string why) => new(true, client.Id, "unrecognized_entry", $"{client.Name} configuration {file}: {why} Folira does not recognize this format, so registration is unknown.")
            {
                Scope = client.Scope,
                ConfigPath = file,
                LocalScopeProjects = localProjects,
                Action = client.RepairAction,
            };

            if (root.TryGetProperty("mcpServers", out var servers) && servers.ValueKind != JsonValueKind.Object)
                return Unrecognized("mcpServers is not an object.");
            var entry = Entry(root);
            if (entry.ValueKind == JsonValueKind.Undefined)
            {
                if (localProjects > 0)
                    return new(true, client.Id, "configured_local_scope", FormattableString.Invariant($"No user-scope folira entry in {file}; local-scope entries exist for {localProjects} project(s) only, so sessions in other folders do not load Folira. Connection is not checked.")) { Scope = "local", ConfigPath = file, LocalScopeProjects = localProjects };
                return new(true, client.Id, "not_configured", $"No folira entry in {client.Name} configuration {file}.{notInspected}") { Scope = client.Scope, ConfigPath = file, LocalScopeProjects = localProjects };
            }
            if (entry.ValueKind != JsonValueKind.Object || !entry.TryGetProperty("command", out var commandValue) || commandValue.ValueKind != JsonValueKind.String || commandValue.GetString() is not { Length: > 0 } command)
                return Unrecognized("the folira entry has no command text.");
            if (entry.TryGetProperty("args", out var arguments) && arguments.ValueKind != JsonValueKind.Array)
                return Unrecognized("the folira entry's args is not a list.");

            bool exists = Path.IsPathFullyQualified(command) && File.Exists(command);
            bool matches = exists && SamePath(command, Path.Combine(AppContext.BaseDirectory, "folira.exe"));
            string target = matches ? "this folira.exe" : exists ? "a different folira.exe or program" : "a command that was not found as an absolute file";
            string local = localProjects > 0 ? FormattableString.Invariant($" Local-scope folira entries exist for {localProjects} project(s) and take precedence there.") : "";
            return new(true, client.Id, "configured", $"Configured in {client.Name} {client.Scope} scope; the entry starts {target}. Connection is not checked: {client.Name} loads it when a new session starts.{local}")
            {
                Scope = client.Scope,
                ConfigPath = file,
                CommandExists = exists,
                CommandMatchesEngine = matches,
                LocalScopeProjects = localProjects,
            };
        }
    }

    static JsonElement Entry(JsonElement scope)
        => scope.ValueKind == JsonValueKind.Object && scope.TryGetProperty("mcpServers", out var servers) && servers.ValueKind == JsonValueKind.Object && servers.TryGetProperty("folira", out var entry) ? entry : default;

    static bool SamePath(string a, string b)
    {
        try { return string.Equals(Path.GetFullPath(a), Path.GetFullPath(b), StringComparison.OrdinalIgnoreCase); }
        catch (Exception e) when (e is ArgumentException or NotSupportedException or PathTooLongException) { return false; }
    }
}
