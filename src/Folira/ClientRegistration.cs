using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.Json.Serialization;

namespace Folira;

// client-registration status|register|remove|adopt: the folira MCP entry of one client's
// user-scope configuration. status only reads (for Codex through `codex mcp list --json`).
// register writes an entry that starts this folira.exe; remove deletes only an entry Folira wrote
// and that is unchanged since. adopt is the upgrade step of an installation that keeps each
// version in its own folder: an entry Folira registered with another engine inside --from (and
// unchanged since) is moved to this folira.exe with its arguments kept, and nothing else is
// changed. A configured entry is not evidence of a connection; the client loads it when a new
// session starts, so every result carries connection "not_checked". RegistrationState records
// what Folira wrote.
public static class ClientRegistration
{
    const string Usage = "Expected client-registration status|remove --client claude|codex|antigravity|claude-desktop [--config-root <absolute directory>] [--client-exe <path>]"
        + " or client-registration register --client <name> [--config-root <absolute directory>] [--client-exe <path>] [--replace] [--access local|restricted] [--allow <directory>]... [--deny <directory>]... [--max-source-bytes <bytes>]"
        + " or client-registration adopt --client <name> --from <installation directory> [--register] [--config-root <absolute directory>] [--client-exe <path>]";
    // .claude.json also keeps per-project history; this bounds what Folira will parse or back up.
    internal const long MaxConfigBytes = 64_000_000;
    static readonly string[] Clients = ["claude", "codex", "antigravity", "claude-desktop"];
    static readonly JsonSerializerOptions Output = new(Program.ErrorJson) { PropertyNamingPolicy = JsonNamingPolicy.CamelCase, DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull };
    // Exit code of a register or remove that left a foreign or modified entry unchanged.
    internal const int ExitNotOwned = 2;

    static FoliraException UsageError(string? detail = null) => new("invalid_arguments", detail is null ? Usage : detail + " " + Usage, "Run folira.exe client-registration status --client <name> as shown.");

    public sealed record Status(bool Success, string Client, string State, string Message)
    {
        public string? Code { get; init; }
        // A configuration entry is never reported as a live connection.
        public string Connection { get; init; } = "not_checked";
        public string? Scope { get; init; }
        public string? ConfigPath { get; init; }
        // Whether the client holds exactly the entry Folira's register wrote; null without an entry
        // or when Folira's registration record cannot be read.
        [JsonIgnore(Condition = JsonIgnoreCondition.Never)]
        public bool? Owned { get; init; }
        // The folira entry's command and arguments (never other servers or other keys).
        public string? Command { get; init; }
        public string[]? Args { get; init; }
        public bool? Enabled { get; init; }
        public bool? CommandExists { get; init; }
        public bool? CommandMatchesEngine { get; init; }
        public int? LocalScopeProjects { get; init; }
        // The copy of the client configuration taken before this command changed it.
        public string? Backup { get; init; }
        public string? ClientExe { get; init; }
        public string[]? Candidates { get; init; }
        public string? Action { get; init; }
    }

    sealed record Request(string Action, string Client, string? ConfigRoot, string? ClientExe, bool Replace, List<string> Access, string? From = null, bool RegisterAbsent = false);

    static string Engine => Path.Combine(AppContext.BaseDirectory, "folira.exe");

    public static int Run(string[] args)
    {
        var request = Parse(args);
        Status result;
        try { result = Execute(request); }
        catch (FoliraException e) { result = new(false, request.Client, "failed", e.Message) { Code = e.Code, Action = e.Action }; }
        Console.WriteLine(JsonSerializer.Serialize(result, Output));
        return result.Success ? 0 : result.State is "conflict" or "preserved" ? ExitNotOwned : 1;
    }

    static Request Parse(string[] args)
    {
        string? action = args.FirstOrDefault();
        if (action is not ("status" or "register" or "remove" or "adopt")) throw UsageError();
        string? client = null, configRoot = null, clientExe = null, from = null;
        bool replace = false, registerAbsent = false;
        var access = new List<string>();
        for (int i = 1; i < args.Length; i++)
        {
            string option = args[i];
            bool value = i + 1 < args.Length;
            if (option == "--client" && client is null && value) client = args[++i];
            else if (option == "--config-root" && configRoot is null && value) configRoot = args[++i];
            else if (option == "--client-exe" && clientExe is null && value) clientExe = args[++i];
            else if (option == "--replace" && action == "register" && !replace) replace = true;
            else if (option is "--access" or "--allow" or "--deny" or "--max-source-bytes" && action == "register" && value) { access.Add(option); access.Add(args[++i]); }
            else if (option == "--from" && action == "adopt" && from is null && value) from = args[++i];
            else if (option == "--register" && action == "adopt" && !registerAbsent) registerAbsent = true;
            else throw UsageError();
        }
        if (client is null || !Clients.Contains(client)) throw UsageError(client is null ? "--client is required." : "Unknown client.");
        if (configRoot is not null && (!Path.IsPathFullyQualified(configRoot) || !Directory.Exists(configRoot)))
            throw new FoliraException("invalid_arguments", "--config-root must name an existing absolute directory.", "Pass the directory that holds the client's configuration, or omit --config-root.");
        if (clientExe is not null && client is "antigravity" or "claude-desktop")
            throw UsageError($"--client-exe applies to claude and codex only; Folira edits the {client} configuration file itself.");
        if (action == "adopt")
        {
            if (from is null) throw UsageError("adopt needs --from.");
            // The installation folder must hold this engine: adopt moves entries between versions
            // of one installation, never into a copy elsewhere.
            if (!Path.IsPathFullyQualified(from) || !Directory.Exists(from) || !InDirectory(Engine, from))
                throw new FoliraException("invalid_arguments", "--from must name an existing absolute directory that contains this folira.exe.", "Pass the installation folder that holds this folira.exe's version folder.");
            from = Path.TrimEndingDirectorySeparator(Path.GetFullPath(from));
        }
        return new(action, client, configRoot is null ? null : Path.GetFullPath(configRoot), clientExe, replace, access, from, registerAbsent);
    }

    static Status Execute(Request request)
    {
        string[] serveArgs = [];
        if (request.Action == "register" || request.RegisterAbsent)
        {
            // The same policy validation config and serve use, before any client is touched.
            // Without --access and --allow the entry says local explicitly, so FOLIRA_ROOTS of
            // this process is never baked into a client's configuration.
            var access = request.Access;
            if (!access.Contains("--access") && !access.Contains("--allow")) access = ["--access", "local", .. access];
            AccessOptions options;
            try { options = AccessOptions.Parse(access.ToArray()); }
            catch (ArgumentException e) { throw new FoliraException("invalid_access", e.Message, "Use --access local, or --access restricted with at least one existing --allow directory."); }
            _ = options.CreatePolicy();
            serveArgs = ["serve", .. options.Arguments];
        }
        if (request.Action != "status" && RegistrationState.Elevated())
            throw new FoliraException("elevated_process", $"client-registration {request.Action} refuses to run elevated: client configurations belong to the signed-in user, and an elevated process may write another account's files.",
                "Run it again from a normal (not administrator) terminal as the user whose client should change.");

        var located = Locate(request);
        if (located.Problem is { } problem)
            return problem.State == "not_configured" && (request.Action == "register" || request.RegisterAbsent)
                ? problem with { Success = false, State = "failed", Code = "client_not_found", Action = "Install and start the Claude desktop app once, or pass --config-root with the directory of its claude_desktop_config.json." }
                : problem;
        var client = located.Client!;
        return request.Action switch
        {
            "status" => ReadStatus(client),
            "register" => Attempt(() => Register(client, serveArgs, request.Replace)),
            "adopt" => Attempt(() => Adopt(client, request.From!, request.RegisterAbsent ? serveArgs : null)),
            _ => Attempt(() => Remove(client)),
        };
    }

    // Codex is read through its CLI; without one, registration is honestly unknown, not an error.
    static Status ReadStatus(ClientConfig client)
    {
        try { return Describe(client, client.Read(), RegistrationState.Peek()); }
        catch (FoliraException e) when (client is CodexClient && e.Code is "client_cli_not_found" or "client_cli_unsupported")
        {
            return new(true, client.Id, "unknown", $"{client.Name} configuration {client.File} exists, but Folira reads it only through the Codex CLI. {e.Message}")
            {
                Scope = client.Scope,
                ConfigPath = client.File,
                Action = e.Action,
            };
        }
    }

    // A JSON client file that changed between Folira's read and write is read again.
    static Status Attempt(Func<Status> operation)
    {
        for (int attempt = 1; ; attempt++)
        {
            try { return operation(); }
            catch (ConfigChangedException) when (attempt < 3) { Thread.Sleep(200 * attempt); }
            catch (ConfigChangedException)
            {
                throw new FoliraException("client_config_changed", "The client kept changing its configuration while Folira tried to update it; nothing was changed.", "Close the client, then retry.");
            }
        }
    }

    sealed record Located(ClientConfig? Client, Status? Problem);

    static Located Locate(Request request)
    {
        string? root = request.ConfigRoot;
        switch (request.Client)
        {
            case "claude": return new(new ClaudeCodeClient(ClaudeConfigFile(root), root, request.ClientExe), null);
            case "codex": return new(new CodexClient(CodexConfigFile(root), root, request.ClientExe), null);
            case "antigravity":
                return new(new JsonFileClient("antigravity", "Antigravity", AntigravityConfigFile(root), "Check the folira entry with Antigravity's Edit config; it needs command and args."), null);
            default:
                var (file, candidates) = ClaudeDesktopConfigFile(root);
                if (file is not null)
                    return new(new JsonFileClient("claude-desktop", "Claude desktop", file, "Check the folira entry in the Claude desktop app's Settings > Developer > Edit Config; it needs command and args."), null);
                if (candidates.Length > 1)
                    return new(null, new(false, "claude-desktop", "ambiguous", "Several Claude desktop configuration locations exist, so Folira does not choose one.")
                    {
                        Code = "client_config_ambiguous",
                        Scope = "user",
                        Candidates = candidates,
                        Action = "Pass --config-root with the directory of the claude_desktop_config.json the Claude desktop app uses.",
                    });
                return new(null, new(true, "claude-desktop", "not_configured", "No Claude desktop app data was found (%APPDATA%\\Claude, %LOCALAPPDATA%\\Claude-Data\\claude_*, or the packaged app's LocalCache).") { Scope = "user" });
        }
    }

    // The same file scripts/register-claude.ps1 reads for user scope: CLAUDE_CONFIG_DIR, else the
    // profile directory. --config-root takes the place of either.
    internal static string ClaudeConfigFile(string? configRoot)
    {
        string? directory = configRoot ?? (Environment.GetEnvironmentVariable("CLAUDE_CONFIG_DIR") is { Length: > 0 } configured ? configured : null);
        return Path.Combine(directory ?? Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), ".claude.json");
    }

    // CODEX_HOME, else profile\.codex; --config-root takes the place of either and is passed to the
    // Codex CLI as CODEX_HOME.
    internal static string CodexConfigFile(string? configRoot)
    {
        string? directory = configRoot ?? (Environment.GetEnvironmentVariable("CODEX_HOME") is { Length: > 0 } configured ? configured : null);
        return Path.Combine(directory ?? Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), ".codex"), "config.toml");
    }

    // Where Antigravity's Edit config opened the file on a maintainer host (profile\.gemini\config);
    // other Antigravity versions may keep it elsewhere. --config-root replaces the profile directory.
    internal static string AntigravityConfigFile(string? configRoot)
        => Path.Combine(configRoot ?? Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), ".gemini", "config", "mcp_config.json");

    // The Claude desktop app's own MCP configuration (separate from Claude Code's): a classic
    // install keeps it in %APPDATA%\Claude, the current Windows app in
    // %LOCALAPPDATA%\Claude-Data\claude_<id>, and an MSIX-virtualized one in the package's
    // LocalCache. Exactly one existing file (or, with none, exactly one existing app directory)
    // is used; several are reported as candidates. --config-root names the directory.
    internal static (string? File, string[] Candidates) ClaudeDesktopConfigFile(string? configRoot)
    {
        const string Name = "claude_desktop_config.json";
        if (configRoot is not null) return (Path.Combine(configRoot, Name), []);
        string Folder(string variable, Environment.SpecialFolder fallback) => Environment.GetEnvironmentVariable(variable) is { Length: > 0 } value ? value : Environment.GetFolderPath(fallback);
        string roaming = Folder("APPDATA", Environment.SpecialFolder.ApplicationData), local = Folder("LOCALAPPDATA", Environment.SpecialFolder.LocalApplicationData);
        var directories = new List<string> { Path.Combine(roaming, "Claude") };
        IEnumerable<string> Under(string parent, string pattern)
        {
            try { return Directory.Exists(parent) ? Directory.EnumerateDirectories(parent, pattern).ToArray() : []; }
            catch (Exception e) when (e is IOException or UnauthorizedAccessException) { return []; }
        }
        directories.AddRange(Under(Path.Combine(local, "Claude-Data"), "claude_*").Order(StringComparer.OrdinalIgnoreCase));
        directories.AddRange(Under(Path.Combine(local, "Packages"), "Claude_*").Order(StringComparer.OrdinalIgnoreCase).Select(p => Path.Combine(p, "LocalCache", "Roaming", "Claude")));
        var files = directories.Select(d => Path.Combine(d, Name)).Where(File.Exists).ToArray();
        if (files.Length == 1) return (files[0], []);
        if (files.Length > 1) return (null, files);
        var existing = directories.Where(Directory.Exists).ToArray();
        return existing.Length == 1 ? (Path.Combine(existing[0], Name), []) : (null, existing);
    }

    static bool? Owns(ConfigRead read, RegistrationState.Owned? record) => read.Entry is null ? null : record is not null && JsonNode.DeepEquals(record.Entry, read.Entry);

    static Status Describe(ClientConfig client, ConfigRead read, IReadOnlyList<RegistrationState.Owned>? records)
    {
        if (read.Problem is { } problem) return problem;
        string file = client.File;
        bool localScope = client is ClaudeCodeClient;
        string notInspected = localScope ? " Project .mcp.json files are not inspected." : " Folira checks only this location.";
        if (!read.FileExists)
            return new(true, client.Id, "not_configured", $"No {client.Name} configuration at {file}.{notInspected}") { Scope = client.Scope, ConfigPath = file, ClientExe = client.ClientExe };
        int? localProjects = read.LocalScopeProjects;
        if (read.Entry is null)
        {
            if (localProjects > 0)
                return new(true, client.Id, "configured_local_scope", FormattableString.Invariant($"No user-scope folira entry in {file}; local-scope entries exist for {localProjects} project(s) only, so sessions in other folders do not load Folira. Connection is not checked.")) { Scope = "local", ConfigPath = file, LocalScopeProjects = localProjects };
            return new(true, client.Id, "not_configured", $"No folira entry in {client.Name} configuration {file}.{notInspected}") { Scope = client.Scope, ConfigPath = file, LocalScopeProjects = localProjects, ClientExe = client.ClientExe };
        }
        bool? owned = records is null ? null : Owns(read, RegistrationState.Find(records, client.Id, file));
        if (read.Command is not { } command)
            return new(true, client.Id, "unrecognized_entry", $"{client.Name} configuration {file}: the folira entry has no command text or its args is not a list of strings. Folira does not recognize this format, so registration is unknown.")
            {
                Scope = client.Scope,
                ConfigPath = file,
                Owned = owned,
                LocalScopeProjects = localProjects,
                ClientExe = client.ClientExe,
                Action = client.RepairAction,
            };
        bool exists = Path.IsPathFullyQualified(command) && File.Exists(command);
        bool matches = exists && SamePath(command, Engine);
        string target = matches ? "this folira.exe" : exists ? "a different folira.exe or program" : "a command that was not found as an absolute file";
        string local = localProjects > 0 ? FormattableString.Invariant($" Local-scope folira entries exist for {localProjects} project(s) and take precedence there.") : "";
        string disabled = read.Enabled == false ? $" The entry is disabled in {client.Name}." : "";
        string ownership = owned switch { true => " Folira's register wrote this entry.", false => " Folira's register did not write this entry, or it changed since.", _ => "" };
        return new(true, client.Id, "configured", $"Configured in {client.Name} {client.Scope} scope; the entry starts {target}.{disabled} Connection is not checked: {client.Name} loads it when a new session starts.{local}{ownership}")
        {
            Scope = client.Scope,
            ConfigPath = file,
            Owned = owned,
            Command = command,
            Args = read.Args,
            Enabled = read.Enabled,
            CommandExists = exists,
            CommandMatchesEngine = matches,
            LocalScopeProjects = localProjects,
            ClientExe = client.ClientExe,
        };
    }

    // Problems that make a file unusable are refused before any change.
    static Status Refused(Status problem) => problem with
    {
        Success = false,
        Code = problem.Code ?? "client_config_unrecognized",
        Action = "Folira did not change the file. " + problem.Action,
    };

    static string Describe(ConfigRead read) => read.Command is { } command ? "starts " + command : "has a form Folira does not recognize";

    static Status Register(ClientConfig client, string[] args, bool replace)
    {
        string engine = Engine, file = client.File;
        using var state = RegistrationState.Acquire();
        var read = client.Read();
        if (read.Problem is { } problem) return Refused(problem);
        var record = state.Find(client.Id, file);
        bool owned = Owns(read, record) == true;
        Status Result(bool success, string kind, string message) => new(success, client.Id, kind, message) { Scope = client.Scope, ConfigPath = file, ClientExe = client.ClientExe };

        if (read.Entry is not null && client.Matches(read, engine, args))
        {
            // The entry is exactly what register writes for this engine, so Folira can own it.
            if (!owned) state.Put(new(client.Id, file, engine, read.Entry, DateTimeOffset.UtcNow, null, null));
            return Result(true, "unchanged", $"{client.Name} already starts this folira.exe with these arguments; nothing was written. Start a new {client.Name} session to load it.") with { Owned = true, Command = engine, Args = args };
        }

        string kind;
        if (read.Entry is null) kind = "registered";
        else if (owned && SamePath(record!.Engine, engine)) kind = "updated";
        else if (replace) kind = "replaced";
        else
        {
            string why = owned ? $"was written by another Folira copy ({record!.Engine})" : "was not written by Folira's register, or was changed after it";
            return Result(false, "conflict", $"{client.Name} already has a folira entry that {Describe(read)}; it {why}, so register left it unchanged.") with
            {
                Code = "registration_conflict",
                Owned = owned,
                Command = read.Command,
                Args = read.Args,
                Action = "Run register again with --replace to replace that entry (Folira keeps it in its registration record and a backup), or change it in the client.",
            };
        }

        string? backup = read.Bytes is { } bytes ? state.Backup(client.Id, file, bytes) : null;
        ConfigRead after;
        try
        {
            client.Write(read, engine, args);
            after = client.Read();
            if (after.Problem is not null || after.Command != engine || after.Args is not { } written || !written.SequenceEqual(args))
                throw new FoliraException("registration_not_verified", $"{client.Name} did not report the folira entry Folira wrote, so ownership was not recorded.", "Check the folira entry with the client; the backup holds the configuration as Folira found it.");
        }
        catch (FoliraException e) { return Result(false, "failed", e.Message) with { Code = e.Code, Action = e.Action, Backup = backup }; }
        var previous = kind == "replaced" ? read.Entry : kind == "updated" ? record!.PreviousEntry : null;
        state.Put(new(client.Id, file, engine, after.Entry!, DateTimeOffset.UtcNow, previous?.DeepClone(), backup));
        string message = kind switch
        {
            "registered" => $"Registered this folira.exe in {client.Name} {client.Scope} scope.",
            "updated" => $"Updated the folira entry this folira.exe registered in {client.Name}.",
            _ => $"Replaced the folira entry that {Describe(read)} in {client.Name}; Folira kept the previous entry in its registration record.",
        };
        return Result(true, kind, message + $" Connection is not checked: start a new {client.Name} session to load it.") with { Owned = true, Command = engine, Args = args, Backup = backup };
    }

    static Status Remove(ClientConfig client)
    {
        string engine = Engine, file = client.File;
        using var state = RegistrationState.Acquire();
        var read = client.Read();
        if (read.Problem is { } problem) return Refused(problem);
        Status Result(bool success, string kind, string message) => new(success, client.Id, kind, message) { Scope = client.Scope, ConfigPath = file, ClientExe = client.ClientExe };
        if (read.Entry is null)
        {
            state.Remove(client.Id, file);
            return Result(true, "not_configured", $"No user-scope folira entry in {client.Name} configuration {file}; nothing to remove.") with { LocalScopeProjects = read.LocalScopeProjects };
        }
        var record = state.Find(client.Id, file);
        bool owned = Owns(read, record) == true;
        if (!owned || !SamePath(record!.Engine, engine))
            return Result(false, "preserved", $"{client.Name}'s folira entry {Describe(read)} and " + (owned ? $"was registered by another Folira copy ({record!.Engine})" : "was not written by Folira's register, or was changed after it") + "; remove left it unchanged.") with
            {
                Code = owned ? "entry_owned_by_other_copy" : "entry_not_owned",
                Owned = owned,
                Command = read.Command,
                Args = read.Args,
                Action = owned ? "Remove it with the Folira copy that registered it, or edit the client configuration." : $"Remove the folira entry in {client.Name} yourself if it is no longer needed; other entries are unaffected.",
            };
        string backup = state.Backup(client.Id, file, read.Bytes!);
        try
        {
            client.Delete(read);
            var after = client.Read();
            if (after.Problem is not null || after.Entry is not null)
                throw new FoliraException("registration_not_verified", $"{client.Name} still reports a folira entry after removal.", "Check the folira entry with the client; the backup holds the configuration as Folira found it.");
        }
        catch (FoliraException e) { return Result(false, "failed", e.Message) with { Code = e.Code, Action = e.Action, Backup = backup, Owned = true }; }
        state.Remove(client.Id, file);
        string previous = record.PreviousEntry is null ? "" : " The entry register had replaced is not restored; earlier copies of the configuration are in Folira's registration backups.";
        return Result(true, "removed", $"Removed the folira entry this folira.exe registered in {client.Name}; other entries are unchanged.{previous}") with { Backup = backup, Owned = null };
    }

    // registerArgs is set for adopt --register: with no entry, or one outside the installation,
    // register runs as usual (an entry it does not own stays a conflict). An entry of this
    // installation keeps its arguments, so access settings chosen earlier are never reset.
    static Status Adopt(ClientConfig client, string from, string[]? registerArgs)
        => AdoptEntry(client, from, registerArgs is not null) ?? Register(client, registerArgs!, replace: false);

    // Null asks the caller to register (only when register is true).
    static Status? AdoptEntry(ClientConfig client, string from, bool register)
    {
        string engine = Engine, file = client.File;
        using var state = RegistrationState.Acquire();
        var read = client.Read();
        if (read.Problem is { } problem) return Refused(problem);
        Status Result(bool success, string kind, string message) => new(success, client.Id, kind, message) { Scope = client.Scope, ConfigPath = file, ClientExe = client.ClientExe };
        if (read.Entry is null)
            return register ? null : Result(true, "not_configured", $"No user-scope folira entry in {client.Name} configuration {file}; adopt changed nothing.") with { LocalScopeProjects = read.LocalScopeProjects };
        var record = state.Find(client.Id, file);
        bool owned = Owns(read, record) == true;
        if (read.Command is { } current && Path.IsPathFullyQualified(current) && SamePath(current, engine))
            return Result(true, "unchanged", $"{client.Name}'s folira entry already starts this folira.exe; nothing was written.") with { Owned = owned, Command = current, Args = read.Args };
        if (read.Command is not { } command || !InDirectory(command, from))
            return register ? null : Result(true, "other_entry", $"{client.Name}'s folira entry {Describe(read)}, which is not part of the installation in {from}; adopt left it unchanged.") with { Owned = owned, Command = read.Command, Args = read.Args };
        if (!owned || !InDirectory(record!.Engine, from) || read.Args is not { } args)
            return Result(false, "preserved", $"{client.Name}'s folira entry starts {command} in this installation, but it was not written by Folira's register or was changed after it; adopt left it unchanged.") with
            {
                Code = "entry_not_owned",
                Owned = owned,
                Command = command,
                Args = read.Args,
                Action = "Enable Folira for this client again in Folira Setup, which asks before replacing the entry, or update the entry in the client.",
            };

        string? backup = read.Bytes is { } bytes ? state.Backup(client.Id, file, bytes) : null;
        ConfigRead after;
        try
        {
            client.Write(read, engine, args);
            after = client.Read();
            if (after.Problem is not null || after.Command != engine || after.Args is not { } written || !written.SequenceEqual(args))
                throw new FoliraException("registration_not_verified", $"{client.Name} did not report the folira entry Folira wrote, so ownership was not recorded.", "Check the folira entry with the client; the backup holds the configuration as Folira found it.");
        }
        catch (FoliraException e) { return Result(false, "failed", e.Message) with { Code = e.Code, Action = e.Action, Backup = backup }; }
        state.Put(new(client.Id, file, engine, after.Entry!, DateTimeOffset.UtcNow, record!.PreviousEntry?.DeepClone(), backup));
        string moved = $"Moved the folira entry {record.Engine} registered in {client.Name} to this folira.exe with the same arguments. Connection is not checked: start a new {client.Name} session to load it.";
        return Result(true, "updated", moved) with { Owned = true, Command = engine, Args = args, Backup = backup };
    }

    // Whether path is inside directory (not the directory itself), compared as full paths.
    static bool InDirectory(string path, string directory)
    {
        if (!Path.IsPathFullyQualified(path)) return false;
        try
        {
            string parent = Path.GetFullPath(directory);
            if (!Path.EndsInDirectorySeparator(parent)) parent += Path.DirectorySeparatorChar;
            return Path.GetFullPath(path).StartsWith(parent, StringComparison.OrdinalIgnoreCase);
        }
        catch (Exception e) when (e is ArgumentException or NotSupportedException or PathTooLongException) { return false; }
    }

    static bool SamePath(string a, string b)
    {
        try { return string.Equals(Path.GetFullPath(a), Path.GetFullPath(b), StringComparison.OrdinalIgnoreCase); }
        catch (Exception e) when (e is ArgumentException or NotSupportedException or PathTooLongException) { return false; }
    }
}
