using System.ComponentModel;
using System.Text.Json;

namespace Folira.Desktop;

// The GUI-free part of the Client registrations tab: which engine command each button runs and
// what its JSON result means for a row. The engine contract is folira.exe client-registration
// status|register|remove (docs/ACCESS.md); MainWindow only renders these views.

// One MCP client, by its engine --client id. UsesCli: Folira changes it through the client's own
// CLI, so an explicit claude.exe/codex.exe path may be passed as --client-exe.
internal sealed record ClientDefinition(string Id, string Name, string LocationPlaceholder, string ReloadHint, string ManualRemoval, bool UsesCli);

internal static class ClientCatalog
{
    public static readonly ClientDefinition[] All =
    [
        new("claude", "Claude Code", "Claude Code profile directory",
            "Start a new Claude Code session to load it.",
            "Run claude mcp remove --scope user folira in a terminal.", UsesCli: true),
        new("claude-desktop", "Claude desktop app", "Claude desktop config folder",
            "Quit the Claude desktop app completely (including from the notification area) and start it again to load it.",
            "In the Claude desktop app, open Settings > Developer > Edit Config and delete the folira entry under mcpServers.", UsesCli: false),
        new("codex", "Codex", "Codex home",
            "Start a new Codex session, or restart the Codex app, to load it.",
            "Run codex mcp remove folira in a terminal, or delete the [mcp_servers.folira] section of config.toml.", UsesCli: true),
        new("antigravity", "Antigravity", "Antigravity profile directory",
            "Restart Antigravity, or refresh its MCP servers, to load it.",
            "In Antigravity, open the MCP servers' Edit config (mcp_config.json) and delete the folira entry under mcpServers.", UsesCli: false),
    ];
}

// The Document access section, applied to entries that Enable writes.
internal sealed record AccessChoice(bool Restricted, IReadOnlyList<string> Allow, IReadOnlyList<string> Deny)
{
    public static readonly AccessChoice Local = new(false, [], []);
}

// The optional locations typed for one client; blank means the engine's default.
internal sealed record ClientInputs(string? ConfigRoot, string? ClientExe)
{
    public static readonly ClientInputs Default = new(null, null);
}

internal static class RegistrationArguments
{
    public static List<string> Status(ClientDefinition client, ClientInputs inputs) => Common("status", client, inputs);

    public static List<string> Remove(ClientDefinition client, ClientInputs inputs) => Common("remove", client, inputs);

    // --replace is added only when the caller has the user's confirmation for it.
    public static List<string> Register(ClientDefinition client, ClientInputs inputs, AccessChoice access, bool replace)
    {
        var args = Common("register", client, inputs);
        if (replace) args.Add("--replace");
        args.AddRange(["--access", access.Restricted ? "restricted" : "local"]);
        if (access.Restricted)
            foreach (string path in access.Allow) args.AddRange(["--allow", path]);
        foreach (string path in access.Deny) args.AddRange(["--deny", path]);
        return args;
    }

    static List<string> Common(string action, ClientDefinition client, ClientInputs inputs)
    {
        var args = new List<string> { "client-registration", action, "--client", client.Id };
        if (Clean(inputs.ConfigRoot) is { } root) args.AddRange(["--config-root", root]);
        if (client.UsesCli && Clean(inputs.ClientExe) is { } exe) args.AddRange(["--client-exe", exe]);
        return args;
    }

    // A path pasted from Explorer's "Copy as path" keeps its quotes; they are not part of it.
    public static string? Clean(string? text)
    {
        string value = (text ?? "").Trim();
        if (value.Length >= 2 && value[0] == '"' && value[^1] == '"') value = value[1..^1].Trim();
        return value.Length == 0 ? null : value;
    }
}

// The engine's one JSON object (stdout, or a top-level error on stderr) and its exit code.
internal sealed record RegistrationReport(int ExitCode, bool Found)
{
    public bool Success { get; init; }
    public string? State { get; init; }
    public string? Code { get; init; }
    public string? Message { get; init; }
    public string? Action { get; init; }
    public bool? Owned { get; init; }
    public string? Command { get; init; }
    public bool? Enabled { get; init; }
    public bool? CommandExists { get; init; }
    public bool? CommandMatchesEngine { get; init; }
    public string? ConfigPath { get; init; }
    public string? Backup { get; init; }
    public string[] Candidates { get; init; } = [];

    // Exit 2 is the engine's answer for an entry it left unchanged, not a failure.
    public bool Expected => Found && (ExitCode == 0 && Success || ExitCode == 2 && State is "conflict" or "preserved");

    public static RegistrationReport From(CommandResult result)
    {
        if ((result.FindReport("state") ?? result.FindReport("code")) is not { } json) return new(result.ExitCode, false);
        static bool? Flag(JsonElement value) => value.ValueKind switch { JsonValueKind.True => true, JsonValueKind.False => false, _ => null };
        var candidates = json.Property("candidates");
        return new(result.ExitCode, true)
        {
            Success = json.Property("success").ValueKind == JsonValueKind.True,
            State = json.String("state"),
            Code = json.String("code"),
            Message = json.String("message"),
            Action = json.String("action"),
            Owned = Flag(json.Property("owned")),
            Command = json.String("command"),
            Enabled = Flag(json.Property("enabled")),
            CommandExists = Flag(json.Property("commandExists")),
            CommandMatchesEngine = Flag(json.Property("commandMatchesEngine")),
            ConfigPath = json.String("configPath"),
            Backup = json.String("backup"),
            Candidates = candidates.ValueKind == JsonValueKind.Array
                ? candidates.EnumerateArray().Where(c => c.ValueKind == JsonValueKind.String).Select(c => c.GetString()!).ToArray()
                : [],
        };
    }
}

internal enum ClientAction { Enable, Disable }

// What one row shows: State and Ownership (second line, optional) in the status column, the
// action button's label, and Detail, the engine's explanation for the tooltip and result text.
internal sealed record ClientRowView(string State, string? Ownership, ClientAction Action, string Detail)
{
    public string StatusText => Ownership is null ? State : State + Environment.NewLine + Ownership;
}

internal enum OutcomeKind { Done, Unchanged, NeedsConfirmation, Declined, Preserved, Failed }

// The result of Enable or Disable for one client. For NeedsConfirmation, Text is the question.
internal sealed record ActionOutcome(OutcomeKind Kind, string Text)
{
    public bool Succeeded => Kind is OutcomeKind.Done or OutcomeKind.Unchanged;
}

internal static class ClientViews
{
    public const string ElevatedText = "Run Folira Setup without administrator rights; client settings belong to your user account.";
    const string NotChecked = "Folira does not check the connection.";

    public static ClientRowView Unchecked { get; } = new("Not checked yet", null, ClientAction.Enable, "");
    public static ClientRowView LocationChanged { get; } = new("Not checked (location changed)", "Refresh to check this location", ClientAction.Enable, "");

    public static ClientRowView CouldNotCheck(string message) => new("Could not check", null, ClientAction.Enable, message);

    public static ClientRowView FromStatus(ClientDefinition client, RegistrationReport report)
    {
        string detail = Detail(report);
        if (!report.Found) return CouldNotCheck("The Folira engine did not return a registration status. It may be from an older build than Folira Setup.");
        switch (report.State)
        {
            case "configured" when report.Success:
                {
                    string command = Shorten(report.Command);
                    string ownership = report.Owned switch
                    {
                        true => "Owned by Folira",
                        false => "Not owned: written elsewhere or changed since",
                        _ => "Ownership not recorded",
                    };
                    if (report.Enabled == false)
                        return new(report.CommandMatchesEngine == true ? $"Turned off in {client.Name} (this Folira)" : $"Turned off in {client.Name}: {command}", ownership, ClientAction.Enable, detail);
                    if (report.CommandMatchesEngine == true) return new("Enabled (this Folira)", ownership, ClientAction.Disable, detail);
                    string other = report.CommandExists == false ? "command not found"
                        : IsFolira(report.Command) ? "another Folira copy" : "another program";
                    return new($"Enabled — {other}: {command}", ownership, ClientAction.Enable, detail);
                }
            case "configured_local_scope" when report.Success: return new("Not enabled", "Only project-level entries exist", ClientAction.Enable, detail);
            case "not_configured" when report.Success: return new("Not enabled", null, ClientAction.Enable, detail);
            case "unknown" when report.Success: return new("Unknown (CLI not found)", client.UsesCli ? "Set the CLI path under Advanced" : null, ClientAction.Enable, detail);
            case "unrecognized_entry": return new("Unrecognized folira entry", report.Owned == true ? "Owned by Folira" : null, ClientAction.Enable, detail);
            case "unreadable": return new("Unreadable configuration", "Folira does not change it", ClientAction.Enable, detail);
            case "ambiguous": return new("Ambiguous config location", "Enter the config folder to use", ClientAction.Enable, detail);
            default: return new("Could not check", report.Code?.Replace('_', ' '), ClientAction.Enable, detail);
        }
    }

    public static ActionOutcome AfterRegister(ClientDefinition client, RegistrationReport report, string engine)
    {
        if (report.Expected && report.State == "conflict") return new(OutcomeKind.NeedsConfirmation, ReplaceQuestion(client, report, engine));
        if (!report.Expected || !report.Success) return Failure(client, report);
        string done = report.State switch
        {
            "unchanged" => $"{client.Name} already starts this Folira with these access settings; nothing was changed.",
            "updated" => $"Updated the Folira entry in {client.Name} with the current access settings.",
            "replaced" => $"Replaced the previous folira entry in {client.Name}; it now starts this Folira. The old entry is kept in Folira's registration record.",
            _ => $"Enabled Folira in {client.Name}.",
        };
        return new(report.State == "unchanged" ? OutcomeKind.Unchanged : OutcomeKind.Done, Join(done, BackupLine(report), $"{client.ReloadHint} {NotChecked}"));
    }

    public static ActionOutcome AfterRemove(ClientDefinition client, RegistrationReport report)
    {
        if (report.Expected && report.State == "preserved")
        {
            string why = report.Code == "entry_owned_by_other_copy"
                ? "another Folira copy registered it; remove it with that copy, or by hand"
                : "Folira did not write it, or it was changed after Folira wrote it";
            return new(OutcomeKind.Preserved, Join(
                $"Folira left the folira entry in {client.Name} unchanged: {why}.",
                $"Command: {report.Command ?? "(a form Folira does not recognize)"}",
                $"Configuration: {report.ConfigPath ?? "(not reported)"}",
                $"To remove it yourself: {client.ManualRemoval} Other MCP servers are not affected."));
        }
        if (!report.Expected || !report.Success) return Failure(client, report);
        if (report.State == "not_configured") return new(OutcomeKind.Unchanged, $"Folira is already disabled in {client.Name}; nothing was changed.");
        return new(OutcomeKind.Done, Join($"Disabled Folira in {client.Name}; other MCP servers are unchanged.", BackupLine(report), $"{client.ReloadHint} {NotChecked}"));
    }

    public static string ReplaceQuestion(ClientDefinition client, RegistrationReport report, string engine)
        => string.Join(Environment.NewLine,
            $"{client.Name} already has a folira entry that starts:",
            report.Command ?? "(a form Folira does not recognize)",
            "",
            report.Owned == true ? "Another Folira copy registered it." : "Folira did not write it, or it was changed after Folira wrote it.",
            "",
            $"Replace it? {client.Name} will then start this Folira instead:",
            engine,
            "",
            "Folira keeps the old entry in its registration record and backs up the configuration file before changing it.");

    static ActionOutcome Failure(ClientDefinition client, RegistrationReport report)
    {
        if (report.Code == "elevated_process") return new(OutcomeKind.Failed, ElevatedText);
        if (!report.Found) return new(OutcomeKind.Failed, FormattableString.Invariant($"The Folira engine did not return a registration result (exit {report.ExitCode}). It may be from an older build than Folira Setup."));
        string? hint = client.UsesCli && report.Code is "client_cli_not_found" or "client_cli_unsupported"
            ? $"Under Advanced, enter the full path of {(client.Id == "claude" ? "claude.exe" : "codex.exe")}."
            : null;
        string candidates = report.Candidates.Length == 0 ? "" : "Locations found: " + string.Join("; ", report.Candidates);
        return new(OutcomeKind.Failed, Join(report.Message ?? "The command failed.", report.Action, candidates, hint, BackupLine(report)));
    }

    static string Detail(RegistrationReport report)
    {
        string candidates = report.Candidates.Length == 0 ? "" : "Locations found: " + string.Join("; ", report.Candidates);
        return Join(report.Message, report.Action, candidates, report.ConfigPath is { } path ? "Configuration: " + path : null);
    }

    static string? BackupLine(RegistrationReport report) => report.Backup is { } backup ? "Backup of the previous configuration: " + backup : null;

    static string Join(params string?[] lines) => string.Join(Environment.NewLine, lines.Where(line => !string.IsNullOrEmpty(line)));

    static bool IsFolira(string? command)
    {
        try { return command is not null && string.Equals(Path.GetFileName(command), "folira.exe", StringComparison.OrdinalIgnoreCase); }
        catch (ArgumentException) { return false; }
    }

    // Keeps the end of a long path, which names the copy: …\0.1.0-preview.7\folira.exe.
    public static string Shorten(string? command, int limit = 48)
    {
        if (string.IsNullOrEmpty(command)) return "(unrecognized command)";
        if (command.Length <= limit) return command;
        string[] parts = command.Split('\\', '/');
        string tail = parts.Length >= 2 ? parts[^2] + "\\" + parts[^1] : parts[^1];
        return tail.Length + 2 > limit ? "…" + command[^(limit - 1)..] : "…\\" + tail;
    }
}

// Runs the engine commands for one client and turns their results into views and outcomes.
// confirmReplace is asked only after a conflict; --replace is sent only when it returns true.
internal sealed class ClientRegistrationController(Func<IReadOnlyList<string>, Task<CommandResult>> run, string engine)
{
    public async Task<ClientRowView> StatusAsync(ClientDefinition client, ClientInputs inputs)
    {
        try { return ClientViews.FromStatus(client, RegistrationReport.From(await run(RegistrationArguments.Status(client, inputs)))); }
        catch (Exception e) when (e is InvalidOperationException or IOException or Win32Exception) { return ClientViews.CouldNotCheck(e.Message); }
    }

    public async Task<ActionOutcome> EnableAsync(ClientDefinition client, ClientInputs inputs, AccessChoice access, Func<string, bool> confirmReplace)
    {
        try
        {
            var outcome = ClientViews.AfterRegister(client, RegistrationReport.From(await run(RegistrationArguments.Register(client, inputs, access, replace: false))), engine);
            if (outcome.Kind != OutcomeKind.NeedsConfirmation) return outcome;
            if (!confirmReplace(outcome.Text)) return new(OutcomeKind.Declined, $"Left the existing folira entry in {client.Name} unchanged.");
            outcome = ClientViews.AfterRegister(client, RegistrationReport.From(await run(RegistrationArguments.Register(client, inputs, access, replace: true))), engine);
            // With --replace the engine never reports a conflict; anything else is shown as is.
            return outcome.Kind == OutcomeKind.NeedsConfirmation ? new(OutcomeKind.Failed, "The engine reported a conflict again after replacing; nothing more was changed.") : outcome;
        }
        catch (Exception e) when (e is InvalidOperationException or IOException or Win32Exception) { return new(OutcomeKind.Failed, e.Message); }
    }

    public async Task<ActionOutcome> DisableAsync(ClientDefinition client, ClientInputs inputs)
    {
        try { return ClientViews.AfterRemove(client, RegistrationReport.From(await run(RegistrationArguments.Remove(client, inputs)))); }
        catch (Exception e) when (e is InvalidOperationException or IOException or Win32Exception) { return new(OutcomeKind.Failed, e.Message); }
    }
}
