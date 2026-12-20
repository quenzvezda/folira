using System.Text.Json.Nodes;

namespace Folira.Desktop;

// Non-interactive checks of the companion, for build and CI hosts without Office or client CLIs.
//   --self-test                    mapping and argument checks of ClientRegistrations.cs (no engine)
//   --self-test <fresh directory>  also drives the real engine through ClientRegistrationController
//                                  for Antigravity and the Claude desktop app, isolated below
//                                  that directory
//   --smoke-test                   creates the window and checks the four client rows
//   --smoke-test <fresh directory> also shows the window off screen without activating it, runs
//                                  the tab's status refresh against empty client locations
//                                  below that directory and saves clients-tab.png there; no
//                                  action button is clicked
// Every engine run gets FOLIRA_REGISTRATION_DIR, APPDATA and LOCALAPPDATA inside the directory
// and no CLAUDE_CONFIG_DIR or CODEX_HOME; register and remove are refused without a
// --config-root inside it, so real client configurations and the real record are never used.
// Output goes to stdout: pipe it (| Out-Host) so PowerShell waits for this GUI executable.
internal static class DesktopSelfTest
{
    static int checks;
    static readonly List<string> Failures = [];

    static void Check(bool condition, string name, string? detail = null)
    {
        checks++;
        if (!condition) Failures.Add(detail is null ? name : name + " — " + detail);
    }

    public static int Run(string[] args)
    {
        if (args.Length > 1) { Console.Error.WriteLine("Usage: Folira.Desktop.exe --self-test [<fresh absolute directory>]"); return 2; }
        UseUtf8Output();
        try
        {
            ArgumentChecks();
            StatusChecks();
            OutcomeChecks();
            ControllerChecks().GetAwaiter().GetResult();
            if (args.Length == 1) EngineFlow(Prepare(args[0])).GetAwaiter().GetResult();
        }
        catch (Exception e) { Failures.Add("Unexpected " + e.GetType().Name + ": " + e.Message); }
        return Report("self-test");
    }

    public static int Smoke(MainWindow window, string[] args)
    {
        if (args.Length > 1) { Console.Error.WriteLine("Usage: Folira.Desktop.exe --smoke-test [<fresh absolute directory>]"); return 2; }
        UseUtf8Output();
        try
        {
            _ = window.Handle;
            window.CreateControl();
            Check(window.IsHandleCreated, "window handle created");
            string[] problems = window.ClientRowProblems().ToArray();
            Check(problems.Length == 0, "four client rows on the Client registrations tab", string.Join(" ", problems));
            if (args.Length == 1)
            {
                string work = Prepare(args[0]);
                var roots = ClientCatalog.All.ToDictionary(client => client.Id, client => Directory.CreateDirectory(Path.Combine(work, "roots", client.Id)).FullName);
                // Antigravity holds an entry of another Folira copy; the other clients have no configuration.
                string otherCopy = Path.Combine(Directory.CreateDirectory(Path.Combine(work, "other-copy", "0.0.1-old")).FullName, "folira.exe");
                File.WriteAllBytes(otherCopy, []);
                string antigravity = Directory.CreateDirectory(Path.Combine(roots["antigravity"], ".gemini", "config")).FullName;
                File.WriteAllText(Path.Combine(antigravity, "mcp_config.json"), new JsonObject { ["mcpServers"] = new JsonObject { ["folira"] = new JsonObject { ["command"] = otherCopy, ["args"] = new JsonArray("serve") } } }.ToJsonString());
                string[] expected = ["claude|Not enabled|Enable", "claude-desktop|Not enabled|Enable", "codex|Not enabled|Enable",
                    @"antigravity|Enabled — another Folira copy: …\0.0.1-old\folira.exe / Not owned: written elsewhere or changed since|Enable"];
                string[]? rows = null;
                string png = Path.Combine(work, "clients-tab.png");
                // A message loop for the tab's async refresh; the window stays off screen and inactive.
                var context = new ApplicationContext();
                async void Start(object? sender, EventArgs e)
                {
                    Application.Idle -= Start;
                    try
                    {
                        window.ShowOffScreen();
                        rows = await window.SmokeRefreshAsync(roots);
                        window.SaveImage(png);
                        window.Hide();
                    }
                    catch (Exception error) { Check(false, "status refresh", error.GetType().Name + ": " + error.Message); }
                    finally { context.ExitThread(); }
                }
                Application.Idle += Start;
                Application.Run(context);
                foreach (string row in rows ?? []) Console.WriteLine("row " + row);
                Check(rows is not null && rows.SequenceEqual(expected), "status refresh shows each row's state and action", string.Join(" || ", rows ?? []));
                Console.WriteLine("capture " + png);
            }
        }
        catch (Exception e) { Failures.Add("Unexpected " + e.GetType().Name + ": " + e.Message); }
        return Report("smoke-test");
    }

    // Paths and status text are not limited to the console code page.
    static void UseUtf8Output() => Console.SetOut(new StreamWriter(Console.OpenStandardOutput(), new System.Text.UTF8Encoding(false)) { AutoFlush = true });

    static int Report(string name)
    {
        foreach (string failure in Failures) Console.WriteLine("FAIL " + failure);
        Console.WriteLine(FormattableString.Invariant($"{name}: {checks - Failures.Count}/{checks} checks passed"));
        return Failures.Count == 0 ? 0 : 1;
    }

    // A fresh absolute directory, with the engine's per-user locations moved into it.
    static string Prepare(string directory)
    {
        if (!Path.IsPathFullyQualified(directory) || Path.Exists(directory))
            throw new ArgumentException("The work directory must be an absolute path that does not exist yet.");
        string work = Directory.CreateDirectory(directory).FullName;
        Environment.SetEnvironmentVariable("FOLIRA_REGISTRATION_DIR", Directory.CreateDirectory(Path.Combine(work, "registration")).FullName);
        Environment.SetEnvironmentVariable("APPDATA", Directory.CreateDirectory(Path.Combine(work, "appdata")).FullName);
        Environment.SetEnvironmentVariable("LOCALAPPDATA", Directory.CreateDirectory(Path.Combine(work, "localappdata")).FullName);
        Environment.SetEnvironmentVariable("CLAUDE_CONFIG_DIR", null);
        Environment.SetEnvironmentVariable("CODEX_HOME", null);
        Environment.SetEnvironmentVariable("FOLIRA_REGISTRATION_ASSUME_ELEVATED", null);
        return work;
    }

    static ClientDefinition Client(string id) => ClientCatalog.All.Single(client => client.Id == id);

    static CommandResult Result(int exit, string json) => new(exit, json, "");

    static void ArgumentChecks()
    {
        var restricted = new AccessChoice(true, [@"D:\Docs"], [@"D:\Docs\Private"]);
        Check(RegistrationArguments.Status(Client("claude"), new(" \"C:\\Profile\" ", @"C:\Tools\claude.exe")).SequenceEqual(
            ["client-registration", "status", "--client", "claude", "--config-root", @"C:\Profile", "--client-exe", @"C:\Tools\claude.exe"]),
            "status passes a trimmed, unquoted config root and the Claude Code CLI");
        Check(!RegistrationArguments.Status(Client("antigravity"), new(null, @"C:\Tools\claude.exe")).Contains("--client-exe"), "no --client-exe for antigravity");
        Check(!RegistrationArguments.Remove(Client("claude-desktop"), new("  ", @"C:\x.exe")).Any(a => a is "--config-root" or "--client-exe"), "blank location and no CLI for claude-desktop");
        Check(RegistrationArguments.Remove(Client("codex"), new(null, @"C:\Tools\codex.exe")).SequenceEqual(
            ["client-registration", "remove", "--client", "codex", "--client-exe", @"C:\Tools\codex.exe"]), "remove passes the Codex CLI");
        var register = RegistrationArguments.Register(Client("codex"), ClientInputs.Default, restricted, replace: false);
        Check(register.SequenceEqual(["client-registration", "register", "--client", "codex", "--access", "restricted", "--allow", @"D:\Docs", "--deny", @"D:\Docs\Private"]),
            "register passes restricted access", string.Join(" ", register));
        Check(!register.Contains("--replace"), "register without confirmation has no --replace");
        var local = RegistrationArguments.Register(Client("antigravity"), ClientInputs.Default, new AccessChoice(false, [@"D:\Docs"], [@"D:\Secret"]), replace: false);
        Check(local.SequenceEqual(["client-registration", "register", "--client", "antigravity", "--access", "local", "--deny", @"D:\Secret"]), "local access ignores allowed folders and keeps denied ones", string.Join(" ", local));
        Check(RegistrationArguments.Register(Client("antigravity"), ClientInputs.Default, AccessChoice.Local, replace: true).Contains("--replace"), "confirmed register passes --replace");
    }

    const string Engine = @"C:\Program Files\Folira\folira.exe";

    static ClientRowView Status(string id, int exit, string json) => ClientViews.FromStatus(Client(id), RegistrationReport.From(Result(exit, json)));

    static void StatusChecks()
    {
        var mine = Status("antigravity", 0, """{"success":true,"client":"antigravity","state":"configured","message":"m","owned":true,"command":"C:\\Program Files\\Folira\\folira.exe","args":["serve"],"commandExists":true,"commandMatchesEngine":true}""");
        Check(mine.State == "Enabled (this Folira)" && mine.Ownership == "Owned by Folira" && mine.Action == ClientAction.Disable, "own entry reads Enabled (this Folira) / Disable", mine.StatusText);
        var unowned = Status("claude", 0, """{"success":true,"client":"claude","state":"configured","message":"m","owned":false,"command":"C:\\Program Files\\Folira\\folira.exe","commandExists":true,"commandMatchesEngine":true}""");
        Check(unowned.Action == ClientAction.Disable && unowned.Ownership!.StartsWith("Not owned", StringComparison.Ordinal), "this Folira but not owned shows ownership", unowned.StatusText);
        var copy = Status("claude-desktop", 0, """{"success":true,"client":"claude-desktop","state":"configured","message":"m","owned":null,"command":"C:\\Tools\\Folira\\0.1.0-preview.7\\some-long-folder-name\\folira.exe","commandExists":true,"commandMatchesEngine":false}""");
        Check(copy.State == "Enabled — another Folira copy: …\\some-long-folder-name\\folira.exe" && copy.Ownership == "Ownership not recorded" && copy.Action == ClientAction.Enable,
            "another Folira copy is shortened and offers Enable", copy.StatusText);
        var program = Status("antigravity", 0, """{"success":true,"client":"antigravity","state":"configured","message":"m","owned":false,"command":"C:\\node\\node.exe","commandExists":true,"commandMatchesEngine":false}""");
        Check(program.State == "Enabled — another program: C:\\node\\node.exe", "another program is named", program.State);
        var missing = Status("antigravity", 0, """{"success":true,"client":"antigravity","state":"configured","message":"m","owned":false,"command":"C:\\gone\\folira.exe","commandExists":false,"commandMatchesEngine":false}""");
        Check(missing.State.StartsWith("Enabled — command not found", StringComparison.Ordinal) && missing.Action == ClientAction.Enable, "missing command", missing.State);
        var off = Status("codex", 0, """{"success":true,"client":"codex","state":"configured","message":"m","owned":false,"command":"C:\\Program Files\\Folira\\folira.exe","enabled":false,"commandExists":true,"commandMatchesEngine":true}""");
        Check(off.State == "Turned off in Codex (this Folira)" && off.Action == ClientAction.Enable, "Codex entry turned off offers Enable", off.State);
        var none = Status("codex", 0, """{"success":true,"client":"codex","state":"not_configured","message":"No Codex configuration","owned":null}""");
        Check(none.StatusText == "Not enabled" && none.Action == ClientAction.Enable && none.Detail.Contains("No Codex configuration", StringComparison.Ordinal), "not configured", none.StatusText);
        var local = Status("claude", 0, """{"success":true,"client":"claude","state":"configured_local_scope","message":"m","owned":null,"localScopeProjects":2}""");
        Check(local.State == "Not enabled" && local.Ownership == "Only project-level entries exist", "local scope only", local.StatusText);
        var unreadable = Status("antigravity", 1, """{"success":false,"client":"antigravity","state":"unreadable","message":"bad","code":"client_config_unreadable","owned":null}""");
        Check(unreadable.State == "Unreadable configuration" && unreadable.Action == ClientAction.Enable, "unreadable", unreadable.State);
        var ambiguous = Status("claude-desktop", 1, """{"success":false,"client":"claude-desktop","state":"ambiguous","message":"Several","code":"client_config_ambiguous","owned":null,"candidates":["C:\\A\\claude_desktop_config.json","C:\\B\\claude_desktop_config.json"]}""");
        Check(ambiguous.State == "Ambiguous config location" && ambiguous.Detail.Contains(@"C:\B\claude_desktop_config.json", StringComparison.Ordinal), "ambiguous lists candidates", ambiguous.Detail);
        var unknown = Status("codex", 0, """{"success":true,"client":"codex","state":"unknown","message":"m","code":null,"owned":null,"action":"Install"}""");
        Check(unknown.State == "Unknown (CLI not found)" && unknown.Ownership == "Set the CLI path under Advanced", "unknown Codex", unknown.StatusText);
        var older = ClientViews.FromStatus(Client("claude"), RegistrationReport.From(new CommandResult(1, "", """{"success":false,"code":"unknown_command","message":"Unknown command","action":"a"}""")));
        Check(older.State == "Could not check" && older.Ownership == "unknown command", "top-level engine error from stderr", older.StatusText);
        var silent = Status("claude", 1, "not json");
        Check(silent.State == "Could not check" && silent.Action == ClientAction.Enable, "no JSON result", silent.StatusText);
        Check(ClientViews.Shorten(@"C:\short\folira.exe") == @"C:\short\folira.exe", "short command kept");
    }

    static ActionOutcome Register(string id, int exit, string json) => ClientViews.AfterRegister(Client(id), RegistrationReport.From(Result(exit, json)), Engine);
    static ActionOutcome Remove(string id, int exit, string json) => ClientViews.AfterRemove(Client(id), RegistrationReport.From(Result(exit, json)));

    static void OutcomeChecks()
    {
        var registered = Register("claude-desktop", 0, """{"success":true,"client":"claude-desktop","state":"registered","message":"m","owned":true,"backup":"C:\\R\\backup.json"}""");
        Check(registered.Kind == OutcomeKind.Done && registered.Text.Contains("Enabled Folira in Claude desktop app.", StringComparison.Ordinal)
            && registered.Text.Contains(@"C:\R\backup.json", StringComparison.Ordinal) && registered.Text.Contains("Quit the Claude desktop app", StringComparison.Ordinal)
            && registered.Text.Contains("does not check the connection", StringComparison.Ordinal), "registered reports backup and reload", registered.Text);
        Check(Register("claude", 0, """{"success":true,"client":"claude","state":"unchanged","message":"m","owned":true}""").Kind == OutcomeKind.Unchanged, "unchanged");
        var replaced = Register("antigravity", 0, """{"success":true,"client":"antigravity","state":"replaced","message":"m","owned":true,"backup":"C:\\R\\b2.json"}""");
        Check(replaced.Kind == OutcomeKind.Done && replaced.Text.Contains("Replaced", StringComparison.Ordinal) && replaced.Text.Contains(@"C:\R\b2.json", StringComparison.Ordinal), "replaced", replaced.Text);
        var conflict = Register("antigravity", 2, """{"success":false,"client":"antigravity","state":"conflict","code":"registration_conflict","message":"m","owned":false,"command":"C:\\Old\\folira.exe","args":["serve"]}""");
        Check(conflict.Kind == OutcomeKind.NeedsConfirmation && conflict.Text.Contains(@"C:\Old\folira.exe", StringComparison.Ordinal) && conflict.Text.Contains(Engine, StringComparison.Ordinal)
            && conflict.Text.Contains("registration record", StringComparison.Ordinal) && conflict.Text.Contains("backs up", StringComparison.Ordinal), "conflict asks to replace", conflict.Text);
        var otherCopy = Register("antigravity", 2, """{"success":false,"client":"antigravity","state":"conflict","code":"registration_conflict","message":"m","owned":true,"command":"C:\\Old\\folira.exe"}""");
        Check(otherCopy.Text.Contains("Another Folira copy registered it.", StringComparison.Ordinal), "conflict names another copy", otherCopy.Text);
        Check(Register("antigravity", 1, """{"success":false,"client":"antigravity","state":"conflict","message":"m"}""").Kind == OutcomeKind.Failed, "conflict with exit 1 is a failure");
        Check(Register("antigravity", 2, """{"success":false,"client":"antigravity","state":"failed","code":"x","message":"m"}""").Kind == OutcomeKind.Failed, "exit 2 with failed state is a failure");
        var elevated = Register("claude", 1, """{"success":false,"client":"claude","state":"failed","code":"elevated_process","message":"refuses","action":"a"}""");
        Check(elevated.Kind == OutcomeKind.Failed && elevated.Text == ClientViews.ElevatedText, "elevated process", elevated.Text);
        var cli = Register("codex", 1, """{"success":false,"client":"codex","state":"failed","code":"client_cli_not_found","message":"No codex","action":"Install"}""");
        Check(cli.Kind == OutcomeKind.Failed && cli.Text.Contains("No codex", StringComparison.Ordinal) && cli.Text.Contains("Install", StringComparison.Ordinal) && cli.Text.Contains("codex.exe", StringComparison.Ordinal), "missing CLI points to Advanced", cli.Text);
        Check(Register("claude", 1, "").Kind == OutcomeKind.Failed, "no result is a failure");

        var removed = Remove("antigravity", 0, """{"success":true,"client":"antigravity","state":"removed","message":"m","owned":null,"backup":"C:\\R\\b3.json"}""");
        Check(removed.Kind == OutcomeKind.Done && removed.Text.Contains("Disabled Folira in Antigravity", StringComparison.Ordinal) && removed.Text.Contains(@"C:\R\b3.json", StringComparison.Ordinal), "removed", removed.Text);
        var already = Remove("antigravity", 0, """{"success":true,"client":"antigravity","state":"not_configured","message":"m","owned":null}""");
        Check(already.Kind == OutcomeKind.Unchanged && already.Text.Contains("already disabled", StringComparison.Ordinal), "already disabled", already.Text);
        var preserved = Remove("claude-desktop", 2, """{"success":false,"client":"claude-desktop","state":"preserved","code":"entry_not_owned","message":"m","owned":false,"command":"C:\\Old\\folira.exe","configPath":"C:\\C\\claude_desktop_config.json"}""");
        Check(preserved.Kind == OutcomeKind.Preserved && preserved.Text.Contains(@"C:\Old\folira.exe", StringComparison.Ordinal) && preserved.Text.Contains(@"C:\C\claude_desktop_config.json", StringComparison.Ordinal)
            && preserved.Text.Contains("Edit Config", StringComparison.Ordinal) && preserved.Text.Contains("did not write it", StringComparison.Ordinal), "preserved explains manual removal", preserved.Text);
        var copy = Remove("claude", 2, """{"success":false,"client":"claude","state":"preserved","code":"entry_owned_by_other_copy","message":"m","owned":true,"command":"C:\\Old\\folira.exe","configPath":"C:\\U\\.claude.json"}""");
        Check(copy.Text.Contains("another Folira copy registered it", StringComparison.Ordinal) && copy.Text.Contains("claude mcp remove", StringComparison.Ordinal), "preserved for another copy", copy.Text);
        Check(Remove("claude", 1, """{"success":false,"client":"claude","state":"failed","code":"registration_busy","message":"busy","action":"wait"}""").Kind == OutcomeKind.Failed, "remove failure");
    }

    static async Task ControllerChecks()
    {
        const string conflict = """{"success":false,"client":"antigravity","state":"conflict","code":"registration_conflict","message":"m","owned":false,"command":"C:\\Old\\folira.exe"}""";
        const string replaced = """{"success":true,"client":"antigravity","state":"replaced","message":"m","owned":true}""";
        var calls = new List<IReadOnlyList<string>>();
        Task<CommandResult> Fake(IReadOnlyList<string> args)
        {
            calls.Add(args);
            return Task.FromResult(args.Contains("--replace") ? Result(0, replaced) : Result(2, conflict));
        }
        var controller = new ClientRegistrationController(Fake, Engine);
        string? asked = null;
        var declined = await controller.EnableAsync(Client("antigravity"), ClientInputs.Default, AccessChoice.Local, question => { asked = question; return false; });
        Check(declined.Kind == OutcomeKind.Declined && calls.Count == 1 && !calls[0].Contains("--replace") && asked?.Contains(@"C:\Old\folira.exe", StringComparison.Ordinal) == true,
            "declined confirmation sends no --replace", string.Join(" | ", calls.Select(c => string.Join(" ", c))));
        calls.Clear();
        var accepted = await controller.EnableAsync(Client("antigravity"), ClientInputs.Default, AccessChoice.Local, _ => true);
        Check(accepted.Kind == OutcomeKind.Done && calls.Count == 2 && !calls[0].Contains("--replace") && calls[1].Contains("--replace"), "confirmed conflict reruns with --replace");

        var plain = new ClientRegistrationController(_ => Task.FromResult(Result(0, """{"success":true,"client":"claude","state":"registered","message":"m","owned":true}""")), Engine);
        bool prompted = false;
        var done = await plain.EnableAsync(Client("claude"), ClientInputs.Default, AccessChoice.Local, _ => prompted = true);
        Check(done.Kind == OutcomeKind.Done && !prompted, "no confirmation without a conflict");

        var broken = new ClientRegistrationController(_ => throw new InvalidOperationException("The Folira engine was not found."), Engine);
        Check((await broken.DisableAsync(Client("codex"), ClientInputs.Default)).Text == "The Folira engine was not found.", "engine start failure is reported");
        Check((await broken.StatusAsync(Client("codex"), ClientInputs.Default)).State == "Could not check", "status without engine");
    }

    // The real engine (found as Folira Setup finds it) against client locations inside the work
    // directory. confirmReplace stands in for the dialog.
    static async Task EngineFlow(string work)
    {
        var engine = new EngineCommands();
        if (!File.Exists(engine.Executable)) { Check(false, "engine flow", "folira.exe was not found beside or above Folira.Desktop.exe: " + engine.Executable); return; }
        Console.WriteLine("engine " + engine.Executable);
        bool replaceConfirmed = false;
        var log = new List<string>();
        async Task<CommandResult> Guarded(IReadOnlyList<string> args)
        {
            string registration = Environment.GetEnvironmentVariable("FOLIRA_REGISTRATION_DIR") ?? "";
            int root = args.ToList().IndexOf("--config-root");
            bool inside = root >= 0 && root + 1 < args.Count && Path.GetFullPath(args[root + 1]).StartsWith(work + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase);
            if (!registration.StartsWith(work + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase) || args[1] != "status" && !inside)
                throw new InvalidOperationException("Refused to run outside the work directory: " + string.Join(" ", args));
            if (args.Contains("--replace"))
            {
                Check(replaceConfirmed, "--replace only after confirmation", string.Join(" ", args));
                replaceConfirmed = false;
            }
            var result = await engine.RunAsync(args);
            log.Add(FormattableString.Invariant($"{string.Join(" ", args.Skip(1).Take(3))}{(args.Contains("--replace") ? " --replace" : "")} -> exit {result.ExitCode}"));
            return result;
        }
        var controller = new ClientRegistrationController(Guarded, engine.Executable);
        bool Refuse(string question) { Check(false, "no confirmation expected", question); return false; }

        var roots = ClientCatalog.All.ToDictionary(client => client.Id, client => Directory.CreateDirectory(Path.Combine(work, "roots", client.Id)).FullName);
        foreach (string id in new[] { "claude", "codex" })
        {
            var view = await controller.StatusAsync(Client(id), new(roots[id], null));
            Check(view.State == "Not enabled" && view.Action == ClientAction.Enable, id + " status without configuration", view.StatusText + " | " + view.Detail);
        }

        string otherCopy = Path.Combine(Directory.CreateDirectory(Path.Combine(work, "other-copy")).FullName, "folira.exe");
        File.WriteAllBytes(otherCopy, []);
        var files = new Dictionary<string, string>
        {
            ["antigravity"] = Path.Combine(roots["antigravity"], ".gemini", "config", "mcp_config.json"),
            ["claude-desktop"] = Path.Combine(roots["claude-desktop"], "claude_desktop_config.json"),
        };
        File.WriteAllText(files["claude-desktop"], """{ "keep": 1, "mcpServers": { "other": { "command": "C:\\Other\\other.exe", "args": [] } } }""");

        foreach (var (id, file) in files)
        {
            var client = Client(id);
            var inputs = new ClientInputs(roots[id], null);
            string Name(string step) => $"{id}: {step}";
            JsonObject? Read() => File.Exists(file) ? JsonNode.Parse(File.ReadAllText(file))?.AsObject() : null;
            string? Command() => Read()?["mcpServers"]?["folira"]?["command"]?.GetValue<string>();
            void Foreign()
            {
                var root = Read()!;
                root["mcpServers"]!["folira"] = new JsonObject { ["command"] = otherCopy, ["args"] = new JsonArray("serve") };
                File.WriteAllText(file, root.ToJsonString());
            }
            bool Others() => id != "claude-desktop" || Read() is { } root && root["keep"]?.GetValue<int>() == 1 && root["mcpServers"]?["other"] is not null;

            var view = await controller.StatusAsync(client, inputs);
            Check(view.State == "Not enabled" && view.Action == ClientAction.Enable, Name("initial status"), view.StatusText + " | " + view.Detail);

            var outcome = await controller.EnableAsync(client, inputs, AccessChoice.Local, Refuse);
            Check(outcome.Kind == OutcomeKind.Done && string.Equals(Command(), engine.Executable, StringComparison.OrdinalIgnoreCase) && Others(), Name("enable"), outcome.Text);
            Check(id != "claude-desktop" || outcome.Text.Contains("Backup of the previous configuration: " + Path.Combine(work, "registration"), StringComparison.OrdinalIgnoreCase), Name("enable reports the backup"), outcome.Text);
            view = await controller.StatusAsync(client, inputs);
            Check(view.State == "Enabled (this Folira)" && view.Ownership == "Owned by Folira" && view.Action == ClientAction.Disable, Name("status after enable"), view.StatusText);
            outcome = await controller.EnableAsync(client, inputs, AccessChoice.Local, Refuse);
            Check(outcome.Kind == OutcomeKind.Unchanged, Name("enable again is unchanged"), outcome.Text);

            Foreign();
            view = await controller.StatusAsync(client, inputs);
            Check(view.State.StartsWith("Enabled — another Folira copy", StringComparison.Ordinal) && view.Action == ClientAction.Enable && view.Ownership!.StartsWith("Not owned", StringComparison.Ordinal), Name("foreign entry status"), view.StatusText);
            string? question = null;
            outcome = await controller.EnableAsync(client, inputs, AccessChoice.Local, q => { question = q; return false; });
            Check(outcome.Kind == OutcomeKind.Declined && Command() == otherCopy && question?.Contains(otherCopy, StringComparison.Ordinal) == true, Name("declined replace leaves the entry"), outcome.Text);
            outcome = await controller.EnableAsync(client, inputs, AccessChoice.Local, _ => replaceConfirmed = true);
            Check(outcome.Kind == OutcomeKind.Done && outcome.Text.Contains("Replaced", StringComparison.Ordinal) && outcome.Text.Contains("Backup of the previous configuration", StringComparison.Ordinal)
                && string.Equals(Command(), engine.Executable, StringComparison.OrdinalIgnoreCase) && Others(), Name("confirmed replace"), outcome.Text);
            view = await controller.StatusAsync(client, inputs);
            Check(view.State == "Enabled (this Folira)" && view.Action == ClientAction.Disable, Name("status after replace"), view.StatusText);

            outcome = await controller.DisableAsync(client, inputs);
            Check(outcome.Kind == OutcomeKind.Done && Command() is null && Read()?["mcpServers"]?["folira"] is null && Others(), Name("disable"), outcome.Text);
            outcome = await controller.DisableAsync(client, inputs);
            Check(outcome.Kind == OutcomeKind.Unchanged && outcome.Text.Contains("already disabled", StringComparison.Ordinal), Name("disable again"), outcome.Text);

            Foreign();
            byte[] before = File.ReadAllBytes(file);
            outcome = await controller.DisableAsync(client, inputs);
            Check(outcome.Kind == OutcomeKind.Preserved && outcome.Text.Contains(otherCopy, StringComparison.Ordinal) && outcome.Text.Contains(file, StringComparison.OrdinalIgnoreCase)
                && File.ReadAllBytes(file).AsSpan().SequenceEqual(before), Name("disable preserves a foreign entry"), outcome.Text);
            view = await controller.StatusAsync(client, inputs);
            Check(view.Action == ClientAction.Enable, Name("foreign entry offers Enable"), view.StatusText);
        }

        Environment.SetEnvironmentVariable("FOLIRA_REGISTRATION_ASSUME_ELEVATED", "1");
        try
        {
            var elevated = await controller.EnableAsync(Client("antigravity"), new(roots["antigravity"], null), AccessChoice.Local, Refuse);
            Check(elevated.Kind == OutcomeKind.Failed && elevated.Text == ClientViews.ElevatedText, "elevated process refused with guidance", elevated.Text);
        }
        finally { Environment.SetEnvironmentVariable("FOLIRA_REGISTRATION_ASSUME_ELEVATED", null); }

        foreach (string line in log) Console.WriteLine("ran " + line);
    }
}
