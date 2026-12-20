using System.Drawing;
using System.Reflection;
using System.Text.Json;

namespace Folira.Desktop;

internal sealed class MainWindow : Form
{
    static readonly Color Paper = Color.FromArgb(248, 247, 252);
    static readonly Color Ink = Color.FromArgb(27, 29, 33);
    static readonly Color Muted = Color.FromArgb(75, 72, 95);
    static readonly Color Accent = Color.FromArgb(82, 76, 181);
    static readonly Color Line = Color.FromArgb(227, 224, 239);

    readonly EngineCommands engine;
    readonly TabControl tabs = new() { Dock = DockStyle.Fill, Padding = new Point(16, 5) };
    readonly Label status = Caption("Checking the Folira installation…");
    readonly Label version = Caption("Checking…");
    readonly Label location = Caption("");
    readonly Label excelRegistration = Caption("—");
    readonly Label excelActivation = Caption("—");
    readonly Label wordRegistration = Caption("—");
    readonly Label wordActivation = Caption("—");
    readonly Label modeNote = Caption("Check registration, or run probes that open disposable Office documents.");
    readonly Button export = Button("Save report…");
    readonly ComboBox access = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 200, AccessibleName = "Document access mode" };
    readonly TextBox allow = PathInput("Allowed folders");
    readonly TextBox deny = PathInput("Denied folders");
    readonly TextBox codexExecutable = new() { Dock = DockStyle.Fill, PlaceholderText = "Optional absolute path to codex.exe", AccessibleName = "Codex executable" };
    readonly ClientRow[] clients =
    [
        new("claude", "Claude Code"),
        new("codex", "Codex"),
        new("antigravity", "Antigravity")
    ];
    readonly Label clientNote = Caption("Select one or more clients. Registration applies to future client sessions.");
    Bitmap? brand;
    Icon? appIcon;
    JsonElement? lastReport;

    public MainWindow(EngineCommands engine)
    {
        this.engine = engine;
        Text = "Folira Setup";
        ClientSize = new Size(850, 705);
        MinimumSize = new Size(725, 620);
        StartPosition = FormStartPosition.CenterScreen;
        AutoScaleMode = AutoScaleMode.Dpi;
        BackColor = Paper;
        ForeColor = Ink;
        Font = new Font("Segoe UI", 10f);
        AccessibleName = "Folira Setup";

        using (var icon = Resource("Folira.Icon"))
            appIcon = new Icon(icon);
        Icon = appIcon;
        using (var mark = Resource("Folira.Mark"))
        using (var original = new Bitmap(mark))
            brand = new Bitmap(original);

        var layout = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 3, Padding = new Padding(22, 18, 22, 14) };
        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 101));
        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 58));
        layout.Controls.Add(Header(), 0, 0);
        layout.Controls.Add(tabs, 0, 1);
        status.Margin = new Padding(2, 10, 2, 0);
        status.Dock = DockStyle.Fill;
        layout.Controls.Add(status, 0, 2);
        tabs.TabPages.Add(DiagnosticsTab());
        tabs.TabPages.Add(RegistrationsTab());
        Controls.Add(layout);
        Shown += async (_, _) => await RefreshDiagnostics();
    }

    Control Header()
    {
        var header = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 2, Margin = new Padding(0) };
        header.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 81));
        header.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        header.RowStyles.Add(new RowStyle(SizeType.Absolute, 52));
        header.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        var mark = new PictureBox { Image = brand, SizeMode = PictureBoxSizeMode.Zoom, Width = 67, Height = 67, Margin = new Padding(0, 1, 12, 0), AccessibleName = "Folira leaf" };
        header.Controls.Add(mark, 0, 0);
        header.SetRowSpan(mark, 2);
        var title = Heading("Folira Setup", 27);
        title.Margin = new Padding(0, 0, 0, 0);
        header.Controls.Add(title, 1, 0);
        var subtitle = Caption("Office diagnostics and MCP client registration");
        subtitle.Margin = new Padding(1, 0, 0, 0);
        header.Controls.Add(subtitle, 1, 1);
        return header;
    }

    TabPage DiagnosticsTab()
    {
        var page = NewTab("Status and diagnostics", out var content);
        content.Controls.Add(Heading("Installation", 15));
        var info = Grid(2, 26, 74);
        AddPair(info, "Version", version, 0);
        location.Text = engine.Executable;
        location.MaximumSize = new Size(555, 0);
        AddPair(info, "Engine", location, 1);
        content.Controls.Add(info);

        content.Controls.Add(Rule());
        content.Controls.Add(Heading("Microsoft Office", 15));
        var office = Grid(3, 25, 37, 38);
        office.Controls.Add(Caption("Application"), 0, 0);
        office.Controls.Add(Caption("Registration"), 1, 0);
        office.Controls.Add(Caption("Activation test"), 2, 0);
        office.Controls.Add(Caption("Excel"), 0, 1);
        office.Controls.Add(excelRegistration, 1, 1);
        office.Controls.Add(excelActivation, 2, 1);
        office.Controls.Add(Caption("Word"), 0, 2);
        office.Controls.Add(wordRegistration, 1, 2);
        office.Controls.Add(wordActivation, 2, 2);
        content.Controls.Add(office);
        content.Controls.Add(modeNote);

        var refresh = Button("Refresh status");
        refresh.Click += async (_, _) => await RefreshDiagnostics();
        var live = Button("Test Office", primary: true);
        live.Click += async (_, _) => await RefreshDiagnostics(live: true);
        export.Enabled = false;
        export.Click += (_, _) => SaveReport();
        content.Controls.Add(Buttons(live, refresh, export));
        return page;
    }

    TabPage RegistrationsTab()
    {
        var page = NewTab("Client registrations", out var content);
        content.Controls.Add(Heading("Select clients", 15));
        var rows = Grid(3, 23, 23, 54);
        rows.Controls.Add(Caption("Client"), 0, 0);
        rows.Controls.Add(Caption("Registration"), 1, 0);
        rows.Controls.Add(Caption("Optional configuration location"), 2, 0);
        for (int i = 0; i < clients.Length; i++)
        {
            ClientRow client = clients[i];
            rows.Controls.Add(client.Select, 0, i + 1);
            rows.Controls.Add(client.Status, 1, i + 1);
            rows.Controls.Add(client.ConfigRoot, 2, i + 1);
        }
        content.Controls.Add(rows);
        var advanced = Grid(2, 27, 73);
        AddPair(advanced, "Codex executable", codexExecutable, 0);
        content.Controls.Add(advanced);
        content.Controls.Add(clientNote);

        content.Controls.Add(Rule());
        content.Controls.Add(Heading("Document access", 15));
        access.Items.AddRange(["Local files", "Restricted folders"]);
        access.SelectedIndex = 0;
        access.SelectedIndexChanged += (_, _) => allow.Enabled = access.SelectedIndex == 1;
        allow.Enabled = false;
        allow.PlaceholderText = "One absolute folder per line";
        deny.PlaceholderText = "One absolute folder per line";
        var policy = Grid(2, 27, 73);
        AddPair(policy, "Access mode", access, 0);
        AddPair(policy, "Allowed folders", allow, 1);
        AddPair(policy, "Denied folders", deny, 2);
        content.Controls.Add(policy);
        var register = Button("Register selected", primary: true);
        var remove = Button("Remove selected");
        var refresh = Button("Refresh clients");
        register.Click += async (_, _) => await ManageClients("register");
        remove.Click += async (_, _) => await ManageClients("remove");
        refresh.Click += async (_, _) => await ManageClients("status");
        content.Controls.Add(Buttons(register, refresh, remove));
        return page;
    }

    async Task RefreshDiagnostics(bool live = false)
    {
        await RunUi(live ? "Testing Excel and Word…" : "Checking the Folira installation…", async () =>
        {
            var result = await Monitor(engine.RunAsync(live ? ["doctor", "--test-office"] : ["doctor"]),
                live ? TimeSpan.FromMinutes(4) : TimeSpan.FromSeconds(15));
            var report = result.FindReport("diagnostics");
            if (report is null)
                throw new InvalidOperationException(result.FindReport("code")?.String("message") ?? "The engine did not return an installation report.");

            lastReport = report;
            export.Enabled = true;
            var data = report.Value;
            version.Text = data.String("version") ?? "Unavailable";
            UpdateOffice(data.Property("excel"), excelRegistration, excelActivation);
            UpdateOffice(data.Property("word"), wordRegistration, wordActivation);
            modeNote.Text = live
                ? "Results reflect this diagnostic run. MCP sessions maintain their own Office state."
                : "Check registration, or run probes that open disposable Office documents.";
            status.Text = live
                ? result.ExitCode == 0 ? "Office test completed." : "One or more Office probes failed. Review the activation results."
                : "Installation status refreshed.";
        });
    }

    async Task ManageClients(string action)
    {
        ClientRow[] selected = action == "status" ? clients : clients.Where(client => client.Select.Checked).ToArray();
        if (selected.Length == 0)
        {
            status.Text = "Select at least one client.";
            return;
        }

        if (action == "register" && access.SelectedIndex == 1 && !Paths(allow).Any())
        {
            status.Text = "Enter at least one allowed folder for restricted access.";
            allow.Focus();
            return;
        }

        string progress = action switch
        {
            "status" => "Checking client registrations…",
            "register" => "Registering selected clients…",
            _ => "Removing owned registrations…"
        };
        await RunUi(progress, async () =>
        {
            int failures = 0;
            var summary = new List<string>();
            foreach (ClientRow client in selected)
            {
                var args = new List<string> { "client-registration", action, "--client", client.Id };
                if (!string.IsNullOrWhiteSpace(client.ConfigRoot.Text))
                    args.AddRange(["--config-root", client.ConfigRoot.Text.Trim()]);
                if (client.Id == "codex" && !string.IsNullOrWhiteSpace(codexExecutable.Text))
                    args.AddRange(["--client-exe", codexExecutable.Text.Trim()]);
                if (action == "register")
                {
                    args.AddRange(["--access", access.SelectedIndex == 0 ? "local" : "restricted"]);
                    if (access.SelectedIndex == 1)
                        foreach (string path in Paths(allow)) args.AddRange(["--allow", path]);
                    foreach (string path in Paths(deny)) args.AddRange(["--deny", path]);
                }

                string message;
                try
                {
                    var result = await Monitor(engine.RunAsync(args), TimeSpan.FromSeconds(80));
                    var response = result.FindReport("state") ?? result.FindReport("code");
                    bool succeeded = result.ExitCode == 0 && response?.Property("success").ValueKind == JsonValueKind.True;
                    if (!succeeded) failures++;
                    // A failed command names its code (unknown_command from an older engine, not_implemented).
                    client.Status.Text = Pretty(response?.String("state") ?? (succeeded ? "completed" : response?.String("code") ?? "error"));
                    message = response?.String("message") ?? "The command did not return a registration result.";
                    if (response?.String("action") is { Length: > 0 } next) message += " " + next;
                }
                catch (Exception error)
                {
                    failures++;
                    client.Status.Text = "Error";
                    message = error.Message;
                }

                summary.Add(client.Name + " — " + message);
            }
            clientNote.Text = string.Join(Environment.NewLine, summary);
            status.Text = failures == 0 ? "Client commands completed." : "Some client commands need attention. Review the results above.";
        });
    }

    async Task<T> Monitor<T>(Task<T> operation, TimeSpan timeout)
    {
        using var waiting = new CancellationTokenSource();
        if (await Task.WhenAny(operation, Task.Delay(timeout, waiting.Token)) != operation && !IsDisposed)
            status.Text = "Still waiting for Folira to finish. You can leave this window open to see the result.";
        waiting.Cancel();
        return await operation;
    }

    async Task RunUi(string progress, Func<Task> action)
    {
        tabs.Enabled = false;
        status.Text = progress;
        try { await action(); }
        catch (Exception e) when (!IsDisposed) { status.Text = e.Message; }
        finally { if (!IsDisposed) tabs.Enabled = true; }
    }

    void SaveReport()
    {
        if (lastReport is not { } report) return;

        using var picker = new SaveFileDialog
        {
            Title = "Save Folira diagnostic report",
            FileName = "folira-diagnostic.json",
            Filter = "JSON files (*.json)|*.json",
            DefaultExt = "json",
            AddExtension = true,
            OverwritePrompt = true
        };
        if (picker.ShowDialog(this) != DialogResult.OK) return;
        try
        {
            // Only the engine's sanitized doctor result is offered for export.
            File.WriteAllText(picker.FileName, JsonSerializer.Serialize(report, new JsonSerializerOptions { WriteIndented = true }));
            status.Text = "Diagnostic report saved.";
        }
        catch (Exception e) { status.Text = "Could not save report. " + e.Message; }
    }

    static void UpdateOffice(JsonElement part, Label registration, Label activation)
    {
        registration.Text = Pretty(part.String("registration") ?? "unknown");
        activation.Text = (part.String("activation") ?? "not-tested") switch
        {
            "tested" => "Passed",
            "not-tested" => "Not run",
            var state => Pretty(state)
        };
    }

    static string Pretty(string state) => state.Length == 0 ? "Unknown" : char.ToUpperInvariant(state[0]) + state[1..].Replace('_', ' ').Replace('-', ' ');
    static IEnumerable<string> Paths(TextBox field)
        => field.Lines.Select(text => text.Trim()).Where(text => text.Length > 0);

    static TabPage NewTab(string label, out FlowLayoutPanel content)
    {
        var page = new TabPage(label) { BackColor = Color.White };
        content = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            FlowDirection = FlowDirection.TopDown,
            WrapContents = false,
            AutoScroll = true,
            Padding = new Padding(18, 16, 18, 12)
        };
        var panel = content;
        panel.Layout += (_, _) =>
        {
            foreach (Control item in panel.Controls)
            {
                int width = Math.Max(570, panel.ClientSize.Width - panel.Padding.Horizontal - item.Margin.Horizontal - 16);
                if (item is Label text) text.MaximumSize = new Size(width, 0);
                else if (item.Width != width) item.Width = width;
            }
        };
        page.Controls.Add(content);
        return page;
    }

    static TableLayoutPanel Grid(int columns, params int[] proportions)
    {
        var table = new TableLayoutPanel { ColumnCount = columns, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, Margin = new Padding(0, 3, 0, 12) };
        foreach (int portion in proportions) table.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, portion));
        return table;
    }

    static void AddPair(TableLayoutPanel table, string label, Control value, int row)
    {
        table.Controls.Add(Caption(label), 0, row);
        table.Controls.Add(value, 1, row);
    }

    static Panel Rule() => new() { Height = 1, BackColor = Line, Margin = new Padding(0, 8, 0, 8) };
    static Label Heading(string text, float size) => new() { Text = text, ForeColor = Ink, AutoSize = true, Font = new Font("Segoe UI", size, FontStyle.Bold), Margin = new Padding(0, 2, 0, 6) };
    static Label Caption(string text) => new() { Text = text, ForeColor = Muted, AutoSize = true, Margin = new Padding(0, 4, 8, 4) };
    static TextBox PathInput(string name) => new() { AccessibleName = name, Dock = DockStyle.Fill, Multiline = true, Height = 46, ScrollBars = ScrollBars.Vertical };
    static Button Button(string name, bool primary = false)
    {
        var button = new Button { Text = name, AutoSize = true, MinimumSize = new Size(113, 36), Padding = new Padding(8, 1, 8, 1), FlatStyle = FlatStyle.Flat, ForeColor = primary ? Color.White : Ink, BackColor = primary ? Accent : Color.White, UseVisualStyleBackColor = false, Margin = new Padding(0, 0, 8, 0) };
        button.FlatAppearance.BorderColor = primary ? Accent : Line;
        return button;
    }
    static FlowLayoutPanel Buttons(params Button[] buttons)
    {
        var row = new FlowLayoutPanel { AutoSize = true, WrapContents = false, Margin = new Padding(0, 9, 0, 4) };
        row.Controls.AddRange(buttons);
        return row;
    }

    static Stream Resource(string name) => Assembly.GetExecutingAssembly().GetManifestResourceStream(name)
        ?? throw new InvalidOperationException("Missing Folira artwork.");

    protected override void Dispose(bool disposing)
    {
        base.Dispose(disposing);
        if (disposing) { brand?.Dispose(); appIcon?.Dispose(); }
    }

    sealed class ClientRow(string id, string name)
    {
        public string Id { get; } = id;
        public string Name { get; } = name;
        public CheckBox Select { get; } = new() { Text = name, AutoSize = true, Margin = new Padding(0, 5, 3, 6) };
        public Label Status { get; } = Caption("Unchecked");
        public TextBox ConfigRoot { get; } = new() { Dock = DockStyle.Fill, AccessibleName = name + " configuration location", PlaceholderText = id == "codex" ? "Optional Codex home" : "Optional profile directory" };
    }
}
