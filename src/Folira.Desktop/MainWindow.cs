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
    readonly TextBox claudeExecutable = new() { Dock = DockStyle.Fill, PlaceholderText = "Optional absolute path to claude.exe", AccessibleName = "Claude Code CLI path" };
    readonly TextBox codexExecutable = new() { Dock = DockStyle.Fill, PlaceholderText = "Optional absolute path to codex.exe", AccessibleName = "Codex CLI path" };
    readonly ClientRow[] clients = ClientCatalog.All.Select(definition => new ClientRow(definition)).ToArray();
    readonly ClientRegistrationController registrations;
    readonly ToolTip tips = new() { AutoPopDelay = 20000, InitialDelay = 400 };
    const string ClientIntro = "Enable adds a folira entry to the client's user settings; Disable removes the entry Folira added. A client loads the change only in a new session or after it restarts.";
    readonly Label clientNote = Caption(ClientIntro);
    TabPage? clientsPage;
    bool clientsChecked;
    bool checkOnShow = true;
    Bitmap? brand;
    Icon? appIcon;
    JsonElement? lastReport;

    public MainWindow(EngineCommands engine)
    {
        this.engine = engine;
        registrations = new ClientRegistrationController(engine.RunAsync, engine.Executable);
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
        Shown += async (_, _) =>
        {
            if (checkOnShow) await RefreshDiagnostics();
        };
        tabs.Selected += async (_, e) =>
        {
            if (e.TabPage == clientsPage && !clientsChecked) await RefreshClients();
        };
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
        clientsPage = page;
        content.Controls.Add(Heading("MCP clients", 15));
        var rows = new FittedTable { ColumnCount = 4, Margin = new Padding(0, 3, 0, 12), Padding = new Padding(0, 0, 0, 4) };
        foreach (int portion in new[] { 26, 37, 37 }) rows.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, portion));
        rows.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        rows.Controls.Add(Caption("Client"), 0, 0);
        rows.Controls.Add(Caption("Status"), 1, 0);
        rows.Controls.Add(Caption("Configuration location (optional)"), 2, 0);
        for (int i = 0; i < clients.Length; i++)
        {
            ClientRow client = clients[i];
            rows.Controls.Add(client.Name, 0, i + 1);
            rows.Controls.Add(client.Status, 1, i + 1);
            rows.Controls.Add(client.ConfigRoot, 2, i + 1);
            rows.Controls.Add(client.Action, 3, i + 1);
            client.Show(ClientViews.Unchecked, tips);
            client.Action.Click += async (_, _) => await ChangeClient(client);
            client.ConfigRoot.TextChanged += (_, _) => client.Show(ClientViews.LocationChanged, tips);
        }
        content.Controls.Add(rows);
        content.Controls.Add(clientNote);
        var refresh = Button("Refresh");
        refresh.AccessibleName = "Refresh client status";
        refresh.Click += async (_, _) => await RefreshClients();
        content.Controls.Add(Buttons(refresh));

        content.Controls.Add(Heading("Advanced", 12));
        var advanced = Grid(2, 27, 73);
        AddPair(advanced, "Claude Code CLI", claudeExecutable, 0);
        AddPair(advanced, "Codex CLI", codexExecutable, 1);
        content.Controls.Add(advanced);

        content.Controls.Add(Rule());
        content.Controls.Add(Heading("Document access", 15));
        content.Controls.Add(Caption("Enable writes these settings into the client's entry. To change them for an enabled client, disable it and enable it again."));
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

    // Status of every client, read in parallel (status only reads); each row updates as its result arrives.
    async Task RefreshClients()
    {
        await RunUi("Checking client registrations…", async () =>
        {
            await CheckClients();
            status.Text = "Client status refreshed.";
        });
    }

    async Task CheckClients()
    {
        clientsChecked = true;
        await Task.WhenAll(clients.Select(async client =>
            client.Show(await Monitor(registrations.StatusAsync(client.Definition, Inputs(client)), TimeSpan.FromSeconds(80)), tips)));
    }

    // Enable registers this Folira with the Document access settings; Disable removes the entry
    // Folira wrote. --replace is sent only after the user confirms it in ConfirmReplace.
    async Task ChangeClient(ClientRow client)
    {
        bool enable = client.Next == ClientAction.Enable;
        if (enable && access.SelectedIndex == 1 && !Paths(allow).Any())
        {
            status.Text = "Enter at least one allowed folder for restricted access.";
            allow.Focus();
            return;
        }

        var policy = new AccessChoice(access.SelectedIndex == 1, Paths(allow).ToArray(), Paths(deny).ToArray());
        string name = client.Definition.Name;
        await RunUi(enable ? $"Enabling Folira in {name}…" : $"Disabling Folira in {name}…", async () =>
        {
            var inputs = Inputs(client);
            var outcome = enable
                ? await Monitor(registrations.EnableAsync(client.Definition, inputs, policy, ConfirmReplace), TimeSpan.FromSeconds(80))
                : await Monitor(registrations.DisableAsync(client.Definition, inputs), TimeSpan.FromSeconds(80));
            clientNote.Text = name + ": " + outcome.Text;
            status.Text = "Checking client registrations…";
            await CheckClients();
            status.Text = outcome.Kind switch
            {
                OutcomeKind.Done => $"{name} updated. Restart the client or start a new session to load the change.",
                OutcomeKind.Unchanged => $"{name} needed no change.",
                OutcomeKind.Declined => $"{name} was not changed.",
                OutcomeKind.Preserved => $"Folira left the {name} entry unchanged. See the explanation above.",
                _ => $"{name} was not changed. See the explanation above.",
            };
        });
    }

    bool ConfirmReplace(string question)
        => MessageBox.Show(this, question, "Replace the folira entry?", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) == DialogResult.Yes;

    ClientInputs Inputs(ClientRow client) => new(client.ConfigRoot.Text, client.Definition.Id switch
    {
        "claude" => claudeExecutable.Text,
        "codex" => codexExecutable.Text,
        _ => null,
    });

    // For Program's --smoke-test: problems with the client rows (none when all four are present
    // on the Client registrations tab).
    internal IEnumerable<string> ClientRowProblems()
    {
        string[] expected = ["claude", "claude-desktop", "codex", "antigravity"];
        if (!clients.Select(client => client.Definition.Id).SequenceEqual(expected)) yield return "Client rows are not " + string.Join(", ", expected) + ".";
        foreach (var client in clients)
            foreach (Control part in new Control[] { client.Name, client.Status, client.ConfigRoot, client.Action })
                if (!IsOn(part, clientsPage))
                    yield return $"{client.Definition.Id}: {part.AccessibleName ?? part.Text} is not on the Client registrations tab.";
    }

    static bool IsOn(Control part, Control? page)
    {
        for (var parent = part.Parent; parent is not null; parent = parent.Parent)
            if (parent == page) return true;
        return false;
    }

    // For Program's --smoke-test with a work directory: fills the configuration locations, runs
    // the same status refresh as the Refresh button and returns id|status|action per row.
    internal async Task<string[]> SmokeRefreshAsync(IReadOnlyDictionary<string, string> roots)
    {
        foreach (var client in clients) client.ConfigRoot.Text = roots[client.Definition.Id];
        clientsChecked = true;
        tabs.SelectedTab = clientsPage;
        await RefreshClients();
        return clients.Select(client => $"{client.Definition.Id}|{client.Status.Text.ReplaceLineEndings(" / ")}|{client.Action.Text}").ToArray();
    }

    // For --smoke-test: shown outside the visible desktop, without activation and without the
    // startup doctor run, so the rendered tab can be saved as an image. No action is clicked.
    internal void ShowOffScreen()
    {
        checkOnShow = false;
        StartPosition = FormStartPosition.Manual;
        Location = new Point(-32000, -32000);
        ShowInTaskbar = false;
        Show();
    }

    protected override bool ShowWithoutActivation => !checkOnShow;

    internal void SaveImage(string file)
    {
        using var image = new Bitmap(Width, Height);
        DrawToBitmap(image, new Rectangle(Point.Empty, Size));
        image.Save(file, System.Drawing.Imaging.ImageFormat.Png);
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
        if (disposing) { brand?.Dispose(); appIcon?.Dispose(); tips.Dispose(); }
    }

    // An auto-sized TableLayoutPanel measures wrapped labels in percent columns at its own
    // preferred width rather than the width the tab gives it, and gives the surplus to the last
    // row. This table takes the width it is given and the height its rows need at that width.
    sealed class FittedTable : TableLayoutPanel
    {
        protected override void OnLayout(LayoutEventArgs levent)
        {
            base.OnLayout(levent);
            int[] widths = GetColumnWidths();
            var heights = new Dictionary<int, int>();
            foreach (Control part in Controls)
            {
                var cell = GetPositionFromControl(part);
                if (cell.Row < 0 || cell.Column < 0 || cell.Column >= widths.Length) continue;
                int width = Math.Max(1, widths[cell.Column] - part.Margin.Horizontal);
                int height = (part is Label ? part.GetPreferredSize(new Size(width, 0)).Height : part.Height) + part.Margin.Vertical;
                heights[cell.Row] = Math.Max(height, heights.GetValueOrDefault(cell.Row));
            }
            int needed = heights.Values.Sum() + Padding.Vertical;
            if (Height != needed) Height = needed;
        }
    }

    sealed class ClientRow(ClientDefinition definition)
    {
        public ClientDefinition Definition { get; } = definition;
        public ClientAction Next { get; private set; } = ClientAction.Enable;
        public Label Name { get; } = new() { Text = definition.Name, ForeColor = Ink, AutoSize = true, Margin = new Padding(0, 8, 8, 8) };
        public Label Status { get; } = new() { ForeColor = Muted, AutoSize = true, Anchor = AnchorStyles.Left | AnchorStyles.Right | AnchorStyles.Top, Margin = new Padding(0, 8, 8, 8), AccessibleName = definition.Name + " status" };
        public TextBox ConfigRoot { get; } = new() { Dock = DockStyle.Fill, Margin = new Padding(0, 6, 8, 6), AccessibleName = definition.Name + " configuration location", PlaceholderText = definition.LocationPlaceholder };
        public Button Action { get; } = RowButton();

        public void Show(ClientRowView view, ToolTip tips)
        {
            Next = view.Action;
            Status.Text = view.StatusText;
            Action.Text = view.Action == ClientAction.Enable ? "Enable" : "Disable";
            Action.AccessibleName = $"{Action.Text} Folira in {Definition.Name}";
            tips.SetToolTip(Status, view.Detail.Length > 0 ? view.Detail : null);
        }

        static Button RowButton()
        {
            var button = Button("Enable");
            button.Margin = new Padding(0, 4, 0, 4);
            return button;
        }
    }
}
