using System.ComponentModel;
using System.Text.Json;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;
using ModelContextProtocol.Server;

namespace Folira;

public static class Program
{
    internal static readonly JsonSerializerOptions Json = new() { WriteIndented = true };
    // Command errors go to a terminal: keep usage text such as <directory> readable.
    internal static readonly JsonSerializerOptions ErrorJson = new() { Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping };
    public static async Task<int> Main(string[] args)
    {
        try
        {
            switch (args.FirstOrDefault() ?? "help")
            {
                case "serve":
                    {
                        var reportOptions = IssueReportOptions.Parse(args.Skip(1).ToArray(), out string[] otherArgs);
                        var toolsets = ToolsetOptions.Parse(otherArgs, out string[] accessArgs);
                        // stdout carries the MCP protocol; the warning goes to stderr (client log).
                        if (reportOptions.Warning is not null) Console.Error.WriteLine(JsonSerializer.Serialize(new { warning = "reports_disabled", message = reportOptions.Warning }));
                        var policy = AccessOptions.Parse(accessArgs).CreatePolicy();
                        var builder = Host.CreateApplicationBuilder();
                        // SDK diagnostic payloads may contain document content: keep its logging disabled.
                        builder.Logging.ClearProviders();
                        builder.Services.AddSingleton(policy);
                        using var serverTools = new Tools(policy);
                        var reporting = IssueReporting.Create(reportOptions, policy);
                        using var reportStore = reporting.Store;
                        serverTools.Reporting = reporting;
                        serverTools.EnabledToolsets = toolsets.Enabled;
                        serverTools.History = WorkbookHistory.ForServer();
                        // The limit hint points at report_issue, so it needs the support tool set.
                        ReportKinds.HintEnabled = reportStore is not null && toolsets.Enabled.Contains(Toolsets.Support);
                        builder.Services.AddMcpServer(options => options.ServerInstructions = ServerGuide.For(toolsets.Enabled, serverTools.History is { Enabled: true })).WithStdioServerTransport()
                            .WithTools(Toolsets.Create(serverTools, toolsets.Enabled, serverTools.History is { Enabled: true }))
                            .WithRequestFilters(filters => filters.AddCallToolFilter(reporting.Filter()).AddCallToolFilter(LargeFiles.Filter(policy)));
                        using var host = builder.Build();
                        await host.RunAsync();
                        return 0;
                    }
                case "reports": return IssueReportCli.Run(args.Skip(1).ToArray());
                case "history": return HistoryCli.Run(args.Skip(1).ToArray());
                case "client-registration": return ClientRegistration.Run(args.Skip(1).ToArray());
                case "version": Console.WriteLine(Diagnostics.Version); return 0;
                case "config": return Diagnostics.Config(args.Skip(1).ToArray());
                case "doctor":
                    Diagnostics.ValidateDoctor(args.Skip(1).ToArray());
                    bool live = args.Contains("--test-office");
                    bool ok = true;
                    if (live)
                    {
                        string root = Path.Combine(Path.GetTempPath(), "folira-doctor-" + Guid.NewGuid().ToString("N"));
                        try
                        {
                            Fixture.Create(root, 10);
                            foreach (string kind in new[] { "excel", "word" })
                            {
                                string result = await Office.RunAsync(kind, Path.Combine(root, kind == "excel" ? "synthetic.xlsx" : "synthetic.docx"), Path.Combine(root, kind + ".pdf"), "A1:D10");
                                using var doc = JsonDocument.Parse(result);
                                ok &= doc.RootElement.GetProperty("success").GetBoolean();
                            }
                        }
                        finally
                        {
                            if (!Office.Busy) Directory.Delete(root, true);
                            else Console.WriteLine(JsonSerializer.Serialize(new { probeArtifacts = root, retention = "retained: worker may still be running; do not delete until actual completion", workMayStillBeRunning = true }));
                        }
                    }
                    await Diagnostics.DoctorReport(args.Skip(1).ToArray(), ok);
                    return ok ? 0 : 1;
                case "native-excel-worker": return NativeExcelWorker.Run(args.Skip(1).ToArray());
                case "office-worker": return Office.Worker(args.Skip(1).ToArray());
                case "help":
                    Console.WriteLine($"Folira {Diagnostics.Version} M6 readiness candidate: version | config [serve options] | serve [--toolsets read,write,native,render,support] [--access local|restricted] [--allow <directory>] [--deny <directory>] [--root <directory>] [--max-source-bytes <bytes>] [--no-reports] [--reports-dir <directory>] [--report-privacy dogfood|strict] | reports list|export <fresh-file> [--json]|clear --yes [--dir <directory>] | history on|off|status|clear [<workbook>] --yes [--dir <directory>] | client-registration status|register|remove|adopt --client claude|codex|antigravity|claude-desktop [--config-root <directory>] [--client-exe <path>] (register also [--replace] [--access local|restricted] [--allow <directory>] [--deny <directory>] [--max-source-bytes <bytes>]; adopt --from <installation directory> [--register]) | doctor [--test-office] [--report <new-absolute-json-path>]. Verification commands are in the separate folira-verify.exe build tool.");
                    return 0;
                default: throw UnknownCommand(args[0]);
            }
        }
        catch (Exception e)
        {
            // Other exception messages are not Folira's to vouch for (they can quote paths or
            // content): only their type name is added to the generic text.
            object error = e is FoliraException f
                ? new { success = false, code = f.Code, message = f.Message, action = f.Action }
                : new { success = false, code = "command_failed", message = "Command failed; check arguments and environment.", errorType = e.GetType().Name };
            Console.Error.WriteLine(JsonSerializer.Serialize(error, ErrorJson));
            return 1;
        }
    }

    // Names the command (control characters removed, length bounded) so an older engine called by
    // a newer companion says which command it lacks instead of a generic failure.
    static FoliraException UnknownCommand(string command)
    {
        string named = new(command.Take(64).Select(c => char.IsControl(c) ? ' ' : c).ToArray());
        return new("unknown_command", $"Unknown command '{named}' for Folira {Diagnostics.Version}.", "Run folira.exe help for the commands this build supports; a companion and engine from different builds can disagree.");
    }
}

public static class Capabilities
{
    static readonly System.Collections.Concurrent.ConcurrentDictionary<string, string> outcomes = new();
    public static void Record(string kind, bool success) => outcomes[kind] = success ? "tested" : "failed";
    // What the capabilities tool returns: only facts that change what an agent does next.
    // Process, runtime and memory diagnostics are in Report (folira doctor).
    // canAsk: whether the connected client can ask its user to confirm a file above sourceBytes.
    public static Dictionary<string, object?> Agent(LargeFiles? sizes = null, bool canAsk = false) => Agent(sizes ?? new LargeFiles(Contract.DefaultMaxSourceBytes), canAsk ? "available" : "unavailable");
    static Dictionary<string, object?> Agent(LargeFiles sizes, string confirmation) => new()
    {
        ["version"] = Diagnostics.Version,
        ["excel"] = State("excel", "Excel.Application", brief: true),
        ["word"] = State("word", "Word.Application", brief: true),
        ["pdfImage"] = outcomes.GetValueOrDefault("pdf", "available"),
        // Bounds a request can run into; internal cache sizing and lifetimes, and the page maxima the
        // tool schemas already state (pageSize, maxPageBytes), stay in the doctor report.
        ["limits"] = new { sourceBytes = sizes.AskAbove, sourceHardBytesRead = sizes.HardRead, sourceHardBytesProcess = sizes.HardProcess, largeFileConfirmation = confirmation, jsonBytes = Contract.MaxJsonBytes, pngBytes = 8_000_000, pdfBytes = 32_000_000, nativeSeconds = 90, renderSelectedPages = 8, renderMaxDimension = 2400, readingSoftPageJsonBytes = PageLimits.SoftPageBytes, nativeReadCells = NativeReadLimits.MaxCells, nativeAppearanceCells = NativeReadLimits.MaxAppearanceCells, formulaErrorLocations = 200, writingRequestedSheets = 20, writingCells = 10000, writingTables = 32, writingTextCharacters = 1000000, writingExpandedPackageBytes = 64000000, writingPartBytes = 16000000, conversionSeconds = (int)LegacyConversions.Timeout.TotalSeconds },
        ["toolLimits"] = ToolLimits
    };
    public static object Report(long maxSourceBytes = Contract.DefaultMaxSourceBytes) => new
    {
        milestone = "M6-readiness-candidate",
        version = Diagnostics.Version,
        scope = "process-local; standalone doctor does not inspect another running MCP server cache",
        runtime = System.Runtime.InteropServices.RuntimeInformation.FrameworkDescription,
        runtimeDirectory = System.Runtime.InteropServices.RuntimeEnvironment.GetRuntimeDirectory(),
        processMemory = Memory(),
        renderReview = new { state = "available", semantics = "explicit Word/PDF pages; bounded selected Excel worksheet print area (selections below row 200 isolated in the disposable snapshot); server-local revision-bound artifacts; native nonoverwrite PDF exports; no exact pixel crop claim" },
        creationEditing = new { state = "available", semantics = "bounded XLSX/DOCX authoring; conservative preservation subset; formula outputs require native Excel; retained checkpoints for same-copy revisions" },
        directXlsx = new { state = "available", semantics = "stored values/formulas; not recalculated" },
        readingOutput = new { rangeDefaultFormat = "table", rangeFormats = new[] { "table", "compact", "detailed" }, findRowsDefaultFormat = "table", nativeDefaultFormat = "compact", rangeDefaultPageJsonBytes = 20000, nativeDefaultPageJsonBytes = 20000, minPageJsonBytes = 1024, maxPageJsonBytes = 220000, byteScope = "complete items array; envelope/metadata add bytes; other paged reads stop at a soft 40000 bytes, but a page's first item may use up to 220000" },
        directDocx = new { state = "available", semantics = "main-body headings/paragraphs/structural tables; original embedded PNG/JPEG; main-body Markdown export to a new .md file; not page layout" },
        excel = State("excel", "Excel.Application"),
        word = State("word", "Word.Application"),
        pdfImage = new { state = "available", test = outcomes.GetValueOrDefault("pdf", "not-tested in this process"), backend = "Windows.Data.Pdf" },
        nativeLane = Office.Busy ? "busy-or-quarantined" : "idle",
        officeDisabled = Environment.GetEnvironmentVariable("FOLIRA_DISABLE_OFFICE") == "1",
        limits = Limits(maxSourceBytes),
        // Per-tool bounds kept out of the tool descriptions; docs/TOOLS.md explains each one.
        toolLimits = ToolLimits,
        limitations = new[] { "Windows 10 build 19041+ x64 experimental", "Native Excel cache max2 source snapshots plus empty controller; idle30s", "M3 Excel recovery requires proven PID/start/executable; unknown cleanup quarantines all native work", "M1 Word/render timeout retains conservative quarantine; restart is not cleanup evidence" }
    };
    static object Limits(long maxSourceBytes) => new { sourceBytes = maxSourceBytes, jsonBytes = Contract.MaxJsonBytes, pngBytes = 8_000_000, pdfBytes = 32_000_000, nativeSeconds = 90, nativeConcurrent = 1, renderSelectedPages = 8, renderMaxDimension = 2400, renderCacheJobs = 16, renderCacheBytes = RenderService.MaxCacheBytes, renderCacheSeconds = 120, readingPageItems = 200, readingPageJsonBytes = 220000, readingSoftPageJsonBytes = PageLimits.SoftPageBytes, nativeCachedWorkbooks = 2, nativeControllerWorkbooks = 1, nativeIdleSeconds = 30, nativeReadCells = NativeReadLimits.MaxCells, nativeAppearanceCells = NativeReadLimits.MaxAppearanceCells, formulaErrorLocations = 200, writingRequestedSheets = 20, writingCells = 10000, writingTables = 32, writingTextCharacters = 1000000, writingExpandedPackageBytes = 64000000, writingPartBytes = 16000000, conversionSeconds = (int)LegacyConversions.Timeout.TotalSeconds, conversionCacheSeconds = (int)LegacyConversions.Lifetime.TotalSeconds };
    // Per-tool bounds kept out of the tool descriptions; docs/TOOLS.md explains each one.
    static readonly object ToolLimits = new
    {
        rangeSelections = 8,
        rangeCells = 20000,
        compareRangeCells = 20000,
        worksheetScannedCells = 2_000_000,
        csvRecords = DelimitedText.RecordLimit,
        csvScannedFields = DelimitedText.FieldLimit,
        structureItems = 1000,
        findRowsSheets = 16,
        findRowsColumns = 32,
        findRowsFilters = 8,
        headerDetectionRows = 50,
        searchSheets = 16,
        searchMaxMatches = 5000,
        searchContextCells = 32,
        searchContextChars = 2000,
        wordReadBlocks = 1000,
        compareWordBlocks = 1000,
        wordSearchMatches = 1000,
        wordSearchContextChars = 500,
        renderRangeCells = NativeRenderSelection.MaxCells,
        renderIsolationFirstRow = NativeRenderSelection.IsolationFirstRow,
        restructureOperations = 32,
        restructureRowCount = 10000,
        restructureColumnCount = 1000,
        restructureMergeCells = 20000,
        appendRecords = 1000,
        appendBlockCells = 10000,
        replaceCells = 5000,
        wordWritingBlocks = 1000,
        wordWritingTableCells = 10000,
        wordWritingImages = 16,
        listedCheckpoints = 50,
    };
    public const string DiagnosticsVariable = "FOLIRA_CAPABILITY_DIAGNOSTICS";
    internal static object ProcessMemory() => Memory();
    static object Memory()
    {
        using var p = System.Diagnostics.Process.GetCurrentProcess();
        return new { workingSetBytes = p.WorkingSet64, privateBytes = p.PrivateMemorySize64, peakWorkingSetBytes = p.PeakWorkingSet64 };
    }
    static object State(string kind, string progId, bool brief = false)
    {
        bool disabled = Environment.GetEnvironmentVariable("FOLIRA_DISABLE_OFFICE") == "1";
        bool detected = !disabled && Type.GetTypeFromProgID(progId) is not null;
        if (brief)
            return new { registration = disabled ? "disabled" : detected ? "detected" : "unavailable", activation = outcomes.GetValueOrDefault(kind, "not-tested") };
        return new { state = disabled || !detected ? "unavailable" : outcomes.GetValueOrDefault(kind, "detected"), registration = disabled ? "disabled" : detected ? "detected" : "unavailable", activation = outcomes.GetValueOrDefault(kind, "not-tested"), scope = "live results in this process only" };
    }
}

[McpServerToolType]
public partial class Tools(FilePolicy policy) : IDisposable
{
    // Tool sets this server lists and accepts (serve --toolsets); all in process.
    internal IReadOnlyList<string> EnabledToolsets { get; set; } = Toolsets.All;
    [McpServerTool(Name = "capabilities", Title = "Report capabilities",
        ReadOnly = true, Destructive = false, Idempotent = true, OpenWorld = false)]
    [Description("Report version, enabled tool sets, file access mode, Excel/Word registration and live test results, the native lane, limits and issue-report state; does not activate Office.")]
    public object GetCapabilities(McpServer? server = null)
    {
        var report = Capabilities.Agent(policy.LargeFiles, LargeFiles.CanAsk(server));
        report["fileAccess"] = new { mode = policy.LocalAccess ? "local" : "restricted", allowCount = policy.Roots.Length, denyCount = policy.Denied.Length };
        report["nativeExcel"] = nativeExcel.BriefState;
        report["issueReports"] = Reporting.BriefState;
        report["history"] = History is { Enabled: true } ? "on" : "off";
        report["toolsets"] = EnabledToolsets;
        // Verification only: load and lifecycle checks observe a running server's caches and
        // memory. Agents never need this, so it stays out of the default output.
        if (Environment.GetEnvironmentVariable(Capabilities.DiagnosticsVariable) == "1")
            report["diagnostics"] = new { processMemory = Capabilities.ProcessMemory(), renderCache = renders.State, nativeExcel = nativeExcel.State, legacyConversions = conversions.State };
        return new { success = true, data = report };
    }
}
