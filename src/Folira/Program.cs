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
                        var reportOptions = IssueReportOptions.Parse(args.Skip(1).ToArray(), out string[] accessArgs);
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
                        ReportKinds.HintEnabled = reportStore is not null;
                        builder.Services.AddMcpServer().WithStdioServerTransport().WithTools(serverTools)
                            .WithRequestFilters(filters => filters.AddCallToolFilter(reporting.Filter()));
                        using var host = builder.Build();
                        await host.RunAsync();
                        return 0;
                    }
                case "reports": return IssueReportCli.Run(args.Skip(1).ToArray());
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
                    Console.WriteLine($"Folira {Diagnostics.Version} M6 readiness candidate: version | config [serve options] | serve [--access local|restricted] [--allow <directory>] [--deny <directory>] [--root <directory>] [--max-source-bytes <bytes>] [--no-reports] [--reports-dir <directory>] [--report-privacy dogfood|strict] | reports list|export <fresh-file> [--json]|clear --yes [--dir <directory>] | doctor [--test-office] [--report <new-absolute-json-path>]. Verification commands are in the separate folira-verify.exe build tool.");
                    return 0;
                default: throw new ArgumentException("Unknown command");
            }
        }
        catch (Exception e)
        {
            Console.Error.WriteLine(JsonSerializer.Serialize(new { success = false, code = e is FoliraException f ? f.Code : "command_failed", message = e is FoliraException fe ? fe.Message : "Command failed; check arguments and environment." }, ErrorJson));
            return 1;
        }
    }
}

public static class Capabilities
{
    static readonly System.Collections.Concurrent.ConcurrentDictionary<string, string> outcomes = new();
    public static void Record(string kind, bool success) => outcomes[kind] = success ? "tested" : "failed";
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
        readingOutput = new { rangeDefaultFormat = "compact", rangeFormats = new[] { "compact", "detailed", "table" }, nativeDefaultFormat = "compact", rangeDefaultPageJsonBytes = 20000, nativeDefaultPageJsonBytes = 20000, minPageJsonBytes = 1024, maxPageJsonBytes = 220000, byteScope = "complete items array; envelope/metadata add bytes; other structured tools retain legacy220000 budget" },
        directDocx = new { state = "available", semantics = "main-body headings/paragraphs/structural tables; original embedded PNG/JPEG; main-body Markdown export to a new .md file; not page layout" },
        excel = State("excel", "Excel.Application"),
        word = State("word", "Word.Application"),
        pdfImage = new { state = "available", test = outcomes.GetValueOrDefault("pdf", "not-tested in this process"), backend = "Windows.Data.Pdf" },
        nativeLane = Office.Busy ? "busy-or-quarantined" : "idle",
        officeDisabled = Environment.GetEnvironmentVariable("FOLIRA_DISABLE_OFFICE") == "1",
        limits = new { sourceBytes = maxSourceBytes, jsonBytes = Contract.MaxJsonBytes, pngBytes = 8_000_000, pdfBytes = 32_000_000, nativeSeconds = 90, nativeConcurrent = 1, renderSelectedPages = 8, renderMaxDimension = 2400, renderCacheJobs = 16, renderCacheBytes = RenderService.MaxCacheBytes, renderCacheSeconds = 120, readingPageItems = 200, readingPageJsonBytes = 220000, readSessions = 2, readSessionAbsoluteSeconds = 30, nativeCachedWorkbooks = 2, nativeControllerWorkbooks = 1, nativeIdleSeconds = 30, nativeReadCells = NativeReadLimits.MaxCells, nativeAppearanceCells = NativeReadLimits.MaxAppearanceCells, formulaErrorLocations = 200, writingRequestedSheets = 20, writingCells = 10000, writingTables = 32, writingTextCharacters = 1000000, writingExpandedPackageBytes = 64000000, writingPartBytes = 16000000 },
        // Per-tool bounds kept out of the tool descriptions; docs/TOOLS.md explains each one.
        toolLimits = new
        {
            rangeSelections = 8,
            rangeCells = 20000,
            compareRangeCells = 20000,
            worksheetScannedCells = 2_000_000,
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
        },
        limitations = new[] { "Windows 10 build 19041+ x64 experimental", "Native Excel cache max2 source snapshots plus empty controller; idle30s", "M3 Excel recovery requires proven PID/start/executable; unknown cleanup quarantines all native work", "M1 Word/render timeout retains conservative quarantine; restart is not cleanup evidence" }
    };
    static object Memory()
    {
        using var p = System.Diagnostics.Process.GetCurrentProcess();
        return new { workingSetBytes = p.WorkingSet64, privateBytes = p.PrivateMemorySize64, peakWorkingSetBytes = p.PeakWorkingSet64 };
    }
    static object State(string kind, string progId)
    {
        bool disabled = Environment.GetEnvironmentVariable("FOLIRA_DISABLE_OFFICE") == "1";
        bool detected = !disabled && Type.GetTypeFromProgID(progId) is not null;
        return new { state = disabled || !detected ? "unavailable" : outcomes.GetValueOrDefault(kind, "detected"), registration = disabled ? "disabled" : detected ? "detected" : "unavailable", activation = outcomes.GetValueOrDefault(kind, "not-tested"), scope = "live results in this process only" };
    }
}

[McpServerToolType]
public partial class Tools(FilePolicy policy) : IDisposable
{
    [McpServerTool(Name = "capabilities", Title = "Report capabilities",
        ReadOnly = true, Destructive = false, Idempotent = true, OpenWorld = false)]
    [Description("Report registration separately from live backend tests; does not activate Office.")]
    public object GetCapabilities()
    {
        var report = JsonSerializer.SerializeToNode(Capabilities.Report(policy.MaxSourceBytes))!.AsObject();
        report["fileAccess"] = JsonSerializer.SerializeToNode(new { mode = policy.LocalAccess ? "local" : "restricted", allowCount = policy.Roots.Length, denyCount = policy.Denied.Length, unc = "refused", reparse = "refused", officeOwnership = "unchanged" });
        report["nativeExcel"] = JsonSerializer.SerializeToNode(nativeExcel.State);
        report["renderCache"] = JsonSerializer.SerializeToNode(renders.State);
        report["issueReports"] = JsonSerializer.SerializeToNode(Reporting.State);
        return new { success = true, requestId = Guid.NewGuid().ToString("N"), data = report, error = (object?)null };
    }
}
