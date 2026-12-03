using System.ComponentModel;
using System.Text.Json;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;
using ModelContextProtocol.Server;
using ModelContextProtocol.Protocol;

namespace Folira;

public static class Program
{
    internal static readonly JsonSerializerOptions Json = new() { WriteIndented = true };
    public static async Task<int> Main(string[] args)
    {
        try
        {
            IssueReportOptions.DisableForVerification(args.FirstOrDefault());
            switch (args.FirstOrDefault() ?? "help")
            {
                case "serve":
                    {
                        var reportOptions = IssueReportOptions.Parse(args.Skip(1).ToArray(), out string[] accessArgs);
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
                case "reports-test": await IssueReportVerification.RunAsync(Path.GetFullPath(args[1])); return 0;
                case "access-test": await AccessVerification.RunAsync(Path.GetFullPath(args[1])); return 0;
                case "version": Console.WriteLine(Diagnostics.Version); return 0;
                case "config": return Diagnostics.Config(args.Skip(1).ToArray());
                case "compact-reading-test": await CompactReadingVerification.RunAsync(Path.GetFullPath(args[1])); return 0;
                case "date-lookup-test": await DateLookupVerification.RunAsync(Path.GetFullPath(args[1])); return 0;
                case "excel-direct-test": await ExcelDirectVerification.RunAsync(Path.GetFullPath(args[1])); return 0;
                case "native-output-test": await NativeCompactVerification.RunAsync(Path.GetFullPath(args[1]), args.Contains("--office")); return 0;
                case "restructure-test": await RestructureVerification.RunAsync(Path.GetFullPath(args[1]), args.Contains("--office")); return 0;
                case "excel-edit-test": await ExcelEditingVerification.RunAsync(Path.GetFullPath(args[1]), args.Contains("--office")); return 0;
                case "deep-render-test": await DeepRenderVerification.RunAsync(Path.GetFullPath(args[1]), args.Contains("--office")); return 0;
                case "native-read-limit-test": await NativeReadLimitVerification.RunAsync(Path.GetFullPath(args[1]), args.Contains("--office")); return 0;
                case "hardening-test": await HardeningVerification.RunAsync(Path.GetFullPath(args[1]), args.Contains("--office"), args.Contains("--load")); return 0;
                case "readiness-test": await ReadinessVerification.RunAsync(Path.GetFullPath(args[1]), args.Contains("--office")); return 0;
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
                case "render-test": await RenderVerification.RunAsync(Path.GetFullPath(args[1]), args.Contains("--office"), args.Contains("--clipping-only"), args.Contains("--lease-only")); return 0;
                case "writing-test": await WritingVerification.RunAsync(Path.GetFullPath(args[1]), args.Contains("--office")); return 0;
                case "word-test": await WordVerification.RunAsync(Path.GetFullPath(args[1]), args.Contains("--office")); return 0;
                case "native-test": await NativeVerification.RunAsync(Path.GetFullPath(args[1]), args.Contains("--office"), args.Contains("--skip-benchmark"), args.Contains("--skip-long-idle")); return 0;
                case "native-parent-harness": await NativeVerification.Harness(Path.GetFullPath(args[1])); return 0;
                case "native-excel-worker": return NativeExcelWorker.Run(args.Skip(1).ToArray());
                case "office-worker": return Office.Worker(args.Skip(1).ToArray());
                case "test-worker": if (args[1] == "malformed") { Console.WriteLine("invalid-worker-output"); return 1; } await Task.Delay(int.Parse(args[1])); Console.WriteLine("{\"success\":true}"); return 0;
                case "fixtures": Fixture.Create(Path.GetFullPath(args[1]), args.Length > 2 ? int.Parse(args[2]) : 100000); return 0;
                case "selftest": await Verification.RunAsync(Path.GetFullPath(args[1]), args.Contains("--office")); return 0;
                case "foundation-test": await FoundationVerification.RunAsync(Path.GetFullPath(args[1])); return 0;
                case "reading-test": await ReadingVerification.RunAsync(Path.GetFullPath(args[1]), args.Contains("--skip-benchmark")); return 0;
                case "benchmark": await Verification.BenchmarkAsync(Path.GetFullPath(args[1]), args.Contains("--office")); return 0;
                case "help":
                    Console.WriteLine($"Folira {Diagnostics.Version} M6 readiness candidate: compact-reading-test <fresh-directory> | date-lookup-test <fresh-directory> | excel-direct-test <fresh-directory> | native-output-test <fresh-directory> [--office] | version | config [serve options] | hardening-test <fresh-directory> [--office] [--load] | readiness-test <fresh-directory> [--office] | serve [--access local|restricted] [--allow <directory>] [--deny <directory>] [--root <directory>] [--max-source-bytes <bytes>] [--no-reports] [--reports-dir <directory>] [--report-privacy dogfood|strict] | reports list|export <fresh-file> [--json]|clear --yes [--dir <directory>] | reports-test <fresh-directory> | doctor [--test-office] [--report <new-absolute-json-path>] | fixtures <directory> [rows] | selftest <directory> [--office] | foundation-test <directory> | reading-test <directory> [--skip-benchmark] | native-test <directory> [--office] | writing-test <directory> [--office] | render-test <directory> [--office] | benchmark <directory> [--office]");
                    return 0;
                default: throw new ArgumentException("Unknown command");
            }
        }
        catch (Exception e)
        {
            if (args.FirstOrDefault() is "readiness-test" or "hardening-test" or "compact-reading-test" or "date-lookup-test" or "excel-direct-test" or "native-output-test" or "word-test" or "restructure-test" or "deep-render-test" or "native-read-limit-test" or "reports-test") Console.Error.WriteLine(e.ToString());
            Console.Error.WriteLine(JsonSerializer.Serialize(new { success = false, code = e is FoliraException f ? f.Code : "command_failed", message = e is FoliraException fe ? fe.Message : "Command failed; check arguments and environment." }));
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
        readingOutput = new { rangeDefaultFormat = "compact", nativeDefaultFormat = "compact", rangeDefaultPageJsonBytes = 20000, nativeDefaultPageJsonBytes = 20000, minPageJsonBytes = 1024, maxPageJsonBytes = 220000, byteScope = "complete items array; envelope/metadata add bytes; other structured tools retain legacy220000 budget" },
        directDocx = new { state = "available", semantics = "main-body headings/paragraphs/structural tables; original embedded PNG/JPEG; not page layout" },
        excel = State("excel", "Excel.Application"),
        word = State("word", "Word.Application"),
        pdfImage = new { state = "available", test = outcomes.GetValueOrDefault("pdf", "not-tested in this process"), backend = "Windows.Data.Pdf" },
        nativeLane = Office.Busy ? "busy-or-quarantined" : "idle",
        officeDisabled = Environment.GetEnvironmentVariable("FOLIRA_DISABLE_OFFICE") == "1",
        limits = new { sourceBytes = maxSourceBytes, jsonBytes = Contract.MaxJsonBytes, pngBytes = 8_000_000, pdfBytes = 32_000_000, nativeSeconds = 90, nativeConcurrent = 1, renderSelectedPages = 8, renderMaxDimension = 2400, renderCacheJobs = 16, renderCacheBytes = RenderService.MaxCacheBytes, renderCacheSeconds = 120, readingPageItems = 200, readingPageJsonBytes = 220000, readSessions = 2, readSessionAbsoluteSeconds = 30, nativeCachedWorkbooks = 2, nativeControllerWorkbooks = 1, nativeIdleSeconds = 30, nativeReadCells = NativeReadLimits.MaxCells, nativeAppearanceCells = NativeReadLimits.MaxAppearanceCells, formulaErrorLocations = 200, writingRequestedSheets = 20, writingCells = 10000, writingTables = 32, writingTextCharacters = 1000000, writingExpandedPackageBytes = 64000000, writingPartBytes = 16000000 },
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
    [McpServerTool(Name = "capabilities"), Description("Report registration separately from live backend tests; does not activate Office.")]
    public object GetCapabilities()
    {
        var report = JsonSerializer.SerializeToNode(Capabilities.Report(policy.MaxSourceBytes))!.AsObject();
        report["fileAccess"] = JsonSerializer.SerializeToNode(new { mode = policy.LocalAccess ? "local" : "restricted", allowCount = policy.Roots.Length, denyCount = policy.Denied.Length, unc = "refused", reparse = "refused", officeOwnership = "unchanged" });
        report["nativeExcel"] = JsonSerializer.SerializeToNode(nativeExcel.State);
        report["renderCache"] = JsonSerializer.SerializeToNode(renders.State);
        report["issueReports"] = JsonSerializer.SerializeToNode(Reporting.State);
        return new { success = true, requestId = Guid.NewGuid().ToString("N"), data = report, error = (object?)null };
    }
    [McpServerTool(Name = "read_document"), Description("Read bounded stored XLSX cells or DOCX main-body paragraphs from configured local roots. Formula caches are not recalculated. expectedRevision optionally enforces the prior SHA256 revision.")]
    public CallToolResult ReadDocument(string path, string sheet = "Data", int startRow = 1, int rowCount = 20, string? expectedRevision = null, CancellationToken cancellationToken = default)
    {
        string id = Guid.NewGuid().ToString("N");
        try
        {
            cancellationToken.ThrowIfCancellationRequested();
            Contract.Selection(sheet, startRow, rowCount);
            using var source = policy.OpenSource(path, expectedRevision);
            object result = Direct.Read(source.Path, sheet, startRow, rowCount);
            source.Verify();
            cancellationToken.ThrowIfCancellationRequested();
            return Contract.Result(id, new { source = new { path = source.Path, revision = source.Revision, location = new { sheet = Path.GetExtension(path).Equals(".xlsx", StringComparison.OrdinalIgnoreCase) ? sheet : null, start = startRow, count = rowCount, unit = Path.GetExtension(path).Equals(".xlsx", StringComparison.OrdinalIgnoreCase) ? "row" : "main-body-paragraph" } }, document = result });
        }
        catch (Exception e) { return Contract.Result(id, error: e); }
    }
    [McpServerTool(Name = "render_document"), Description("Render first Word page or small top-of-sheet Excel rectangle using owned native Office. Root/revision policy enforced; artifacts are ephemeral, inline PNG returned. Timeout may leave work running; native lane then quarantined until exit.")]
    public async Task<CallToolResult> RenderDocument(string path, string range = "A1:D10", string? expectedRevision = null, CancellationToken cancellationToken = default)
    {
        string id = Guid.NewGuid().ToString("N");
        SourceLease? source = null;
        ArtifactLease? artifacts = null;
        try
        {
            cancellationToken.ThrowIfCancellationRequested();
            source = policy.OpenSource(path, expectedRevision);
            string kind = Path.GetExtension(source.Path).Equals(".xlsx", StringComparison.OrdinalIgnoreCase) ? "excel" : "word";
            if (kind == "excel") Contract.Range(range);
            artifacts = new ArtifactLease(policy);
            string pdf = Path.Combine(artifacts.DirectoryPath, "preview.pdf");
            // Office opens a read-only snapshot in the owned temporary directory, never the
            // saved source path, so the source path length does not reach Office.
            string snapshot = Path.Combine(artifacts.DirectoryPath, "source" + Path.GetExtension(source.Path).ToLowerInvariant());
            using (var copy = new FileStream(snapshot, FileMode.CreateNew, FileAccess.Write, FileShare.None)) { source.Stream.Position = 0; await source.Stream.CopyToAsync(copy, cancellationToken); }
            // Completion owns leases, including after a timeout response. It releases only after exit/drain.
            var retainedSource = source; var retainedArtifacts = artifacts;
            string result = await Office.RunAsync(kind, snapshot, pdf, range, requestId: id, cancellationToken: cancellationToken,
                onLateCompletion: () => { retainedSource.Dispose(); retainedArtifacts.Dispose(); });
            using var native = JsonDocument.Parse(result);
            if (native.RootElement.TryGetProperty("resourcesRetained", out var running) && running.GetBoolean()) { source = null; artifacts = null; }
            if (!native.RootElement.GetProperty("success").GetBoolean())
                return Contract.Result(id, new { native = native.RootElement.Clone() }, new FoliraException(native.RootElement.TryGetProperty("code", out var code) ? code.GetString()! : "native_failed", "Native preview did not complete successfully.", "Check capabilities/doctor; if work may still be running, wait for that worker to exit before retrying."));
            source!.Verify();
            if (new FileInfo(pdf).Length > 32_000_000) throw new InvalidDataException("PDF exceeds 32 MB");
            var artifact = await Pdf.RenderAsync(pdf, Path.Combine(artifacts!.DirectoryPath, "preview.png"));
            source.Verify();
            cancellationToken.ThrowIfCancellationRequested();
            return Contract.Result(id, new { source = new { path = source.Path, revision = source.Revision, location = kind == "word" ? "page:1" : "sheet:1!" + range }, artifact = new { id = artifacts.Id, mimeType = "image/png", artifact.Width, artifact.Height, artifact.PageCount, retention = "inline only; temporary files deleted after response construction" }, native = native.RootElement.Clone(), method = "native print-layout first page Ã¢â€ â€™ PDF Ã¢â€ â€™ Windows.Data.Pdf" }, image: ImageContentBlock.FromBytes(await File.ReadAllBytesAsync(artifact.Path), "image/png"));
        }
        catch (Exception e) { return Contract.Result(id, error: e); }
        finally { source?.Dispose(); artifacts?.Dispose(); }
    }
}
