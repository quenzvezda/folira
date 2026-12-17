using System.Diagnostics;
using System.Text.Json;
using System.Text.Json.Nodes;
using ModelContextProtocol.Client;
using ModelContextProtocol.Protocol;

namespace Folira;

// Issue reporting checks. Every store writes into fresh directories below the test directory;
// the maintainer's %LOCALAPPDATA%\Folira\reports is never used.
public static class IssueReportVerification
{
    static void Check(bool value, string label)
    {
        if (!value) throw new InvalidOperationException("FAIL: " + label);
        Console.WriteLine("PASS: " + label);
    }

    static JsonElement Envelope(CallToolResult result)
    {
        using var doc = JsonDocument.Parse(result.Content.OfType<TextContentBlock>().First().Text);
        return doc.RootElement.Clone();
    }

    static int Encoding(CallToolResult result) => System.Text.Encoding.UTF8.GetByteCount(result.Content.OfType<TextContentBlock>().First().Text);

    static JsonElement Data(CallToolResult result)
    {
        var envelope = Envelope(result);
        if (result.IsError == true) throw new InvalidOperationException(envelope.ToString());
        return envelope.GetProperty("data");
    }

    static string? Code(CallToolResult result) =>
        result.IsError == true ? Envelope(result).GetProperty("error").GetProperty("code").GetString() : null;

    static Dictionary<string, JsonElement> Arguments(Dictionary<string, object?> arguments) =>
        JsonSerializer.SerializeToElement(arguments).EnumerateObject().ToDictionary(p => p.Name, p => p.Value.Clone());

    // Mirrors the serve filter: begin a call trace, run the tool, then observe the result.
    static async Task<CallToolResult> Observed(IssueReportStore store, string tool, Dictionary<string, object?> arguments, Func<CallToolResult> invoke)
    {
        await Task.Yield();
        var trace = CallTrace.Begin();
        var result = invoke();
        store.Observe(tool, Arguments(arguments), result, null, "Folira reports test", "1.0", trace);
        return result;
    }

    static List<JsonObject> Reports(string directory) =>
        IssueReportCli.Read(directory).Select(e => e.Report ?? throw new InvalidOperationException("unreadable report " + e.File)).ToList();

    static string Text(JsonNode? node) => node?.ToString() ?? "";

    static async Task Flush(IssueReportStore store) => Check(await store.FlushAsync(TimeSpan.FromSeconds(10)), "queued reports flushed");

    public static async Task RunAsync(string directory)
    {
        if (Directory.Exists(directory)) throw new ArgumentException("Use a fresh reports-test directory");
        string root = Path.Combine(directory, "root"), outside = Path.Combine(directory, "outside");
        Directory.CreateDirectory(root);
        Directory.CreateDirectory(outside);
        Check(Environment.GetEnvironmentVariable(IssueReportOptions.DisableVariable) == "off", "verification commands disable reporting for this process and its children");
        var policy = new FilePolicy([root]);
        using var tools = new Tools(policy);
        string book = Path.Combine(root, "book.xlsx");
        Data(await tools.CreateWorkbook(book, new WorkbookInput([new SheetInput("Data", [new CellInput("A1", text: "Key"), new CellInput("A2", text: "ITEM-001")])])));
        string bookRevision = "sha256:" + Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(File.ReadAllBytes(book))).ToLowerInvariant();
        string compound = Path.Combine(root, "compound.xlsx");
        var cfb = new byte[512];
        new byte[] { 0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1 }.CopyTo(cfb, 0);
        File.WriteAllBytes(compound, cfb);

        await Automatic(directory, policy, tools, book, bookRevision, compound);
        await Caps(directory, policy, tools, root);
        await Failures(directory, policy, tools, compound);
        await AgentReports(directory, policy, tools, book);
        await Strict(directory, policy, tools, book, compound);
        await StrictContent(directory, policy, tools, root);
        Export(directory);
        SinceReview(directory);
        Cli(directory);
        await Measure(directory, policy, tools, compound);
        await Protocol(directory, root, book, compound);
        Console.WriteLine("Issue report verification complete; synthetic fixtures only.");
    }

    static async Task Automatic(string directory, FilePolicy policy, Tools tools, string book, string bookRevision, string compound)
    {
        string reports = Path.Combine(directory, "reports-auto");
        using var store = new IssueReportStore(reports, ReportPrivacy.Dogfood, policy);
        var product = await Observed(store, "inspect", new() { ["path"] = compound }, () => tools.InspectWorkbook(compound));
        Check(Code(product) == "unsupported_container", "compound container refused as before");
        await Flush(store);
        var auto = Reports(reports).Single();
        Check(Text(auto["source"]) == "auto" && Text(auto["error"]!["kind"]) == "product" && Text(auto["error"]!["code"]) == "unsupported_container", "product-limit failure recorded with kind product");
        var document = auto["documents"]![0]!;
        Check(Text(document["extension"]) == ".xlsx" && Text(document["bytes"]) == "512" && Text(document["revision"]).StartsWith("sha256:") && Text(document["path"]) == compound, "document traits reuse the call's revision and size");
        Check(auto["schemaVersion"]!.GetValue<int>() == 1 && Text(auto["privacy"]) == "dogfood" && Text(auto["client"]!["name"]) == "Folira reports test", "schema version, privacy mode and client recorded");
        Check(Text(auto["call"]!["requestId"]) == Envelope(product).GetProperty("requestId").GetString(), "record carries the tool response request id");
        Check(Text(auto["office"]!["scope"]).Contains("not activated"), "Office state is registration only");

        var stale = await Observed(store, "inspect", new() { ["path"] = book, ["expectedRevision"] = "sha256:" + new string('0', 64) }, () => tools.InspectWorkbook(book, expectedRevision: "sha256:" + new string('0', 64)));
        Check(Code(stale) == "stale_revision", "stale revision refused as before");
        await Flush(store);
        var caller = Reports(reports).Single(r => Text(r["error"]!["code"]) == "stale_revision");
        Check(Text(caller["error"]!["kind"]) == "caller" && Text(caller["documents"]![0]!["revision"]) == bookRevision, "caller mistake recorded with kind caller and actual revision");

        await Observed(store, "inspect", new() { ["path"] = book }, () => tools.InspectWorkbook(book));
        await Flush(store);
        Check(Reports(reports).Count == 2, "successful call writes no report");

        for (int i = 0; i < 3; i++)
            await Observed(store, "inspect", new() { ["path"] = compound }, () => tools.InspectWorkbook(compound));
        await Flush(store);
        var repeated = Reports(reports);
        var counted = repeated.Single(r => Text(r["error"]!["code"]) == "unsupported_container");
        Check(repeated.Count == 2 && counted["count"]!.GetValue<long>() == 4 && Text(counted["lastSeenUtc"]).CompareTo(Text(counted["firstSeenUtc"])) >= 0, "identical failures increment one report's counter");

        string foreign = Path.Combine(directory, "outside", "foreign.xlsx");
        var refused = await Observed(store, "inspect", new() { ["path"] = foreign }, () => tools.InspectWorkbook(foreign));
        await Flush(store);
        var outsideReport = Reports(reports).Single(r => Text(r["error"]!["code"]) == "out_of_root");
        Check(Code(refused) == "out_of_root" && outsideReport["documents"]![0]!["authorized"]!.GetValue<bool>() == false && outsideReport["documents"]![0]!["bytes"] is null, "unauthorized document path gets no file traits");

        var big = new Dictionary<string, object?> { ["path"] = new string('p', 5000), ["items"] = Enumerable.Range(0, 100).ToArray(), ["nested"] = new { a = new { b = new { c = "deep" } } } };
        store.Observe("synthetic_tool", Arguments(big), product, null, null, null, null);
        await Flush(store);
        var bounded = Reports(reports).Single(r => Text(r["call"]!["tool"]) == "synthetic_tool");
        string path = Text(bounded["call"]!["arguments"]!["path"]);
        Check(path.Length < 600 && path.EndsWith("...[truncated 4488 chars]"), "long argument strings truncated with an explicit marker");
        var items = bounded["call"]!["arguments"]!["items"]!.AsArray();
        Check(items.Count == 33 && Text(items[32]) == "[truncated 68 more items]", "long argument arrays truncated with an explicit marker");

        ReportKinds.HintEnabled = true;
        try
        {
            string productAction = Envelope(tools.InspectWorkbook(compound)).GetProperty("error").GetProperty("action").GetString()!;
            string callerAction = Envelope(tools.InspectWorkbook(book, expectedRevision: "sha256:" + new string('0', 64))).GetProperty("error").GetProperty("action").GetString()!;
            Check(productAction.EndsWith(ReportKinds.HintText) && !callerAction.Contains("report_issue"), "hint appended to product-limit actions only");
            Console.WriteLine($"MEASURE: hint adds {ReportKinds.HintText.Length} characters to each product-limit error action, 0 to caller mistakes");
        }
        finally { ReportKinds.HintEnabled = false; }
        Check(!Envelope(tools.InspectWorkbook(compound)).GetProperty("error").GetProperty("action").GetString()!.Contains("report_issue"), "no hint while reporting is not active");
    }

    static async Task Caps(string directory, FilePolicy policy, Tools tools, string root)
    {
        string reports = Path.Combine(directory, "reports-caps");
        Directory.CreateDirectory(reports);
        string[] decoys =
        [
            Path.Combine(reports, "notes.txt"),
            Path.Combine(reports, "20200101T000000000Z-0123456789ab.json.bak"),
            Path.Combine(reports, "20200101T000000000Z-0123.json"),
            Path.Combine(reports, "20200101T000000000Z-0123456789AB.json"),
            Path.Combine(reports, "report.json"),
        ];
        foreach (string decoy in decoys)
        {
            File.WriteAllText(decoy, "{\"decoy\":true}");
            File.SetLastWriteTimeUtc(decoy, new DateTime(2020, 1, 1, 0, 0, 0, DateTimeKind.Utc));
        }
        string nested = Path.Combine(reports, "20200101T000000000Z-aaaaaaaaaaaa.json");
        Directory.CreateDirectory(nested);

        using (var store = new IssueReportStore(reports, ReportPrivacy.Dogfood, policy, maxFiles: 5))
        {
            for (int i = 0; i < 12; i++)
            {
                string missing = Path.Combine(root, $"missing-{i:00}.xlsx");
                await Observed(store, "inspect", new() { ["path"] = missing }, () => tools.InspectWorkbook(missing));
                await Flush(store);
                await Task.Delay(15);
            }
            var kept = Reports(reports);
            var paths = kept.Select(r => Text(r["documents"]![0]!["path"])).OrderBy(p => p).ToArray();
            Check(kept.Count == 5 && paths.SequenceEqual(Enumerable.Range(7, 5).Select(i => Path.Combine(root, $"missing-{i:00}.xlsx"))), "file-count cap prunes the oldest reports first");
            Check(decoys.All(File.Exists) && Directory.Exists(nested), "pruning never deletes non-matching files or directories");
            var capsState = JsonSerializer.SerializeToElement(store.State);
            Check(capsState.GetProperty("process").GetProperty("pruned").GetInt64() == 7 && capsState.GetProperty("process").GetProperty("reportingFailures").GetInt64() == 0, "pruned count reported in state");
        }

        string bytesDirectory = Path.Combine(directory, "reports-bytes");
        long single;
        using (var probe = new IssueReportStore(bytesDirectory, ReportPrivacy.Dogfood, policy))
        {
            string first = Path.Combine(root, "size-probe.xlsx");
            await Observed(probe, "inspect", new() { ["path"] = first }, () => tools.InspectWorkbook(first));
            await Flush(probe);
            single = IssueReportStore.ReportFiles(bytesDirectory).Single().Length;
        }
        using (var store = new IssueReportStore(bytesDirectory, ReportPrivacy.Dogfood, policy, maxTotalBytes: single * 3 + single / 2))
        {
            for (int i = 0; i < 6; i++)
            {
                string missing = Path.Combine(root, $"size-{i}.xlsx");
                await Observed(store, "inspect", new() { ["path"] = missing }, () => tools.InspectWorkbook(missing));
            }
            await Flush(store);
            var files = IssueReportStore.ReportFiles(bytesDirectory);
            Check(files.Count == 3 && files.Sum(f => f.Length) <= single * 3 + single / 2, "total-bytes cap prunes oldest reports");
        }

        string sizeDirectory = Path.Combine(directory, "reports-size");
        using (var store = new IssueReportStore(sizeDirectory, ReportPrivacy.Dogfood, policy, maxReportBytes: 3000))
        {
            var large = Enumerable.Range(0, 30).ToDictionary(i => "argument" + i, i => (object?)new string('x', 400));
            store.Observe("synthetic_tool", Arguments(large), tools.InspectWorkbook(Path.Combine(root, "absent.xlsx")), null, null, null, null);
            await Flush(store);
            var file = IssueReportStore.ReportFiles(sizeDirectory).Single();
            var report = Reports(sizeDirectory).Single();
            Check(file.Length <= 3000 && Text(report["call"]!["arguments"]) == "[omitted: report size cap]", "per-report size cap drops oversized arguments");
        }
    }

    static async Task Failures(string directory, FilePolicy policy, Tools tools, string compound)
    {
        string blocked = Path.Combine(directory, "reports-blocked");
        File.WriteAllText(blocked, "a file where the reports directory should be");
        using (var store = new IssueReportStore(blocked, ReportPrivacy.Dogfood, policy))
        {
            var result = await Observed(store, "inspect", new() { ["path"] = compound }, () => tools.InspectWorkbook(compound));
            await Flush(store);
            Check(Code(result) == "unsupported_container" && store.Failures == 1, "unwritable reports directory is counted, result unchanged");
        }
        string throwing = Path.Combine(directory, "reports-throwing");
        using (var store = new IssueReportStore(throwing, ReportPrivacy.Dogfood, policy) { BeforeWrite = () => throw new InvalidOperationException("synthetic") })
        {
            store.Observe("inspect", null, tools.InspectWorkbook(compound), null, null, null, null);
            store.Observe("inspect", null, null, new InvalidOperationException("thrown by tool"), null, null, null);
            await Flush(store);
            Check(store.Failures == 2 && !Directory.Exists(throwing), "exceptions in the reporting path are swallowed and counted");
        }
    }

    static async Task AgentReports(string directory, FilePolicy policy, Tools tools, string book)
    {
        string reports = Path.Combine(directory, "reports-agent");
        using var store = new IssueReportStore(reports, ReportPrivacy.Dogfood, policy);
        var disabled = Data(tools.ReportIssue("wrong_result", "read totals"));
        Check(!disabled.GetProperty("recorded").GetBoolean() && disabled.GetProperty("reason").GetString() == "reporting_disabled", "report_issue says clearly when reporting is disabled");
        tools.Reporting = new IssueReporting(store, null, null);
        try
        {
            var recorded = Data(tools.ReportIssue("wrong_result", new string('a', 1500), "B7 = 42", "B7 = 41", "used read_native_range", new string('d', 6000), "read", "abc123", book, "=SUM(B2:B6)"));
            Check(recorded.GetProperty("recorded").GetBoolean() && recorded.GetProperty("truncatedFields").EnumerateArray().Select(e => e.GetString()).SequenceEqual(["attempted", "details"]), "report_issue truncates long fields and names them");
            var report = Reports(reports).Single();
            var agent = report["agent"]!;
            Check(Text(agent["attempted"]).EndsWith("...[truncated 500 chars]") && Text(agent["details"]).EndsWith("...[truncated 2000 chars]") && Text(agent["snippet"]) == "=SUM(B2:B6)" && Text(agent["documentPath"]) == book, "agent fields bounded; dogfood keeps snippet and path");
            Check(Text(report["source"]) == "agent" && report["documents"]![0]!["bytes"]!.GetValue<long>() == new FileInfo(book).Length && report["documents"]![0]!["revision"] is null, "agent document traits without hashing");
            Check(Code(tools.ReportIssue("bug", "x")) == "invalid_input", "unknown category refused");
            Check(Code(tools.ReportIssue("other", " ")) == "invalid_input", "empty attempted refused");
            int stored = 1;
            while (Data(tools.ReportIssue("other", "loop " + stored)).GetProperty("recorded").GetBoolean()) stored++;
            Check(stored == IssueReportStore.MaxAgentReportsPerProcess, "agent reports capped per server process");
        }
        finally { tools.Reporting = IssueReporting.NotConfigured; }
    }

    static async Task Strict(string directory, FilePolicy policy, Tools tools, string book, string compound)
    {
        string reports = Path.Combine(directory, "reports-strict");
        using var store = new IssueReportStore(reports, ReportPrivacy.Strict, policy);
        await Observed(store, "inspect", new() { ["path"] = compound, ["detail"] = "structures" }, () => tools.InspectWorkbook(compound));
        tools.Reporting = new IssueReporting(store, null, null);
        try
        {
            var outcome = Data(tools.ReportIssue("missing_capability", "read encrypted workbook", snippet: "=SECRET()", documentPath: book));
            Check(outcome.GetProperty("omittedByPrivacy").EnumerateArray().Select(e => e.GetString()).SequenceEqual(["snippet", "documentPath"]), "strict mode names omitted agent fields");
        }
        finally { tools.Reporting = IssueReporting.NotConfigured; }
        await Flush(store);
        string all = string.Concat(IssueReportStore.ReportFiles(reports).Select(f => File.ReadAllText(f.FullName)));
        var auto = Reports(reports).Single(r => Text(r["source"]) == "auto");
        Check(!all.Contains(directory.Replace("\\", "\\\\")) && !all.Contains(directory) && !all.Contains("SECRET") && !all.Contains("structures"), "strict mode stores no paths, argument values or snippets");
        Check(Text(auto["call"]!["arguments"]!["path"]) == $"[string:{compound.Length}]" && Text(auto["documents"]![0]!["extension"]) == ".xlsx" && Text(auto["privacy"]) == "strict", "strict mode keeps argument shape and document traits");
    }

    // Error messages can quote document text (here the header cells listed by unknown_header)
    // and object arguments can carry document text as keys (template placeholders): strict
    // mode keeps neither, while dogfood mode keeps the message as documented.
    static async Task StrictContent(string directory, FilePolicy policy, Tools tools, string root)
    {
        string sheet = Path.Combine(root, "headers.xlsx");
        Data(await tools.CreateWorkbook(sheet, new WorkbookInput([new SheetInput("Data", [new CellInput("A1", text: "Key"), new CellInput("B1", text: "CONFIDENTIAL-HEADER")])])));
        string revision = "sha256:" + Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(File.ReadAllBytes(sheet))).ToLowerInvariant();
        var record = JsonSerializer.SerializeToElement(new Dictionary<string, string> { ["Key"] = "a", ["UNKNOWN-COLUMN"] = "b" }).EnumerateObject().ToDictionary(p => p.Name, p => p.Value.Clone());
        var appendArguments = new Dictionary<string, object?> { ["path"] = sheet, ["outputPath"] = Path.Combine(root, "headers-out.xlsx"), ["expectedRevision"] = revision, ["sheet"] = "Data", ["records"] = new[] { record } };
        CallToolResult Append() => tools.AppendRows(sheet, Path.Combine(root, "headers-out.xlsx"), revision, "Data", [record]).GetAwaiter().GetResult();
        string template = Path.Combine(root, "missing-template.docx");
        var fillArguments = new Dictionary<string, object?> { ["path"] = template, ["outputPath"] = Path.Combine(root, "filled.docx"), ["expectedRevision"] = revision, ["values"] = new Dictionary<string, string> { ["PRIVATE-PLACEHOLDER"] = "v" } };
        CallToolResult Fill() => tools.FillWordTemplate(template, Path.Combine(root, "filled.docx"), revision, new() { ["PRIVATE-PLACEHOLDER"] = "v" }).GetAwaiter().GetResult();

        string dogfood = Path.Combine(directory, "reports-content-dogfood");
        using (var store = new IssueReportStore(dogfood, ReportPrivacy.Dogfood, policy))
        {
            var failed = await Observed(store, "append_rows", appendArguments, Append);
            Check(Code(failed) == "unknown_header" && Envelope(failed).GetProperty("error").GetProperty("message").GetString()!.Contains("CONFIDENTIAL-HEADER"), "unknown_header message quotes the sheet's header text");
            await Flush(store);
        }
        Check(Reports(dogfood).Single()["error"]!["message"]!.ToString().Contains("CONFIDENTIAL-HEADER"), "dogfood mode keeps the error message, as documented");

        string strict = Path.Combine(directory, "reports-content-strict");
        using (var store = new IssueReportStore(strict, ReportPrivacy.Strict, policy))
        {
            await Observed(store, "append_rows", appendArguments, Append);
            Check(Code(await Observed(store, "fill_word_template", fillArguments, Fill)) is not null, "fill_word_template on a missing template fails");
            await Flush(store);
        }
        var reports = Reports(strict);
        string all = string.Concat(reports.Select(r => r.ToJsonString()));
        var append = reports.Single(r => Text(r["call"]!["tool"]) == "append_rows");
        var fill = reports.Single(r => Text(r["call"]!["tool"]) == "fill_word_template");
        Check(reports.Count == 2 && !all.Contains("CONFIDENTIAL-HEADER") && !all.Contains("UNKNOWN-COLUMN") && !all.Contains("PRIVATE-PLACEHOLDER"), "strict mode stores no document text from error messages or object keys");
        Check(Text(append["error"]!["code"]) == "unknown_header" && append["error"]!["action"] is null && Text(append["error"]!["message"]).StartsWith("[omitted:"), "strict mode keeps the error code and omits message and action");
        Check(Text(append["call"]!["arguments"]!["records"]) == "[array:1]" && Text(fill["call"]!["arguments"]!["values"]) == "[object:1]", "strict mode keeps argument kinds and counts only");
    }

    // The reports CLI shows its usage for a missing subcommand and fails clear when files remain.
    static void Cli(string directory)
    {
        var start = Office.StartInfo("reports");
        using (var process = Process.Start(start)!)
        {
            string error = process.StandardError.ReadToEnd();
            process.WaitForExit();
            Check(process.ExitCode == 1 && error.Contains("invalid_arguments") && error.Contains("Expected reports list"), "reports without a subcommand prints its usage");
        }
        string reports = Path.Combine(directory, "reports-clear-locked");
        using (var store = new IssueReportStore(reports, ReportPrivacy.Dogfood, null))
        {
            store.RecordAgent(new AgentIssue("other", "first", null, null, null, null, null, null, null, null), "req1");
            store.RecordAgent(new AgentIssue("other", "second", null, null, null, null, null, null, null, null), "req2");
        }
        var files = IssueReportStore.ReportFiles(reports);
        int exit;
        using (new FileStream(files[0].FullName, FileMode.Open, FileAccess.Read, FileShare.Read))
            exit = IssueReportCli.Run(["clear", "--yes", "--dir", reports]);
        Check(exit == 1 && IssueReportStore.ReportFiles(reports).Count == 1, "clear exits non-zero when a report file could not be deleted");
    }

    static void SinceReview(string directory)
    {
        string reports = Path.Combine(directory, "reports-since");
        using (var store = new IssueReportStore(reports, ReportPrivacy.Dogfood, null))
        {
            store.RecordAgent(new AgentIssue("other", "before review one", null, null, null, null, null, null, null, null), "req1");
            store.RecordAgent(new AgentIssue("other", "before review two", null, null, null, null, null, null, null, null), "req2");
        }
        static string? Code(Action action)
        {
            try { action(); return null; }
            catch (FoliraException e) { return e.Code; }
        }
        Check(Code(() => IssueReportCli.Since(reports, "reviewed")) == "review_marker_missing", "--since reviewed without a marker fails with review_marker_missing");
        Check(Code(() => IssueReportCli.Since(reports, "yesterday")) == "invalid_arguments", "an unreadable --since value is refused");
        Check(Code(() => IssueReportCli.Run(["clear", "--yes", "--since", "2026-01-01", "--dir", reports])) == "invalid_arguments" && IssueReportStore.ReportFiles(reports).Count == 2, "--since is refused outside list and export");
        Check(IssueReportCli.Since(reports, "2026-12-09T07:11:00Z") == new DateTime(2026, 12, 9, 7, 11, 0, DateTimeKind.Utc)
            && IssueReportCli.Since(reports, "2026-12-09T14:11:00+07:00") == new DateTime(2026, 12, 9, 7, 11, 0, DateTimeKind.Utc)
            && IssueReportCli.Since(reports, "2026-12-09T14:11") == new DateTime(2026, 12, 9, 14, 11, 0, DateTimeKind.Local).ToUniversalTime(), "--since reads UTC, offset and local times");
        Check(IssueReportCli.List(reports, new DateTime(2000, 1, 1, 0, 0, 0, DateTimeKind.Utc)).Contains("2 of 2 last seen after 2000-01-01T00:00:00.000Z"), "list names how many reports the filter shows");

        Check(IssueReportCli.Run(["reviewed", "--dir", reports]) == 0 && File.Exists(Path.Combine(reports, IssueReportCli.ReviewMarker)), "reports reviewed writes the review marker");
        var reviewed = IssueReportCli.Since(reports, "reviewed");
        Check(IssueReportCli.List(reports, reviewed).Contains("0 of 2 last seen after"), "reports seen before the review are hidden by --since reviewed");
        Thread.Sleep(20);
        using (var store = new IssueReportStore(reports, ReportPrivacy.Dogfood, null))
            store.RecordAgent(new AgentIssue("slow", "after review", null, null, null, null, "read", null, null, null), "req3");
        string list = IssueReportCli.List(reports, reviewed);
        Check(list.Contains("1 of 3 last seen after") && list.Contains("read") && list.Split('\n').Count(l => l.Contains(" agent ")) == 1, "a report recorded after the review is listed alone");
        string json = Path.Combine(directory, "since.json");
        IssueReportCli.Export(reports, json, true, reviewed);
        using (var bundle = JsonDocument.Parse(File.ReadAllText(json)))
            Check(bundle.RootElement.GetProperty("reports").GetArrayLength() == 1 && bundle.RootElement.GetProperty("sinceUtc").GetString()!.EndsWith('Z'), "JSON export with --since bundles only newer reports and names the time");
        string markdown = Path.Combine(directory, "since.md");
        IssueReportCli.Export(reports, markdown, false, reviewed);
        Check(File.ReadAllText(markdown).Contains("1 of 3 last seen after"), "Markdown export with --since states the filter");
        Check(IssueReportCli.Run(["clear", "--yes", "--dir", reports]) == 0 && File.Exists(Path.Combine(reports, IssueReportCli.ReviewMarker)) && IssueReportCli.Since(reports, "reviewed") == reviewed, "clear keeps the review marker");
    }

    static void Export(string directory)
    {
        string reports = Path.Combine(directory, "reports-export");
        using (var store = new IssueReportStore(reports, ReportPrivacy.Dogfood, null))
        {
            string hostile = "line one\n# Injected heading\n| a | b |\n<script>alert(1)</script> [link](http://example.invalid) ```fence``` **bold** \u001b[31mred ‮evil";
            store.RecordAgent(new AgentIssue("confusing_contract", hostile, hostile, null, null, hostile, "read_ranges|x", null, null, "`=A1`"), "req1");
            store.RecordAgent(new AgentIssue("slow", "second", null, null, null, null, "read", null, null, null), "req2");
        }
        string markdown = Path.Combine(directory, "export.md");
        IssueReportCli.Export(reports, markdown, false);
        string text = File.ReadAllText(markdown);
        string[] lines = text.Split('\n');
        Check(lines[0].TrimEnd() == "# Folira issue reports" && text.Contains("Unverified content") && text.Contains(IssueReportCli.Notice), "export header states that report text is unverified");
        Check(!lines.Any(l => l.StartsWith("# Injected") || l.StartsWith("| a |")) && !text.Contains("<script>") && !text.Contains("](http") && !text.Contains("```") && !text.Contains('\u001b') && !text.Contains('‮'), "hostile agent text cannot add Markdown structure");
        Check(text.Contains("\\<script\\>") && text.Contains("\\# Injected heading"), "hostile text remains visible as escaped data");
        Check(lines.Count(l => l.StartsWith("## ")) == 2 && lines.Count(l => l.StartsWith("### Agent report")) == 2, "agent reports listed under their tool/category groups");
        long length = new FileInfo(markdown).Length;
        bool refused = false;
        try { IssueReportCli.Export(reports, markdown, false); }
        catch (FoliraException e) when (e.Code == "output_exists") { refused = true; }
        Check(refused && new FileInfo(markdown).Length == length, "export refuses to overwrite an existing file");
        string json = Path.Combine(directory, "export.json");
        IssueReportCli.Export(reports, json, true);
        using (var bundle = JsonDocument.Parse(File.ReadAllText(json)))
            Check(bundle.RootElement.GetProperty("reports").GetArrayLength() == 2 && bundle.RootElement.GetProperty("notice").GetString() == IssueReportCli.Notice, "JSON export bundles every report with the notice");
        string list = IssueReportCli.List(reports);
        Check(list.Contains("agent") && !list.Contains('\u001b'), "list prints a compact table without control characters");
        File.WriteAllText(Path.Combine(reports, "keep.txt"), "not a report");
        bool unconfirmed = false;
        try { IssueReportCli.Run(["clear", "--dir", reports]); }
        catch (FoliraException e) when (e.Code == "confirmation_required") { unconfirmed = true; }
        Check(unconfirmed && IssueReportStore.ReportFiles(reports).Count == 2, "clear requires --yes");
        Check(IssueReportCli.Run(["clear", "--yes", "--dir", reports]) == 0 && IssueReportStore.ReportFiles(reports).Count == 0 && File.Exists(Path.Combine(reports, "keep.txt")), "clear deletes only report files");
    }

    static async Task Measure(string directory, FilePolicy policy, Tools tools, string compound)
    {
        string reports = Path.Combine(directory, "reports-measure");
        using var store = new IssueReportStore(reports, ReportPrivacy.Dogfood, policy);
        var failure = tools.InspectWorkbook(compound);
        var success = tools.InspectWorkbook(Path.Combine(directory, "root", "book.xlsx"));
        var arguments = Arguments(new() { ["path"] = compound, ["pageSize"] = 100 });
        const int n = 200;
        var watch = Stopwatch.StartNew();
        for (int i = 0; i < n; i++) store.Observe("inspect", arguments, success, null, null, null, null);
        double successMicros = watch.Elapsed.TotalMilliseconds * 1000 / n;
        watch.Restart();
        for (int i = 0; i < n; i++) store.Observe("inspect", arguments, failure, null, null, null, null);
        double failureMicros = watch.Elapsed.TotalMilliseconds * 1000 / n;
        await Flush(store);
        watch.Restart();
        for (int i = 0; i < 50; i++)
        {
            var distinct = Arguments(new() { ["path"] = Path.Combine(directory, "root", $"m{i}.xlsx") });
            store.Observe("inspect", distinct, failure, null, null, null, null);
        }
        await Flush(store);
        double writeMillis = watch.Elapsed.TotalMilliseconds / 50;
        long dropped = JsonSerializer.SerializeToElement(store.State).GetProperty("process").GetProperty("dropped").GetInt64();
        Console.WriteLine($"MEASURE: synchronous Observe {successMicros:0.00} us per successful call, {failureMicros:0.00} us per failed call; background write {writeMillis:0.00} ms per new report file; {dropped} of {n} back-to-back failures dropped by the {128}-entry queue");
        Check(IssueReportStore.ReportFiles(reports).Count == 51, "measured records written (1 deduplicated + 50 distinct)");
    }

    static async Task<McpClient> Server(string root, Dictionary<string, string?> environment, params string[] extra)
    {
        var start = Office.StartInfo(["serve", "--root", root, .. extra]);
        environment["FOLIRA_DISABLE_OFFICE"] = "1";
        return await McpClient.CreateAsync(new DirectStdioTransport(new StdioClientTransportOptions
        {
            Name = "Folira reports test",
            Command = start.FileName,
            Arguments = start.ArgumentList.ToArray(),
            EnvironmentVariables = environment,
            ShutdownTimeout = TimeSpan.FromSeconds(10),
        }), new McpClientOptions { ClientInfo = new Implementation { Name = "Folira reports test", Version = "1.0" } });
    }

    static async Task<JsonElement> Capabilities(McpClient client) =>
        Envelope(await client.CallToolAsync("capabilities", new Dictionary<string, object?>())).GetProperty("data").GetProperty("issueReports");

    static async Task<bool> Until(Func<Task<bool>> condition)
    {
        for (int i = 0; i < 200; i++)
        {
            if (await condition()) return true;
            await Task.Delay(50);
        }
        return false;
    }

    static async Task Protocol(string directory, string root, string book, string compound)
    {
        string reports = Path.Combine(directory, "reports-sdk");
        await using (var client = await Server(root, new() { ["FOLIRA_REPORTS"] = "on", ["FOLIRA_REPORTS_DIR"] = reports }))
        {
            var tool = (await client.ListToolsAsync()).Single(t => t.Name == "report_issue");
            string schema = tool.JsonSchema.GetRawText();
            Check(!schema.Contains("\"server\"") && schema.Contains("\"category\"") && schema.Contains("\"attempted\""), "official SDK discovers report_issue without server-injected parameters");
            Console.WriteLine($"MEASURE: report_issue description {tool.Description!.Length} characters, input schema {schema.Length} characters");
            var product = await client.CallToolAsync("inspect", new Dictionary<string, object?> { ["path"] = compound });
            string action = Envelope(product).GetProperty("error").GetProperty("action").GetString()!;
            Check(product.IsError == true && action.EndsWith(ReportKinds.HintText), "served product-limit error carries the report hint");
            Console.WriteLine($"MEASURE: served product-limit response {Encoding(product)} bytes including the {ReportKinds.HintText.Length}-character hint");
            var caller = await client.CallToolAsync("inspect", new Dictionary<string, object?> { ["path"] = book, ["expectedRevision"] = "sha256:" + new string('0', 64) });
            Check(!Envelope(caller).GetProperty("error").GetProperty("action").GetString()!.Contains("report_issue"), "served caller mistake carries no hint");
            Check((await client.CallToolAsync("inspect", new Dictionary<string, object?> { ["path"] = book })).IsError != true, "served successful call unchanged");
            var agent = Envelope(await client.CallToolAsync("report_issue", new Dictionary<string, object?>
            {
                ["category"] = "missing_capability",
                ["attempted"] = "Read the totals of a password-protected workbook.",
                ["expected"] = "Cell values from sheet Data.",
                ["actual"] = "unsupported_container refusal.",
                ["workaround"] = "Asked the user for an unencrypted copy.",
                ["relatedTool"] = "inspect",
                ["relatedRequestId"] = Envelope(product).GetProperty("requestId").GetString(),
                ["documentPath"] = compound,
            }));
            Check(agent.GetProperty("data").GetProperty("recorded").GetBoolean(), "official SDK records an agent report");
            Check(await Until(async () => (await Capabilities(client)).GetProperty("process").GetProperty("recorded").GetInt64() == 2), "capabilities count automatic records");
            var state = await Capabilities(client);
            Check(state.GetProperty("state").GetString() == "enabled" && state.GetProperty("directory").GetString() == reports && state.GetProperty("privacy").GetString() == "dogfood" && state.GetProperty("stored").GetProperty("files").GetInt32() == 3, "capabilities report state, directory, mode and stored count");
            var refused = await client.CallToolAsync("read", new Dictionary<string, object?> { ["path"] = Path.Combine(reports, "x.docx") });
            Check(Code(refused) is "internal_path" or "out_of_root", "tools refuse paths inside the reports directory");
            var misapplied = await client.CallToolAsync("read", new Dictionary<string, object?> { ["path"] = book, ["ranges"] = new[] { new RangeSelection("Data", "A1") }, ["startBlock"] = 3 });
            Check(Code(misapplied) == "invalid_input", "served merged read refuses a Word argument for a workbook");
        }
        var stored = Reports(reports);
        var autoProduct = stored.Single(r => Text(r["source"]) == "auto" && Text(r["error"]!["code"]) == "unsupported_container");
        var agentReport = stored.Single(r => Text(r["source"]) == "agent");
        Check(Text(autoProduct["client"]!["name"]) == "Folira reports test" && Text(autoProduct["documents"]![0]!["revision"]).StartsWith("sha256:"), "served automatic record has client and revision");
        Check(Text(agentReport["client"]!["name"]) == "Folira reports test" && Text(agentReport["agent"]!["relatedTool"]) == "inspect", "served agent report has client and related tool");
        var mergedRefusal = stored.Single(r => Text(r["source"]) == "auto" && Text(r["call"]!["tool"]) == "read" && Text(r["error"]!["code"]) == "invalid_input");
        Check(mergedRefusal["call"]!["arguments"]!["startBlock"]!.GetValue<int>() == 3 && Text(mergedRefusal["error"]!["kind"]) == ReportKinds.Caller && Text(mergedRefusal["error"]!["message"]).Contains("startBlock")
            && Text(mergedRefusal["documents"]![0]!["extension"]) == ".xlsx", "automatic record of a merged tool keeps the new tool name, its arguments, the caller kind and the document type");
        Console.WriteLine("EXAMPLE auto report: " + autoProduct.ToJsonString(Program.Json));
        Console.WriteLine("EXAMPLE agent report: " + agentReport.ToJsonString(Program.Json));

        // Inherited FOLIRA_REPORTS=off (set for every verification command) disables a child server.
        string inherited = Path.Combine(directory, "reports-inherited");
        await using (var client = await Server(root, new() { ["FOLIRA_REPORTS_DIR"] = inherited }))
        {
            var state = await Capabilities(client);
            Check(state.GetProperty("state").GetString() == "disabled" && state.GetProperty("disabledBy").GetString() == "FOLIRA_REPORTS", "child servers of verification commands inherit disabled reporting");
            var failure = await client.CallToolAsync("inspect", new Dictionary<string, object?> { ["path"] = compound });
            Check(!Envelope(failure).GetProperty("error").GetProperty("action").GetString()!.Contains("report_issue"), "no hint while reporting is disabled");
            var outcome = Envelope(await client.CallToolAsync("report_issue", new Dictionary<string, object?> { ["category"] = "other", ["attempted"] = "x" })).GetProperty("data");
            Check(outcome.GetProperty("reason").GetString() == "reporting_disabled", "served report_issue reports disabled state");
        }
        Check(!Directory.Exists(inherited), "disabled server writes nothing");

        string flagged = Path.Combine(directory, "reports-flag");
        await using (var client = await Server(root, new() { ["FOLIRA_REPORTS"] = "on", ["FOLIRA_REPORTS_DIR"] = flagged }, "--no-reports"))
        {
            await client.CallToolAsync("inspect", new Dictionary<string, object?> { ["path"] = compound });
            Check((await Capabilities(client)).GetProperty("disabledBy").GetString() == "--no-reports", "--no-reports disables reporting");
        }
        Check(!Directory.Exists(flagged), "--no-reports server writes nothing");

        // An unusable FOLIRA_REPORTS_DIR never stops the server: ignored while reporting is off,
        // otherwise reporting is disabled with a visible warning.
        await using (var client = await Server(root, new() { ["FOLIRA_REPORTS"] = "off", ["FOLIRA_REPORTS_DIR"] = @"relative\reports" }, "--no-reports"))
            Check((await Capabilities(client)).GetProperty("disabledBy").GetString() == "--no-reports", "invalid FOLIRA_REPORTS_DIR is ignored while reporting is off");
        await using (var client = await Server(root, new() { ["FOLIRA_REPORTS"] = "on", ["FOLIRA_REPORTS_DIR"] = @"relative\reports" }))
        {
            var state = await Capabilities(client);
            Check(state.GetProperty("state").GetString() == "disabled" && state.GetProperty("disabledBy").GetString() == "invalid FOLIRA_REPORTS_DIR" && state.GetProperty("warning").GetString()!.Contains("FOLIRA_REPORTS_DIR"), "invalid FOLIRA_REPORTS_DIR disables reporting with a warning instead of failing startup");
            Check((await client.CallToolAsync("inspect", new Dictionary<string, object?> { ["path"] = book })).IsError != true, "server with an invalid reports directory still serves tools");
        }
        var config = Office.StartInfo("config");
        config.Environment["FOLIRA_REPORTS"] = "on";
        config.Environment["FOLIRA_REPORTS_DIR"] = @"relative\reports";
        using (var process = Process.Start(config)!)
        {
            string output = process.StandardOutput.ReadToEnd();
            process.WaitForExit();
            using var descriptor = JsonDocument.Parse(output);
            var state = descriptor.RootElement.GetProperty("issueReports");
            Check(process.ExitCode == 0 && state.GetProperty("disabledBy").GetString() == "invalid FOLIRA_REPORTS_DIR" && state.GetProperty("warning").ValueKind == JsonValueKind.String, "config shows reporting disabled by an invalid FOLIRA_REPORTS_DIR");
        }

        string blocked = Path.Combine(directory, "reports-sdk-blocked");
        File.WriteAllText(blocked, "not a directory");
        await using (var client = await Server(root, new() { ["FOLIRA_REPORTS"] = "on", ["FOLIRA_REPORTS_DIR"] = blocked }))
        {
            var failure = await client.CallToolAsync("inspect", new Dictionary<string, object?> { ["path"] = compound });
            Check(Code(failure) == "unsupported_container", "served failure unchanged when reports cannot be written");
            Check(await Until(async () => (await Capabilities(client)).GetProperty("process").GetProperty("reportingFailures").GetInt64() == 1), "served reporting failure counted in capabilities");
            Check((await client.CallToolAsync("inspect", new Dictionary<string, object?> { ["path"] = book })).IsError != true, "server keeps working after a reporting failure");
            var outcome = Envelope(await client.CallToolAsync("report_issue", new Dictionary<string, object?> { ["category"] = "other", ["attempted"] = "x" }));
            Check(outcome.GetProperty("success").GetBoolean() && outcome.GetProperty("data").GetProperty("reason").GetString() == "write_failed", "report_issue reports a write failure without failing");
        }

        // Two concurrent servers append to one directory; the second uses strict privacy.
        string shared = Path.Combine(directory, "reports-shared");
        await using var first = await Server(root, new() { ["FOLIRA_REPORTS"] = "on", ["FOLIRA_REPORTS_DIR"] = shared });
        await using var second = await Server(root, new() { ["FOLIRA_REPORTS"] = "on", ["FOLIRA_REPORTS_DIR"] = shared }, "--report-privacy", "strict");
        const int calls = 15;
        var work = new List<Task<CallToolResult>>();
        for (int i = 0; i < calls; i++)
        {
            work.Add(first.CallToolAsync("inspect", new Dictionary<string, object?> { ["path"] = Path.Combine(root, $"first-{i}.xlsx") }).AsTask());
            work.Add(second.CallToolAsync("inspect", new Dictionary<string, object?> { ["path"] = Path.Combine(root, $"second-{i}.xlsx") }).AsTask());
        }
        var results = await Task.WhenAll(work);
        Check(results.All(r => Code(r) == "file_not_found"), "concurrent failures return their normal results");
        Check(await Until(() => Task.FromResult(IssueReportStore.ReportFiles(shared).Count == calls * 2)), "two concurrent servers write one file per distinct failure");
        var sharedReports = Reports(shared);
        Check(sharedReports.Count(r => Text(r["privacy"]) == "dogfood") == calls && sharedReports.Count(r => Text(r["privacy"]) == "strict") == calls, "both instances' reports are complete and parseable");
        Check(sharedReports.Where(r => Text(r["privacy"]) == "strict").All(r => !r.ToJsonString().Contains("second-")), "strict served reports omit document paths");
    }
}
