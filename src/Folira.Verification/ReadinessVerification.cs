using System.Diagnostics;
using System.Security.Cryptography;
using System.Text.Json;
using ModelContextProtocol.Client;
using ModelContextProtocol.Protocol;

namespace Folira;

// Product applications are deliberately separate from this SDK integration harness.
public static class ReadinessVerification
{
    static void Check(bool value, string label) { if (!value) throw new FoliraException("readiness_assertion", "FAIL: " + label, "Inspect the synthetic readiness evidence and rerun in a fresh directory."); Console.WriteLine("PASS: " + label); }
    static JsonElement Envelope(CallToolResult result) { using var json = JsonDocument.Parse(result.Content.OfType<TextContentBlock>().First().Text); return json.RootElement.Clone(); }
    static JsonElement Data(CallToolResult result) { var json = Envelope(result); if (result.IsError == true) throw new InvalidOperationException(json.ToString()); return json.GetProperty("data"); }
    static void Error(CallToolResult result, string code) => Check(result.IsError == true && Envelope(result).GetProperty("error").GetProperty("code").GetString() == code, "M6 structured refusal: " + code);
    static string Revision(string path) => "sha256:" + Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(path))).ToLowerInvariant();
    static Dictionary<string, object?> Args(params (string Key, object? Value)[] values) => values.ToDictionary(p => p.Key, p => p.Value);
    static int busyRetries;
    static async Task<CallToolResult> Call(McpClient client, string tool, params (string Key, object? Value)[] args)
    {
        var budget = Stopwatch.StartNew();
        while (true)
        {
            var result = await client.CallToolAsync(tool, Args(args));
            if (result.IsError != true || Envelope(result).GetProperty("error").GetProperty("code").GetString() != "native_busy" || budget.Elapsed >= TimeSpan.FromSeconds(35)) return result;
            // Only native_busy is known to refuse this request before starting work.
            // A timer may be closing an older cache. Never retry timeout, unknown
            // cleanup, recovery-required or any potentially published operation.
            busyRetries++;
            await Task.Delay(250);
        }
    }
    static readonly System.Runtime.CompilerServices.ConditionalWeakTable<McpClient, DirectStdioTransport> transports = new();
    static async Task<McpClient> Client(string root, bool office)
    {
        var start = Office.StartInfo("serve", "--root", root);
        var transport = new DirectStdioTransport(new StdioClientTransportOptions { Name = "Folira M6 isolated SDK", Command = start.FileName, Arguments = start.ArgumentList.ToArray(), EnvironmentVariables = new Dictionary<string, string?> { ["FOLIRA_DISABLE_OFFICE"] = office ? "0" : "1" }, ShutdownTimeout = TimeSpan.FromSeconds(15) });
        var client = await McpClient.CreateAsync(transport);
        transports.Add(client, transport);
        return client;
    }
    // OS counters of the server process behind a client, sampled from outside it.
    static object ServerMemory(McpClient client)
    {
        using var p = Process.GetProcessById(transports.TryGetValue(client, out var t) && t.ProcessId is int id ? id : throw new InvalidOperationException("server process unknown"));
        return new { workingSetBytes = p.WorkingSet64, privateBytes = p.PrivateMemorySize64, peakWorkingSetBytes = p.PeakWorkingSet64 };
    }
    static WorkbookInput Book(bool formula) => new([new("Data", [new("A1", text: "Key"), new("B1", text: "Amount"), new("C1", text: "Double"), new("A2", text: "ITEM-001"), new("B2", number: 12.5), formula ? new("C2", formula: "B2*2") : new("C2", number: 25)], [new(1, 32), new(2, 15), new(3, 15)])]);
    static string Id(JsonElement rendered) => rendered.GetProperty("artifacts")[0].GetProperty("id").GetString()!;
    static async Task Save(McpClient client, JsonElement rendered, string path)
    {
        var result = await Call(client, "get_render_artifact", ("artifactId", Id(rendered))); Data(result);
        byte[] bytes = result.Content.OfType<ImageContentBlock>().Single().DecodedData.ToArray();
        var meta = rendered.GetProperty("artifacts")[0];
        Check(bytes.Length <= 8_000_000 && bytes.AsSpan(0, 8).SequenceEqual(new byte[] { 137, 80, 78, 71, 13, 10, 26, 10 }) && "sha256:" + Convert.ToHexString(SHA256.HashData(bytes)).ToLowerInvariant() == meta.GetProperty("revision").GetString(), "M6 SDK PNG bytes/hash bounded");
        Check(System.Buffers.Binary.BinaryPrimitives.ReadUInt32BigEndian(bytes.AsSpan(16, 4)) == meta.GetProperty("width").GetUInt32() && System.Buffers.Binary.BinaryPrimitives.ReadUInt32BigEndian(bytes.AsSpan(20, 4)) == meta.GetProperty("height").GetUInt32(), "M6 SDK actual PNG dimensions match metadata");
        await File.WriteAllBytesAsync(path, bytes);
    }
    public static async Task RunAsync(string directory, bool office)
    {
        if (Directory.Exists(directory)) throw new ArgumentException("Use a fresh readiness evidence directory.");
        Directory.CreateDirectory(directory);
        string first = Path.Combine(directory, "first"), second = Path.Combine(directory, "second"); Directory.CreateDirectory(first); Directory.CreateDirectory(second);
        var observations = new List<object>();
        await using (var a = await Client(first, office))
        await using (var b = await Client(second, office))
        {
            string source = Path.Combine(first, "source.xlsx"), work = Path.Combine(first, "working.xlsx");
            Data(await Call(a, "create_workbook", ("outputPath", source), ("workbook", Book(office))));
            string original = Revision(source);
            Check(Data(await Call(a, "inspect", ("path", source))).GetProperty("source").GetProperty("revision").GetString() == original, "M6 SDK inspect binds source revision");
            var found = Data(await Call(a, "find_rows", ("path", source), ("sheets", new[] { "Data" }), ("keyHeader", "Key"), ("key", "ITEM-001"), ("columns", new[] { "Amount" })));
            Check(found.ToString().Contains("12.5"), "M6 SDK find by business-neutral synthetic key");
            Data(await Call(a, "create_working_copy", ("path", source), ("outputPath", work), ("expectedRevision", original)));
            Check(Revision(work) == original, "M6 SDK byte-identical working copy");
            Data(await Call(a, "compare", ("leftPath", source), ("left", new RangeSelection("Data", "A1:C2")), ("rightPath", work), ("right", new RangeSelection("Data", "A1:C2"))));
            var edit = Data(await Call(a, "edit_workbook", ("path", work), ("outputPath", work), ("expectedRevision", original), ("overwrite", true), ("changes", new WorkbookInput([new("Data", [new("B2", number: 15)])]))));
            Check(Revision(edit.GetProperty("checkpoint").GetProperty("path").GetString()!) == original && Revision(source) == original, "M6 SDK edit retains checkpoint/source");
            string edited = Revision(work);
            Error(await Call(a, "edit_workbook", ("path", work), ("outputPath", work), ("expectedRevision", original), ("overwrite", true), ("changes", Book(false))), "stale_revision");
            Error(await Call(b, "read", ("path", source), ("ranges", new[] { new RangeSelection("Data", "A1:C2") })), "out_of_root");
            string pdfA = Path.Combine(first, "pages.pdf"), pdfB = Path.Combine(second, "pages.pdf"); RenderVerification.PdfFixture(pdfA); RenderVerification.PdfFixture(pdfB);
            var preview = Data(await Call(a, "render_pages", ("path", pdfA), ("pages", new[] { 2 }), ("maxWidth", 400), ("maxHeight", 400)));
            Data(await Call(b, "render_pages", ("path", pdfB), ("pages", new[] { 1 }), ("maxWidth", 400), ("maxHeight", 400)));
            Error(await Call(b, "get_render_artifact", ("artifactId", Id(preview))), "artifact_unavailable");
            await Save(a, preview, Path.Combine(directory, "direct-page2.png"));
            using (var held = File.Open(work, FileMode.Open, FileAccess.ReadWrite, FileShare.None)) Error(await Call(a, "read", ("path", work), ("ranges", new[] { new RangeSelection("Data", "A1") })), "file_busy");
            string corrupt = Path.Combine(first, "corrupt.xlsx"); await File.WriteAllTextAsync(corrupt, "synthetic invalid package"); Error(await Call(a, "inspect", ("path", corrupt)), "invalid_document");
            string unsupported = Path.Combine(first, "legacy.xls"); await File.WriteAllTextAsync(unsupported, "synthetic unsupported format"); Error(await Call(a, "inspect", ("path", unsupported)), "unsupported_format");
            // Bounds and memory samples span several completed batches, without forced GC.
            for (int batch = 0; batch < 5; batch++)
            {
                for (int i = 0; i < 20; i++)
                {
                    Data(await Call(a, "read", ("path", work), ("ranges", new[] { new RangeSelection("Data", "A1:C2") }), ("expectedRevision", edited)));
                    Data(await Call(b, "render_pages", ("path", pdfB), ("pages", new[] { i % 3 + 1 }), ("maxWidth", 160 + (i % 18) * 2), ("maxHeight", 160)));
                }
                var cache = Data(await Call(b, "capabilities")).GetProperty("diagnostics").GetProperty("renderCache");
                Check(cache.GetProperty("entries").GetInt32() <= 16 && cache.GetProperty("bytes").GetInt64() <= RenderService.MaxCacheBytes, "M6 cache entry/byte bounds batch " + batch);
                observations.Add(new { batch, readsPerBatch = 20, rendersPerBatch = 20, first = ServerMemory(a), second = ServerMemory(b), secondRenderCache = cache });
            }
            string word = Path.Combine(first, "source.docx"), wordWork = Path.Combine(first, "working.docx");
            Data(await Call(a, "create_word", ("outputPath", word), ("document", new WordInput([new("title", "Synthetic review"), new("paragraph", "Initial review text.")]))));
            string wordOriginal = Revision(word);
            Data(await Call(a, "create_working_copy", ("path", word), ("outputPath", wordWork), ("expectedRevision", wordOriginal)));
            var blocks = Data(await Call(a, "read", ("path", wordWork))).GetProperty("result").GetProperty("items"); string locator = blocks[1].GetProperty("locator").GetString()!;
            Data(await Call(a, "edit_word", ("path", wordWork), ("outputPath", wordWork), ("expectedRevision", wordOriginal), ("overwrite", true), ("edits", new[] { new WordEdit(locator, new("paragraph", "Reviewed and revised synthetic text.")) })));
            Data(await Call(a, "compare", ("leftPath", word), ("rightPath", wordWork)));
            Check(Revision(word) == wordOriginal, "M6 SDK Word copy/read/edit/compare preserves source");
            if (office)
            {
                var native = Data(await Call(a, "read_native_range", ("path", work), ("sheet", "Data"), ("range", "B2:C2"), ("expectedRevision", edited)));
                Check(native.GetProperty("native").GetProperty("items").EnumerateArray().Single(i => i.GetProperty("address").GetString() == "C2").GetProperty("nativeValue").GetDouble() == 30, "M6 formula edit freshly calculated to30");
                var before = Data(await Call(a, "render_range", ("path", work), ("sheet", "Data"), ("range", "A1:C3")));
                await Save(a, before, Path.Combine(directory, "workbook-before-revision.png"));
                Data(await Call(a, "edit_workbook", ("path", work), ("outputPath", work), ("expectedRevision", edited), ("overwrite", true), ("changes", new WorkbookInput([new("Data", [new("B2", number: 20)])]))));
                Error(await Call(a, "get_render_artifact", ("artifactId", Id(before))), "stale_artifact");
                var after = Data(await Call(a, "render_range", ("path", work), ("sheet", "Data"), ("range", "A1:C3")));
                await Save(a, after, Path.Combine(directory, "workbook-after-revision.png"));
                Data(await Call(a, "recalculate_workbook", ("path", work), ("outputPath", Path.Combine(first, "recalculated.xlsx")), ("sheet", "Data"), ("range", "B2:C2"), ("expectedRevision", Revision(work))));
                var pages = Data(await Call(a, "render_pages", ("path", wordWork), ("pages", new[] { 1 })));
                await Save(a, pages, Path.Combine(directory, "word-reviewed.png"));
                Data(await Call(a, "export_pdf", ("path", wordWork), ("outputPath", Path.Combine(first, "reviewed.pdf"))));
                // Two live native owners are deliberately independent across stdio instances.
                string other = Path.Combine(second, "native.xlsx"); Data(await Call(b, "create_workbook", ("outputPath", other), ("workbook", Book(false))));
                var na = Data(await Call(a, "read_native_range", ("path", work), ("sheet", "Data"), ("range", "A1:C2")));
                var nb = Data(await Call(b, "read_native_range", ("path", other), ("sheet", "Data"), ("range", "A1:C2")));
                var ia = na.GetProperty("native").GetProperty("officeIdentity").Deserialize<OwnedIdentity>()!; var ib = nb.GetProperty("native").GetProperty("officeIdentity").Deserialize<OwnedIdentity>()!;
                Check(ia.Pid != ib.Pid && !ia.Exited() && !ib.Exited(), "M6 independent stdio processes own different live Excel identities");
                var closing = Stopwatch.StartNew();
                while (!ia.Exited() && closing.Elapsed < TimeSpan.FromSeconds(50)) { await Task.Delay(250); Data(await Call(b, "read_native_range", ("path", other), ("sheet", "Data"), ("range", "A1:C2"))); }
                Check(ia.Exited() && !ib.Exited(), "M6 idle cleanup of the first instance leaves the second, still busy, owned Excel usable");
                for (int batch = 0; batch < 4; batch++)
                {
                    for (int i = 0; i < 15; i++) Data(await Call(b, "read_native_range", ("path", other), ("sheet", "Data"), ("range", "A1:C2")));
                    var caps = Data(await Call(b, "capabilities")); Check(caps.GetProperty("nativeExcel").GetProperty("cachedWorkbooks").GetInt32() <= 2, "M6 native workbook bound batch " + batch);
                    using var op = ib.Open(); Check(op is not null, "M6 exact native identity remains live"); op!.Refresh();
                    observations.Add(new { nativeBatch = batch, readsPerBatch = 15, parent = ServerMemory(b), office = new { workingSetBytes = op.WorkingSet64, privateBytes = op.PrivateMemorySize64 }, native = caps.GetProperty("nativeExcel") });
                }
                await File.WriteAllTextAsync(Path.Combine(directory, "load-progress.json"), JsonSerializer.Serialize(observations, Program.Json));
                Console.WriteLine("M6 waiting for actual default native idle cleanup (bounded50s).");
                var wait = Stopwatch.StartNew(); JsonElement idleCaps;
                do
                {
                    await Task.Delay(250);
                    idleCaps = Data(await Call(b, "capabilities"));
                }
                while (wait.Elapsed < TimeSpan.FromSeconds(50) && (!ib.Exited() || idleCaps.GetProperty("nativeExcel").GetProperty("running").GetBoolean() || idleCaps.GetProperty("nativeExcel").GetProperty("cachedWorkbooks").GetInt32() != 0));
                await File.WriteAllTextAsync(Path.Combine(directory, "idle-progress.json"), JsonSerializer.Serialize(new { elapsedMs = wait.Elapsed.TotalMilliseconds, exactOwnerExited = ib.Exited(), state = idleCaps.GetProperty("nativeExcel") }, Program.Json));
                Check(ib.Exited() && !idleCaps.GetProperty("nativeExcel").GetProperty("running").GetBoolean() && idleCaps.GetProperty("nativeExcel").GetProperty("cachedWorkbooks").GetInt32() == 0, "M6 actual default idle closes exact second owner and clears cache");
                observations.Add(new { idleCleanupMs = wait.Elapsed.TotalMilliseconds, native = idleCaps.GetProperty("nativeExcel") });
            }
            else Console.WriteLine("PENDING: native full workflow/load/idle needs --office. Office absence in this harness is simulated.");
            Check(Revision(source) == original && Revision(word) == wordOriginal, "M6 complete workflows leave original sources unchanged");
        }
        Check(!Directory.GetDirectories(first, ".folira-*").Any(p => !Path.GetFileName(p).StartsWith(".folira-checkpoint-")) && !Directory.GetDirectories(second, ".folira-*").Any(), "M6 stdio exit releases completed artifact directories");
        await File.WriteAllTextAsync(Path.Combine(directory, "readiness.json"), JsonSerializer.Serialize(new { schemaVersion = 1, version = Diagnostics.Version, officeRequested = office, nativeBusyRetries = busyRetries, nativeBusyRetryDelayMs = 250, nativeBusyRetryBudgetSeconds = 35, status = "local-readiness-only", actualOfficeFreeHost = new { validated = false, requirementStatus = "waived", decisionDate = "2026-11-29" }, separateRuntimeAbsenceValidated = false, officialSdk = "2.4.0", independentInstances = 2, directReads = 100, pdfRenderCalls = 100, nativeReads = office ? 60 : 0, memoryMethod = "Server process OS counters sampled from the test after completed batches; native exact-identity OS counters; no forced GC, OS cache not flushed. Bounded local run, not a universal leak proof.", observations, pending = new[] { "absence of a separately installed .NET runtime not validated", "named product-client matrix", "real activation failure/busy/modal/crash/legacy Word parent death", "privileged symlink fixtures", "signing and public release" } }, Program.Json));
        Console.WriteLine("M6 local SDK readiness completed; mandatory external release gates remain pending.");
    }
}
