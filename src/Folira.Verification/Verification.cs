using System.ComponentModel.DataAnnotations;
using System.Diagnostics;
using System.Security.Cryptography;
using System.Text.Json;
using ModelContextProtocol;
using ModelContextProtocol.Client;
using ModelContextProtocol.Protocol;

namespace Folira;

public static class Verification
{
    static void Check(bool condition, string label)
    {
        if (!condition)
            throw new InvalidOperationException("FAIL: " + label);
        Console.WriteLine("PASS: " + label);
    }

    static string AsJson(object value) => JsonSerializer.Serialize(value, Program.Json);
    static string Text(CallToolResult result) => string.Join("", result.Content.OfType<TextContentBlock>().Select(t => t.Text));
    static string? Code(CallToolResult result) =>
        result.IsError == true ? JsonDocument.Parse(Text(result)).RootElement.GetProperty("error").GetProperty("code").GetString() : null;
    public static async Task RunAsync(string directory, bool office)
    {
        Directory.CreateDirectory(directory);
        string fixtures = Path.Combine(directory, "fixtures");
        Fixture.Create(fixtures, 100);
        string xlsx = Path.Combine(fixtures, "synthetic.xlsx"), docx = Path.Combine(fixtures, "synthetic.docx");
        var originalX = SHA256.HashData(await File.ReadAllBytesAsync(xlsx));
        var originalW = SHA256.HashData(await File.ReadAllBytesAsync(docx));
        using (var direct = new Tools(new FilePolicy([fixtures])))
        {
            string cells = Text(direct.ReadRanges(xlsx, [new("Data", "A99:L100")], format: "detailed"));
            Check(cells.Contains("ITEM-000098") && cells.Contains("ITEM-000099"), "direct XLSX offset rows include both adjacent rows");
            Check(cells.Contains("not recalculated") && cells.Contains("B99*2"), "formula and cached-value semantics explicit");
            Check(Text(direct.ReadWord(docx)).Contains("ITEM-000001"), "DOCX table paragraphs extracted");
            Check(Code(direct.ReadRanges(xlsx, [new("Data", "A1:L1667")])) == "invalid_input", "oversized request rejected");
        }

        var info = Office.StartInfo("serve", "--root", fixtures);
        var env = new Dictionary<string, string?>
        {
            ["FOLIRA_DISABLE_OFFICE"] = office ? "0" : "1",
            // The agent-facing capabilities output, without the verification diagnostics.
            [Capabilities.DiagnosticsVariable] = "0"
        };
        await using var client = await McpClient.CreateAsync(new DirectStdioTransport(new StdioClientTransportOptions { Name = "Folira M0 test", Command = info.FileName, Arguments = info.ArgumentList.ToArray(), EnvironmentVariables = env, ShutdownTimeout = TimeSpan.FromSeconds(10) }));
        var tools = await client.ListToolsAsync();
        Check(tools.Any(t => t.Name == "read") && tools.Any(t => t.Name == "render_pages"), "actual MCP initialize/list-tools over stdio");
        Check(!tools.Any(t => t.Name is "read_document" or "render_document"), "removed M0 prototype tools are not advertised");
        ToolMetadata(tools);
        Check(client.ServerInstructions == ServerGuide.Instructions && ServerGuide.Instructions.Length <= ServerGuide.MaxLength && ServerGuide.Instructions.Contains("Excel") && ServerGuide.Instructions.Contains("Word"),
            $"server instructions are sent at initialization within {ServerGuide.MaxLength} characters ({ServerGuide.Instructions.Length})");
        string[] alwaysLoaded = tools.Where(t => t.ProtocolTool.Meta?["anthropic/alwaysLoad"]?.GetValue<bool>() == true).Select(t => t.Name).Order(StringComparer.Ordinal).ToArray();
        Check(alwaysLoaded.SequenceEqual(["find_rows", "inspect", "read", "search", "summarize"]), "exactly inspect, summarize, read, search and find_rows carry _meta anthropic/alwaysLoad on the wire: " + string.Join(", ", alwaysLoaded));
        Check(!tools.Any(t => t.Name is "open_read_session" or "close_read_session" or "close_native_session" or "clear_render_cache") && !tools.Any(t => t.JsonSchema.TryGetProperty("properties", out var p) && p.TryGetProperty("sessionId", out _)),
            "removed session/cache tools and every sessionId parameter are gone");
        await Progress(client, tools, fixtures, xlsx, office);
        var read = await client.CallToolAsync("read", new Dictionary<string, object?> { ["path"] = xlsx, ["ranges"] = new[] { new RangeSelection("Data", "A1:D3") } });
        Check(read.IsError != true && Text(read).Contains("ITEM-000001"), "actual MCP document tool result");
        var capability = await client.CallToolAsync("capabilities", new Dictionary<string, object?>());
        string caps = string.Join("", capability.Content.OfType<TextContentBlock>().Select(t => t.Text));
        Check(caps.Contains(office ? "detected" : "disabled"), office ? "Office registration distinct from activation" : "Office disabled simulation: server starts and direct read works");
        Console.WriteLine($"MEASURE: capabilities response {caps.Length} characters");
        Check(caps.Length <= 2000 && !caps.Contains("\"diagnostics\"") && !caps.Contains("processMemory") && !caps.Contains("requestId"), $"capabilities stays within 2,000 characters without diagnostics ({caps.Length})");
        using (var reported = JsonDocument.Parse(caps))
        {
            var data = reported.RootElement.GetProperty("data");
            Check(data.GetProperty("toolLimits").GetProperty("rangeCells").GetInt32() == 20000 && data.GetProperty("limits").GetProperty("nativeReadCells").GetInt32() > 0, "capabilities report the limits kept out of tool descriptions");
        }
        if (office)
        {
            foreach (var path in new[]
            {
                docx,
                xlsx
            }

            )
            {
                var render = Path.GetExtension(path) == ".docx"
                    ? await client.CallToolAsync("render_pages", new Dictionary<string, object?> { ["path"] = path, ["pages"] = new[] { 1 } })
                    : await client.CallToolAsync("render_range", new Dictionary<string, object?> { ["path"] = path, ["sheet"] = "Data", ["range"] = "A1:D10" });
                Check(render.IsError != true, "MCP render " + Path.GetExtension(path) + " success: " + Text(render));
                using var metadata = JsonDocument.Parse(Text(render));
                var artifacts = metadata.RootElement.GetProperty("data").GetProperty("artifacts");
                if (Path.GetExtension(path) == ".docx")
                    Check(metadata.RootElement.GetProperty("data").GetProperty("target").GetProperty("pdfPageCount").GetInt32() >= 2 && artifacts.GetArrayLength() == 1, "multipage Word source rasterized only the requested first page");

                var retrieved = await client.CallToolAsync("get_render_artifact", new Dictionary<string, object?> { ["artifactId"] = artifacts[0].GetProperty("id").GetString() });
                Check(retrieved.IsError != true, "MCP render artifact retrieval " + Path.GetExtension(path));
                var image = retrieved.Content.OfType<ImageContentBlock>().Single();
                byte[] png = image.DecodedData.ToArray();
                Check(png.Length > 1000 && png.Take(8).SequenceEqual(new byte[] { 137, 80, 78, 71, 13, 10, 26, 10 }), "inline PNG artifact signature " + Path.GetExtension(path));
                await File.WriteAllBytesAsync(Path.Combine(directory, Path.GetExtension(path)[1..] + ".png"), png);
            }
        }

        var finalX = SHA256.HashData(await File.ReadAllBytesAsync(xlsx));
        var finalW = SHA256.HashData(await File.ReadAllBytesAsync(docx));
        Check(originalX.SequenceEqual(finalX) && originalW.SequenceEqual(finalW), "source hashes unchanged after direct/native reads");
        Console.WriteLine(office ? "Selftest complete; installed Office exercised with synthetic fixtures; no clean-host claim." : "Selftest complete; Office absence was simulated, not a separate Office-free machine.");
    }

    // Descriptions are sent to the client in every session; limits and edge cases belong in
    // docs/TOOLS.md and capabilities. Clients use the annotations to decide what to auto-approve.
    const int MaxToolDescription = 360, MaxToolDescriptionTotal = 12000;

    static void ToolMetadata(IList<McpClientTool> tools)
    {
        int Length(McpClientTool tool) => tool.Description?.Length ?? 0;
        Console.WriteLine($"MEASURE: {tools.Count} tools, {tools.Sum(Length)} description characters, longest {tools.Max(Length)}");
        string[] verbose = tools.Where(t => Length(t) > MaxToolDescription).Select(t => t.Name).ToArray();
        Check(verbose.Length == 0, $"every tool description has at most {MaxToolDescription} characters {string.Join(", ", verbose)}");
        Check(tools.Sum(Length) <= MaxToolDescriptionTotal, $"tool descriptions total at most {MaxToolDescriptionTotal} characters");

        string[] unannotated = tools.Where(t => t.ProtocolTool.Annotations is not
        {
            ReadOnlyHint: not null,
            DestructiveHint: not null,
            IdempotentHint: not null,
            OpenWorldHint: false,
            Title.Length: > 0,
        }).Select(t => t.Name).ToArray();
        Check(unannotated.Length == 0, $"every tool declares a title and read-only, destructive, idempotent and closed-world hints {string.Join(", ", unannotated)}");

        static bool Accepts(McpClientTool tool, string parameter) =>
            tool.JsonSchema.TryGetProperty("properties", out var properties) && properties.TryGetProperty(parameter, out _);
        string[] inconsistent = tools.Where(t =>
            (t.ProtocolTool.Annotations!.ReadOnlyHint == true && (Accepts(t, "outputPath") || t.ProtocolTool.Annotations.DestructiveHint == true))
            || (Accepts(t, "overwrite") && t.ProtocolTool.Annotations.DestructiveHint != true)).Select(t => t.Name).ToArray();
        Check(inconsistent.Length == 0, $"writing tools are not read-only and overwrite-capable tools are destructive {string.Join(", ", inconsistent)}");
        ToolEnums(tools);
    }

    // Every enumerated argument is advertised as a JSON Schema enum holding exactly the values the
    // tool's validation accepts; an enum added, dropped or changed on either side fails here.
    static void ToolEnums(IList<McpClientTool> tools)
    {
        static string[] V(AllowedValuesAttribute values) => AllowedValueSets.Values(values);
        string[] formats = V(new OutputFormatsAttribute()), presets = V(new StylePresetsAttribute()), comparisons = V(new RuleComparisonsAttribute());
        string[] wordMatch = V(new WordTextMatchesAttribute()), wordScope = V(new WordScopesAttribute());
        string[] blockTypes = ["title", "heading", "paragraph", "bullet", "numbered", "table", "image"];
        var expected = new Dictionary<string, string[]>
        {
            ["find_rows .keyType"] = ["stored", "date"],
            ["find_rows .format"] = V(new RangeFormatsAttribute()),
            ["find_rows .headerMatch"] = TextMatch.HeaderModes,
            ["find_rows .keyMatch"] = TextMatch.ValueModes,
            ["find_rows .filters[].match"] = FilterMatch.Modes,
            ["summarize .filters[].match"] = FilterMatch.Modes,
            ["summarize .measures[].op"] = V(new SummaryOperationsAttribute()),
            ["summarize .dateBy"] = V(new DatePartsAttribute()),
            ["search .match"] = TextMatch.ValueModes,
            ["search .scope"] = wordScope,
            ["read .part"] = V(new ReadPartsAttribute()),
            ["replace_values .match"] = TextMatch.ValueModes,
            ["append_rows .headerMatch"] = TextMatch.HeaderModes,
            ["read .format"] = V(new RangeFormatsAttribute()),
            ["read_native_range .format"] = formats,
            ["inspect .detail"] = ["summary", "structures"],
            ["compare .mode"] = ["value", "raw", "formula", "rows"],
            ["replace_word_text .match"] = wordMatch,
            ["replace_word_text .mode"] = ["all", "first"],
            ["replace_word_text .scope"] = wordScope,
            ["report_issue .category"] = IssueReportStore.Categories,
            ["restructure_workbook .operations[].type"] = ["addSheet", "renameSheet", "deleteSheet", "moveSheet", "insertRows", "deleteRows", "insertColumns", "deleteColumns", "mergeCells", "unmergeCells", "autoFitRows", "autoFitColumns"],
            ["create_word .document.preset"] = presets,
            ["create_word .document.blocks[].type"] = blockTypes,
            ["edit_word .edits[].action"] = V(new WordEditActionsAttribute()),
            ["edit_word .edits[].replacement.type"] = blockTypes,
            ["edit_word .edits[].blocks[].type"] = blockTypes,
        };
        foreach (string tool in new[] { "inspect", "read", "search", "find_rows", "summarize", "compare" })
            expected[tool + " .csv.encoding"] = V(new CsvEncodingsAttribute());
        foreach (string root in new[] { "create_workbook .workbook", "edit_workbook .changes" })
        {
            expected[root + ".preset"] = presets;
            expected[root + ".sheets[].cells[].style.border"] = ["none", "thin", "medium"];
            expected[root + ".sheets[].cells[].style.horizontal"] = ["left", "center", "right", "general"];
            expected[root + ".sheets[].validations[].type"] = ["list", "whole", "decimal", "date"];
            expected[root + ".sheets[].validations[].comparison"] = comparisons;
            expected[root + ".sheets[].conditionalFormats[].type"] = ["cellValue", "colorScale"];
            expected[root + ".sheets[].conditionalFormats[].comparison"] = comparisons;
        }
        var actual = new Dictionary<string, string[]>();
        void Walk(string tool, JsonElement node, string path)
        {
            if (node.ValueKind == JsonValueKind.Array)
            {
                foreach (var item in node.EnumerateArray()) Walk(tool, item, path);
                return;
            }
            if (node.ValueKind != JsonValueKind.Object) return;
            if (node.TryGetProperty("enum", out var values)) actual[tool + " " + path] = values.EnumerateArray().Select(v => v.ToString()).ToArray();
            foreach (var child in node.EnumerateObject())
                if (child.Name == "properties") foreach (var property in child.Value.EnumerateObject()) Walk(tool, property.Value, path + "." + property.Name);
                else if (child.Name == "items") Walk(tool, child.Value, path + "[]");
                else if (child.Name is "anyOf" or "oneOf" or "allOf") Walk(tool, child.Value, path);
        }
        foreach (var tool in tools) Walk(tool.Name, tool.JsonSchema, "");
        string[] wrong = expected.Keys.Union(actual.Keys).Order(StringComparer.Ordinal)
            .Where(key => !(expected.TryGetValue(key, out var want) && actual.TryGetValue(key, out var got) && want.SequenceEqual(got))).ToArray();
        Check(wrong.Length == 0, $"{expected.Count} enumerated arguments advertise exactly their accepted values as schema enums {string.Join(", ", wrong)}");
        var bounds = new Dictionary<string, (int Min, int Max)> { ["pageSize"] = (PageLimits.MinPageSize, PageLimits.MaxPageSize), ["maxPageBytes"] = (PageLimits.MinPageBytes, PageLimits.MaxPageBytes) };
        var paged = tools.SelectMany(t => t.JsonSchema.TryGetProperty("properties", out var p) ? p.EnumerateObject().Where(a => bounds.ContainsKey(a.Name)).Select(a => (Tool: t.Name, a.Name, a.Value)) : []).ToArray();
        string[] unbounded = paged.Where(a => !(a.Value.TryGetProperty("minimum", out var min) && min.GetInt32() == bounds[a.Name].Min && a.Value.TryGetProperty("maximum", out var max) && max.GetInt32() == bounds[a.Name].Max)).Select(a => a.Tool + "." + a.Name).ToArray();
        Check(paged.Length >= 8 && unbounded.Length == 0, $"{paged.Length} paging arguments advertise their accepted bounds as schema minimum/maximum {string.Join(", ", unbounded)}");
        string readDescription = tools.Single(t => t.Name == "read").Description!;
        Check(V(new ReadPartsAttribute()).Skip(1).All(readDescription.Contains),
            "the read description names every non-body part its part enum accepts");
    }

    // Records progress notifications as the client receives them.
    sealed class ProgressLog : IProgress<ProgressNotificationValue>
    {
        readonly System.Collections.Concurrent.ConcurrentQueue<ProgressNotificationValue> values = new();
        public ProgressNotificationValue[] Values => values.ToArray();
        public void Report(ProgressNotificationValue value) => values.Enqueue(value);

        public async Task<bool> WaitForAsync(string message)
        {
            for (int i = 0; i < 100 && !Values.Any(v => v.Message == message); i++) await Task.Delay(20);
            return Values.Any(v => v.Message == message);
        }

        public bool Increasing() => Values.Zip(Values.Skip(1)).All(pair => pair.First.Progress < pair.Second.Progress);
    }

    // Native stages report coarse progress to callers that send a progress token. Without
    // Office, the PDF rasterization stage of render_pages exercises the same path end to end.
    static async Task Progress(McpClient client, IList<McpClientTool> tools, string fixtures, string xlsx, bool office)
    {
        Check(tools.All(t => !(t.JsonSchema.TryGetProperty("properties", out var p) && p.TryGetProperty("progress", out _))), "progress reporters are not part of any tool input schema");
        string pdf = Path.Combine(fixtures, "progress.pdf");
        RenderVerification.PdfFixture(pdf);
        var log = new ProgressLog();
        var rendered = await client.CallToolAsync("render_pages", new Dictionary<string, object?> { ["path"] = pdf, ["pages"] = new[] { 1 } }, log);
        Check(rendered.IsError != true && await log.WaitForAsync("Rasterizing the selected pages") && log.Increasing(), "render_pages reports progress to a caller with a progress token");
        var silent = await client.CallToolAsync("render_pages", new Dictionary<string, object?> { ["path"] = pdf, ["pages"] = new[] { 2 } });
        Check(silent.IsError != true, "render_pages without a progress token is unchanged");
        if (!office) return;
        var native = new ProgressLog();
        var read = await client.CallToolAsync("read_native_range", new Dictionary<string, object?> { ["path"] = xlsx, ["sheet"] = "Data", ["range"] = "A1:B2" }, native);
        Check(read.IsError != true && await native.WaitForAsync("Excel is reading the selection") && native.Increasing(), "read_native_range reports native stages: " + string.Join(" | ", native.Values.Select(v => v.Message)));
        var export = new ProgressLog();
        var range = await client.CallToolAsync("render_range", new Dictionary<string, object?> { ["path"] = xlsx, ["sheet"] = "Data", ["range"] = "A1:D5" }, export);
        Check(range.IsError != true && await export.WaitForAsync("Starting Office for the PDF export") && await export.WaitForAsync("Rasterizing the selected pages") && export.Increasing(), "render_range reports native export stages: " + string.Join(" | ", export.Values.Select(v => v.Message)));
    }

    static long Uncompressed(string path)
    {
        using var zip = System.IO.Compression.ZipFile.OpenRead(path);
        return zip.Entries.Sum(e => e.Length);
    }

    public static async Task BenchmarkAsync(string directory, bool office)
    {
        Directory.CreateDirectory(directory);
        string fixtures = Path.Combine(directory, "fixtures");
        Fixture.Create(fixtures, 100000);
        string path = Path.Combine(fixtures, "synthetic.xlsx");
        using var samplerCancel = new CancellationTokenSource();
        long peakWorking = 0, peakPrivate = 0;
        var sampler = Task.Run(async () =>
        {
            while (!samplerCancel.IsCancellationRequested)
            {
                using var p = Process.GetCurrentProcess();
                peakWorking = Math.Max(peakWorking, p.WorkingSet64);
                peakPrivate = Math.Max(peakPrivate, p.PrivateMemorySize64);
                await Task.Delay(10);
            }
        });
        // The supported range reader, called in process as the read_ranges tool does it
        // (SHA-256 before and after the streaming scan), replaces the removed M0 reader.
        using var reader = new Tools(new FilePolicy([fixtures]));
        void ReadDeepRows()
        {
            var result = reader.ReadRanges(path, [new("Data", "A99990:L99999")], pageSize: 200, maxPageBytes: 220000);
            if (result.IsError == true) throw new InvalidOperationException("Benchmark read failed: " + Text(result));
        }

        var watch = Stopwatch.StartNew();
        ReadDeepRows();
        double cold = watch.Elapsed.TotalMilliseconds;
        var warm = new List<double>();
        for (int i = 0; i < 5; i++)
        {
            watch.Restart();
            ReadDeepRows();
            warm.Add(watch.Elapsed.TotalMilliseconds);
        }

        long afterReads = Process.GetCurrentProcess().WorkingSet64;
        GC.Collect();
        GC.WaitForPendingFinalizers();
        await Task.Delay(1000);
        long idle = Process.GetCurrentProcess().WorkingSet64;
        var native = new List<JsonElement>();
        if (office)
            foreach (var kind in new[]
            {
                "excel",
                "excel",
                "word"
            }

            )
            {
                string input = Path.Combine(fixtures, kind == "excel" ? "synthetic.xlsx" : "synthetic.docx");
                string pdf = Path.Combine(directory, kind + "-" + native.Count + ".pdf");
                var result = await Office.RunAsync(kind, input, pdf, kind == "excel" ? "A99990:L99999" : "", benchmark: true);
                using (var nativeDoc = JsonDocument.Parse(result))
                {
                    var n = nativeDoc.RootElement;
                    if (!n.GetProperty("success").GetBoolean() || !n.GetProperty("ownedProcessExited").GetBoolean())
                        throw new InvalidOperationException("Native benchmark failure: " + result);
                    if (kind == "excel")
                    {
                        var values = n.GetProperty("observedValues");
                        if (values[0].GetDouble() != 3 || values[2].GetDouble() != 6)
                            throw new InvalidOperationException("Native known-answer B2=3, D2=6 failed");
                    }

                    native.Add(n.Clone());
                }

                if (File.Exists(pdf))
                {
                    watch.Restart();
                    await Pdf.RenderAsync(pdf, Path.ChangeExtension(pdf, "png"));
                    native.Add(JsonSerializer.SerializeToElement(new { pdfRenderMs = watch.Elapsed.TotalMilliseconds }));
                }
            }

        samplerCancel.Cancel();
        await sampler;
        var info = Office.StartInfo("serve", "--root", fixtures);
        await using var client = await McpClient.CreateAsync(new DirectStdioTransport(new StdioClientTransportOptions { Name = "Folira benchmark", Command = info.FileName, Arguments = info.ArgumentList.ToArray() }));
        await Task.Delay(1000);
        var idleServer = await client.CallToolAsync("capabilities", new Dictionary<string, object?>());
        await client.CallToolAsync("read", new Dictionary<string, object?> { ["path"] = path, ["ranges"] = new[] { new RangeSelection("Data", "A99990:L99999") } });
        var activeServer = await client.CallToolAsync("capabilities", new Dictionary<string, object?>());
        var report = new
        {
            timestampUtc = DateTime.UtcNow,
            machine = new
            {
                os = System.Runtime.InteropServices.RuntimeInformation.OSDescription,
                architecture = System.Runtime.InteropServices.RuntimeInformation.ProcessArchitecture.ToString(),
                runtime = System.Runtime.InteropServices.RuntimeInformation.FrameworkDescription,
                cpuCount = Environment.ProcessorCount,
                totalMemoryBytes = GC.GetGCMemoryInfo().TotalAvailableMemoryBytes
            },
            fixture = new
            {
                rows = 100000,
                columns = 12,
                formulaCells = 99999,
                compressedBytes = new FileInfo(path).Length,
                uncompressedBytes = Uncompressed(path),
                sha256 = Convert.ToHexString(SHA256.HashData(await File.ReadAllBytesAsync(path))),
                lookup = "read_ranges Data!A99990:L99999 in process; SHA-256 before and after, streaming scan, no cached index"
            },
            mcp = new
            {
                idle = string.Join("", idleServer.Content.OfType<TextContentBlock>().Select(t => t.Text)),
                afterRead = string.Join("", activeServer.Content.OfType<TextContentBlock>().Select(t => t.Text))
            },
            direct = new
            {
                firstReadMs = cold,
                warmReadMs = warm,
                afterReadsWorkingSetBytes = afterReads,
                idleAfterGcAnd1SecondBytes = idle,
                peakWorkingSetBytes = peakWorking,
                peakPrivateBytes = peakPrivate
            },
            native,
            method = "Run in a fresh process; first read is process-cold only, OS file cache is NOT flushed. 10ms parent memory sampling starts after fixture generation; includes reads and later PDF work. Native peaks use OS process counters; idle holds workbook open for 1 second in benchmark only. No persistent workbook reuse; second Excel sample reopens. Idle is measured after direct reads only. Native worker output reports owned process exit."
        };
        string json = AsJson(report);
        await File.WriteAllTextAsync(Path.Combine(directory, "baseline.json"), json);
        Console.WriteLine(json);
    }
}
