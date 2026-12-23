using System.Diagnostics;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Text.Json;
using System.Xml.Linq;
using ModelContextProtocol.Client;
using ModelContextProtocol.Protocol;

namespace Folira;

public static partial class ReadingVerification
{
    static void Check(bool condition, string label)
    {
        if (!condition)
            throw new InvalidOperationException("FAIL: " + label);
        Console.WriteLine("PASS: " + label);
    }
    static JsonElement Result(CallToolResult result)
    {
        using var doc = JsonDocument.Parse(result.Content.OfType<TextContentBlock>().First().Text);
        if (result.IsError == true)
            throw new InvalidOperationException(doc.RootElement.ToString());
        return doc.RootElement.GetProperty("data").Clone();
    }
    static JsonElement Items(CallToolResult result) => Result(result).GetProperty("result").GetProperty("items");
    static void Error(CallToolResult result, string code)
    {
        using var doc = JsonDocument.Parse(result.Content.OfType<TextContentBlock>().First().Text);
        Check(result.IsError == true && doc.RootElement.GetProperty("error").GetProperty("code").GetString() == code, "structured " + code);
    }
    static void WriterBlocked(string path, bool blocked)
    {
        bool actual = false;
        try
        {
            using var stream = File.Open(path, FileMode.Open, FileAccess.Write, FileShare.Read);
        }
        catch (IOException) { actual = true; }
        Check(actual == blocked, blocked ? "held session blocks source writer" : "source lock released");
    }
    public static async Task RunAsync(string directory, bool skipBenchmark = false)
    {
        ReadingFixtures.Create(directory);
        string x = Path.Combine(directory, "synthetic.xlsx"), w = Path.Combine(directory, "synthetic.docx"), x4 = Path.Combine(directory, "dates1904.xlsx"), wc = Path.Combine(directory, "changed.docx");
        byte[] beforeX = SHA256.HashData(File.ReadAllBytes(x)), beforeW = SHA256.HashData(File.ReadAllBytes(w));
        var policy = new FilePolicy([directory]);
        using var tools = new Tools(policy);
        var inspect = Items(tools.InspectWorkbook(x));
        var dataSheet = inspect.EnumerateArray().Single(i => i.GetProperty("sheet").GetString() == "Data");
        Check(dataSheet.GetProperty("storedCellArea").GetString() == "A1:J8" && dataSheet.GetProperty("declaredDimension").GetString() == "A1:Z99", "actual stored area distinguished from declared dimension");
        Check(inspect.EnumerateArray().Any(i => i.GetProperty("sheet").GetString() == "Chart" && i.GetProperty("supported").GetBoolean() == false), "unsupported chartsheet reported");
        Check(inspect.EnumerateArray().Any(i => i.GetProperty("sheet").GetString() == "EmptyHidden" && i.GetProperty("state").GetString() == "hidden" && i.GetProperty("storedCellArea").ValueKind == JsonValueKind.Null), "empty hidden worksheet inspected");
        var cells = Items(tools.ReadRanges(x, [new("Data", "A2:J6")], 200, format: "detailed", maxPageBytes: 220000)).EnumerateArray().ToDictionary(i => i.GetProperty("cell").GetProperty("Address").GetString()!, i => i.GetProperty("cell"));
        Check(cells["G2"].GetProperty("RawValue").GetString() == "0" && cells["G2"].GetProperty("Value").GetString() == "Rich value" && cells["H2"].GetProperty("Value").GetString() == "Inline Rich", "shared and inline rich strings decoded, raw index retained");
        Check(cells["E2"].GetProperty("Value").GetString() == "true" && cells["F2"].GetProperty("ValueType").GetString() == "error" && cells["I2"].GetProperty("ValueType").GetString() == "iso-date", "stored boolean/error/ISO date types preserved");
        Check(cells["B2"].GetProperty("Interpretation").GetString()!.StartsWith("1904-01-01") && cells["B3"].GetProperty("Interpretation").GetString()!.StartsWith("1900-02-28") && cells["B5"].GetProperty("Interpretation").GetString()!.StartsWith("1900-03-01"), "1900 date serials and leap discontinuity correct");
        Check(cells["B4"].GetProperty("RawValue").GetString() == "60" && cells["B4"].GetProperty("InterpretationStatus").GetString()!.Contains("fictional"), "serial60 retained as fictional leap day");
        Check(cells["B6"].GetProperty("Interpretation").GetString()!.Contains("12:00:00") && cells["C3"].GetProperty("Interpretation").GetString() == "12:00:00" && cells["C4"].GetProperty("Interpretation").GetString() == "129600", "date fractions, time-only and duration kept distinct");
        Check(cells["C5"].GetProperty("Interpretation").ValueKind == JsonValueKind.Null && cells["C5"].GetProperty("InterpretationStatus").GetString() == "unsupported_number_format" && cells["C6"].GetProperty("Interpretation").ValueKind == JsonValueKind.Null, "color codes and quoted date-like literals do not produce false dates");
        Check(cells["D4"].GetProperty("FormulaType").GetString() == "shared" && cells["D4"].GetProperty("SharedFormulaIndex").GetString() == "2" && cells["D4"].GetProperty("DerivedFormula").GetString() == "B4*2" && cells["D4"].GetProperty("Semantics").GetString()!.Contains("not stored text") && cells["D5"].GetProperty("Semantics").GetString()!.Contains("absent"), "shared followers derive labelled formulas and absent formula caches explicit");
        var cross = Items(tools.FindRows(x, ["Data", "Shifted"], "Key", "CASE-001", ["Status", "Owner"]).Result);
        Check(cross.GetArrayLength() == 4 && cross.EnumerateArray().Where(i => i.TryGetProperty("summary", out _)).Select(i => i.GetProperty("headerRow").GetInt32()).SequenceEqual([1, 4]), "same business key across shifted headers and columns");
        Check(Items(tools.FindRows(x, ["Ambiguous"], "Key", "CASE-001", ["Status"]).Result)[0].GetProperty("status").GetString() == "ambiguous_header", "ambiguous detected header rows reported");
        Check(Items(tools.FindRows(x, ["DuplicateHeader"], "Key", "CASE-001", ["Status"], 1).Result)[0].GetProperty("status").GetString() == "ambiguous_header", "duplicate header names reported even with explicit row");
        Check(Items(tools.FindRows(x, ["Ambiguous"], "Key", "CASE-001", ["Status"], 3).Result).GetArrayLength() == 2, "explicit header row resolves shifted header ambiguity");
        var duplicates = Items(tools.FindRows(x, ["Data"], "Key", "CASE-DUP", ["Date"]).Result);
        Check(duplicates[0].GetProperty("status").GetString() == "multiple_rows" && duplicates[0].GetProperty("matchCount").GetInt32() == 2, "duplicate key count known before row pagination");
        Check(Items(tools.FindRows(x, ["Data"], "Missing", "CASE-001", ["Status"]).Result)[0].GetProperty("status").GetString() == "header_not_found", "missing header explicit");
        var comments = Items(tools.ReadComments(x, "Data"));
        Check(comments.GetArrayLength() == 2 && comments[0].GetProperty("type").GetString() == "legacy_note" && comments[0].GetProperty("text").GetString() == "Review note" && comments[1].GetProperty("type").GetString() == "threaded_comment" && comments[1].GetProperty("supported").GetBoolean() && comments[1].GetProperty("text").GetString() == "Threaded synthetic text" && comments[1].GetProperty("authorStatus").GetString() == "persons_part_absent", "legacy notes distinct from threaded comments");
        RangeSelection[] ranges = [new("Data", "A2:C3"), new("Shifted", "B4:D5")];
        string? cursor = null;
        var locators = new List<string>();
        do
        {
            var page = Result(tools.ReadRanges(x, ranges, 3, cursor, format: "detailed", maxPageBytes: 220000));
            locators.AddRange(page.GetProperty("result").GetProperty("items").EnumerateArray().Select(i => i.GetProperty("locator").GetString()!));
            cursor = page.GetProperty("result").GetProperty("pagination").Next();
        } while (cursor is not null);
        Check(locators.Count == 12 && locators.Distinct().Count() == 12, "multiple range pages cover blanks exactly once");
        var first = Result(tools.ReadRanges(x, ranges, 1, format: "detailed", maxPageBytes: 220000));
        cursor = first.GetProperty("result").GetProperty("pagination").Next()!;
        Error(tools.ReadRanges(x, ranges, 1, cursor[..^2] + "aa", format: "detailed", maxPageBytes: 220000), "invalid_cursor");
        using (var otherServer = new Tools(policy))
            Error(otherServer.ReadRanges(x, ranges, 1, cursor, format: "detailed", maxPageBytes: 220000), "invalid_cursor");
        Error(tools.ReadRanges(x, [new("Data", "A1:A2")], 1, cursor, format: "detailed", maxPageBytes: 220000), "invalid_cursor");
        Error(tools.ReadRanges(x, ranges, 1, expectedRevision: "sha256:stale", format: "detailed", maxPageBytes: 220000), "stale_revision");
        // Byte-bounded pages continue whole items rather than shortening raw text.
        using (var z = ZipFile.Open(x, ZipArchiveMode.Update))
        {
            using var sr = new StreamReader(z.GetEntry("xl/worksheets/sheet5.xml")!.Open());
            string xml = sr.ReadToEnd();
            sr.Dispose();
            string row = string.Concat(Enumerable.Range(1, 5).Select(i => $"<c r='{ReadingPackage.Column(i)}1' t='inlineStr'><is><t>{new string('x', 60000)}</t></is></c>"));
            ReadingFixtures.Put(z, "xl/worksheets/sheet5.xml", xml.Replace("<sheetData/>", "<sheetData><row r='1'>" + row + "</row></sheetData>"));
        }
        Error(tools.ReadRanges(x, ranges, 1, cursor, format: "detailed", maxPageBytes: 220000), "stale_revision");
        var bytePage = Result(tools.ReadRanges(x, [new("EmptyHidden", "A1:E1")], 200, format: "detailed", maxPageBytes: 220000));
        Check(bytePage.GetProperty("result").GetProperty("pagination").GetProperty("reason").GetString() == "page_byte_limit" && bytePage.GetProperty("result").GetProperty("items")[0].GetProperty("cell").GetProperty("Value").GetString()!.Length == 60000, "byte limit returns whole raw strings with explicit continuation");
        var byteNext = bytePage.GetProperty("result").GetProperty("pagination").Next();
        Check(Items(tools.ReadRanges(x, [new("EmptyHidden", "A1:E1")], 200, byteNext, format: "detailed", maxPageBytes: 220000)).GetArrayLength() + bytePage.GetProperty("result").GetProperty("items").GetArrayLength() == 5, "byte-bounded continuation recovers all five complete strings");
        byte[] afterFixtureChange = SHA256.HashData(File.ReadAllBytes(x));
        string oversized = Path.Combine(directory, "oversized.xlsx");
        File.Copy(x, oversized);
        using (var z = ZipFile.Open(oversized, ZipArchiveMode.Update))
            ReadingFixtures.Put(z, "xl/worksheets/sheet5.xml", $"<worksheet xmlns='{ReadingPackage.S}'><sheetData><row r='1'><c r='A1' t='inlineStr'><is><t>{new string('x', 64001)}</t></is></c></row></sheetData></worksheet>");
        Error(tools.ReadRanges(oversized, [new("EmptyHidden", "A1")], format: "detailed", maxPageBytes: 220000), "item_limit");
        Error(tools.ReadRanges(x, [new("Data", "A1:XFD1048576")], format: "detailed", maxPageBytes: 220000), "invalid_input");
        var word = Result(tools.ReadWord(w));
        var blocks = word.GetProperty("result").GetProperty("items");
        Check(blocks[0].GetProperty("type").GetString() == "heading" && blocks[0].GetProperty("headingLevel").GetInt32() == 1 && blocks.EnumerateArray().Any(i => i.GetProperty("type").GetString() == "table"), "Word headings and structural tables with stable locators");
        var imageBlock = blocks.EnumerateArray().Single(i => i.TryGetProperty("images", out var images) && images.GetArrayLength() == 2);
        Check(imageBlock.GetProperty("text").GetString()!.Contains("\t") && imageBlock.GetProperty("text").GetString()!.Contains("\n") && !imageBlock.GetProperty("images")[1].GetProperty("supported").GetBoolean(), "Word tabs/breaks and linked image refusal explicit");
        Check(blocks.EnumerateArray().Any(i => i.GetProperty("type").GetString() == "unsupported"), "unsupported Word content control reported");
        string wr = word.GetProperty("source").GetProperty("revision").GetString()!;
        var image = tools.ReadWordImage(w, "image1", wr).Result;
        Result(image);
        Check(image.Content.OfType<ImageContentBlock>().Single().DecodedData.Length > 8, "original embedded PNG returned inline");
        Error(tools.ReadWordImage(w, "external1", wr).Result, "unsupported_structure");
        Error(tools.ReadWordImage(w, "image1", "sha256:stale").Result, "stale_revision");
        Check(Items(tools.CompareRanges(x, new("Data", "B2"), x4, new("Data", "B2"), "value")).GetArrayLength() == 0, "equivalent calendar dates compare equal across1900/1904 systems");
        Check(Items(tools.CompareRanges(x, new("Data", "B2"), x4, new("Data", "B2"), "raw")).GetArrayLength() == 1, "raw date serial difference recoverable");
        Check(Items(tools.CompareRanges(x, new("Data", "B7"), x, new("Data", "B8"), "value")).GetArrayLength() == 0 && Items(tools.CompareRanges(x, new("Data", "B7"), x, new("Data", "B8"), "raw")).GetArrayLength() == 1, "numeric1 and1.0 value equality distinct from raw lexical equality");
        Check(Items(tools.CompareRanges(x, new("Data", "D3"), x, new("Data", "D4"), "formula")).GetArrayLength() == 1, "stored formula metadata comparison");
        Check(Items(tools.CompareWord(w, wc)).GetArrayLength() == 2 && Items(tools.CompareWord(w, w)).GetArrayLength() == 0, "selected Word heading/table differences and equal extraction");
        var compareFirst = Result(tools.CompareWord(w, wc, pageSize: 1));
        string compareCursor = compareFirst.GetProperty("result").GetProperty("pagination").Next()!;
        Check(Items(tools.CompareWord(w, wc, pageSize: 1, continuation: compareCursor)).GetArrayLength() == 1, "comparison continuation binds both source revisions");
        using (var z = ZipFile.Open(wc, ZipArchiveMode.Update))
        {
            using var reader = new StreamReader(z.GetEntry("word/document.xml")!.Open());
            string xml = reader.ReadToEnd();
            reader.Dispose();
            ReadingFixtures.Put(z, "word/document.xml", xml.Replace("Changed Heading", "Changed Again"));
        }
        Error(tools.CompareWord(w, wc, pageSize: 1, continuation: compareCursor), "stale_revision");
        await SkipEmptyAndEscapingAsync(directory, tools);
        await WordTableFormatsAsync(directory, tools);
        await MarkdownAsync(directory, tools);
        await WordNumberingAsync(directory, tools);
        await WordImportsAsync(directory, tools);
        await WordMarksAsync(directory, tools);
        await SessionChecksAsync(policy, tools, x, w);
        await ProtocolChecksAsync(directory, x, w);
        // The only source alteration above was intentional synthetic fixture augmentation.
        Check(beforeW.SequenceEqual(SHA256.HashData(File.ReadAllBytes(w))), "read/compare/image source Word hash unchanged");
        Check(afterFixtureChange.SequenceEqual(SHA256.HashData(File.ReadAllBytes(x))), "read/search/compare source workbook hash unchanged after intentional fixture change");
        Check(!beforeX.SequenceEqual(SHA256.HashData(File.ReadAllBytes(x))), "intentional synthetic change used for stale cursor test");
        if (!skipBenchmark)
            await BenchmarkAsync(directory, policy);
        Console.WriteLine("M2 reading verification complete; no product client integrations or native Office work performed.");
    }
    // read_word skipEmpty keeps locators; tool results escape only what JSON requires.
    static async Task SkipEmptyAndEscapingAsync(string directory, Tools tools)
    {
        string path = Path.Combine(directory, "skip-empty.docx");
        const string special = "Say \"hi\" <b> & caf\u00E9\u00A0x \u2014 \u2018ok\u2019";
        Result(await tools.CreateWord(path, new([new("heading", "Title"), new("paragraph", "First"), new("paragraph", special)])));
        using (var z = ZipFile.Open(path, ZipArchiveMode.Update))
        {
            XDocument xml;
            using (var stream = z.GetEntry("word/document.xml")!.Open()) xml = XDocument.Load(stream);
            var W = ReadingPackage.W;
            var first = xml.Descendants(W + "p").Single(p => p.Value == "First");
            first.AddAfterSelf(
                new XElement(W + "p"),
                new XElement(W + "p", new XElement(W + "r", new XElement(W + "t", new XAttribute(XNamespace.Xml + "space", "preserve"), " \u00A0\t "))),
                new XElement(W + "p", new XElement(W + "r", new XElement(W + "br", new XAttribute(W + "type", "page")))),
                new XElement(W + "p", new XElement(W + "pPr", new XElement(W + "outlineLvl", new XAttribute(W + "val", "0")))));
            ReadingFixtures.Put(z, "word/document.xml", xml.ToString(SaveOptions.DisableFormatting));
        }
        var all = Items(tools.ReadWord(path));
        var kept = Items(tools.ReadWord(path, skipEmpty: true));
        string[] Locators(JsonElement items) => items.EnumerateArray().Select(i => i.GetProperty("locator").GetString()!.Split('/').Last()).ToArray();
        Check(Locators(all).SequenceEqual(["1", "2", "3", "4", "5", "6", "7"]) && Locators(kept).SequenceEqual(["1", "2", "5", "6", "7"]),
            "skipEmpty omits empty and whitespace-only paragraphs, keeps page breaks and empty headings, and leaves locators unchanged");
        var firstPage = Result(tools.ReadWord(path, pageSize: 2, skipEmpty: true));
        string next = firstPage.GetProperty("result").GetProperty("pagination").Next()!;
        Check(Locators(Items(tools.ReadWord(path, pageSize: 2, skipEmpty: true, continuation: next))).SequenceEqual(["5", "6"]), "skipEmpty continuation resumes after the last returned block");
        Error(tools.ReadWord(path, pageSize: 2, continuation: next), "invalid_cursor");

        string raw = tools.ReadWord(path).Content.OfType<TextContentBlock>().First().Text;
        // The relaxed encoder still escapes a few invisible characters such as NBSP.
        Check(raw.Contains("Say \\\"hi\\\" <b> & caf\u00E9\\u00A0x \u2014 \u2018ok\u2019") && !raw.Contains("\\u0022") && !raw.Contains("\\u003C") && !raw.Contains("\\u2014"),
            "tool results write quotes as \\\", and <, &, accented letters, dashes and curly quotes as themselves");
        Check(all.EnumerateArray().Last().GetProperty("text").GetString() == special, "relaxed escaping round-trips the exact text");
    }

    // Read sessions were removed: every read holds the source for one call only, hashing it
    // before and after, and releases it afterwards, also when cancelled.
    static async Task SessionChecksAsync(FilePolicy policy, Tools tools, string x, string w)
    {
        long before = SourceLease.HashPasses;
        Result(tools.ReadRanges(x, [new("Data", "A2:B3")], format: "detailed", maxPageBytes: 220000));
        Check(SourceLease.HashPasses == before + 2, "every read hashes the source before and after the operation");
        WriterBlocked(x, false);
        Result(tools.ReadWord(w));
        WriterBlocked(w, false);
        using var cts = new CancellationTokenSource();
        cts.Cancel();
        Error(tools.ReadRanges(x, [new("Data", "A2:B3")], cancellationToken: cts.Token), "cancelled");
        WriterBlocked(x, false);
        Check(!policy.InternalDirectories.Any(), "no read leaves a held source or private copy behind");
        await Task.CompletedTask;
    }
    static async Task ProtocolChecksAsync(string directory, string x, string w)
    {
        var info = Office.StartInfo("serve", "--root", directory);
        await using (var client = await McpClient.CreateAsync(new DirectStdioTransport(new StdioClientTransportOptions { Name = "Folira M2 test", Command = info.FileName, Arguments = info.ArgumentList.ToArray(), EnvironmentVariables = new Dictionary<string, string?> { ["FOLIRA_DISABLE_OFFICE"] = "1" }, ShutdownTimeout = TimeSpan.FromSeconds(10) })))
        {
            var list = await client.ListToolsAsync();
            Check(new[] { "inspect", "read", "search", "find_rows", "compare", "read_word_image", "export_word_markdown" }.All(name => list.Any(t => t.Name == name)), "MCP discovery includes the merged read tool surface");
            Check(!list.Any(t => t.Name is "read_ranges" or "read_comments" or "read_word" or "read_word_parts" or "read_word_outline" or "inspect_workbook" or "search_values" or "find_word_text" or "compare_ranges" or "compare_word"), "old per-format read tool names are gone, without aliases");
            Check(!list.Any(t => t.Name is "open_read_session" or "close_read_session" or "close_native_session" or "clear_render_cache"), "removed session and cache tools are not advertised");
            string rangeSchema = list.Single(t => t.Name == "read").JsonSchema.GetRawText();
            Check(rangeSchema.Contains("\"sheet\"") && rangeSchema.Contains("\"range\""), "discovered range schema declares explicit lowercase sheet/range properties");
            var arguments = new Dictionary<string, object?> { ["path"] = x, ["ranges"] = new[] { new { sheet = "Data", range = "A2:B3" }, new { sheet = "Shifted", range = "B4:D5" } }, ["pageSize"] = 2 };
            var first = Result(await client.CallToolAsync("read", arguments));
            string next = first.GetProperty("result").GetProperty("pagination").Next()!;
            arguments["continuation"] = next;
            Check(Result(await client.CallToolAsync("read", arguments)).GetProperty("result").GetProperty("pagination").GetProperty("offset").GetInt32() == 2, "actual MCP object-array range schema and continuation");
            Check(Items(await client.CallToolAsync("find_rows", new Dictionary<string, object?> { ["path"] = x, ["sheets"] = new[] { "Data", "Shifted" }, ["keyHeader"] = "Key", ["key"] = "CASE-001", ["columns"] = new[] { "Status", "Owner" } })).GetArrayLength() == 4, "actual MCP cross-sheet business-key lookup");
            var word = Result(await client.CallToolAsync("read", new Dictionary<string, object?> { ["path"] = w }));
            var image = await client.CallToolAsync("read_word_image", new Dictionary<string, object?> { ["path"] = w, ["relationshipId"] = "image1", ["expectedRevision"] = word.GetProperty("source").GetProperty("revision").GetString() });
            Check(image.IsError != true && image.Content.OfType<ImageContentBlock>().Single().MimeType == "image/png", "actual MCP embedded image retrieval");
            await MergedToolsAsync(client, directory, x, w);
            WriterBlocked(x, false);
        }
        await ToolsetsAsync(directory, x);
    }
    static async Task BenchmarkAsync(string directory, FilePolicy policy)
    {
        string large = Path.Combine(directory, "large");
        Fixture.Create(large, 100000);
        string path = Path.Combine(large, "synthetic.xlsx");
        using var tools = new Tools(policy);
        double[] stateless = new double[5];
        RangeSelection[] range = [new("Data", "A99990:L99999")];
        long startHashes = SourceLease.HashPasses;
        var timer = Stopwatch.StartNew();
        Result(tools.ReadRanges(path, range, 200, format: "detailed", maxPageBytes: 220000));
        double first = timer.Elapsed.TotalMilliseconds;
        for (int i = 0; i < stateless.Length; i++)
        {
            timer.Restart();
            Result(tools.ReadRanges(path, range, 200, format: "detailed", maxPageBytes: 220000));
            stateless[i] = timer.Elapsed.TotalMilliseconds;
        }
        long statelessHashes = SourceLease.HashPasses - startHashes;
        Check(statelessHashes == 12, "measured stateless hashing: two SHA256 passes per read");
        object report = new
        {
            fixture = new
            {
                rows = 100000,
                columns = 12,
                bytes = new FileInfo(path).Length,
                revision = Result(tools.ReadRanges(path, range, 1)).GetProperty("source").GetProperty("revision").GetString()
            },
            method = "Same process; OS cache not flushed; same reader/JIT already exercised by semantic tests; selected end rows parsed each call; no native cache or document parse cache; read sessions removed, every read hashes before and after",
            firstLargeFixtureReadMs = first,
            statelessRangeMs = stateless,
            statelessHashPasses = statelessHashes,
            sourcePreserved = "read-only; source hash identified in report",
            workingSetBytes = Process.GetCurrentProcess().WorkingSet64
        };
        await File.WriteAllTextAsync(Path.Combine(directory, "m2-performance.json"), JsonSerializer.Serialize(report, Program.Json));
        Console.WriteLine("M2 measurements: " + JsonSerializer.Serialize(report));
    }
}
