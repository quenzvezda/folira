using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using ModelContextProtocol.Client;
using ModelContextProtocol.Protocol;

namespace Folira;

public static class CompactReadingVerification
{
    static void Check(bool value, string label) { if (!value) throw new InvalidOperationException("FAIL: " + label); Console.WriteLine("PASS: " + label); }
    static JsonElement Data(CallToolResult value)
    {
        using var doc = JsonDocument.Parse(value.Content.OfType<TextContentBlock>().First().Text);
        if (value.IsError == true) throw new InvalidOperationException(doc.RootElement.ToString());
        return doc.RootElement.GetProperty("data").Clone();
    }
    static void Error(CallToolResult value, string code)
    {
        using var doc = JsonDocument.Parse(value.Content.OfType<TextContentBlock>().First().Text);
        Check(value.IsError == true && doc.RootElement.GetProperty("error").GetProperty("code").GetString() == code, "compact structured refusal " + code);
    }
    static JsonElement Page(CallToolResult value) => Data(value).GetProperty("result");
    static string? Next(JsonElement page) => page.GetProperty("pagination").GetProperty("next").GetString();
    static int TextBytes(CallToolResult value) => Encoding.UTF8.GetByteCount(value.Content.OfType<TextContentBlock>().First().Text);
    static string Revision(string path) { using var stream = File.OpenRead(path); return "sha256:" + Convert.ToHexString(SHA256.HashData(stream)).ToLowerInvariant(); }
    static void Replace(string path, string part, string xml) { using var zip = ZipFile.Open(path, ZipArchiveMode.Update); ReadingFixtures.Put(zip, part, xml); }
    static string? Field(JsonElement cell, string name) => cell.TryGetProperty(name, out var value) && value.ValueKind != JsonValueKind.Null ? value.ToString() : null;
    static void Require(bool value, string label) { if (!value) throw new InvalidOperationException("FAIL: " + label); }
    static void Parity(JsonElement detailed, JsonElement compact)
    {
        string? value = Field(compact, "Value");
        foreach (string field in new[] { "Address", "Value", "ValueType", "Formula", "FormulaType", "FormulaReference", "SharedFormulaIndex", "Interpretation" })
            Require(Field(detailed, field) == Field(compact, field), "compact retains " + field);
        string? raw = compact.TryGetProperty("RawValueAbsent", out _) ? null : Field(compact, "RawValue") ?? value;
        Require(Field(detailed, "RawValue") == raw, "compact raw representation reconstructs exactly");
        string? format = compact.TryGetProperty("NumberFormatAbsent", out _) ? null : Field(compact, "NumberFormat") ?? "General";
        Require(Field(detailed, "NumberFormat") == format, "compact format representation reconstructs exactly");
        string? status = Field(compact, "InterpretationStatus") ?? (Field(compact, "ValueType") == "number" ? "numeric; display formatting not applied" : null);
        Require(Field(detailed, "InterpretationStatus") == status, "compact interpretation status retained/defaulted exactly");
        Require(!compact.EnumerateObject().Any(p => p.Value.ValueKind == JsonValueKind.Null), "compact cell has no null properties");
    }
    public static async Task RunAsync(string directory)
    {
        if (Directory.Exists(directory)) throw new ArgumentException("Use a fresh compact reading test directory.");
        Directory.CreateDirectory(directory);
        string sparseRoot = Path.Combine(directory, "sparse"); Fixture.Create(sparseRoot, 20);
        string sparse = Path.Combine(sparseRoot, "synthetic.xlsx");
        XNamespace ns = ReadingPackage.S;
        var rows = new List<XElement>(); int stored = 0;
        for (int row = 1; row <= 3; row++)
        {
            var node = new XElement(ns + "row", new XAttribute("r", row));
            for (int col = 1; col <= (row == 3 ? 5 : 16); col++)
            {
                string address = ReadingPackage.Column(col) + row;
                node.Add(row == 2 ? new XElement(ns + "c", new XAttribute("r", address), new XElement(ns + "v", col - 1)) : new XElement(ns + "c", new XAttribute("r", address), new XAttribute("t", "inlineStr"), new XElement(ns + "is", new XElement(ns + "t", "Synthetic " + address))));
                stored++;
            }
            rows.Add(node);
        }
        Replace(sparse, "xl/worksheets/sheet1.xml", new XDocument(new XElement(ns + "worksheet", new XElement(ns + "sheetData", rows))).ToString());
        string initial = Revision(sparse);
        using var tools = new Tools(new FilePolicy([directory])); RangeSelection[] selection = [new("Data", "A1:P12")];
        var detailed = tools.ReadRanges(sparse, selection, 200, format: "detailed", maxPageBytes: 220000);
        var compact = tools.ReadRanges(sparse, selection, 200);
        var filtered = tools.ReadRanges(sparse, selection, 200, skipBlanks: true);
        var dp = Page(detailed); var cp = Page(compact); var fp = Page(filtered);
        Check(stored == 37 && dp.GetProperty("items").GetArrayLength() == 192 && cp.GetProperty("items").GetArrayLength() == 192 && fp.GetProperty("items").GetArrayLength() == 37, "sparse192 coordinates preserve blanks by default and explicitly filter to37");
        Check(Next(cp) is null && Next(fp) is null, "sparse compact responses fit default page budget");
        Check(!dp.GetProperty("metadata").TryGetProperty("compactDefaults", out _), "detailed metadata omits irrelevant compact-only defaults");
        int detailBytes = TextBytes(detailed), compactBytes = TextBytes(compact), filteredBytes = TextBytes(filtered);
        Check(compactBytes < detailBytes / 2 && filteredBytes < detailBytes / 4, "full contract text substantially smaller, not only item byte counter");
        var meta = cp.GetProperty("metadata"); Check(meta.GetProperty("format").GetString() == "compact" && meta.GetProperty("selections")[0].GetProperty("sheet").GetString() == "Data", "default compact schema exposes shared selection/locator metadata");
        foreach (var cell in cp.GetProperty("items").EnumerateArray())
        {
            Require(!cell.TryGetProperty("locator", out _) && !cell.TryGetProperty("sheet", out _), "compact avoids repeated sheet/locator");
            string addr = cell.GetProperty("cell").GetProperty("Address").GetString()!;
            var legacy = dp.GetProperty("items").EnumerateArray().Single(x => x.GetProperty("cell").GetProperty("Address").GetString() == addr);
            Require(legacy.GetProperty("locator").GetString() == meta.GetProperty("selections")[0].GetProperty("locatorPrefix").GetString() + addr, "shared locator prefix reconstructs original locator");
        }
        Check(true, "all shared prefixes reconstruct the original locators without per-item repetition");
        var all = new List<string>(); string? cursor = null; int pageCount = 0;
        do
        {
            var page = Page(tools.ReadRanges(sparse, selection, 200, cursor, maxPageBytes: 1024)); var items = page.GetProperty("items");
            Check(page.GetProperty("pagination").GetProperty("itemJsonBytes").GetInt32() == Encoding.UTF8.GetByteCount(items.GetRawText()) && Encoding.UTF8.GetByteCount(items.GetRawText()) <= 1024, "byte page counts actual array braces/commas and respects1024");
            all.AddRange(items.EnumerateArray().Select(x => x.GetProperty("cell").GetProperty("Address").GetString()!)); cursor = Next(page); pageCount++;
            Check(cursor is null || items.GetArrayLength() > 0, "continuation always makes progress");
        } while (cursor is not null);
        Check(pageCount > 1 && all.Count == 192 && all.Distinct().Count() == 192, "byte pages cover all coordinates exactly once");
        var first = Page(tools.ReadRanges(sparse, selection, 2)); cursor = Next(first)!;
        Error(tools.ReadRanges(sparse, selection, 3, cursor), "invalid_cursor");
        Error(tools.ReadRanges(sparse, selection, 2, cursor, format: "detailed"), "invalid_cursor");
        Error(tools.ReadRanges(sparse, selection, 2, cursor, skipBlanks: true), "invalid_cursor");
        Error(tools.ReadRanges(sparse, selection, 2, cursor, maxPageBytes: 21000), "invalid_cursor");
        Error(tools.ReadRanges(sparse, [new("Data", "A1:P11")], 2, cursor), "invalid_cursor");
        Error(tools.ReadRanges(sparse, selection, 2, cursor[..^3] + "aaa"), "invalid_cursor");
        using (var second = new Tools(new FilePolicy([directory]))) Error(second.ReadRanges(sparse, selection, 2, cursor), "invalid_cursor");
        Check(Page(tools.ReadRanges(sparse, selection, 2, cursor, format: "compact", skipBlanks: false, maxPageBytes: 20000)).GetProperty("pagination").GetProperty("offset").GetInt32() == 2, "explicit defaults match omitted defaults in cursor binding");
        Error(tools.ReadRanges(sparse, selection, maxPageBytes: 1023), "invalid_input");
        Error(tools.ReadRanges(sparse, selection, maxPageBytes: 220001), "invalid_input");
        Error(tools.ReadRanges(sparse, selection, format: "unknown"), "invalid_input");
        string richRoot = Path.Combine(directory, "rich"); ReadingFixtures.Create(richRoot); string rich = Path.Combine(richRoot, "synthetic.xlsx");
        var legacyRich = Page(tools.ReadRanges(rich, [new("Data", "A2:J6")], 200, format: "detailed", maxPageBytes: 220000)).GetProperty("items");
        var compactRich = Page(tools.ReadRanges(rich, [new("Data", "A2:J6")], 200)).GetProperty("items");
        for (int i = 0; i < legacyRich.GetArrayLength(); i++) Parity(legacyRich[i].GetProperty("cell"), compactRich[i].GetProperty("cell"));
        Check(true, "compact retains typed/raw/formula/date semantics across every rich fixture cell");
        string edgeXml = $"<worksheet xmlns='{ns}'><sheetData><row r='1'><c r='A1'><v>0</v></c><c r='B1' t='b'><v>0</v></c><c r='C1' t='inlineStr'><is><t></t></is></c><c r='D1' t='e'><v>#DIV/0!</v></c><c r='E1'><f>1+1</f></c><c r='F1' s='1'/><c r='H1'/><c r='I1' t='inlineStr'><is><t></t></is></c><c r='J1'><f t='shared' si='1'/></c></row></sheetData></worksheet>";
        Replace(rich, "xl/worksheets/sheet5.xml", edgeXml);
        var edge = Page(tools.ReadRanges(rich, [new("EmptyHidden", "A1:J1")], 200, skipBlanks: true)).GetProperty("items");
        Check(edge.EnumerateArray().Select(x => x.GetProperty("cell").GetProperty("Address").GetString()).SequenceEqual(new[] { "A1", "B1", "C1", "D1", "E1", "I1", "J1" }), "skipBlanks retains zero false empty strings errors and uncached/shared formulas");
        var empty = Page(tools.ReadRanges(rich, [new("EmptyHidden", "F1:H1")], skipBlanks: true));
        Check(empty.GetProperty("items").GetArrayLength() == 0 && Next(empty) is null && empty.GetProperty("pagination").GetProperty("itemJsonBytes").GetInt32() == 2, "all-blank filtered range has a final empty array, no loop");
        Replace(rich, "xl/worksheets/sheet5.xml", $"<worksheet xmlns='{ns}'><sheetData><row r='1'><c r='A1' t='inlineStr'><is><t>{new string('x', 2000)}</t></is></c></row></sheetData></worksheet>");
        Error(tools.ReadRanges(rich, [new("EmptyHidden", "A1")], maxPageBytes: 1024), "item_limit");
        var large = Page(tools.ReadRanges(rich, [new("EmptyHidden", "A1")], maxPageBytes: 4096));
        Check(large.GetProperty("items")[0].GetProperty("cell").GetProperty("Value").GetString()!.Length == 2000 && Next(large) is null, "larger explicit budget returns entire oversized item without truncation");
        Replace(sparse, "xl/worksheets/sheet1.xml", new XDocument(new XElement(ns + "worksheet", new XElement(ns + "dimension", new XAttribute("ref", "A1:P12")), new XElement(ns + "sheetData", rows))).ToString());
        Error(tools.ReadRanges(sparse, selection, 2, cursor), "stale_revision");
        Error(tools.ReadRanges(sparse, selection, expectedRevision: initial), "stale_revision");
        await Protocol(directory, rich);
        await File.WriteAllTextAsync(Path.Combine(directory, "compact-reading.json"), JsonSerializer.Serialize(new { schemaVersion = 1, scope = "synthetic direct/SDK compact reading; no Office", selectedCoordinates = 192, populatedCoordinates = 37, detailedContractTextBytes = detailBytes, compactContractTextBytes = compactBytes, filteredContractTextBytes = filteredBytes, compactReductionPercent = (1d - (double)compactBytes / detailBytes) * 100, filteredReductionPercent = (1d - (double)filteredBytes / detailBytes) * 100, bytePageCount = pageCount, minPageBudget = 1024, defaultPageBudget = 20000, maxPageBudget = 220000, semanticsParity = true, signedCursorOptionBinding = true }, Program.Json));
        Console.WriteLine($"Compact reading complete: contract bytes detailed={detailBytes}, compact={compactBytes}, filtered={filteredBytes}; bounded pages={pageCount}.");
    }
    static async Task Protocol(string directory, string source)
    {
        var info = Office.StartInfo("serve", "--root", directory);
        await using var client = await McpClient.CreateAsync(new StdioClientTransport(new StdioClientTransportOptions { Name = "Folira compact output", Command = info.FileName, Arguments = info.ArgumentList.ToArray(), EnvironmentVariables = new Dictionary<string, string?> { ["FOLIRA_DISABLE_OFFICE"] = "1" } }));
        var tools = await client.ListToolsAsync(); string schema = tools.Single(t => t.Name == "read_ranges").JsonSchema.GetRawText();
        Check(new[] { "format", "skipBlanks", "maxPageBytes" }.All(schema.Contains), "SDK discovers compact/blank/budget options");
        var response = await client.CallToolAsync("read_ranges", new Dictionary<string, object?> { ["path"] = source, ["ranges"] = new[] { new RangeSelection("Data", "A2:B2") } });
        Check(Page(response).GetProperty("metadata").GetProperty("format").GetString() == "compact", "actual SDK omitted format uses compact default");
    }
}
