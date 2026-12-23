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
    static string? Next(JsonElement page) => page.GetProperty("pagination").TryGetProperty("next", out var next) ? next.GetString() : null;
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
    // A table row item reconstructs the detailed cell: value type, stored value, number format
    // and interpretation status for numbers/dates, and every formula field.
    static void TableParity(JsonElement detailed, JsonElement row, int k, string column, JsonElement legend, JsonElement columnFormats)
    {
        string type = detailed.GetProperty("ValueType").GetString()!;
        string? value = Field(detailed, "Value");
        var values = row.GetProperty("values");
        Require(values.GetArrayLength() == 0 || values[values.GetArrayLength() - 1].ValueKind != JsonValueKind.Null, "a table row ends with its last value");
        using var blank = JsonDocument.Parse("null");
        var v = k < values.GetArrayLength() ? values[k] : blank.RootElement;
        JsonElement note = row.TryGetProperty("notes", out var notes) && notes.TryGetProperty(column, out var n) ? n : default;
        string? Note(string name) => note.ValueKind == JsonValueKind.Object ? Field(note, name) : null;
        bool noted = Note("Value") is not null;
        Require(!noted || Note("Value") == value && Note("ValueType") == type, "table note keeps the exact stored value " + column);
        switch (type)
        {
            case "blank": Require(v.ValueKind == JsonValueKind.Null, "table blank is null " + column); break;
            case "string" or "iso-date": Require(v.GetString() == value && !noted, "table text is exact " + column); break;
            case "boolean": Require(v.ValueKind == (value == "true" ? JsonValueKind.True : JsonValueKind.False), "table boolean " + column); break;
            case "error": Require(v.GetProperty("error").GetString() == value, "table error code " + column); break;
            case "number":
                if (Field(detailed, "Interpretation") is { } interpretation) Require(v.GetString() == interpretation && !noted, "table shows a date or time without repeating its serial " + column);
                else Require(v.ValueKind == JsonValueKind.Number && v.GetDouble() == double.Parse(value!, System.Globalization.CultureInfo.InvariantCulture) && (noted || v.GetRawText() == value), "table number round-trips or is noted " + column);
                break;
            default: Require(noted, "table unsupported type is noted " + column); break;
        }
        foreach (string field in new[] { "Formula", "FormulaType", "FormulaReference", "SharedFormulaIndex", "DerivedFormula", "DerivedFormulaStatus" })
            Require(Field(detailed, field) == Note(field), "table note retains " + field + " " + column);
        Require((Field(detailed, "FormulaType") is not null && Field(detailed, "RawValue") is null) == (Note("RawValueAbsent") == "True"), "table marks absent cached results " + column);
        // The row's own exception, else the format of the column.
        int? index = row.TryGetProperty("formats", out var formats) && formats.TryGetProperty(column, out var own) ? own.ValueKind == JsonValueKind.Null ? null : own.GetInt32()
            : type is "number" or "iso-date" && columnFormats.ValueKind == JsonValueKind.Object && columnFormats.TryGetProperty(column, out var common) ? common.GetInt32() : null;
        string? format = Field(detailed, "NumberFormat"), status = Field(detailed, "InterpretationStatus");
        bool plain = format == "General" && status is null or "numeric; display formatting not applied";
        if (type is not ("number" or "iso-date") || plain) { Require(index is null, "table omits default formats " + column); return; }
        var entry = legend[index!.Value];
        Require((entry.TryGetProperty("numberFormatAbsent", out _) ? null : Field(entry, "numberFormat")) == format && Field(entry, "interpretationStatus") == status, "table format legend reconstructs " + column);
    }
    static void TableMatches(JsonElement detailedItems, JsonElement table)
    {
        var meta = table.GetProperty("metadata").GetProperty("table");
        var rows = table.GetProperty("items").EnumerateArray().ToArray();
        int compared = 0;
        foreach (var item in detailedItems.EnumerateArray())
        {
            int selection = item.GetProperty("selection").GetInt32();
            var cell = item.GetProperty("cell"); string address = cell.GetProperty("Address").GetString()!;
            string column = new(address.TakeWhile(char.IsLetter).ToArray()); int number = int.Parse(address[column.Length..]);
            var row = rows.Single(r => r.GetProperty("selection").GetInt32() == selection && r.GetProperty("row").GetInt32() == number);
            int k = Array.IndexOf(meta.GetProperty("columns")[selection].EnumerateArray().Select(c => c.GetString()).ToArray(), column);
            TableParity(cell, row, k, column, meta.TryGetProperty("formats", out var legend) ? legend : default, meta.TryGetProperty("columnFormats", out var common) ? common[selection] : default); compared++;
        }
        Require(compared > 0, "table parity compared cells");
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
        var compact = tools.ReadRanges(sparse, selection, 200, format: "compact");
        var filtered = tools.ReadRanges(sparse, selection, 200, format: "compact", skipBlanks: true);
        var dp = Page(detailed); var cp = Page(compact); var fp = Page(filtered);
        Check(stored == 37 && dp.GetProperty("items").GetArrayLength() == 192 && cp.GetProperty("items").GetArrayLength() == 192 && fp.GetProperty("items").GetArrayLength() == 37, "sparse192 coordinates preserve blanks by default and explicitly filter to37");
        Check(Next(cp) is null && Next(fp) is null, "sparse compact responses fit default page budget");
        Check(new[] { dp, cp, fp }.All(p => !p.GetProperty("metadata").TryGetProperty("compactDefaults", out _) && !p.GetProperty("metadata").TryGetProperty("valueSemantics", out _) && !p.TryGetProperty("limitations", out _)), "range metadata carries no static field legends or limitations");
        int detailBytes = TextBytes(detailed), compactBytes = TextBytes(compact), filteredBytes = TextBytes(filtered);
        Check(compactBytes < detailBytes / 2 && filteredBytes < detailBytes / 4, "full contract text substantially smaller, not only item byte counter");
        var meta = cp.GetProperty("metadata"); Check(!meta.TryGetProperty("format", out _) && !meta.TryGetProperty("skipBlanks", out _) && meta.GetProperty("selections")[0].TryGetProperty("locatorPrefix", out _), "compact metadata exposes the shared locator prefix and no request echoes");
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
            var page = Page(tools.ReadRanges(sparse, selection, 200, cursor, format: "compact", maxPageBytes: 1024)); var items = page.GetProperty("items");
            Check(Encoding.UTF8.GetByteCount(items.GetRawText()) <= 1024 && !page.GetProperty("pagination").TryGetProperty("itemJsonBytes", out _), "byte page counts actual array braces/commas and respects1024");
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
        Check(Page(tools.ReadRanges(sparse, selection, 2, cursor, format: "table", skipBlanks: false, maxPageBytes: 20000)).GetProperty("pagination").GetProperty("offset").GetInt32() == 2, "explicit defaults match omitted defaults in cursor binding");
        Check(!first.GetProperty("pagination").TryGetProperty("offset", out _) && first.GetProperty("pagination").GetProperty("reason").GetString() == "item_count_limit", "first page omits offset 0 and states why it stopped");
        Error(tools.ReadRanges(sparse, selection, maxPageBytes: 1023), "invalid_input");
        Error(tools.ReadRanges(sparse, selection, maxPageBytes: 220001), "invalid_input");
        Error(tools.ReadRanges(sparse, selection, format: "unknown"), "invalid_input");
        string richRoot = Path.Combine(directory, "rich"); ReadingFixtures.Create(richRoot); string rich = Path.Combine(richRoot, "synthetic.xlsx");
        var legacyRich = Page(tools.ReadRanges(rich, [new("Data", "A2:J6")], 200, format: "detailed", maxPageBytes: 220000)).GetProperty("items");
        var compactRich = Page(tools.ReadRanges(rich, [new("Data", "A2:J6")], 200, format: "compact")).GetProperty("items");
        for (int i = 0; i < legacyRich.GetArrayLength(); i++) Parity(legacyRich[i].GetProperty("cell"), compactRich[i].GetProperty("cell"));
        Check(true, "compact retains typed/raw/formula/date semantics across every rich fixture cell");
        Table(tools, sparse, selection, rich);
        string edgeXml = $"<worksheet xmlns='{ns}'><sheetData><row r='1'><c r='A1'><v>0</v></c><c r='B1' t='b'><v>0</v></c><c r='C1' t='inlineStr'><is><t></t></is></c><c r='D1' t='e'><v>#DIV/0!</v></c><c r='E1'><f>1+1</f></c><c r='F1' s='1'/><c r='H1'/><c r='I1' t='inlineStr'><is><t></t></is></c><c r='J1'><f t='shared' si='1'/></c></row></sheetData></worksheet>";
        Replace(rich, "xl/worksheets/sheet5.xml", edgeXml);
        var edge = Page(tools.ReadRanges(rich, [new("EmptyHidden", "A1:J1")], 200, format: "compact", skipBlanks: true)).GetProperty("items");
        Check(edge.EnumerateArray().Select(x => x.GetProperty("cell").GetProperty("Address").GetString()).SequenceEqual(new[] { "A1", "B1", "C1", "D1", "E1", "I1", "J1" }), "skipBlanks retains zero false empty strings errors and uncached/shared formulas");
        var empty = Page(tools.ReadRanges(rich, [new("EmptyHidden", "F1:H1")], skipBlanks: true));
        Check(empty.GetProperty("items").GetArrayLength() == 0 && Next(empty) is null && !empty.GetProperty("pagination").GetProperty("hasMore").GetBoolean(), "all-blank filtered range has a final empty array, no loop");
        Replace(rich, "xl/worksheets/sheet5.xml", $"<worksheet xmlns='{ns}'><sheetData><row r='1'><c r='A1' t='inlineStr'><is><t>{new string('x', 2000)}</t></is></c></row></sheetData></worksheet>");
        Error(tools.ReadRanges(rich, [new("EmptyHidden", "A1")], format: "compact", maxPageBytes: 1024), "item_limit");
        var large = Page(tools.ReadRanges(rich, [new("EmptyHidden", "A1")], format: "compact", maxPageBytes: 4096));
        Check(large.GetProperty("items")[0].GetProperty("cell").GetProperty("Value").GetString()!.Length == 2000 && Next(large) is null, "larger explicit budget returns entire oversized item without truncation");
        Replace(sparse, "xl/worksheets/sheet1.xml", new XDocument(new XElement(ns + "worksheet", new XElement(ns + "dimension", new XAttribute("ref", "A1:P12")), new XElement(ns + "sheetData", rows))).ToString());
        Error(tools.ReadRanges(sparse, selection, 2, cursor), "stale_revision");
        Error(tools.ReadRanges(sparse, selection, expectedRevision: initial), "stale_revision");
        await Protocol(directory, rich);
        await File.WriteAllTextAsync(Path.Combine(directory, "compact-reading.json"), JsonSerializer.Serialize(new { schemaVersion = 1, scope = "synthetic direct/SDK compact reading; no Office", selectedCoordinates = 192, populatedCoordinates = 37, detailedContractTextBytes = detailBytes, compactContractTextBytes = compactBytes, filteredContractTextBytes = filteredBytes, compactReductionPercent = (1d - (double)compactBytes / detailBytes) * 100, filteredReductionPercent = (1d - (double)filteredBytes / detailBytes) * 100, bytePageCount = pageCount, minPageBudget = 1024, defaultPageBudget = 20000, maxPageBudget = 220000, semanticsParity = true, signedCursorOptionBinding = true }, Program.Json));
        Console.WriteLine($"Compact reading complete: contract bytes detailed={detailBytes}, compact={compactBytes}, filtered={filteredBytes}; bounded pages={pageCount}.");
    }
    static void Table(Tools tools, string sparse, RangeSelection[] selection, string rich)
    {
        var compact = TextBytes(tools.ReadRanges(sparse, selection, 200, format: "compact", maxPageBytes: 220000));
        var tableResult = tools.ReadRanges(sparse, selection, 200, format: "table", maxPageBytes: 220000);
        var table = Page(tableResult); var items = table.GetProperty("items");
        Check(items.GetArrayLength() == 12 && items[0].GetProperty("values").GetArrayLength() == 16 && items[0].GetProperty("row").GetInt32() == 1 && items[11].GetProperty("values").EnumerateArray().All(v => v.ValueKind == JsonValueKind.Null), "table returns one item per selected row with a value per column, blanks as null");
        Check(items[1].GetProperty("values")[3].ValueKind == JsonValueKind.Number && items[1].GetProperty("values")[3].GetInt32() == 3 && items[0].GetProperty("values")[0].GetString() == "Synthetic A1", "table values are typed JSON numbers and strings");
        Check(TextBytes(tableResult) < compact / 2, $"table contract text is under half of compact ({TextBytes(tableResult)} vs {compact})");
        var meta = table.GetProperty("metadata");
        Check(!meta.TryGetProperty("compactDefaults", out _) && !meta.GetProperty("table").TryGetProperty("semantics", out _) && meta.GetProperty("table").GetProperty("columns")[0].GetArrayLength() == 16, "table metadata names the columns once instead of per cell");
        var filtered = Page(tools.ReadRanges(sparse, selection, 200, format: "table", skipBlanks: true)).GetProperty("items");
        Check(filtered.EnumerateArray().Select(r => r.GetProperty("row").GetInt32()).SequenceEqual([1, 2, 3]), "table skipBlanks omits rows without stored values or formulas");
        var detailed = Page(tools.ReadRanges(sparse, selection, 200, format: "detailed", skipBlanks: true, maxPageBytes: 220000)).GetProperty("items");
        TableMatches(detailed, table); Check(true, "table reconstructs every populated sparse cell");
        var rows = new List<int>(); string? cursor = null; int pages = 0;
        do
        {
            var page = Page(tools.ReadRanges(sparse, selection, 5, cursor, format: "table", maxPageBytes: 1024));
            rows.AddRange(page.GetProperty("items").EnumerateArray().Select(r => r.GetProperty("row").GetInt32())); cursor = Next(page); pages++;
        } while (cursor is not null && pages < 50);
        Check(pages > 1 && rows.SequenceEqual(Enumerable.Range(1, 12)), "table pages cover every row exactly once");
        var first = Page(tools.ReadRanges(sparse, selection, 2, format: "table")); cursor = Next(first)!;
        Error(tools.ReadRanges(sparse, selection, 2, cursor, format: "compact"), "invalid_cursor");
        Check(Page(tools.ReadRanges(sparse, selection, 2, cursor, format: "table")).GetProperty("items")[0].GetProperty("row").GetInt32() == 3, "table cursor is bound to the table format and resumes by row");
        RangeSelection[] richSelection = [new("Data", "A1:J8"), new("Data", "B2:D4")];
        var richDetailed = Page(tools.ReadRanges(rich, richSelection, 200, format: "detailed", maxPageBytes: 220000)).GetProperty("items");
        var richTable = Page(tools.ReadRanges(rich, richSelection, 200, format: "table", maxPageBytes: 220000));
        TableMatches(richDetailed, richTable);
        Check(true, "table reconstructs typed values, dates, booleans, errors, formulas and shared followers across overlapping rich selections");
        var legend = richTable.GetProperty("metadata").GetProperty("table").GetProperty("formats");
        Check(legend.GetArrayLength() == legend.EnumerateArray().Select(e => e.GetRawText()).Distinct().Count() && legend.GetArrayLength() > 0, "table format legend lists each distinct number format once");
        var dup = richTable.GetProperty("items").EnumerateArray().Single(r => r.GetProperty("selection").GetInt32() == 0 && r.GetProperty("row").GetInt32() == 8);
        Check(dup.GetProperty("values")[1].GetDouble() == 1 && dup.GetProperty("notes").GetProperty("B").GetProperty("Value").GetString() == "1.0", "table keeps non-canonical stored number text in notes");
        Error(tools.ReadRanges(sparse, selection, format: "tables"), "invalid_input");
    }
    static async Task Protocol(string directory, string source)
    {
        var info = Office.StartInfo("serve", "--root", directory);
        await using var client = await McpClient.CreateAsync(new DirectStdioTransport(new StdioClientTransportOptions { Name = "Folira compact output", Command = info.FileName, Arguments = info.ArgumentList.ToArray(), EnvironmentVariables = new Dictionary<string, string?> { ["FOLIRA_DISABLE_OFFICE"] = "1" } }));
        var tools = await client.ListToolsAsync(); string schema = tools.Single(t => t.Name == "read").JsonSchema.GetRawText();
        Check(new[] { "format", "skipBlanks", "maxPageBytes" }.All(schema.Contains), "SDK discovers compact/blank/budget options");
        var response = await client.CallToolAsync("read", new Dictionary<string, object?> { ["path"] = source, ["ranges"] = new[] { new RangeSelection("Data", "A2:B2") } });
        var page = Page(response);
        Check(page.GetProperty("items")[0].TryGetProperty("values", out _) && page.GetProperty("metadata").TryGetProperty("table", out _), "actual SDK omitted format uses the table default");
        string text = response.Content.OfType<TextContentBlock>().First().Text;
        var one = await client.CallToolAsync("read", new Dictionary<string, object?> { ["path"] = source, ["ranges"] = new[] { new RangeSelection("Data", "A2:A2") } });
        string oneText = one.Content.OfType<TextContentBlock>().First().Text;
        Console.WriteLine($"MEASURE: one-cell read response {oneText.Length} characters");
        Check(one.IsError != true && oneText.Length <= 500, $"envelope size: a one-cell read response stays within 500 characters ({oneText.Length})");
        using var envelope = JsonDocument.Parse(oneText);
        var root = envelope.RootElement;
        Check(root.EnumerateObject().Select(p => p.Name).SequenceEqual(["success", "data"]) && root.GetProperty("data").GetProperty("source").EnumerateObject().Select(p => p.Name).SequenceEqual(["revision"]),
            "success envelope is {success, data} with source {revision}: no requestId, null error, path echo or read session");
        Check(root.GetProperty("data").GetProperty("result").GetProperty("pagination").EnumerateObject().Select(p => p.Name).SequenceEqual(["returned", "hasMore"]),
            "a complete page reports only returned and hasMore");
        Check(text.Length > 0 && !text.Contains("limitations") && !text.Contains("byteScope") && !text.Contains("Semantics"), "range responses carry no static prose");

        // Metadata and summary fields without a value are omitted, not sent as null.
        static string? NullProperty(JsonElement element, string path = "")
        {
            if (element.ValueKind == JsonValueKind.Object)
                foreach (var property in element.EnumerateObject())
                {
                    string where = path + "/" + property.Name;
                    if (property.Value.ValueKind == JsonValueKind.Null) return where;
                    if (NullProperty(property.Value, where) is { } found) return found;
                }
            else if (element.ValueKind == JsonValueKind.Array)
                foreach (var item in element.EnumerateArray())
                    if (NullProperty(item, path) is { } found) return found;
            return null;
        }
        var noMatch = Page(await client.CallToolAsync("search", new Dictionary<string, object?> { ["path"] = source, ["query"] = "no-such-text-in-this-workbook" }));
        var noMatchItems = noMatch.GetProperty("items");
        Check(noMatchItems.GetArrayLength() >= 1 && noMatchItems.EnumerateArray().All(i => i.TryGetProperty("summary", out _) && i.GetProperty("matchCount").GetInt32() == 0) && NullProperty(noMatch) is null,
            "a workbook search without a match carries no null-valued property (reason and headerRow are omitted): " + (NullProperty(noMatch) ?? "none"));
        string? sample = page.GetProperty("items")[0].GetProperty("values")[0] is { ValueKind: not JsonValueKind.Null } cellValue ? cellValue.ToString() : null;
        if (sample is { Length: > 0 })
        {
            var hit = Page(await client.CallToolAsync("search", new Dictionary<string, object?> { ["path"] = source, ["query"] = sample }));
            Check(hit.GetProperty("items").EnumerateArray().Any(i => i.TryGetProperty("matchedOn", out _)) && NullProperty(hit) is null,
                "a workbook search with matches and no headerRow carries no null-valued property (header is omitted): " + (NullProperty(hit) ?? "none"));
        }
    }
}
